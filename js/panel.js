/* Draws one email: the status, the info box, what needs a look, and the tools under Other. */
import { analyse } from "./analyse.js";
import { openSelected, saveEdits } from "./cases.js";
import { splitPoints } from "./check.js";
import { copilotBox } from "./copilot.js";
import { AGENT, fileKind, isFromAgent, isInvoice, officialDocument } from "./documents.js";
import {
  app,
  button,
  context,
  copy,
  copyBadge,
  el,
  makeEditable,
  markNode,
  outsideLink,
  registerLinks,
  section,
  small,
  tag,
  valueNode,
} from "./dom.js";
import { applyEdits, changeValue } from "./edits.js";
import { log, placeInCode } from "./log.js";
import { notice } from "./notice.js";
import { findPatentNumbers, withoutKindCode } from "./numbers.js";
import { technicalOptions } from "./options.js";
import { attachmentBytes, supports } from "./outlook.js";
import { literatureText, resultText } from "./resulttext.js";
import { LITERATURE, REFERENCE, categoryRows, entryRows, literatureRows, rowsWithAI, rowsWithoutAI } from "./rows.js";
import { searchBox } from "./search.js";
import { showFile, showPdf, showText, sourceOf } from "./source.js";
import { splitNode } from "./split.js";
import { session } from "./state.js";
import { statusBox } from "./status.js";
import { size } from "./text.js";
import { clearReference, showReference } from "./topbar.js";
import { closeViewer, isViewerOpen } from "./viewer.js";

const REPLIES = {
  en: { label: "Acknowledge receipt", text: "Dear recipient,\n\nWe acknowledge safe receipt of your e-mail with thanks.\n\nKind regards," },
  nl: {
    label: "Ontvangstbevestiging",
    text: "Geachte meneer, mevrouw,\n\nHartelijk dank voor uw e-mail, wij bevestigen bij deze de ontvangst.\n\nMet vriendelijke groet,",
  },
};
/* ---------- The info box ---------- */

const PARTS = [
  { name: "asked", title: "" }, // Its rows have their own headings.
  { name: "case", title: "Case information" },
  { name: "entry", title: "Information for data entry", note: "Not compared with Patricia." },
  { name: "email", title: "This email" },
];

function pointNode({ text, literal, open, marks }) {
  return el("li", {}, literal ? valueNode(text, open, "ask") : text, ...marks.map(markNode));
}

/** The value of a row, which the user can change. Then it gets the mark "changed", and a click on that puts the old value back. */
function editableValue(row, onChange) {
  const { value, note, open, edit } = row;
  const node = value ? valueNode(value, open) : el("span", { textContent: note });
  return edit ? makeEditable(node, value, (text) => onChange(row, text), showWaiting) : node;
}
function changedMark(row, onChange) {
  if (!row.edit || !row.edit.changed) {
    return null;
  }
  const title = `Changed by you. It was: ${row.edit.was || "not found"}. Click to put that back`;
  return markNode({ text: "changed", kind: "warn", title, open: () => onChange(row, "") });
}

const AS_WRITTEN = new Set(["Title", "Applicant", "Costs", "Deadline"]); // Numbers in these are no list.

const splitOf = ({ label, value, copy: canCopy }) => (canCopy && !AS_WRITTEN.has(label) ? splitNode(value) : null);

function rowNode(row, onChange) {
  const { value, old, copy: canCopy, points, marks, number, note, style, edit } = row;
  const markNodes = marks.map(markNode);
  const canFill = !value && !!edit; // "not found", which the user can fill in.
  const hasContent = value || points.length > 0;
  const split = splitOf(row);
  return el(
    "dd",
    { className: style },
    old ? el("s", { className: "muted", textContent: old }) : null,
    old ? " " : null,
    value || canFill ? editableValue(row, onChange) : null,
    value && canCopy ? copyBadge(value) : null,
    split && split.toggle,
    changedMark(row, onChange),
    points.length ? el("ul", { className: "points" }, ...points.map(pointNode)) : null,
    ...(value ? markNodes : []),
    number ? registerLinks(value, number.links) : null,
    note && !canFill ? el("span", { className: hasContent ? "context" : "", textContent: note }) : null,
    ...(value ? [] : markNodes),
    split && split.list,
  );
}

/** Closed at first, because an office action can cite a lot. */
function literatureNode(rows, onChange) {
  const doubtful = rows.filter((row) => row.doubtful).length;
  const certain = rows.filter((row) => !row.doubtful);
  const count = [certain.length, doubtful ? `${doubtful} to check` : ""].filter(Boolean).join(", ");
  return el(
    "details",
    { className: "more literature", id: "literature" },
    el("summary", { textContent: `${LITERATURE} (${count})` }),
    el("ul", {}, ...rows.map((row) => el("li", {}, ...rowNode(row, onChange).childNodes))),
    certain.length > 1 ? button(`Copy all ${certain.length}`, (node) => copy(certain.map((row) => row.value).join("\n"), node)) : null,
    small("Found with fixed rules. Literature without a patent or XP number is not in this list."),
  );
}

/** Many references, such as those of a whole family, take one place. The one in view also stands in the bar at the top. */
function referencesNode(c, rows, onChange) {
  const node = el("dd");
  const count = rows.length;
  function show(index) {
    c.reference = (index + count) % count;
    const row = rows[c.reference];
    const step = (text, name, by) => button(text, () => show(c.reference + by), { "aria-label": name, title: name });
    const pager = el(
      "div",
      { className: "pager" },
      step("\u2039", "Previous reference", -1),
      el("span", { className: "muted", textContent: `${c.reference + 1} of ${count}` }),
      step("\u203a", "Next reference", 1),
    );
    node.replaceChildren(...rowNode(row, onChange).childNodes, ...(count > 1 ? [pager] : []));
    showReference(row.value, count - 1, () => show(c.reference + 1));
  }
  show(Math.min(c.reference || 0, count - 1));
  return node;
}

/** Rows in two columns. The same label is written once. */
function table(rows, onChange, className = "meta") {
  const cells = rows.flatMap((row, i) => {
    const repeated = i > 0 && rows[i - 1].label === row.label;
    return [el("dt", { textContent: repeated ? "" : row.label }), rowNode(row, onChange)];
  });
  return el("dl", { className }, ...cells);
}

function infoBox(c, rows) {
  const onChange = (row, value) => saveEdits(c, changeValue(c.mail.edits, row, value));
  const references = rows.filter((row) => row.label === REFERENCE);
  const literature = rows.filter((row) => row.label === LITERATURE);
  const sections = PARTS.flatMap(({ name, title, note }) => {
    const own = rows.filter((row) => row.part === name && !references.includes(row) && !literature.includes(row));
    const withLiterature = name === "entry" && literature.length > 0;
    const withReferences = name === "case" && references.length > 0;
    if (!own.length && !withReferences && !withLiterature) {
      return [];
    }
    const list = table(own, onChange, name === "asked" ? "meta stack" : "meta");
    if (withReferences) {
      list.prepend(el("dt", { textContent: REFERENCE }), referencesNode(c, references, onChange));
    }
    if (withLiterature) {
      list.append(el("dd", { className: "whole" }, literatureNode(literature, onChange)));
    }
    if (note) {
      list.append(el("dd", { className: "context whole", textContent: note }));
    }
    return [el("section", {}, title ? el("h2", { textContent: title }) : null, list)];
  });
  return el("div", { className: "card" }, ...sections);
}

/* ---------- Lists below the info box ---------- */

/** Something that was found, with its place in the email. extra comes right after the value. */
function foundItem(x, open, extra = null) {
  const uncertain = /^(?:Unclear|Year)/.test(x.note || "");
  const remark = x.note || x.warn;
  const split = splitNode(x.value);
  const showContext = x.context && x.where !== "subject" && x.context !== x.value;
  return el(
    "li",
    {},
    valueNode(x.value, open),
    uncertain ? null : copyBadge(x.value),
    split && split.toggle,
    extra,
    x.near ? tag(`near \u201c${x.near}\u201d`, "near") : null,
    x.label ? tag(x.label) : null,
    remark ? tag(remark, "warn") : null,
    tag(x.where),
    registerLinks(x.value, x.links),
    showContext ? context(x.context) : null,
    split && split.list,
  );
}

function unsupportedItem({ field, value, open, reason }) {
  return el(
    "li",
    {},
    el("span", { className: "muted", textContent: `${field}: ` }),
    valueNode(value, open),
    tag("not supported", "bad"),
    reason ? context(reason) : null,
  );
}

function askedItem(ask, open) {
  return el("li", {}, valueNode(ask.value, open, "ask"), copyBadge(ask.value), ...ask.acts.map((act) => tag(act)));
}

function publicationItem(x, open) {
  const [number] = findPatentNumbers(x.value);
  const link = number && number.links.find((y) => y.id === "esp");
  return foundItem(x, open, outsideLink("Espacenet", link ? link.url : `https://worldwide.espacenet.com/patent/search?q=pn=${x.value}`));
}

function sizeOrType(file) {
  return { item: "attached email", cloud: "cloud file" }[file.type] || size(file.size);
}

/** What was read of a file. For a ZIP one line for every file in it. */
function readLine(file, attachment) {
  const inZip = file.name !== attachment.name;
  const mentions = file.text ? officialDocument(file.text) : "";
  const result =
    file.error || `read, ${file.language ? `in ${file.language}, ` : ""}${file.note}${mentions ? `, mentions ${mentions}` : ""}`;
  const open = file.bytes ? () => showFile(file) : null;
  return el("span", { className: "context" }, inZip ? valueNode(file.name, open, "plain") : null, inZip ? `: ${result}` : result);
}

function attachmentItem(attachment, c, fromAgent) {
  const { mail } = c;
  const kind = fileKind(attachment.name);
  const invoice = isInvoice(attachment.name);
  const type = kind ? kind.type : "";
  const category = fromAgent ? AGENT : kind ? kind.category : "";
  const read = mail.read.filter((file) => file.id === attachment.id);
  async function open(event) {
    const known = read.find((file) => file.bytes);
    if (known) {
      showFile(known);
      return;
    }
    const node = event.currentTarget;
    node.disabled = true;
    const stillOpen = () => session.current === c;
    try {
      const bytes = await attachmentBytes(c.item, attachment);
      if (stillOpen()) {
        showPdf({ title: attachment.name, bytes });
      }
    } catch (error) {
      if (stillOpen()) {
        showText(attachment.name, `This file could not be opened: ${error.message}`);
      }
    }
    node.disabled = false;
  }
  const canOpen = /\.pdf$/i.test(attachment.name) && attachment.type === "file" && supports("1.8");
  return el(
    "li",
    {},
    valueNode(attachment.name, canOpen ? open : null),
    copyBadge(attachment.name),
    tag(sizeOrType(attachment)),
    invoice ? tag("possibly an invoice", "warn") : type ? tag(type) : null,
    category && !invoice && category !== type ? tag(category) : null,
    ...read.map((file) => readLine(file, attachment)),
  );
}

/** Outlook lists the attachments itself. These need a look: a ZIP, a possible invoice, another language, or not readable. */
function needsLook(attachment, mail) {
  const read = mail.read.filter((file) => file.id === attachment.id);
  return (
    isInvoice(attachment.name) ||
    (/\.zip$/i.test(attachment.name) && read.length > 0) ||
    read.some((file) => file.language || file.partial || (file.error && !/skipped$/.test(file.error)))
  );
}

/** Returns { inView, more, count }: what needs a look, and everything else that was found, one click away. */
function lists(c, a, check, { rows, shown, unsupported = [] }) {
  const { mail } = c;
  const item = (x) => foundItem(x, sourceOf(x, mail, a));
  const left = (list) => list.filter((x) => !shown.has(x));
  const references = left([...a.ownRefs, ...a.otherRefs]);
  const numbers = left(a.numbers);
  const deadline = a.overview.deadline && a.overview.deadline.found;
  const dates = a.dates.filter((x) => x !== deadline);
  const otherDeadlines = dates.filter((x) => x.near && !x.earlier && !(check && rows.some((row) => row.value === x.value)));
  const otherDates = dates.filter((x) => !otherDeadlines.includes(x)).slice(0, 25);
  const knownNumbers = new Set(a.numbers.map((x) => withoutKindCode((x.key || x.value).toUpperCase().replace(/\s/g, ""))));
  const cited = new Set(a.literature.map((x) => withoutKindCode(x.value)));
  const publications = a.publications.filter((x) => {
    if (cited.has(withoutKindCode(x.value))) {
      return false;
    }
    const [number] = findPatentNumbers(x.value);
    return !number || !knownNumbers.has(withoutKindCode(number.std).toUpperCase().replace(/\s/g, ""));
  });
  const fromAgent = isFromAgent(a.overview, check ? check.answer.role : "");
  const attachments = mail.attachments.filter((file) => !file.inline);
  const file = (x) => attachmentItem(x, c, fromAgent);
  const special = attachments.filter((x) => needsLook(x, mail));
  const ordinary = attachments.filter((x) => !special.includes(x));
  const certain = (list) => list.filter((x) => !x.warn);
  const doubtful = [...references, ...numbers].filter((x) => x.warn);
  const facts = left(a.facts);
  const counted = [certain(references), certain(numbers), otherDates, a.periods, facts, publications, ordinary];
  return {
    inView: [
      section("Other deadline dates", otherDeadlines.map(item)),
      section("Check these", [...unsupported.map(unsupportedItem), ...doubtful.map(item)]),
      section("Attachments to note", special.map(file)),
    ],
    count: counted.reduce((total, list) => total + list.length, 0),
    more: [
      section("Other references", certain(references).map(item)),
      section("Patent numbers", certain(numbers).map(item)),
      section("Dates", otherDates.map(item)),
      section("Periods, not calculated", a.periods.map(item)),
      section("Case data", facts.map(item)),
      check
        ? section(
            "Requests, literally",
            a.asks.map((x) => askedItem(x, sourceOf(x, mail, a))),
          )
        : null,
      section(
        "Publications in files",
        publications.map((x) => publicationItem(x, sourceOf(x, mail, a))),
      ),
      section("Attachments", ordinary.map(file)),
    ],
  };
}

/* ---------- The panel ---------- */

const ASKS_RECEIPT = /ontvangst\S*(?:\s+\S+){0,4}\s+(?:te\s+)?bevestig|bevestig\S*(?:\s+\S+){0,4}\s+ontvangst|ontvangstbevestiging/i;
/** Both buttons before the check, after it only the one in the language of the sender: Dutch, or else English. They only copy a text. */
function replyButtons(a, mail, check) {
  const language = (check && check.answer.language) || (a.dutch ? "nl" : "en");
  const fitting = language === "nl" ? "nl" : "en";
  const wanted = !!a.receipt || (!!check && splitPoints(check.answer.gevraagd).some((point) => ASKS_RECEIPT.test(point)));
  return Object.entries(REPLIES).flatMap(([lang, { label, text }]) => {
    if (check && lang !== fitting) {
      return [];
    }
    const node = button(label, (self) => copy(text, self), { title: "Copies the text of the acknowledgement", lang });
    if (!wanted || lang !== fitting) {
      return [node];
    }
    node.className = "wanted";
    return [node, a.receipt ? valueNode("asked for", sourceOf(a.receipt, mail, a), "tag warn") : tag("asked for", "warn")];
  });
}

function incompleteNotice(problem) {
  return el(
    "div",
    { className: "notice", role: "status" },
    el("strong", { textContent: "Incomplete: Outlook did not supply the text of this email" }),
    el("div", { textContent: `Only the subject and attachment names were searched. Outlook says: ${problem}` }),
    el("div", { className: "bar" }, button("Try again", openSelected)),
  );
}

/** What the user had open or was typing, to put it back after a redraw of the same email. */
function rememberView() {
  const open = [...app.querySelectorAll("details[open]")].map((node) => node.id);
  const typing = document.activeElement && document.activeElement.closest(".ask input");
  const draft = typing && typing.value;
  const scroller = document.scrollingElement.scrollTop ? document.scrollingElement : document.body;
  const { scrollTop } = scroller;
  return () => {
    open.forEach((id) => {
      const node = document.getElementById(id);
      if (node) {
        node.open = true;
      }
    });
    if (typing) {
      const field = app.querySelector(".ask input");
      field.value = draft;
      field.focus();
    }
    scroller.scrollTop = scrollTop;
  };
}

function drawPanel(c) {
  const { mail } = c;
  const restore = c.drawn ? rememberView() : () => {};
  c.drawn = true;
  c.dirty = false;
  closeViewer();
  clearReference();

  const a = analyse(mail);
  const check = c.read ? mail.check : null; // The sources of a saved check are looked up in the attachments, so those are read first.
  const result = check ? rowsWithAI(a, mail, check) : rowsWithoutAI(a, mail);
  const rows = applyEdits(
    [...result.rows, ...categoryRows(a, mail, check), ...entryRows(a, mail, check), ...literatureRows(a, mail)],
    mail,
  );
  const asText = () => resultText(check.answer, result.items, mail.edits, rows);
  const { inView, more, count } = lists(c, a, check, result);
  const status = statusBox(c, () => c.dirty && render(c));
  const moreRows = table(rows.filter((row) => row.part === "more"));
  const tools = el(
    "div",
    { className: "bar tools" },
    searchBox(c, a, rows),
    check
      ? button("Copy result", (node) => copy(asText(), node), {
          title: "Copies the whole result in Dutch",
        })
      : null,
    el(
      "details",
      { className: "more wide", id: "more" },
      el("summary", { textContent: `More from this email${count ? ` (${count})` : ""}` }),
      moreRows,
      ...more,
    ),
    technicalOptions(c, status),
  );
  app.replaceChildren(
    ...[
      mail.bodyError ? incompleteNotice(mail.bodyError) : null,
      status.box,
      infoBox(c, rows),
      el("div", { className: "bar tools" }, ...replyButtons(a, mail, check)),
      ...inView,
      copilotBox(c, { mail, a, check, result: asText, literature: literatureText(rows) }),
      el("details", { className: "more other", id: "other" }, el("summary", { textContent: "Other" }), tools),
      small(`Click a value to see its source, double-click to change it.${check ? "" : " Found with fixed rules, without AI."}`),
    ].filter(Boolean),
  );
  restore();
}

function render(c) {
  try {
    drawPanel(c);
  } catch (error) {
    log(`ERROR while drawing: ${error.message || error} ${placeInCode(error)}`);
    notice("The panel could not show this email", "Copy the report and send it to the administrator.", true);
  }
}

/** Draws a case. While the user looks at a source or fills in the address, the new drawing waits. */
export function showCase(c, isNew) {
  if (!isNew && (isViewerOpen() || app.querySelector(".claude input, .edit"))) {
    c.dirty = true;
    return;
  }
  render(c);
}
export function showWaiting() {
  const c = session.current;
  if (c && c.dirty) {
    render(c);
  }
}
