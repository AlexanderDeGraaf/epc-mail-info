/* The rows of the info box, before they are drawn. The same rows are searched by "Search".
   part   where the row stands: asked, case, entry, email or more
   label  first column
   value  the thing itself, with a copy button unless copy is false. open shows its source, old is the value that it replaces
   note   explanation, or the whole text when there is no value
   points a list of { text, open, marks }
   marks  what stands behind the value: { text, kind, title, open }. With places it is one mark for all sources
   number the patent number that gives the register links */
import { noCase } from "./analyse.js";
import { lookUp, problemWith, review, splitPoints } from "./check.js";
import { describeDate, describeDeadline } from "./deadline.js";
import { OUTGOING, emailCategory, fileKind, isFromAgent, isInvoice } from "./documents.js";
import { markConflicts } from "./entries.js";
import { findPatentNumbers } from "./numbers.js";
import { placeMark, placesOf } from "./places.js";
import { openText, sourceOf } from "./source.js";

const row = (part, label, value, extra = {}) => ({ part, label, value, note: "", style: "", copy: true, points: [], marks: [], ...extra });
const text = (part, label, note, extra) => row(part, label, "", { note, ...extra });

export const REFERENCE = "EP&C ref.";
export const partOf = (field) => (field === "Deadline" ? "asked" : "case");

const MISSING = "unknown, the text is missing";
const FROM_AI = { text: "AI", kind: "ai", title: "From AI" };
const SCAN = { text: "scan", kind: "warn", title: "Read with OCR. Compare it with the page." };
const QUOTE_NOT_FOUND = { text: "quote not found", kind: "bad" };
const aiMark = (open) => (open ? { ...FROM_AI, title: "From AI. Click to see the source", open } : FROM_AI);
/** The mark of the AI, with every place where the value or quote stands. */
const sourcesOfAI = (places) => (places.length ? placeMark(places, "AI", "ai") : FROM_AI);

/* ---------- Without AI ---------- */

function originOf(found) {
  if (/^(?:subject|message)$/.test(found.where)) {
    return "";
  }
  return found.file ? "from an attachment" : found.where;
}

function requestRow(a, mail) {
  const { reply } = a.overview;
  const label = "Requests";
  if (a.missing) {
    return text("asked", label, MISSING);
  }
  if (!a.asks.length) {
    return text("asked", label, reply, { style: /^(?:Yes|Check|Not)/.test(reply) ? "strong" : "" });
  }
  const note = (/^Yes/.test(reply) ? "" : `${reply}. `) + (a.forwarded ? "In the forwarded email" : "");
  const points = a.asks.map((ask) => ({
    text: ask.value,
    literal: true,
    open: sourceOf(ask, mail, a),
    marks: ask.acts.filter((act) => act !== "confirmation of receipt").map((act) => ({ text: act })),
  }));
  return text("asked", label, note, { points });
}

function deadlineRow(a, mail) {
  const { deadline } = a.overview;
  if (!deadline) {
    return text("asked", "Deadline", a.missing ? MISSING : "not found");
  }
  return row("asked", "Deadline", deadline.shown, {
    note: describeDeadline(deadline),
    style: deadline.days <= 30 ? "hot" : "",
    copy: !deadline.unclear,
    open: sourceOf(deadline.found, mail, a),
  });
}

/** The few case details that count most. Cited patents and data from an earlier email stay under "More from this email". */
function caseDetails(a) {
  const certain = (x) => !x.earlier && !x.warn && !/^after/.test(x.label || "");
  const numbers = a.numbers.filter((x) => certain(x) && !x.file && !/^US (?:patent|publication)$/.test(x.label));
  // All references of a family, first those that the email itself names. The rest keeps its warning.
  const own = a.ownRefs.filter((x) => !x.earlier).sort((x, y) => Number(!!x.warn) - Number(!!y.warn));
  const facts = ["Title", "Applicant", "Filing date"].flatMap((label) => a.facts.filter((x) => x.label === label).slice(0, 1));
  return [
    ...own.map((found) => ({ label: REFERENCE, found })),
    ...a.otherRefs
      .filter(certain)
      .slice(0, 3)
      .map((found) => ({ label: a.overview.kind === OUTGOING ? "Other ref." : "Their ref.", found })),
    ...numbers.slice(0, 2).map((found) => ({ label: "Number", found })),
    ...facts.map((found) => ({ label: found.label, found })),
  ];
}

const kindRow = (a, mail) => {
  const words = /\u201c(.+?)\u201d/.exec(a.overview.why);
  return row("email", "Kind", a.overview.kind, { copy: false, open: words && sourceOf(a.locate(words[1]), mail, a) });
};
const postRows = (a, mail) => (a.post ? a.post.fields.map((x) => row("asked", x.label, x.value, { open: sourceOf(x.hit, mail, a) })) : []);

function moreRows(a) {
  const { why, forward } = a.overview;
  return [
    text("more", "Why", why),
    ...(forward ? [text("more", "Forwarded", forward)] : []),
    ...(a.topics.length ? [text("more", "About", a.topics.map((x) => x.value).join(", "))] : []),
  ];
}

const warningOf = ({ warn }) => (warn ? [{ text: warn, kind: "warn" }] : []);

/** Returns { rows, shown }. "shown" holds what was found and already has a row, so that it is not listed again. */
export function rowsWithoutAI(a, mail) {
  const loose = noCase(a);
  const details = loose ? [] : caseDetails(a);
  const caseRows = details.map(({ label, found }) =>
    row(partOf(label), label, found.value, {
      note: originOf(found),
      open: sourceOf(found, mail, a),
      number: found,
      marks: warningOf(found),
    }),
  );
  if (loose) {
    caseRows.push(text("case", "Case", "no reference or deadline found, probably not about a specific case"));
  } else if (!caseRows.some((x) => x.label === REFERENCE)) {
    caseRows.unshift(text("case", REFERENCE, "not found"));
  }
  const rows = [
    ...(a.overview.kind === OUTGOING ? [] : [requestRow(a, mail)]),
    ...caseRows,
    ...postRows(a, mail),
    ...(loose ? [] : [deadlineRow(a, mail)]),
    kindRow(a, mail),
    ...moreRows(a),
  ];
  return { rows, shown: new Set(details.map((x) => x.found)) };
}

/* ---------- After the check ---------- */

/** The marks behind a sentence of the AI: one for each quote that was found, a red one when a quote was not. */
function evidenceMarks(answer, name, mail, a) {
  const proofs = answer.evidence.filter((x) => x.for.toLowerCase() === name).map((x) => lookUp(x, mail, a));
  const marks = [sourcesOfAI(placesOf("", proofs, [], mail, a))];
  return proofs.some((x) => !x.found) ? [...marks, QUOTE_NOT_FOUND] : marks;
}

/** Attachments in another language: what is in them, and a warning when the AI passed over one. */
function foreignPoints(answer, mail, a) {
  const read = answer.foreign.filter((x) => mail.read.some((file) => file.name === x.source));
  const passedOver = mail.read.filter((file) => file.language && !answer.foreign.some((x) => x.source === file.name));
  const language = (x) => (x.language ? ` (${x.language})` : "");
  return [
    ...read.map((x) => {
      const proof = x.relevant && x.quote ? lookUp(x, mail, a) : null;
      const marks = [aiMark(proof && proof.open), ...(proof && !proof.found ? [QUOTE_NOT_FOUND] : [])];
      return { text: `${x.source}${language(x)}: ${x.relevant || "niets relevants gevonden"}`, marks };
    }),
    ...passedOver.map((file) => ({
      text: file.name + language(file),
      marks: [{ text: "not assessed", kind: "warn", title: "The AI did not say what is in this attachment" }],
    })),
  ];
}

function checkedMarks(item, places) {
  const marks = [];
  if (item.verdict === "confirmed") {
    marks.push(places.length ? placeMark(places, "\u2713", "ok") : { text: "\u2713", kind: "ok", title: "Confirmed by AI" });
  } else if (item.verdict !== "skipped") {
    marks.push(sourcesOfAI(places));
  }
  if (item.proof && item.proof.scan) {
    marks.push(SCAN);
  }
  if (item.warn) {
    marks.push({ text: item.warn, kind: item.verdict === "skipped" ? "warn" : "bad" });
  }
  return marks;
}

function checkedNote(item, a, mail) {
  if (item.field !== "Deadline") {
    return { note: item.verdict === "corrected" ? item.reason : "" };
  }
  const date = /^\d\d-\d\d-\d{4}$/.test(item.value) ? describeDate(mail, item.value) : null;
  const unclear = isUnchanged(item) && a.overview.deadline ? a.overview.deadline.unclear : "";
  const note = [date ? `${date.level}, ${date.text}` : "", unclear, item.reason].filter(Boolean).join(". ");
  return { note, style: date && date.level !== "Normal" ? "hot" : "" };
}

const isUnchanged = (item) => item.verdict === "confirmed" || item.verdict === "skipped";
const FIELD_ORDER = [
  "Deadline",
  REFERENCE,
  "Their ref.",
  "Number",
  "Title",
  "Applicant",
  "Inventor",
  "Filing date",
  "Priority",
  "Grant date",
  "Costs",
];

const firstOpen = ([place]) => openText(place.source, place.at, place.length);

/** One row for a checked item, with what the rules found next to it. */
function checkedRow(item, found, a, mail) {
  const unchanged = isUnchanged(item);
  const places = item.verdict === "skipped" ? [] : placesOf(item.value, item.proofs, unchanged && found ? [found] : [], mail, a);
  const open = places.length ? firstOpen(places) : unchanged && found ? sourceOf(found, mail, a) : item.proof && item.proof.open;
  let number = null;
  if (item.field === "Number" && (!item.warn || item.verdict === "skipped")) {
    number = unchanged ? found : findPatentNumbers(item.value)[0];
  }
  return row(partOf(item.field), item.field, item.value, {
    ...checkedNote(item, a, mail),
    old: item.verdict === "corrected" ? item.old : "",
    olds: item.olds,
    marks: checkedMarks(item, places),
    open,
    number,
  });
}

/** Returns { rows, shown, unsupported, items }. unsupported: what the rules found and the AI could not find back. */
export function rowsWithAI(a, mail, check) {
  const { answer, list, part } = check;
  const before = rowsWithoutAI(a, mail);
  const { shown } = before;
  const items = review(answer, list, mail, a, part);
  const known = [...a.ownRefs, ...a.otherRefs, ...a.numbers, ...a.facts];
  const unsupported = [];
  const loose = noCase(a);
  const evidence = (name) => evidenceMarks(answer, name, mail, a);

  function foundFor(item) {
    if (item.field === "Deadline") {
      return item.olds.length && a.overview.deadline ? [a.overview.deadline.found] : [];
    }
    return item.olds.map((old) => known.find((x) => x.value === old)).filter(Boolean);
  }
  function rowsOf(field) {
    return items
      .filter((item) => item.field === field)
      .flatMap((item) => {
        const allFound = foundFor(item);
        const found = allFound.find((x) => shown.has(x)) || allFound[0] || null;
        if (item.verdict === "not_supported") {
          shown.add(found);
          unsupported.push({ field, value: item.value, reason: item.reason, open: sourceOf(found, mail, a) });
          return [];
        }
        // Extra data that only confirms what was found stays under "More from this email".
        const minor = !item.added && found && !shown.has(found) && field !== "Deadline" && isUnchanged(item);
        if (minor && (!item.warn || item.verdict === "skipped")) {
          return [];
        }
        allFound.forEach((x) => shown.add(x));
        return [checkedRow(item, found, a, mail)];
      });
  }

  const otherFields = items.map((item) => item.field).filter((field) => !FIELD_ORDER.includes(field));
  const fieldRows = [...FIELD_ORDER, ...new Set(otherFields)].flatMap((field) => {
    const rows = rowsOf(field);
    const expected = !loose && (field === REFERENCE || field === "Deadline");
    return rows.length || !expected ? rows : [text(partOf(field), field, a.missing ? MISSING : "not found")];
  });
  const checkedReferences = new Set(items.filter((item) => item.field === REFERENCE).flatMap((item) => [item.value, ...item.olds]));
  const otherReferences = before.rows.filter((x) => x.label === REFERENCE && x.value && !checkedReferences.has(x.value));
  if (otherReferences.length) {
    const place = fieldRows.findLastIndex((x) => x.label === REFERENCE && x.value);
    fieldRows.splice(place + 1, 0, ...otherReferences);
  }
  const asked = splitPoints(answer.gevraagd);
  const foreign = foreignPoints(answer, mail, a);
  const kind = answer.role + (answer.type ? `, ${answer.type.toLowerCase()}` : "");
  const rows = [
    ...(answer.samenvatting ? [text("asked", "Summary", answer.samenvatting, { marks: evidence("samenvatting") })] : []),
    text("asked", answer.type === "Instructions" ? "Instructions" : "Requests", asked.length ? "" : "nothing", {
      points: asked.map((point, i) => ({ text: point, marks: evidence(`gevraagd ${i + 1}`) })),
      marks: asked.length ? [] : [FROM_AI],
    }),
    ...fieldRows,
    ...(answer.let_op ? [text("asked", "Note", answer.let_op, { style: "strong", marks: evidence("let_op") })] : []),
    answer.role
      ? row("email", "Kind", kind, { copy: false, note: a.overview.forward ? "forwarded by a colleague" : "", marks: evidence("role") })
      : kindRow(a, mail),
    ...(answer.document ? [text("email", "Document", answer.document, { marks: evidence("document") })] : []),
    ...(foreign.length ? [text("email", "Other language", "", { points: foreign })] : []),
    ...postRows(a, mail),
    ...moreRows(a),
  ];
  return { rows, shown, unsupported, items };
}

/* ---------- With and without AI. check is null as long as there is no answer. ---------- */

/** Data for Patricia. An answer from before this part existed keeps what the rules found. */
export const LITERATURE = "Cited literature";
/** Found with fixed rules, also after the check: the AI does not list the literature. */
export function literatureRows(a, mail) {
  const files = new Set(a.literature.flatMap((x) => x.places.map((y) => y.name)));
  return a.literature.map((x) => {
    const pages = x.places.slice(0, 6).map((y) => `${files.size > 1 ? `${y.name} ` : ""}p. ${y.page}`);
    const [number] = findPatentNumbers(x.value);
    return row("entry", LITERATURE, x.value, {
      note: [x.label, pages.join(", ")].filter(Boolean).join(", "),
      open: sourceOf(x, mail, a),
      marks: [
        ...(x.like
          ? [{ text: `looks like ${x.like}, check`, kind: "warn", title: "One digit differs. The scan was perhaps read wrong" }]
          : []),
        ...(x.src.from.scan && !x.like ? [SCAN] : []),
      ],
      number: number ? { links: number.links.filter((y) => y.id === "esp") } : null,
      doubtful: !!x.like,
    });
  });
}

/** The rules know these for certain, so they stay when the AI does not mention them. */
const missedRanges = (a, answer) => a.entries.filter((x) => x.isRange && !answer.some((y) => y.value.includes(/\d+/.exec(x.value)[0])));

export function entryRows(a, mail, check) {
  const answer = check && check.answer.entry;
  const fromAI = (x) => {
    const proof = lookUp(x, mail, a);
    const places = placesOf(x.value, [proof], [], mail, a);
    return {
      ...x,
      ai: true,
      also: [],
      places,
      open: places.length ? firstOpen(places) : null,
      scan: proof.scan,
      warn: problemWith(x.value, x.quote, proof),
    };
  };
  const fromRules = (x) => ({ ...x, open: sourceOf(x, mail, a), scan: !!(x.src.from && x.src.from.scan) });
  const entries = answer ? [...markConflicts(answer.map(fromAI)), ...missedRanges(a, answer).map(fromRules)] : a.entries.map(fromRules);
  return entries.map((x) =>
    row("entry", x.field, x.value, {
      note: x.why + (x.also.length ? `, also in ${x.also.join(", ")}` : ""),
      open: x.open,
      marks: [
        ...(x.ai ? [sourcesOfAI(x.places)] : []),
        ...(x.scan ? [SCAN] : []),
        ...(x.conflict
          ? [{ text: "two dates, check", kind: "warn", title: "The email and attachments give different dates for this" }]
          : []),
        ...(x.warn ? [{ text: x.warn, kind: "bad" }] : []),
      ],
    }),
  );
}

export function categoryRows(a, mail, check) {
  const role = check ? check.answer.role : "";
  const view = a.overview;
  if (view.kind === OUTGOING || (a.missing && !role)) {
    return [];
  }
  const category = emailCategory(mail, view, role);
  const files = mail.attachments
    .filter((file) => !file.inline && !isInvoice(file.name))
    .map((file) => ({ name: file.name, kind: fileKind(file.name) }));
  if (isFromAgent(view, role)) {
    return [
      row("email", "Category", category, {
        note: files.length ? "also for the attachments" : "",
        marks: categoryMarks(category, view, role),
      }),
    ];
  }
  const known = files.filter((file) => file.kind).map((file) => ({ text: `${file.name}: ${file.kind.category}`, marks: [] }));
  const open = files.length - known.length;
  const unknown = "depends on agent or client";
  const points = !category && known.length ? [{ text: `Email: ${unknown}`, marks: [] }, ...known] : known;
  let note = open ? `${open} ${open === 1 ? "attachment" : "attachments"} not determined` : "";
  if (!category) {
    note = known.length ? "" : unknown;
  }
  return [row("email", "Category", category, { note, points: points.slice(0, 8), marks: categoryMarks(category, view, role) })];
}
function categoryMarks(category, view, role) {
  return role && category !== view.category ? [{ ...FROM_AI, title: "Follows from the sender that the AI found" }] : [];
}
