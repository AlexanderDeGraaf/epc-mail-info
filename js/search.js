/* "Search" under Other. Finds words, their translations and the found data in the email and its attachments. No AI. */
import { sourceTexts } from "./check.js";
import { context, el, small, valueNode } from "./dom.js";
import { openText } from "./source.js";
import { bare, escapeRegExp, sentences } from "./text.js";

// Words that mean the same, Dutch and English. "field" names the row of the info box that answers the question.
const SAME_MEANING = [
  {
    field: "Deadline",
    words: ["termijn", "termijnen", "deadline", "wanneer", "uiterlijk", "when", "due", "no later than", "time limit", "frist"],
  },
  {
    field: "Costs",
    words: ["kosten", "kost", "bedrag", "prijs", "taks", "taksen", "cost", "costs", "fee", "fees", "amount", "eur", "usd", "\u20ac", "$"],
  },
  { words: ["factuur", "facturen", "invoice", "debit note", "rechnung"] },
  { words: ["betalen", "betaling", "betaald", "pay", "paid", "payment"] },
  { field: "Applicant", words: ["aanvrager", "applicant", "houder", "proprietor", "anmelder"] },
  { field: "Inventor", words: ["uitvinder", "uitvinders", "inventor", "inventors"] },
  { field: "Title", words: ["titel", "title"] },
  { field: "Priority", words: ["prioriteit", "priority"] },
  { field: "Filing date", words: ["indieningsdatum", "ingediend", "filing date", "filed"] },
  { field: "Grant date", words: ["verlening", "verleend", "grant", "granted"] },
  { field: "Number", words: ["nummer", "nummers", "aanvraagnummer", "number", "application no"] },
  { field: "EP&C ref.", words: ["referentie", "kenmerk", "dossier", "reference", "your ref"] },
  { field: "Their ref.", words: ["referentie", "kenmerk", "reference", "our ref"] },
  {
    field: "Requests",
    words: ["gevraagd", "vraagt", "verzoek", "doen", "actie", "asked", "request", "requested", "please", "instructions", "instructies"],
  },
  { field: "Kind", words: ["afzender", "sender"] },
  { words: ["volmacht", "power of attorney", "poa", "vollmacht"] },
  { words: ["handtekening", "ondertekenen", "ondertekend", "tekenen", "sign", "signed", "signature"] },
  { words: ["verklaring", "declaration", "oath"] },
  { words: ["vertaling", "vertalingen", "vertalen", "translation", "translations", "translate"] },
  { words: ["overdracht", "assignment", "akte", "deed"] },
  { words: ["uitstel", "verlenging", "verlengen", "extension", "extend"] },
  { words: ["conclusie", "conclusies", "claim", "claims"] },
  { words: ["tekening", "tekeningen", "drawing", "drawings"] },
  { words: ["jaartaks", "instandhouding", "renewal", "annuity", "maintenance fee"] },
  { words: ["oppositie", "opposition"] },
  { words: ["bevestigen", "bevestiging", "ontvangst", "confirm", "acknowledge", "receipt"] },
  { words: ["afgewezen", "afwijzing", "geweigerd", "rejection", "rejected", "refusal", "refused"] },
  { words: ["bijlage", "bijlagen", "attachment", "attached", "enclosed"] },
  { words: ["validatie", "valideren", "validation", "validate"] },
  { words: ["eenheidsoctrooi", "eenheidswerking", "unitary"] },
];
const SMALL_WORDS =
  /^(?:de|het|een|en|of|is|zijn|er|wat|wie|waar|welke|welk|hoe|hoeveel|moet|moeten|ik|wij|we|in|op|van|voor|aan|met|te|om|dit|deze|dat|die|staat|staan|iets|over|the|a|an|and|or|are|there|what|who|where|which|how|much|many|must|should|do|does|did|i|to|on|of|for|with|this|that|it|be|was|has|have|any|about|email|e-mail|mail)$/;

const wordPattern = (word) => escapeRegExp(word).replace(/ /g, "\\s+");
const START = "(?<![\\p{L}\\p{N}])";

/** A longer word also matches with another ending: "vertalingen" finds "vertaling". */
function patternOfWord(word) {
  const stem = word.length > 6 && /^[a-z\u00c0-\u024f]+$/.test(word) ? word.slice(0, -2) : word;
  return new RegExp((/^[a-z\d\u00c0-\u024f]/.test(word) ? START : "") + wordPattern(stem), "iu");
}

/** What to look for: patterns for the text, and the rows of the info box that answer the question. */
function understand(question) {
  let rest = ` ${question
    .toLowerCase()
    .replace(/[?!,;:"\u201c\u201d]/g, " ")
    .replace(/\.(?=\s|$)/g, " ")
    .replace(/\s+/g, " ")
    .trim()} `;
  const groups = SAME_MEANING.filter((group) => group.words.some((word) => rest.includes(` ${word} `)));
  groups.forEach((group) => {
    group.words.forEach((word) => {
      rest = rest.replace(` ${word} `, "  ");
    });
  });
  // Two groups with the same words, such as our and their reference, count once.
  const sources = new Set(groups.map((group) => `${START}(?:${group.words.map(wordPattern).join("|")})(?![\\p{L}])`));
  const words = rest.split(" ").filter((word) => word.length > 1 && !SMALL_WORDS.test(word));
  return {
    fields: groups.map((group) => group.field).filter(Boolean),
    patterns: [...[...sources].map((x) => new RegExp(x, "iu")), ...words.map(patternOfWord)],
  };
}

/** The sentences with the most of the words, at most five. */
function findSentences(patterns, mail, a) {
  const hits = [];
  const seen = new Set();
  sourceTexts(mail, a).forEach((source) => {
    sentences(source.text).forEach(({ text, at }) => {
      const score = patterns.filter((pattern) => pattern.test(text)).length;
      const key = bare(text);
      if (!score || seen.has(key)) {
        return;
      }
      seen.add(key);
      const clean = text.trim();
      const start = at + text.length - text.trimStart().length;
      hits.push({ score, text: clean.replace(/\s+/g, " "), name: source.name, open: openText(source, start, clean.length) });
    });
  });
  const best = Math.max(0, ...hits.map((hit) => hit.score));
  return hits.filter((hit) => hit.score === best).slice(0, 5);
}

function answerRow({ label, value, note, points, open }) {
  const text = value || points.map((point) => point.text).join("; ") || note;
  return text && text !== "not found"
    ? el("li", {}, el("span", { className: "muted", textContent: `${label}: ` }), valueNode(text, value ? open : null))
    : null;
}
function sentenceRow({ text, name, open }) {
  return el("li", {}, valueNode(text.length > 220 ? `${text.slice(0, 220)}\u2026` : text, open, "ask"), context(name));
}

/** rows are those of the info box. The question stays with the case, so that it is still there after a redraw. */
export function searchBox(c, a, rows) {
  const field = el("input", {
    type: "search",
    value: c.question || "",
    placeholder: "Search a word, for example: volmacht",
    "aria-label": "Search in this email and its attachments",
  });
  const answer = el("div", { role: "status" });
  function search() {
    c.question = field.value.trim();
    if (!c.question) {
      answer.replaceChildren();
      return;
    }
    const { fields, patterns } = understand(c.question);
    const found = rows.filter((row) => fields.includes(row.label === "Instructions" ? "Requests" : row.label)).map(answerRow);
    const items = [...found, ...findSentences(patterns, c.mail, a).map(sentenceRow)].filter(Boolean);
    const result = items.length ? el("ul", {}, ...items) : small("Nothing found in the email or the attachments that were read.");
    answer.replaceChildren(result, small("Found by searching, without AI."));
  }
  const form = el("form", { className: "ask" }, field, el("button", { type: "submit", textContent: "Search" }));
  form.onsubmit = (event) => {
    event.preventDefault();
    search();
  };
  field.oninput = () => field.value || search();
  search();
  return el("div", { className: "wide" }, form, answer);
}
