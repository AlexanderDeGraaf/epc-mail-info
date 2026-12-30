/* Which document a file or email is about, and its category in Patricia. The categories are those of the dashboard. */
import { OWN } from "./find.js";
import { all, around } from "./text.js";

export const PTO = "PTO correspondence";
export const AGENT = "Foreign agent correspondence";
export const INTERNAL = "Internal correspondence";
const CLIENT = "Client correspondence";
const ANNUITY = "Annuity correspondence";
export const OUTGOING = "Outgoing email"; // A kind of email, not a category.

const ABOUT_ANNUITY = /\bannuit(?:y|ies)\b|\brenewal fees?\b|\bmaintenance fees?\b|\bjaartaks\w*|\binstandhoudingstaks\w*/i;
// Fixed words in a file name or text. The first match counts. Without a category the words only tell what an email is about.
const DOCUMENTS = [
  { name: "Non-final office action", pattern: /\bnon[-\s\u2010-\u2014]*final (?:office ?action|rejection)\b/i, category: PTO },
  { name: "Final office action", pattern: /(?<!\bnon[-\s\u2010-\u2014]*)\bfinal (?:office ?action|rejection)\b/i, category: PTO },
  {
    name: "Office action",
    pattern:
      /\b(?:office ?action|examination report|communication (?:pursuant to|under) article 94 ?\(3\)|pr(?:\u00fc|ue)fungsbescheid)(?!\w)/i,
    category: PTO,
  },
  { name: "Summons to oral proceedings", pattern: /\bsummons to (?:attend )?oral proceedings\b/i, category: PTO },
  { name: "Search report", pattern: /\bsearch ?report\b|\brecherchenbericht\b|\bonderzoeksrapport\b|\bISR\b/i, category: PTO },
  { name: "Written opinion", pattern: /\bwritten ?opinion\b|\bschriftelijke opinie\b/i, category: PTO },
  { name: "Preliminary report on patentability", pattern: /\bpreliminary report on patentability\b|\bIPRP\b|\bIPER\b/i, category: PTO },
  { name: "Rule 161/162", pattern: /\brules? ?161\b/i, category: PTO },
  { name: "Rule 71(3)", pattern: /\brule 71 ?\(3\)|\bintention to grant\b/i, category: PTO },
  {
    name: "Allowance or grant",
    pattern: /\bnotice of allowance\b|\bdecision to grant\b|\bissue notification\b|\bcertificate of grant\b|\bverleningsbesluit\w*/i,
    category: PTO,
  },
  { name: "Filing receipt", pattern: /\bfiling ?receipt\b|\backnowledge?ment of receipt\b|\bontvangstbevestiging\b/i, category: PTO },
  {
    name: "Formal deficiency",
    pattern: /\binvitation to (?:correct|remedy)\b|\bnotice to file (?:corrected|missing)\b|\bdeficienc(?:y|ies)\b/i,
    category: PTO,
  },
  { name: "Publication notice", pattern: /\bnotice of publication\b|\bpublication notice\b/i, category: PTO },
  { name: "Loss of rights", pattern: /\bloss of rights\b/i, category: PTO },
  { name: "Annuity or renewal", pattern: ABOUT_ANNUITY, category: ANNUITY },
  { name: "Invoice", pattern: /\binvoice\b|\bdebit ?note\b|\bfactuur\b|\brechnung\b/i, category: "General" },
  { name: "Cost estimate", pattern: /\bcost estimate\b|\bquotation\b|\bofferte\b/i, category: "General" },
  { name: "Power of attorney", pattern: /\bpower ?of ?attorney\b|\bPOA\b|\bvolmacht\b|\bvollmacht\b/i, category: "Forms" },
  { name: "Assignment", pattern: /\bdeed of assignment\b|\bassignment\b|\boverdracht\b/i, category: "Forms" },
  { name: "Declaration", pattern: /\bdeclaration\b/i, category: "Forms" },
  {
    name: "Application text",
    pattern: /\b(?:amended |clean |marked[- ]?up )?claims\b|\bspecification\b|\bdescription\b|\bconclusies\b|\bdruckexemplar\b/i,
    category: "Text",
  },
  { name: "Drawings", pattern: /\b(?:formal |informal )?drawings\b|\bfigures\b|\btekeningen\b/i, category: "Drawings" },
  { name: "Extension of time", pattern: /\bextension of (?:time|term)\b/i },
  { name: "National or regional phase", pattern: /\b(?:national|regional)(?: \w+)? phase\b/i },
  { name: "Reminder", pattern: /\breminder\b|\bherinnering\b/i },
];
const PUBLISHED = /^(?:D\d{1,2} )?(?:US|EP|WO|CN|JP|KR|DE|GB|FR) ?\d[\d ]{5,14}(?: ?[A-Z]\d?)?$/i; // The whole name, so not a letter that only starts with a patent number.

const tidyName = (name) =>
  name
    .replace(/\.[a-z0-9]{2,4}$/i, "")
    .replace(/[_-]+/g, " ")
    .replace(/([a-z])([A-Z])/g, "$1 $2");

/** What a file is, by its name: { type, category }, or null when the name does not tell. */
export function fileKind(name) {
  const title = tidyName(name);
  const letter = /\b(L\d{3})\b/.exec(title);
  if (letter && new RegExp(`\\b${OWN}\\b`).test(title)) {
    return { type: `OCNL letter ${letter[1]}`, category: PTO };
  }
  if (/\b(?:report(?:ing)? letter|letter report(?:ing)?|letter of report)\b/i.test(title)) {
    return { type: "Reporting letter", category: AGENT };
  }
  const known = DOCUMENTS.find((x) => x.category && x.pattern.test(title));
  if (known) {
    return { type: known.name, category: known.category };
  }
  return PUBLISHED.test(title) ? { type: "Published document", category: "Literature" } : null;
}

export function isInvoice(name) {
  const kind = fileKind(name);
  return /(?:^|[ _-])nota(?:[ _.-]|$)/i.test(name) || (!!kind && kind.type === "Invoice");
}

/** Claims, descriptions, drawings and cited publications hold nothing that this panel looks for. */
export function whyNotRead(path) {
  const kind = fileKind(path.split("/").pop());
  return kind && /^(?:Text|Drawings|Literature)$/.test(kind.category) ? `${kind.type.toLowerCase()}, skipped` : "";
}

const TOO_GENERAL = ["Application text", "Drawings", "Declaration"];
/** What an email is about. These are mentions, not a classification. */
export function findTopics(text) {
  const mentions = DOCUMENTS.filter((x) => !TOO_GENERAL.includes(x.name)).flatMap(({ name, pattern }) => {
    const match = pattern.exec(text);
    return match ? [{ value: name, context: around(text, match) }] : [];
  });
  const precise = mentions.some((x) => /final office action$/i.test(x.value));
  const letters = /\bOCNL\b/.test(text)
    ? all(/\bL\d{3}\b/g, text, (m) => ({ value: `OCNL letter ${m[0]}`, context: around(text, m) }))
    : [];
  return [...mentions.filter((x) => !(precise && x.value === "Office action")), ...letters];
}

/** The document of a patent office that the first pages name first, or an empty text. */
export function officialDocument(text) {
  const start = text.slice(0, 4000);
  const found = DOCUMENTS.filter((x) => x.category === PTO)
    .map((x) => ({ name: x.name, match: x.pattern.exec(start) }))
    .filter((x) => x.match)
    .sort((x, y) => x.match.index - y.match.index)[0];
  return found ? found.name.toLowerCase() : "";
}

const CATEGORY_OF_ROLE = { Agent: AGENT, Client: CLIENT, Colleague: INTERNAL };
/** For an email the sender decides. role comes from the AI and is empty before the check. */
export function emailCategory(mail, view, role) {
  if (view.kind === OUTGOING) {
    return "";
  }
  if (ABOUT_ANNUITY.test(mail.subject || "")) {
    return ANNUITY;
  }
  return role ? CATEGORY_OF_ROLE[role] || PTO : view.category;
}

/** House rule: everything in an email of an agent is filed as foreign agent correspondence, also a document of a patent office. */
export const isFromAgent = (view, role) => (role ? role === "Agent" : view.category === AGENT);
