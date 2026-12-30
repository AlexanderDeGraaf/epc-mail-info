/* Dates in a text, and whether they stand next to a word that means "deadline". */
import { showDate, snippet, validDate } from "./text.js";

const MONTH_NAMES = [
  "jan january januari januar",
  "feb february februari februar",
  "mar march maart m\u00e4rz mrt",
  "apr april",
  "may mei mai",
  "jun june juni",
  "jul july juli",
  "aug august augustus",
  "sep sept september",
  "oct october oktober okt",
  "nov november",
  "dec december dezember dez",
];
const MONTHS = Object.fromEntries(MONTH_NAMES.flatMap((names, i) => names.split(" ").map((name) => [name, i + 1])));
const MONTH = Object.keys(MONTHS)
  .sort((a, b) => b.length - a.length)
  .join("|");
const monthNumber = (name) => MONTHS[name.toLowerCase()];

const DEADLINE_WORD =
  /\b(deadline|due(?! to\b)|no later than|at the latest|time limit|respond by|response by|reply by|instructions? by|expir\w*|final date|termijn|uiterlijk|uiterste (?:datum|dag)|vervaldatum|verval\w*|frist|sp\u00e4testens)\b/i;
const HEADER_LINE = /^\s*(?:sent|date|verzonden|datum|gesendet|received|ontvangen)\s*:/i;
// In "the action dated X is due Y" the date X is not the deadline.
const DATE_OF_DOCUMENT =
  /\b(?:dated|mailed|issued|received|filed|sent|gedateerd|verzonden|ontvangen|ingediend|vom|d\.d\.)\s*(?:on|op|of|am)?\s*$/i;
const BY = /\b(?:by|before|until|bis|v\u00f3\u00f3r|voor)\s*(?:the\s*)?$/i;
const REQUEST = /\b(?:please|kindly|must|should|has to|have to|needs? to|graag|gelieve|moet|bitte|aub|svp|kun je|kunt u)\b/i;
const OWN_PLAN = /\b(?:we|wij|wir)\s+(?:will|shall|expect|aim|intend|plan|zullen|verwachten|werden)\b/i;

/** The deadline word next to a date, or an empty text. before and after are the rest of its sentence. */
function deadlineWord(before, after) {
  if (!DATE_OF_DOCUMENT.test(before)) {
    const afterDate = /\b(?:of|van)\s*$/i.test(before) ? null : DEADLINE_WORD.exec(after);
    const word = DEADLINE_WORD.exec(before.slice(-60)) || afterDate;
    if (word) {
      return word[1].toLowerCase();
    }
  }
  return BY.test(before) && REQUEST.test(before) ? "please \u2026 by" : "";
}

/** 03/04/2027 can be two dates. Returns { value, note, key }, or null when it is no date. */
function readNumbers(written, first, second, year) {
  const dayFirst = validDate(first, second, year) && showDate(first, second, year);
  const monthFirst = validDate(second, first, year) && showDate(second, first, year);
  if (dayFirst && monthFirst && first !== second) {
    return { value: written, note: `Unclear: ${dayFirst} or ${monthFirst}`, key: `?${written}` };
  }
  if (dayFirst) {
    return { value: dayFirst };
  }
  return monthFirst ? { value: monthFirst, note: `Written as month first: ${written}` } : null;
}

const readDate = (day, month, year) => (validDate(day, month, year) ? { value: showDate(day, month, year) } : null);
function readWithoutYear(day, name) {
  const month = monthNumber(name);
  const isWord = name === "may"; // "Claim 3 may be due."
  return !isWord && validDate(day, month, 2028) ? { value: `${day} ${name}`, note: "Year not stated", key: `~${day}-${month}` } : null;
}

/* onlyNear: without a year or with two digits a date only counts next to a deadline word, because other numbers look the same. */
const FORMS = [
  {
    pattern: new RegExp(`\\b(\\d{1,2})(?:st|nd|rd|th|\\.)?\\s+(?:of\\s+)?(${MONTH})\\b(?!\\.?,?\\s*\\d{4})`, "gi"),
    onlyNear: true,
    read: ([, day, name]) => readWithoutYear(+day, name),
  },
  {
    pattern: new RegExp(`\\b(${MONTH})\\.?\\s+(\\d{1,2})(?:st|nd|rd|th)?\\b(?!,?\\s*\\d{4})`, "gi"),
    onlyNear: true,
    read: ([, name, day]) => readWithoutYear(+day, name),
  },
  {
    pattern: /(?:^|[^\d/.-])((\d{1,2})([-/.])(\d{1,2})\3(\d{2}))(?![\d/-]|\.\d)/g,
    onlyNear: true,
    read([, written, first, , second, year]) {
      const date = readNumbers(written, +first, +second, 2000 + +year);
      return date && { ...date, note: date.key ? date.note : `Written as ${written}` };
    },
  },
  {
    pattern: new RegExp(`\\b(\\d{1,2})(?:st|nd|rd|th|\\.)?\\s+(?:of\\s+)?(${MONTH})\\.?,?\\s+(\\d{4})\\b`, "gi"),
    read: ([, day, name, year]) => readDate(+day, monthNumber(name), +year),
  },
  {
    pattern: new RegExp(`\\b(${MONTH})\\.?\\s+(\\d{1,2})(?:st|nd|rd|th)?,?\\s+(\\d{4})\\b`, "gi"),
    read: ([, name, day, year]) => readDate(+day, monthNumber(name), +year),
  },
  {
    pattern: /(?:^|[^\d/.-])((\d{4})-(\d{2})-(\d{2}))(?![\d/-])/g,
    read: ([, , year, month, day]) => readDate(+day, +month, +year),
  },
  {
    pattern: /(?:^|[^\d/.-])((\d{1,2})([-/.])(\d{1,2})\3(\d{4}))(?![\d/-])/g,
    read: ([, written, first, , second, year]) => readNumbers(written, +first, +second, +year),
  },
];

/** Every date in the order of the text: { value, key, note, near, context, raw, at }. */
export function findDates(text) {
  const dates = [];
  FORMS.forEach(({ pattern, read, onlyNear }) => {
    for (const match of text.matchAll(pattern)) {
      const date = read(match);
      const end = match.index + match[0].length;
      const lineStart = text.lastIndexOf("\n", match.index) + 1;
      const nextLine = text.indexOf("\n", match.index + 1);
      const lineEnd = nextLine < 0 ? text.length : nextLine;
      if (!date || HEADER_LINE.test(text.slice(lineStart, lineEnd))) {
        continue;
      }
      // A pattern can start with the character before the date.
      const raw = match[0].replace(/^[^\w]/, "");
      const at = end - raw.length;
      const before = text
        .slice(Math.max(lineStart, at - 200), at)
        .split(/[.!?]\s/)
        .pop();
      const after = text.slice(end, Math.min(lineEnd, end + 35)).split(/[.!?](?:\s|$)/)[0];
      const word = deadlineWord(before, after);
      // A date that the sender promises for its own work is not a deadline for us.
      const ownPlan = word && OWN_PLAN.test(before);
      const near = ownPlan ? "" : word;
      if (near || !onlyNear) {
        const context = snippet(text, Math.max(lineStart, match.index - 70), Math.min(lineEnd, end + 50), lineStart, lineEnd);
        const note = date.note || (ownPlan ? "The sender\u2019s own plan" : undefined);
        dates.push({ value: date.value, key: date.key || date.value, note, near, context, raw, at });
      }
    }
  });
  return dates.sort((x, y) => x.at - y.at);
}
