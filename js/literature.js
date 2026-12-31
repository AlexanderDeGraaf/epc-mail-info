/* The literature that office actions and search reports cite. The same publication is one entry, however often and in whatever form it is named. */
import { fileKind, officialDocument } from "./documents.js";
import { isLetter } from "./entries.js";
import { findPublications } from "./find.js";
import { all, around, pageAt } from "./text.js";

const CITING = /office action|rejection|search report|written opinion|report on patentability|summons|allowance|rule 71/i;
const LIST_OF_REFERENCES = /references cited|\b(?:PTO[\s_-]?)?(?:892|1449)\b|\bIDS\b|information disclosure/i;
/** The annex of a search report lists the family of the cited patents. Those are not cited themselves. */
const FAMILY_ANNEX = /information on patent family|annex to the [\w ]{0,40}search report/i;
const MOST = 100;

// Ways of writing that the general rule for publications does not know.
const OTHER_FORMS = [
  {
    pattern:
      /\bU\.?\s?S\.?\s*(?:Pat(?:ent)?|Pub(?:lication)?|PG-?Pub)\b\D{0,45}?((?:19|20)\d{2}\/\d{7}|\d{1,2},\d{3},\d{3})(?!\d)(?:\s?([AB]\d))?/gi,
    value: (m) => `US${m[1].replace(/\D/g, "")}${m[2] || ""}`,
  },
  {
    pattern: /\bJP[\s-]?([HS])[\s-]?(\d{1,2})[\s-]?(\d{3,7})(?:\s?([ABUY]\d?))?\b/g,
    value: (m) => `JP${m[1]}${m[2].padStart(2, "0")}${m[3].padStart(6, "0")}${m[4] || ""}`,
  },
  { pattern: /\b(DE|KR)[\s-]?([12]0)[\s-]?((?:19|20)\d{2})[\s-]?(\d{6,7})(?:\s?([ABCUY]\d?))?\b/g, value: (m) => m.slice(1).join("") },
  { pattern: /\bXP[\s-]?(\d{8,9})\b/g, value: (m) => `XP${m[1].padStart(9, "0")}` },
];

const findOtherForms = (text) =>
  OTHER_FORMS.flatMap(({ pattern, value }) => all(pattern, text, (m) => ({ value: value(m), label: "", context: around(text, m) })));

const withoutKind = (value) => value.replace(/[A-Z]\d?$/, "");

function cites(file) {
  const kind = fileKind(file.name);
  return CITING.test(officialDocument(file.text)) || (!!kind && CITING.test(kind.type)) || LIST_OF_REFERENCES.test(file.name);
}

/** One digit differs, or two neighbours changed places. */
function looksLike(x, y) {
  if (x.length !== y.length || x.slice(0, 2) !== y.slice(0, 2)) {
    return false;
  }
  const other = [...x].flatMap((sign, i) => (sign === y[i] ? [] : [i]));
  const [i, j] = other;
  return other.length === 1 || (other.length === 2 && j === i + 1 && x[i] === y[j] && x[j] === y[i]);
}

/** files are the sources of the attachments. Returns { value, label, src, at, raw, pages, count, like }. like: the number that a scan was perhaps read wrong from. */
export function findLiterature(files) {
  const known = new Map();
  files
    .filter((src) => cites(src.from))
    .forEach((src) => {
      const found = [...findPublications(src.text), ...findOtherForms(src.text)].sort((x, y) => x.at - y.at);
      found.forEach((x) => {
        const page = pageAt(src.text, x.at);
        if (isLetter(page) || FAMILY_ANNEX.test(page)) {
          return;
        }
        const key = withoutKind(x.value);
        const place = { name: src.from.name, page: src.text.slice(0, x.at).split("\f").length };
        const old = known.get(key);
        if (!old) {
          known.set(key, { ...x, key, src, count: 1, places: [place] });
          return;
        }
        old.count += 1;
        old.value = old.value === key ? x.value : old.value; // Rather with the kind code.
        old.label = old.label || x.label;
        if (!old.places.some((y) => y.name === place.name && y.page === place.page)) {
          old.places.push(place);
        }
      });
    });
  const list = [...known.values()].slice(0, MOST);
  return list.map((x, i) => {
    const like = x.src.from.scan
      ? list.find((y, j) => looksLike(x.key, y.key) && (x.count < y.count || (x.count === y.count && j < i)))
      : null;
    return { ...x, like: like ? like.value : "" };
  });
}
