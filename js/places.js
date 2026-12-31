/* Every place where a value stands, so that the user can compare more than one source. */
import { sourceTexts } from "./check.js";
import { PTO, fileKind } from "./documents.js";
import { isLetter } from "./entries.js";
import { emailHead, openText } from "./source.js";
import { escapeRegExp } from "./text.js";

const MOST = 200;

const isDate = (value) => /\d\d-\d\d-\d{4}/.test(value);

function occurrences(value, texts) {
  // A short value stands everywhere by chance. The same date can mean something else in another place, so that is no proof.
  if (value.replace(/[^\p{L}\p{N}]/gu, "").length < 5 || isDate(value)) {
    return [];
  }
  const words = value.trim().split(/\s+/).map(escapeRegExp);
  const pattern = new RegExp(`(?<![\\p{L}\\p{N}])${words.join("\\s+")}(?![\\p{L}\\p{N}])`, "giu");
  return texts.flatMap((source) =>
    [...source.text.matchAll(pattern)].slice(0, MOST).map((match) => ({ source, at: match.index, length: match[0].length })),
  );
}

/** What the rules found, as a place in the same texts. */
function placeOfFound({ src, at, raw }, texts, mail) {
  const inFile = src.from;
  const source = texts.find((x) => (inFile ? x.file === inFile : !x.file));
  if (!source || !raw || (!inFile && src.where !== "subject" && typeof src.base !== "number")) {
    return null;
  }
  const start = src.where === "subject" ? "Subject: ".length : emailHead(mail).length + src.base;
  return { source, at: inFile ? at : start + at, length: raw.length };
}

const overlaps = (x, y) => x.source.name === y.source.name && x.at < y.at + y.length && y.at < x.at + x.length;

// The name of a patent office at the top of a page. A letter of an agent can hold it too, but starts with "Dear".
const OFFICE =
  /patent (?:and trademark )?office|patentamt|office europ\u00e9en|intellectual property (?:office|organization|administration)|international bureau|international (?:search|preliminary examin)\w+ authority|octrooicentrum|rijksdienst voor ondernemend|ip australia|\u77e5\u8bc6\u4ea7\u6743\u5c40|\u7279\u8a31\u5e81|\ud2b9\ud5c8\uccad/i;
const isOfficialPage = (page) => OFFICE.test(page.slice(0, 600)) && !isLetter(page);

function pageAt(text, at) {
  const end = text.indexOf("\f", at);
  return text.slice(text.lastIndexOf("\f", at - 1) + 1, end < 0 ? undefined : end);
}

const KINDS = ["official document", "attachment", "letter", "email", "email heading"];
/** How much weight a source has, as a place in KINDS. An official document counts more than a letter, and a letter more than the email. */
function kindOf({ source, at }, mail) {
  const { file, text } = source;
  if (!file) {
    return at < emailHead(mail).length ? 4 : 3;
  }
  const [first] = text.split("\f", 1);
  const kind = fileKind(file.name);
  const isReport = isLetter(first) || (!!kind && kind.type === "Reporting letter");
  if (isOfficialPage(pageAt(text, at)) || (!isReport && (isOfficialPage(first) || (!!kind && kind.category === PTO)))) {
    return 0;
  }
  return isReport ? 2 : 1;
}

/** Official documents first. Within a kind first one place in every document, then the rest. */
function inOrder(places, mail) {
  const seen = new Set();
  return places
    .map((place) => {
      const isNew = !seen.has(place.source.name);
      seen.add(place.source.name);
      const kind = kindOf(place, mail);
      return { ...place, kind: KINDS[kind], order: kind * 2 + (isNew ? 0 : 1) };
    })
    .sort((x, y) => x.order - y.order);
}

/** proofs: the quotes of the AI. found: what the rules found for the same field and value. */
export function placesOf(value, proofs, found, mail, a) {
  const texts = sourceTexts(mail, a);
  const all = [
    ...proofs.filter((proof) => proof.found).map((proof) => ({ ...proof, byAI: true })),
    ...found.map((x) => placeOfFound(x, texts, mail)).filter(Boolean),
    ...occurrences(value, texts),
  ];
  const places = [];
  all.forEach((place) => {
    if (!places.some((known) => overlaps(known, place))) {
      places.push(place);
    }
  });
  return inOrder(places, mail).slice(0, MOST);
}

function describe({ source, at, byAI, kind }) {
  const page = /\.pdf$/i.test(source.name) ? `, p. ${source.text.slice(0, at).split("\f").length}` : "";
  const name = source.file ? `${source.name}${page} (${kind})` : kind;
  return `${name}${byAI ? ", given by the AI" : ""}`;
}

/** One mark for all places, such as AI +2. Every click shows the next one. */
export function placeMark(places, text, kind) {
  return {
    text,
    kind,
    places: places.map((place) => ({ title: describe(place), open: openText(place.source, place.at, place.length) })),
  };
}
