/* Every place where a value stands, so that the user can compare more than one source. */
import { sourceTexts } from "./check.js";
import { emailHead, openText } from "./source.js";
import { escapeRegExp } from "./text.js";

const VISIBLE = 3; // The rest comes after a click on "+2".
const MOST = 20;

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

/** First the quotes of the AI, then one place in every other document, then the rest. */
function inOrder(places) {
  const seen = new Set(places.filter((place) => place.byAI).map((place) => place.source.name));
  const rank = (place) => {
    if (place.byAI) {
      return 0;
    }
    const isNew = !seen.has(place.source.name);
    seen.add(place.source.name);
    return isNew ? 1 : 2;
  };
  return places
    .map((place) => ({ place, rank: rank(place) }))
    .sort((x, y) => x.rank - y.rank)
    .map((x) => x.place);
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
  return inOrder(places).slice(0, MOST);
}

function describe({ source, at, byAI }) {
  const page = /\.pdf$/i.test(source.name) ? `, p. ${source.text.slice(0, at).split("\f").length}` : "";
  return `${byAI ? "Source given by the AI" : "Also found here"}: ${source.name}${page}`;
}

/** A numbered mark for every place, such as AI 1, AI 2, AI 3 and +2. */
export function placeMarks(places, text, kind) {
  const marks = places.map((place, i) => ({
    text: places.length > 1 ? `${text} ${i + 1}` : text,
    kind,
    title: describe(place),
    open: openText(place.source, place.at, place.length),
  }));
  const rest = marks.slice(VISIBLE);
  return rest.length ? [...marks.slice(0, VISIBLE), { text: `+${rest.length}`, kind, title: "Show the other places", more: rest }] : marks;
}
