/* Checks the answer of the AI against the source. The word of the AI is never enough: a quote must really be there. */
import { findDates } from "./dates.js";
import { findPatentNumbers, withoutKindCode } from "./numbers.js";
import { emailHead, openText } from "./source.js";
import { bare, escapeRegExp, showDate } from "./text.js";

const compact = (text) => bare(text).replace(/ /g, "");

/** The email and every file that was read, as { name, text, file }. */
export function sourceTexts(mail, a) {
  const files = mail.read.filter((file) => file.text).map((file) => ({ name: file.name, text: file.text, file }));
  return [{ name: "email", text: emailHead(mail) + a.body }, ...files];
}

/** The place of a quote. Line breaks and spaces may differ between the file and the quote. */
function placeOf(quote, text) {
  const words = quote.split(/\s+/).filter(Boolean).map(escapeRegExp);
  const letters = Array.from(quote.replace(/\s/g, "")).map(escapeRegExp);
  const match = new RegExp(words.join("\\s+")).exec(text) || new RegExp(letters.join("\\s*"), "u").exec(text);
  return match ? { at: match.index, length: match[0].length } : { at: 0, length: 0 };
}

/** Returns { found, scan, open, source, at, length }. Looks first in the source that the AI names. */
export function lookUp({ quote, source }, mail, a) {
  const key = compact(quote);
  const shortest = /[\u3040-\u30ff\u3400-\u9fff\uac00-\ud7af]/.test(key) ? 2 : 4;
  if (key.length < shortest) {
    return { found: false };
  }
  const texts = sourceTexts(mail, a);
  texts.sort((x, y) => (y.name === source) - (x.name === source));
  const hit = texts.find((x) => compact(x.text).includes(key));
  if (!hit) {
    return { found: false };
  }
  const { at, length } = placeOf(quote, hit.text);
  return { found: true, scan: !!(hit.file && hit.file.scan), open: openText(hit, at, length), source: hit, at, length };
}

const MONTHS_ABROAD = [
  "janvier|enero|gennaio|janeiro|stycznia",
  "f\u00e9vrier|febrero|febbraio|fevereiro|lutego",
  "mars|marzo|mar\u00e7o|marca",
  "avril|abril|aprile|kwietnia",
  "mai|mayo|maggio|maio|maja",
  "juin|junio|giugno|junho|czerwca",
  "juillet|julio|luglio|julho|lipca",
  "ao\u00fbt|agosto|sierpnia",
  "septembre|septiembre|settembre|setembro|wrze\u015bnia",
  "octobre|octubre|ottobre|outubro|pa\u017adziernika",
  "novembre|noviembre|novembro|listopada",
  "d\u00e9cembre|diciembre|dicembre|dezembro|grudnia",
].map((names) => new RegExp(`(\\d{1,2})(?:er|\\u00ba|\\.)?\\s+(?:de\\s+)?(?:${names})\\s+(?:de(?:l)?\\s+)?(\\d{4})`, "gi"));
const ASIAN_DATE = /(\d{4})\s*[\u5e74\ub144]\s*(\d{1,2})\s*[\u6708\uc6d4]\s*(\d{1,2})\s*[\u65e5\uc77c]/g;

/** Every date in a quote as dd-mm-yyyy, both readings when day and month are unclear, also in other languages. */
function datesIn(quote) {
  const text = quote.normalize("NFKC");
  const known = findDates(quote).flatMap((x) => (/^Unclear/.test(x.note || "") ? x.note.match(/\d\d-\d\d-\d{4}/g) : [x.value]));
  const asian = [...text.matchAll(ASIAN_DATE)].map((m) => showDate(+m[3], +m[2], m[1]));
  const abroad = MONTHS_ABROAD.flatMap((pattern, i) => [...text.matchAll(pattern)].map((m) => showDate(+m[1], i + 1, m[2])));
  return new Set([...known, ...asian, ...abroad]);
}

/** Is the value itself in the quote? Dates and patent numbers may be written in another form. */
export function inQuote(value, quote) {
  if (compact(quote).includes(compact(value))) {
    return true;
  }
  const dates = value.match(/\d\d-\d\d-\d{4}/g);
  if (dates) {
    const quoted = datesIn(quote);
    return dates.every((date) => quoted.has(date));
  }
  const [number] = findPatentNumbers(value);
  return !!number && findPatentNumbers(quote).some((x) => withoutKindCode(x.std) === withoutKindCode(number.std));
}

/** The same value in another form, such as March 4, 2024 and 04-03-2024. */
function sameValue(value, old) {
  if (compact(value) === compact(old)) {
    return true;
  }
  const dates = findDates(old);
  if (dates.length === 1 && !dates[0].note && dates[0].raw === old.trim()) {
    return dates[0].value === value;
  }
  const [x, ...moreX] = findPatentNumbers(value);
  const [y, ...moreY] = findPatentNumbers(old);
  return !!x && !!y && !moreX.length && !moreY.length && x.std === y.std;
}

/** Was this only found in files, or in a cut email, that the AI did not get completely? */
export function notSent(where, missing) {
  let rest = where.replace(/, p\. \d+/g, "");
  missing.forEach((name) => {
    rest = rest.split(`in ${name}`).join("");
  });
  if (missing.includes("email")) {
    rest = rest.replace(/forwarded email|earlier email|message/g, "");
  }
  return rest !== where && !/[a-z]/i.test(rest.replace(/\band\b/g, ""));
}

/** What is wrong with a value and its quote, or an empty text. */
export function problemWith(value, quote, proof) {
  if (!proof.found) {
    return "quote not found";
  }
  return inQuote(value, quote) ? "" : "value is not in the quote";
}

/** Text that the rules cut off at the end of a line is no mistake to show: the AI only completed it. */
const isCutOff = ({ field, old, value }) => /^(?:Title|Applicant)$/.test(field) && compact(value).includes(compact(old));

/** The same value from different items becomes one row, with every quote as proof. */
function mergeSame(rows) {
  const merged = [];
  rows.forEach((row) => {
    const checked = row.verdict !== "not_supported" && row.verdict !== "skipped";
    const next = { ...row, olds: row.old ? [row.old] : [], proofs: row.proof ? [row.proof] : [], added: row.verdict === "added" };
    if (row.verdict === "corrected" && isCutOff(row)) {
      Object.assign(next, { old: "", reason: "" });
    }
    const same = checked && merged.find((x) => x.checked && x.field === row.field && sameValue(x.value, row.value));
    if (!same) {
      merged.push({ ...next, checked });
      return;
    }
    same.olds.push(...next.olds);
    same.proofs.push(...next.proofs);
    same.added ||= next.added;
    if (next.reason && !same.reason.includes(next.reason)) {
      same.reason = [same.reason, next.reason].filter(Boolean).join("; "); // Two actions can have the same deadline.
    }
    if (row.verdict === "confirmed" || same.verdict === "confirmed") {
      Object.assign(same, { verdict: "confirmed", old: "" });
    } else {
      same.old ||= next.old;
    }
    if (same.warn && !row.warn) {
      Object.assign(same, { warn: "", proof: row.proof });
    }
  });
  return merged;
}

/** The items of the AI next to the numbered list that it got. Every row: { field, old, value, verdict, reason, proof, warn }.
    olds and proofs hold those of every item with this value. added tells that the AI came with it. */
export function review(answer, list, mail, a, missing) {
  const answered = new Set();
  const answeredIds = new Set(answer.items.map((x) => x.id));
  /** The claim that an item is about. An "added" item can still be a value that was in the list. */
  const claimOf = (item) =>
    list.find((claim) => claim.id === item.id) ||
    (item.verdict === "added" &&
      list.find(
        (claim) =>
          claim.field === item.field && !answered.has(claim.id) && !answeredIds.has(claim.id) && sameValue(item.value, claim.value),
      ));

  function judge(item) {
    const claim = claimOf(item);
    const row = { field: item.field, old: "", value: item.value, verdict: "added", reason: item.reason, proof: null, warn: "" };
    if (claim) {
      if (answered.has(claim.id)) {
        return [];
      }
      answered.add(claim.id);
      Object.assign(row, { field: claim.field, old: claim.value });
      // The AI cannot judge data from a part that it did not get.
      if (item.verdict === "not_supported" && notSent(claim.found_in, missing)) {
        return [{ ...row, value: claim.value, verdict: "skipped", reason: "", warn: "from a part that was not sent" }];
      }
      // A changed value is a correction, whatever the AI calls it. Another way of writing is not.
      row.verdict = item.verdict === "not_supported" ? item.verdict : sameValue(item.value, claim.value) ? "confirmed" : "corrected";
    }
    if (row.verdict !== "not_supported") {
      row.proof = lookUp(item, mail, a);
      row.warn = problemWith(item.value, item.quote, row.proof);
    }
    return [row];
  }

  const rows = mergeSame(answer.items.flatMap(judge));
  const skipped = list.filter((claim) => !answered.has(claim.id));
  return [
    ...rows,
    ...skipped.map(({ field, value }) => ({
      field,
      old: value,
      olds: [value],
      value,
      verdict: "skipped",
      reason: "",
      proof: null,
      warn: "not checked by AI",
    })),
  ];
}

/** "a; b" as separate points. Nothing asked gives an empty list. */
export function splitPoints(text) {
  return text
    .split(/\s*;\s*|\s*\n\s*/)
    .map((point) =>
      point
        .replace(/^[-\u2022]\s*/, "")
        .replace(/\.$/, "")
        .trim(),
    )
    .filter((point) => point && !/^niets$/i.test(point))
    .map((point) => point.charAt(0).toUpperCase() + point.slice(1));
}
