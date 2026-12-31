/* Data that someone probably has to enter in the case system: something has happened, or a reference must be used. Only sentences that say so. */
import { findDates } from "./dates.js";
import { OWN, findLabelled, findNumbers } from "./find.js";
import { findRanges } from "./split.js";
import { bare, sentences } from "./text.js";

const USE_REF =
  /\b(?:quote|use|note|refer to|record|update|mention|vermeld\w*|gebruik\w*|noteer\w*)\b[^.\n]{0,50}\b(?:our|onze|unser\w*)\s+(?:new\s+|nieuwe\s+)?(?:ref\w*|docket|file|kenmerk)|\b(?:our|onze)\s+(?:new\s+|nieuwe\s+)?(?:ref\w*|docket|file|kenmerk)(?:\s+(?:no\.?|number|nummer))?\s+(?:for this (?:case|matter|application)\s+)?(?:is|will be|has changed|wordt|has been)\b/i;

/* date and number: the fields that get the date and the number in such a sentence. */
const EVENTS = [
  {
    what: "response filed",
    pattern:
      /\b(?:response|reply|amendments?|observations|reactie)\b[^.\n]{0,60}\b(?:was|were|been|have|has|is|zijn)\b[^.\n]{0,60}\b(?:filed|submitted|lodged|recorded|ingediend)\b/i,
    date: "Response filed",
  },
  {
    what: "document filed",
    pattern:
      /\b(request|opposition|appeal|declaration|assignment|translations?|documents?|power of attorney|certified copy|volmacht|vertaling|akte)\b[^.\n]{0,60}\b(?:was|were|been|have|has|is|zijn)\b[^.\n]{0,60}\b(?:filed|submitted|lodged|recorded|ingediend|ingeschreven)\b/i,
    date: "Document filed",
  },
  {
    what: "national phase filed",
    pattern:
      /\b(?:national|regional)\s+(?:phase|stage)\b[^.\n]{0,90}\b(?:filed|entered|lodged)\b|\b(?:filed|entered)\b[^.\n]{0,40}\b(?:national|regional)\s+(?:phase|stage)\b|\bnationale fase\b[^.\n]{0,90}\bingediend\b/i,
    date: "National phase filed",
    number: "Application number",
    ofPct: true,
  },
  {
    what: "application filed",
    pattern:
      /(?<!\bpriority )\bapplication\b[^.\n]{0,80}\b(?:was|were|been|has|have)\b[^.\n]{0,60}\b(?:filed|lodged)\b|\b(?:have|has)\b[^.\n]{0,30}\b(?:filed|lodged)\b[^.\n]{0,40}(?<!\bpriority )\bapplication\b|\bfiling date (?:of|is|was)\b|\baanvra(?:ag|ge)\b[^.\n]{0,100}\bingediend\b|\banmeldung\b[^.\n]{0,100}\beingereicht\b/i,
    date: "Filing date",
    number: "Application number",
  },
  {
    what: "number given",
    pattern:
      /\b(?:application|serial|filing)\s+(?:number|no\.?)\b[^.\n]{0,40}\b(?:is|was|been)\b[^.\n]{0,20}(?:\bassigned|\ballotted|\baccorded|\d)|\b(?:assigned|allotted|accorded)\b[^.\n]{0,40}\bnumber\b/i,
    number: "Application number",
  },
  {
    what: "granted",
    pattern: /\b(?:was|were|been|is)\s+granted\b|\bgranted\s+(?:on|under)\b|\b(?:is|werd)\b[^.\n]{0,40}\bverleend\b/i,
    date: "Grant date",
    number: "Patent number",
  },
  {
    what: "published",
    pattern: /\b(?:application|patent)\b[^.\n]{0,40}\b(?:was|been)\s+published\b|\bgepubliceerd\b/i,
    date: "Publication date",
    number: "Publication number",
  },
  {
    what: "fee paid",
    pattern:
      /\b(?:annuit\w+|renewal|maintenance|fees?|jaartaks|taksen?)\b[^.\n]{0,80}\b(?:been|was|were|is|zijn)\s+(?:duly\s+)?(?:paid|betaald)\b/i,
    date: "Fee paid",
  },
];

// Not yet done, or only possible.
const LATER =
  /\b(?:please|kindly|will|shall|would|could|can|must|should|need|intend|plan|if|unless|until|once|due|no later than|to be filed|not|never|graag|zal|zullen|moet|moeten|indien|wilt|uiterlijk|niet|nicht)\b/i;

const REF_VALUE =
  /\b(?:our|onze|unser\w*)\s+(?:new\s+|nieuwe\s+)?(?:ref\w*|docket|file|kenmerk)[.:]?(?:\s*(?:no\.?|number|nummer|as|is|will be|has changed to|wordt|:))*\s*((?=\S*\d)[A-Z0-9][\w.\/-]{2,40}(?:\s+[A-Z0-9]{2,4}\b)?)/i;

const FILING_DOCUMENT =
  /\b(?:filing receipt|acknowledge?ment (?:of )?receipt|filing (?:report|certificate|particulars)|notification of (?:the )?(?:application|filing))\b/i;

/** In a national phase sentence the PCT number only says which case it is about. */
const isPct = (number) => /PCT/.test(number.label) || /^WO/.test(number.value);
/** A letter speaks to us. An office action or search report tells about other dates and other patents. */
export const isLetter = (text) => /^\s*(?:dear|geachte|beste|sehr geehrte)\b/im.test(text);

function referenceToUse(text) {
  const match = REF_VALUE.exec(text);
  const value = match ? match[1].replace(/\s+[a-z]\w*$/, "").replace(/[./-]+$/, "") : "";
  if (!value || new RegExp(`^${OWN}(?!\\d)`).test(value)) {
    return null;
  }
  return { value, raw: value, at: match.index + match[0].length - match[1].length };
}

/** Whatever one sentence says has happened: a date, a number, or both. */
function readEvent(text) {
  const plain = text.replace(/\b(?:please|kindly)\s+(?=find|note|be |see)/gi, "");
  const event = LATER.test(plain) ? null : EVENTS.find((x) => x.pattern.test(plain));
  if (!event) {
    return [];
  }
  const document = event.pattern.exec(plain)[1];
  const why = document ? `${document.toLowerCase()} filed` : event.what;
  const dates = event.date ? findDates(text).slice(0, 1) : [];
  const numbers = event.number ? findNumbers(text).filter((x) => !x.warn && !(event.ofPct && isPct(x))) : [];
  return [
    ...dates.map((x) => ({ field: event.date, why, value: x.value, raw: x.raw, at: x.at })),
    ...numbers.slice(0, 2).map((x) => ({ field: isPct(x) ? "PCT number" : event.number, why, value: x.value, raw: x.raw, at: x.at })),
  ];
}

/** A receipt or report of filing has its data in lines with a label. */
function readFilingDocument(text, top) {
  const why = "in a filing document";
  const line = findLabelled(text).find((x) => x.label === "Filing date");
  const date = line && findDates(line.value)[0];
  const number = findNumbers(top).find((x) => !x.warn && /application/.test(x.label) && !/PCT/.test(x.label));
  return [
    ...(date ? [{ field: "Filing date", why, value: date.value, raw: line.raw, at: line.at }] : []),
    ...(number ? [{ field: "Application number", why, value: number.value, raw: number.raw, at: number.at }] : []),
  ];
}

/** Several numbers in one go, mostly the name numbers of inventors, applicants or contacts. */
function readRanges(text, refs) {
  return findRanges(text)
    .filter((x) => !refs.some((ref) => ref.value.includes(x.value)))
    .map((x) => {
      const isName = /\b(?:naam|name|relatie|contact|person)[\s-]?(?:nummers?|numbers?|nos?\b)[^\d\n]{0,40}$/i.test(text.slice(0, x.at));
      return { ...x, field: isName ? "Name numbers" : "Numbers", why: "", isRange: true };
    });
}

/** refs: the references of the sender in the email, for "please quote our reference" without the reference itself. */
export function findEntries(sources, refs) {
  const entries = [];
  function add(entry, src) {
    const known = entries.find((x) => x.field === entry.field && bare(x.value) === bare(entry.value));
    if (!known) {
      entries.push({ ...entry, src, also: [] });
    } else if (src.file && known.src !== src && !known.also.includes(src.from.name)) {
      known.also.push(src.from.name);
    }
  }
  sources.forEach((src) => {
    const top = src.text.slice(0, 3000);
    const isFilingDocument = src.file && FILING_DOCUMENT.test(top);
    if (src.file && !isFilingDocument && !isLetter(top)) {
      return;
    }
    sentences(src.text)
      .filter((sentence) => sentence.text.length <= 700)
      .forEach(({ text, at }) => {
        if (USE_REF.test(text)) {
          const given = referenceToUse(text);
          const why = "asked to use it";
          if (given) {
            add({ field: "Their reference", why, ...given, at: at + given.at }, src);
          } else if (refs[0]) {
            add({ field: "Their reference", why, value: refs[0].value, raw: refs[0].raw, at: refs[0].at }, refs[0].src);
          }
        }
        [...readEvent(text), ...readRanges(text, refs)].forEach((entry) => add({ ...entry, at: at + entry.at }, src));
      });
    if (isFilingDocument) {
      readFilingDocument(src.text, top).forEach((entry) => add(entry, src));
    }
  });
  return markConflicts(entries).slice(0, 12);
}

/** Different dates for the same thing in different sources need a look. */
export function markConflicts(entries) {
  // A filing receipt does not say that it is about a national phase, so for the rules these two are the same thing.
  const thing = (x) => (!x.ai && x.field === "National phase filed" ? "Filing date" : x.field);
  const source = (x) => x.source || x.src;
  return entries.map((x) => ({
    ...x,
    conflict:
      /date|filed|paid/i.test(x.field) &&
      entries.some((y) => thing(y) === thing(x) && bare(y.value) !== bare(x.value) && source(y) !== source(x)),
  }));
}
