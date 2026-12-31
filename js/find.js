import { findPatentNumbers } from "./numbers.js";
import { all, around } from "./text.js";

/** Adds a match once. The first place wins, in the order subject, message, attachment name, file, earlier email. */
export function collect(sources, find) {
  const seen = {};
  const out = [];
  sources.forEach((s) => {
    find(s.text).forEach((x) => {
      const k = x.key || x.value.toUpperCase().replace(/[\s,]/g, "");
      const old = seen[k];
      x.where = s.where + (s.file && s.text.indexOf("\f") >= 0 ? `, p. ${s.text.slice(0, x.at).split("\f").length}` : "");
      x.file = !!s.file;
      x.earlier = !!s.earlier;
      x.src = s;
      if (!old) {
        seen[k] = x;
        out.push(x);
      }
      // The same date can return next to a deadline word. That place is the useful one.
      else if (x.near && !old.near && (!x.earlier || old.earlier)) {
        ["near", "where", "file", "earlier", "context", "note", "src", "at", "raw"].forEach((f) => {
          old[f] = x[f];
        });
      }
    });
  });
  return out;
}

// P00001US00, T00001NL00, XX00001WW00, XXX00001BX00, P00001FREP (validation) and the short form P00001.
export const OWN = "(?:[A-Z]{1,3}\\d{5}(?:[A-Z]{2}\\d{2}|[A-Z]{2}(?:EP|EU|IM)(?:\\d{2})?)|P-?\\d{5,6})";

const RELATED =
  /\b(divisional of|division of|parent (?:case|application|matter)|related (?:case|matter)|family member|same family as|see also|cf\.|previously filed as|priority from|priority application|earlier (?:case|matter)|afsplitsing van|moederaanvrage|gerelateerde zaak|zie ook)\b[^\n]{0,60}$/i;

export function findOwnRefs(text) {
  return all(new RegExp(`\\b${OWN}\\b`, "g"), text, (m) => {
    const r = RELATED.exec(text.slice(text.lastIndexOf("\n", m.index) + 1, m.index));
    return { value: m[0], label: r ? `after \u201c${r[1].toLowerCase()}\u201d` : "", context: around(text, m) };
  });
}

export function findOtherRefs(text) {
  return all(
    /\b((?:our|your|client|agent|attorney|onze|uw|ihr|unser)\s+(?:ref(?:erence|erentie)?|docket|file|zeichen|kenmerk)(?:\s*(?:no|nr|number))?(?=\W)|(?:ref(?:erence|erentie)?|docket|kenmerk|zeichen)(?:\s*(?:no|nr|number))?(?=\.?\s*:))\.?\s*:?[ \t]*([^\s:;,][^\n\r;,|]{1,45}?)(?=\s+[-\u2013]\s|\s+(?:and|for|please|we|en|voor|und)\s|\s{2,}|\s*[\n\r;,|]|\s*$)/gi,
    text,
    (m) => {
      const v = m[2]
        .trim()
        .replace(/\s+\(.*$/, "")
        .replace(/[.\])]+$/, "");
      // Without a colon, only a short value counts. This keeps out ordinary sentences such as "your file 3 pages are missing".
      if (!/:\s*$/.test(m[0].slice(0, m[0].lastIndexOf(m[2]))) && v.split(/\s+/).length > 2) {
        return null;
      }
      return /\d/.test(v) && !new RegExp(`^${OWN}(?!\\d)`).test(v)
        ? { value: v, label: m[1].replace(/\s+/g, " "), context: around(text, m) }
        : null;
    },
  );
}

export function findNumbers(text) {
  const known = findPatentNumbers(text).map((r) => {
    const value = r.bad ? r.raw.replace(/\s+/g, " ") : r.shown || r.std;
    return {
      value,
      key: r.std.toUpperCase().replace(/\s/g, ""),
      label: r.kind,
      warn: r.bad || "",
      links: r.links,
      at: r.at,
      raw: r.raw,
      context: around(text, { index: r.at, 0: r.raw }),
    };
  });
  const taken = known.map((x) => [x.at, x.at + x.raw.length]);
  // Without a register link: national and US application numbers.
  const rest = [
    ["National application", /\b[A-Z]{2}\/[a-zA-Z]\/\d{4}\/\d{6}\b|\b[A-Z]{2}\d{4}-\d{6}\b/g],
    ["US application", /\b\d{2}\/\d{3},?\d{3}\b/g],
  ].reduce(
    (acc, d) =>
      acc.concat(
        all(d[1], text, (m) =>
          taken.some((t) => m.index < t[1] && m.index + m[0].length > t[0]) ? null : { value: m[0], label: d[0], context: around(text, m) },
        ),
      ),
    [],
  );
  return known.concat(rest).sort((x, y) => x.at - y.at);
}

const LABELS = [
  ["Applicant", "applicants?(?:\\(s\\))?|proprietors?|patentee|aanvragers?|octrooihouder|anmelder"],
  ["Inventor", "inventors?(?:\\(s\\))?|uitvinders?|erfinder"],
  ["Title", "title(?: of (?:the )?invention)?|titel"],
  ["Country", "country|land"],
  ["Application number", "(?:patent )?application (?:no|number|nr)\\.?|aanvra(?:ag|ge)?nummer|serial no\\.?"],
  ["Filing date", "filing date|date of filing|indieningsdatum|anmeldetag"],
  ["Priority", "priority(?: date| number| no\\.?| claimed)?|prioriteit(?:sdatum)?"],
  ["Publication date", "publication date|publicatiedatum"],
  ["Patent number", "patent (?:no|number|nr)\\.?|octrooinummer"],
  ["Grant date", "grant date|date of grant|verleningsdatum"],
  ["Client", "client(?: name)?|cli\u00ebnt"],
];

const ANY_LABEL = new RegExp(
  `^\\s*(?:(?:our|your|onze|uw)\\b|ref\\b|re:|date|datum|client|${LABELS.map((label) => label[1]).join("|")})`,
  "i",
);
const ENDS_OPEN = /(?:[,(-]|\b(?:an?|the|of|for|and|or|with|in|to|by|from|een|de|het|van|voor|en|of|met|in|tot|door))$/i;
const isCapitals = (line) => /[A-Z]{2}/.test(line) && line === line.toUpperCase();

/** The next lines of a title that does not end at the end of its line. */
function restOfTitle(title, text, end) {
  let last = title;
  let tail = "";
  for (const line of text
    .slice(end, end + 700)
    .split("\n")
    .slice(1, 5)) {
    const clean = line.trim();
    const goesOn = ENDS_OPEN.test(last) || (isCapitals(last) && isCapitals(clean) && last.length > 25);
    if (!goesOn || !clean || clean.includes(":") || /\d{3}/.test(clean) || ANY_LABEL.test(clean)) {
      break;
    }
    tail += `\n${line}`;
    last = clean;
  }
  return tail;
}
/** A title with its next lines. */
function wholeTitle(title, match, text) {
  const tail = restOfTitle(title, text, match.index + match[0].length);
  return { value: (title + tail).replace(/\s+/g, " ").trim(), tail };
}

export function findLabelled(text) {
  return LABELS.reduce(
    (acc, l) =>
      acc.concat(
        all(new RegExp(`^[ \\t\u2022*-]*(?:${l[1]})[ \\t]*:[ \\t]*(\\S[^\\n]{1,140})$`, "gim"), text, (m) => {
          const v = m[1].trim();
          if (/_{4,}|\.{5,}/.test(v)) {
            return null;
          }
          const { value, tail } = l[0] === "Title" ? wholeTitle(v, m, text) : { value: v, tail: "" };
          return { value, tail, key: l[0] + value.toUpperCase(), label: l[0], context: "" };
        }).slice(0, 3),
      ),
    [],
  );
}

/** Title and applicant in a table of a file, where no colon separates the label from the value. */
export function findTabled(text) {
  return all(/^[ \t]*(Title|Applicant|Titel|Aanvrager)[ \t]+([A-Z0-9\u00c0-\u00dd][^\n]{4,140}?)[ \t]*$/gm, text, (m) => {
    const v = m[2];
    const title = /^Tit/.test(m[1]);
    const label = title ? "Title" : "Applicant";
    if (
      !/\s/.test(v) ||
      (title
        ? v !== v.toUpperCase()
        : !/\b(?:AS|A\/S|B\.?V\.?|N\.?V\.?|Inc\.?|Ltd\.?|Limited|GmbH|AG|SE|S\.?A\.?|S\.?p\.?A\.?|LLC|Corp(?:oration|\.)?|AB|Oy|University|Universiteit|Holding|Company|Co\.)$/.test(
            v,
          ))
    ) {
      return null;
    }
    const { value, tail } = title ? wholeTitle(v, m, text) : { value: v, tail: "" };
    return { value, tail, key: label + value.toUpperCase(), label, context: "", table: true };
  }).slice(0, 2);
}

export function findPeriods(text) {
  return all(
    /\b(?:(?:within|period of|term of|time limit of|binnen|termijn van|innerhalb von|frist von)\s+(?:a (?:period|term) of\s+)?)((?:\d{1,3}|one|two|three|four|six|twelve|een|\u00e9\u00e9n|twee|drie|vier|zes|zwei|drei|vier|sechs)\s*(?:\(\w+\)\s*)?(?:calendar |working )?(?:days?|weeks?|months?|dagen|weken|maand(?:en)?|tagen?|wochen|monat(?:en)?))\b/gi,
    text,
    (m) => ({ value: m[1].replace(/\s+/g, " "), key: around(text, m), context: around(text, m) }),
  );
}

/** Publication numbers in a file that was read. Application numbers are left out. */
export function findPublications(text) {
  return all(
    /(?:\b(D\d{1,2})\s*[:=.)\-]?\s*)?\b(US|EP|WO|CN|JP|KR|DE|GB|FR|NL|CA|AU|TW)[\s-]?((?:19|20)\d{2}\s?[\/-]?\s?\d{5,8}|\d{2}\/\d{5}|\d{1,3}(?:[ ,.]\d{3}){2,3}|\d{6,9})(?:\s?([ABCUY]\d?))?(?![\d.]*\d)\b/g,
    text,
    (m) => {
      const c = m[2];
      const digits = m[3].replace(/\D/g, "");
      // The EPO writes US 2099/011220 for US 2099/0011220.
      const n = c === "US" && /^(?:19|20)\d{8}$/.test(digits) ? `${digits.slice(0, 4)}0${digits.slice(4)}` : digits;
      if (
        (c === "EP" && n.length !== 7) ||
        (c === "WO" && n.length < 7) ||
        (c === "US" && n.length !== 11 && (n.length < 7 || n.length > 8)) ||
        (!m[4] && !m[1] && c !== "EP" && c !== "WO" && c !== "US")
      ) {
        return null;
      }
      return { value: c + n + (m[4] || ""), label: m[1] || "", context: around(text, m) };
    },
  );
}
