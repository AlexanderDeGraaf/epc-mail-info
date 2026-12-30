/* Patent numbers: one standard form, and the links to the registers with the form that each register expects. Links tested on 29-12-2026. */
const ESPACENET = "https://worldwide.espacenet.com/patent/search?q=";
const EP_REGISTER = "https://register.epo.org/";
const PATENTSCOPE = "https://patentscope.wipo.int/search/en/detail.jsf?docId=";
const NL_REGISTER = "https://mijnoctrooi.rvo.nl/fo-eregister-view/search#/query/";

const espacenet = (query) => ({ id: "esp", name: "Espacenet", url: ESPACENET + encodeURIComponent(query) });
const epSearch = (query) => ({
  id: "reg",
  name: "EP Register",
  url: `${EP_REGISTER}smartSearch?searchMode=smart&query=${encodeURIComponent(query)}`,
});
const patentscope = (number) => ({ id: "scope", name: "Patentscope", url: PATENTSCOPE + encodeURIComponent(number) });

// The type must be in the link: the same seven digits can be a Dutch patent and a completely different European patent.
// The register lists some European patents as 2000002 and others as EP2077306, so the link asks for both.
function nlRegister(number, type) {
  const either = type === "EPV" ? `${number} OR EP${number}` : number;
  return { id: "nl", name: "NL register", url: NL_REGISTER + btoa(`(nummer:(${either}) AND (rechtsoort:${type} )) AND patentRecordSeq:1`) };
}

function fullYear(year) {
  return year.length === 4 ? year : (Number(year) >= 78 ? "19" : "20") + year;
}
const sixDigits = (serial) => `000000${serial}`.slice(-6);

/** Check digit of an EP application number: weights 1 and 2 in turn, add the digits, fill up to ten. */
function epCheckDigit(number) {
  const sum = [...number].reduce((total, digit, i) => {
    const product = Number(digit) * (i % 2 ? 2 : 1);
    return total + (product > 9 ? product - 9 : product);
  }, 0);
  return String((10 - (sum % 10)) % 10);
}

const KINDS = [
  {
    kind: "PCT application",
    pattern: /\bPCT\s?[/-]\s?([A-Z]{2})\s?(\d{4}|\d{2})\s?[/-]\s?(\d{5,6})\b/g,
    read([, office, shortYear, digits]) {
      const year = fullYear(shortYear);
      const serial = digits.length === 6 && digits[0] === "0" ? digits.slice(1) : digits;
      const std = `PCT/${office}${year}/${sixDigits(digits)}`;
      const query = `ap=WO${year}${office}${serial}`;
      return { std, links: [epSearch(query), patentscope(std), espacenet(query)] };
    },
  },
  {
    kind: "WO publication",
    pattern: /\bWO[\s-]?(?:[AB]\d?[\s-])?(\d{4}|\d{2})\s?[/ ]?\s?(\d{5,6})(?!\d)(?:\s?\(?([AB]\d)\b\)?)?/g,
    read([, shortYear, digits, code = ""]) {
      if (shortYear.length === 4 && !/^(?:19|20)/.test(shortYear)) {
        return null;
      }
      const year = fullYear(shortYear);
      const serial = sixDigits(digits);
      const number = `WO${year}${serial}`;
      // Before 2004 Espacenet uses the short year, and before 2002 also a shorter serial number.
      const old = `WO${year.slice(2)}${Number(year) < 2002 ? serial.slice(1) : digits}`;
      return {
        std: `WO ${year}/${serial}${code ? ` ${code}` : ""}`,
        links: [patentscope(number), epSearch(`pn=${number}`), espacenet(`pn=${Number(year) < 2004 ? old : number}${code}`)],
      };
    },
  },
  {
    kind: "EP application",
    pattern: /\b(?:EPA?\s?)?(\d{2})\s?(\d{3})\s?(\d{3})\.(\d)\b|\bEP\s?(\d{2})\s?(\d{3})\s?(\d{3})(?!\d|\.\d)/g,
    read([, a, b, c, given, d, e, f]) {
      const number = given === undefined ? `EP${d}${e}${f}` : `EP${a}${b}${c}`;
      const expected = epCheckDigit(number.slice(2));
      if (given !== undefined && given !== expected) {
        return { std: `${number}.${given}`, bad: `The check digit should be ${expected}.`, links: [] };
      }
      return {
        std: `${number}.${expected}`,
        shown: given === undefined ? number : "",
        links: [{ id: "reg", name: "EP Register", url: `${EP_REGISTER}application?number=${number}` }, espacenet(`ap=${number}`)],
      };
    },
  },
  {
    kind: "EP publication",
    pattern: /\bEP[\s-]?(?:[AB]\d?[\s-])?(\d)[\s.,]?(\d{3})[\s.,]?(\d{3})(?!\d|\.\d)(?:\s?\(?([AB]\d)\b\)?)?/g,
    read([, a, b, c, code = ""]) {
      const number = a + b + c;
      const links = [epSearch(`pn=EP${number}`), espacenet(`pn=EP${number}${code}`)];
      // The NL register only holds granted European patents.
      return { std: `EP${number}${code}`, links: code.startsWith("A") ? links : [...links, nlRegister(number, "EPV")] };
    },
  },
  {
    kind: "NL application or patent",
    pattern: /\bNL[\s-]?(?:OA[\s-]?)?(\d)[\s.]?(\d{3})[\s.]?(\d{3})(?:\s?([ABC]\d?))?\b/g,
    read([, a, b, c, code = ""]) {
      const number = a + b + c;
      return { std: `NL${number}${code}`, links: [nlRegister(number, "NP"), espacenet(`pn=NL${number}${code}`)] };
    },
  },
  {
    kind: "US publication",
    pattern: /\bUS[\s-]?(20\d{2})(?:[\s/-]?(\d{7})(?:\s?(A\d))?|(\d{6})(A\d))\b/g,
    read([, year, seven, codeOfSeven, six, codeOfSix]) {
      const serial = seven || `0${six}`;
      const code = codeOfSeven || codeOfSix || "";
      // Espacenet leaves out the first zero of the serial number.
      return { std: `US ${year}/${serial}${code ? ` ${code}` : ""}`, links: [espacenet(`pn=US${year}${serial.replace(/^0/, "")}${code}`)] };
    },
  },
  {
    kind: "US patent",
    pattern: /\bUS[\s-]?(\d{1,2}[,.]\d{3}[,.]\d{3}|\d{7,8})(?:\s?([ABE]\d?))?\b/g,
    read([, digits, code = ""]) {
      const std = `US${digits.replace(/\D/g, "")}${code}`;
      return { std, links: [espacenet(`pn=${std}`)] };
    },
  },
];

/** Every number once, in the order of the text. A piece of text belongs to one number only. */
export function findPatentNumbers(source) {
  // Lower case counts only when letters and digits are written together, so that ordinary words are left alone. The length stays the same.
  const text = source
    .replace(/\bpct\s?[/-]\s?[a-z]{2}(?=\s?\d)|\b(?:ep|wo|nl|us)-?(?=\d)|\d[abc]\d?\b/gi, (x) => x.toUpperCase())
    .replace(/\u00a0/g, " ");
  const taken = [];
  const numbers = new Map();
  KINDS.forEach(({ kind, pattern, read }) => {
    for (const match of text.matchAll(pattern)) {
      const start = match.index;
      const end = start + match[0].length;
      const number = taken.some((t) => start < t[1] && end > t[0]) ? null : read(match);
      if (!number) {
        continue;
      }
      taken.push([start, end]);
      if (!numbers.has(kind + number.std)) {
        numbers.set(kind + number.std, { ...number, kind, raw: source.slice(start, end), at: start });
      }
    }
  });
  return [...numbers.values()].sort((x, y) => x.at - y.at);
}

/** The number without its kind code, so that EP1234567A1 and EP1234567B1 count as the same case. */
export const withoutKindCode = (std) => std.replace(/ ?[ABC]\d?$/, "");
