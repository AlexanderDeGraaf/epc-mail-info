import { MAX_TEXT } from "./config.js";

const QUOTE =
  /^\s*(?:>|-{2,}\s*(?:original message|oorspronkelijk bericht|forwarded message|ursprüngliche nachricht)|(?:from|van|von|de)\s*:\s*\S.*\n(?:.*\n)?\s*[^\s:][^\n:]{0,20}\s*:|on .{6,120} wrote:|op .{6,120} schreef)/im;

// Outlook's own plain text can lose line breaks. The formatted text keeps them, so it is converted here. Nothing in it is run or loaded.
export function htmlToText(html) {
  const doc = new DOMParser().parseFromString(html, "text/html");
  let out = "";
  (function walk(n) {
    if (n.nodeType === 3) {
      out += n.nodeValue.replace(/[ \t\r\n]+/g, " ");
      return;
    }
    if (
      n.nodeType !== 1 ||
      /^(?:script|style|head|title|template)$/i.test(n.tagName) ||
      /display\s*:\s*none/i.test(n.getAttribute("style") || "")
    ) {
      return;
    }
    const t = n.tagName.toLowerCase();
    const block = /^(?:p|div|tr|li|ul|ol|table|blockquote|h[1-6]|hr|pre|section|article)$/.test(t);
    if (t === "br") {
      out += "\n";
      return;
    }
    if (block && out && !/\n$/.test(out)) {
      out += "\n";
    }
    Array.prototype.forEach.call(n.childNodes, walk);
    if (t === "p") {
      out += "\n\n";
    } else if (block && !/\n$/.test(out)) {
      out += "\n";
    } else if (t === "td" || t === "th") {
      out += " ";
    }
  })(doc.body);
  return out
    .replace(/\u00a0/g, " ")
    .replace(/[ \t]*\n[ \t]*/g, "\n")
    .replace(/\n{3,}/g, "\n\n")
    .trim();
}

const BANNER =
  /(?:graag )?(?:niet op links (?:te )?klikken|klik niet op links)[^.\n]*\.?|(?:do not|don.t) click (?:on )?(?:any )?links[^.\n]*\.?|this (?:e-?mail|message) originated from outside[^.\n]*\.?/gi;

/** Puts the header lines of earlier emails back on their own line where they were joined, and drops the security banner. */
export function tidyBody(body) {
  return body
    .replace(/\r\n?/g, "\n")
    .replace(/\u00a0/g, " ")
    .slice(0, MAX_TEXT)
    .replace(BANNER, "")
    .replace(/(From|Van|Von): ?([^\n]{3,160}?)\s*(Sent|Verzonden|Gesendet|Date|Datum): ?/g, "\n$1: $2\n$3: ")
    .replace(/^((?:Sent|Verzonden|Gesendet|Date|Datum): [^\n]{0,60}?)(To|Aan|An): ?/gm, "$1\n$2: ")
    .replace(/^((?:To|Aan|An): [^\n]{0,600}?)(Cc|CC): ?/gm, "$1\n$2: ")
    .replace(/^((?:To|Aan|An|Cc|CC): [^\n]{0,600}?)(Subject|Onderwerp|Betreff): ?/gm, "$1\n$2: ");
}

export function splitQuoted(body) {
  const m = QUOTE.exec(body);
  return m ? { own: body.slice(0, m.index), earlier: body.slice(m.index) } : { own: body, earlier: "" };
}

function pad(n) {
  return (n < 10 ? "0" : "") + n;
}

export function validDate(d, m, y) {
  const t = new Date(Date.UTC(y, m - 1, d));
  return y >= 1900 && y <= 2099 && t.getUTCMonth() === m - 1 && t.getUTCDate() === d;
}

export function showDate(d, m, y) {
  return `${pad(d)}-${pad(m)}-${y}`;
}

export function all(re, text, fn) {
  let m;
  const out = [];
  re.lastIndex = 0;
  while ((m = re.exec(text))) {
    const r = fn(m);
    if (r) {
      const whole = m[0] + (r.tail || ""); // tail: the next lines, when the value goes on there.
      // The exact piece of text to mark in the source: the value itself, or the whole match when the value was tidied up.
      const i = whole.lastIndexOf(r.value);
      r.raw = i >= 0 ? r.value : whole.trim();
      r.at = m.index + (i >= 0 ? i : whole.search(/\S/));
      delete r.tail;
      out.push(r);
    }
    if (!m[0]) {
      re.lastIndex++;
    }
  }
  return out;
}

/** Cuts at whole words, so that a date or number is never shown half. */
export function snippet(text, from, to, a, b) {
  while (from > a && /\S/.test(text[from - 1])) {
    from--;
  }
  while (to < b && /\S/.test(text[to])) {
    to++;
  }
  return (from > a ? "\u2026 " : "") + text.slice(from, to).replace(/\s+/g, " ").trim() + (to < b ? " \u2026" : "");
}

export function around(text, m) {
  const a = text.lastIndexOf("\n", m.index) + 1;
  let b = text.indexOf("\n", m.index);
  if (b < 0) {
    b = text.length;
  }
  return snippet(text, Math.max(a, m.index - 60), Math.min(b, m.index + m[0].length + 60), a, b);
}

/** The language of a file, when that is not Dutch or English. By script, or by counting small words. Empty when unclear. */
const SMALL = {
  "": /\b(?:the|and|of|for|with|you|your|this|please|is|het|een|van|voor|niet|met|wij|uw|deze|de)\b/gi,
  German: /\b(?:der|die|das|und|ist|nicht|mit|f\u00fcr|wird|von|den|dem|eine[rnms]?|zu)\b/gi,
  French: /\b(?:le|la|les|des|et|est|une|pour|dans|vous|votre|sur|du|par|au)\b/gi,
  Spanish: /\b(?:el|los|las|una|para|por|del|con|que|se|su|al|y|es)\b/gi,
  Italian: /\b(?:il|gli|una|per|della|del|che|con|di|si|sono|la|nel|e)\b/gi,
  Portuguese: /\b(?:os|as|uma|para|por|do|da|dos|com|que|n\u00e3o|ao|e|em)\b/gi,
  Polish: /(?:^|\s)(?:nie|jest|oraz|dla|przez|na|do|si\u0119|kt\u00f3ry|od|po|w|z|i)(?=\s)/gi,
};

export function foreignLanguage(text) {
  const t = String(text).slice(0, 20000);
  const letters = (t.match(/\p{L}/gu) || []).length;
  if (letters < 20) {
    return "";
  }
  function part(x) {
    return (t.match(x) || []).length / letters;
  }
  if (part(/[\u3040-\u30ff]/g) > 0.05) {
    return "Japanese";
  }
  if (part(/[\uac00-\ud7af]/g) > 0.1) {
    return "Korean";
  }
  if (part(/[\u3400-\u9fff]/g) > 0.1) {
    return "Chinese";
  }
  if (part(/[\u0400-\u04ff]/g) > 0.3) {
    return "Cyrillic script";
  }
  if (part(/[\u0600-\u06ff]/g) > 0.3) {
    return "Arabic script";
  }
  if (part(/[^\u0000-\u024f\u1e00-\u1eff]/g) > 0.3) {
    return "another script";
  }
  let best = "";
  let most = (t.match(SMALL[""]) || []).length * 1.2;
  Object.keys(SMALL).forEach((k) => {
    const n = k ? (t.match(SMALL[k]) || []).length : 0;
    if (n >= 5 && n > most) {
      most = n;
      best = k;
    }
  });
  return best;
}

/** Counts small words. Only used for the language of the acknowledgement when the answer of the AI does not name one. */
export function isDutch(t) {
  function n(x) {
    return (t.match(x) || []).length;
  }
  return (
    n(/\b(?:de|het|een|en|van|voor|niet|met|wij|uw|deze|bijgaand|graag|geachte|beste|groet|bijgevoegd|is er|aan)\b/gi) >
    n(/\b(?:the|a|and|of|for|not|with|we|you|your|this|please|dear|regards|enclosed|attached|to)\b/gi)
  );
}

/** Sentences with their place. A sentence ends at a point, but not after a number or a short form such as No. or Ref. */
export function sentences(text) {
  const stop =
    /(?<!(?<!\d{3})\d|\b(?:No|Nr|Nos|Mr|Mrs|Ms|Dr|Ref|Art|Appl|Ser|Pat|incl|ca|e\.g|i\.e|p|pp|U\.S|S))[.](?=\s|$)|[!?;](?=\s|$)|[\u3002\uff01\uff1f]|\n(?![a-z(])/g;
  let from = 0;
  const out = [];
  let m;
  do {
    m = stop.exec(text);
    out.push({ at: from, text: text.slice(from, m ? m.index : text.length) });
    from = m ? m.index + m[0].length : 0;
  } while (m);
  return out;
}

export function bare(t) {
  return String(t)
    .normalize("NFKC")
    .toUpperCase()
    .split(/\s+/)
    .map((w) => w.replace(/[^\p{L}\p{M}\p{N}]/gu, ""))
    .join(" ");
}

export const escapeRegExp = (text) => text.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");

export const person = ({ displayName, emailAddress }) =>
  displayName && displayName !== emailAddress ? `${displayName} <${emailAddress}>` : emailAddress || "";
export const dateAndTime = (date) =>
  date ? `${showDate(date.getDate(), date.getMonth() + 1, date.getFullYear())} ${pad(date.getHours())}:${pad(date.getMinutes())}` : "";
export function size(bytes) {
  if (typeof bytes !== "number") {
    return "";
  }
  if (bytes < 1024) {
    return `${bytes} B`;
  }
  return bytes < 1048576 ? `${Math.round(bytes / 1024)} KB` : `${(bytes / 1048576).toFixed(1)} MB`;
}

/** The page of a file around a place. A form feed ends each page. */
export function pageAt(text, at) {
  const end = text.indexOf("\f", at);
  return text.slice(text.lastIndexOf("\f", at - 1) + 1, end < 0 ? undefined : end);
}
