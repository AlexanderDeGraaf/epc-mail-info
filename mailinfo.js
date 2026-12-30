/*
 * EP&C Mail Info. Shows what can be read from the selected email with fixed rules, without AI.
 *  - Read-only: calls no Outlook function that changes, moves, sends or deletes anything.
 *  - Works without a server. The PDF reader (pdf.js) and the scan reader (Tesseract) come from this same website and run on this computer.
 *  - One exception, only after a click on "Check with AI": this email, the text of its attachments and the found data go to the
 *    Power Automate flow that the user connected, and from there to a scheduled task of Claude. Files themselves are not sent. The flow address is typed in by the user and kept in the
 *    browser storage of this computer until the user removes it. It is never part of this code.
 *  - Attachments are read when an email is opened, on this computer. They are not sent anywhere by that.
 *  - A found value opens its source in this panel. Outlook does not let an add-in with read permission mark the message itself.
 *  - Sources can open in a second Outlook window of this same website. The text goes there through Outlook itself, not over the internet.
 *  - Copilot is not contacted. The panel only offers a prompt to copy.
 *  - Register links open only after a click, in the browser. The register then receives the patent number and nothing else.
 *  - The answer of a check and the text of a scan are kept in the browser storage of this computer for 7 days, so that they are still there
 *    when the user comes back to an email. "Delete saved results" removes them at once.
 *  - References, numbers and dates are found with fixed patterns. They are candidates, not conclusions. Deadlines are never calculated.
 */
(function () {
  "use strict";
  var VERSION = "1.15.0", START_LIMIT = 15000, MAX_ZIP = 25 * 1024 * 1024, MAX_TEXT = 300000, MAX_PAGES = 30, MAX_FILES = 20;
  var app = document.getElementById("app"), seq = 0, live = false;

  /* ---------- What happened, for "Copy report". Never a text, name, reference or address from an email: only kinds, sizes, times and errors. ---------- */

  var LOG = [];
  function clean(t) { return String(t).replace(/https?:\/\/\S+/gi, "[address]").replace(/[^\s@]+@[^\s@]+/g, "[email]").replace(/\b[A-Z]{0,3}\d{5,}\w*/g, "[number]").replace(/\s+/g, " ").slice(0, 300); }
  function log(text) { var d = new Date(); LOG.push(d.toTimeString().slice(0, 8) + " " + clean(text)); if (LOG.length > 80) { LOG.shift(); } }
  window.addEventListener("error", function (e) { log("ERROR " + (e.message || "unknown") + " at line " + (e.lineno || "?")); });
  window.addEventListener("unhandledrejection", function (e) { var x = e.reason || {}; log("ERROR " + (x.message || x) + " " + ((String(x.stack || "").match(/:(\d+):\d+/) || [])[1] || "")); });

  /* ---------- Patent numbers: one standard form and the form that each register expects. Tested on 29-12-2026. ---------- */

  var Numbers = (function () {
  function b64(x) { return btoa(x); }
  function digits(s) { return s.replace(/\D/g, ""); }
  function year(y) { return y.length === 4 ? y : (+y >= 78 ? "19" : "20") + y; }
  /** Check digit of an EP application number: weights 1 and 2 in turn, add the digits, fill up to ten. */
  function epCheck(n8) { var sum = 0; n8.split("").forEach(function (d, i) { var p = +d * (i % 2 ? 2 : 1); sum += p > 9 ? p - 9 : p; }); return String((10 - sum % 10) % 10); }

  var ESPACENET = "https://worldwide.espacenet.com/patent/search?q=", REGISTER = "https://register.epo.org/", SCOPE = "https://patentscope.wipo.int/search/en/", NL = "https://mijnoctrooi.rvo.nl/fo-eregister-view/search#/query/";
  function q(s) { return encodeURIComponent(s); }
  function link(id, name, url, form, state) { return { id: id, name: name, url: url, form: form, state: state }; }
  var TEST = "to test", SEEN = "tested";
  // The type must be in the link: the same seven digits can be a Dutch patent and a completely different European patent.
  // The register lists some European patents as 2000002 and others as EP2077306, so the link asks for both.
  function nlLink(n, type) { var ep = type === "EPV"; return link("nl", "NL register", NL + b64("(nummer:(" + n + (ep ? " OR EP" + n : "") + ") AND (rechtsoort:" + type + " )) AND patentRecordSeq:1"), n + " (" + (ep ? "European patent" : "Dutch patent") + ")", SEEN); }

  var KINDS = [
    { kind: "PCT application", re: /\bPCT\s?[\/-]\s?([A-Z]{2})\s?(\d{4}|\d{2})\s?[\/-]\s?(\d{5,6})\b/g, make: function (m) {
      var y = year(m[2]), serial = m[3].length === 6 && m[3][0] === "0" ? m[3].slice(1) : m[3], six = ("000000" + m[3]).slice(-6), epo = "WO" + y + m[1] + serial, std = "PCT/" + m[1] + y + "/" + six;
      return { std: std, notes: ["Only found once the application has been published."].concat(serial.length === 6 ? ["Six-digit serial that does not start with 0: the EPO form still has to be tested."] : []), api: { "EPO OPS, register": "application/epodoc/" + epo },
        links: [link("reg", "EP Register", REGISTER + "smartSearch?searchMode=smart&query=" + q("ap=" + epo), "ap=" + epo, TEST), link("scope", "Patentscope", SCOPE + "detail.jsf?docId=" + q(std), std, TEST), link("esp", "Espacenet", ESPACENET + q("ap=" + epo), "ap=" + epo, TEST)] }; } },
    { kind: "WO publication", re: /\bWO[\s-]?(?:[AB]\d?[\s-])?(\d{4}|\d{2})\s?[\/ ]?\s?(\d{5,6})(?!\d)(?:\s?\(?([AB]\d)\b\)?)?/g, make: function (m) {
      if (m[1].length === 4 && !/^(?:19|20)/.test(m[1])) { return null; }
      var y = year(m[1]), six = ("000000" + m[2]).slice(-6), std = "WO" + y + six, old = +y < 2004, esp = (old ? "WO" + y.slice(2) + (+y < 2002 ? six.slice(1) : m[2]) : std) + (m[3] || "");
      return { std: "WO " + y + "/" + six + (m[3] ? " " + m[3] : ""), notes: old ? ["Before 2004: Espacenet uses the short year, Patentscope and the EP Register the full year."] : [], api: { "EPO OPS, register": "publication/epodoc/" + std },
        links: [link("scope", "Patentscope", SCOPE + "detail.jsf?docId=" + std, std, TEST), link("reg", "EP Register", REGISTER + "smartSearch?searchMode=smart&query=" + q("pn=" + std), "pn=" + std, TEST), link("esp", "Espacenet", ESPACENET + q("pn=" + esp), "pn=" + esp, TEST)] }; } },
    { kind: "EP application", re: /\b(?:EPA?\s?)?(\d{2})\s?(\d{3})\s?(\d{3})\.(\d)\b|\bEP\s?(\d{2})\s?(\d{3})\s?(\d{3})(?!\d|\.\d)/g, make: function (m) {
      var given = m[4] !== undefined, n = given ? m[1] + m[2] + m[3] : m[5] + m[6] + m[7], right = epCheck(n), ok = !given || right === m[4]; m[4] = given ? m[4] : right;
      return { std: "EP" + n + "." + m[4], shown: given ? "" : "EP" + n, bad: ok ? "" : "The check digit should be " + right + ". Probably a typing error, so no link is offered.", notes: ok ? [given ? "Check digit is right." : "Written without a check digit. It should be ." + right + ".", "Only public after publication. Before that, MyEPO is the source for EP&C\u2019s own cases."] : [], api: ok ? { "EPO OPS, register": "application/epodoc/EP" + n } : {},
        links: ok ? [link("reg", "EP Register", REGISTER + "application?number=EP" + n, "EP" + n, TEST), link("esp", "Espacenet", ESPACENET + q("ap=EP" + n), "ap=EP" + n, TEST)] : [] }; } },
    { kind: "EP publication", re: /\bEP[\s-]?(?:[AB]\d?[\s-])?(\d)[\s.,]?(\d{3})[\s.,]?(\d{3})(?!\d|\.\d)(?:\s?\(?([AB]\d)\b\)?)?/g, make: function (m) {
      var n = m[1] + m[2] + m[3], app = /^A/.test(m[4] || ""), granted = /^B/.test(m[4] || "");
      return { std: "EP" + n + (m[4] || ""), notes: app ? ["No NL link: the NL register only holds granted European patents."] : granted ? [] : ["The NL register finds this only if the patent was granted for the Netherlands."], api: { "EPO OPS, register": "publication/epodoc/EP" + n },
        links: [link("reg", "EP Register", REGISTER + "smartSearch?searchMode=smart&query=" + q("pn=EP" + n), "pn=EP" + n, TEST), link("esp", "Espacenet", ESPACENET + q("pn=EP" + n + (m[4] || "")), "pn=EP" + n + (m[4] || ""), TEST)].concat(app ? [] : [nlLink(n, "EPV")]) }; } },
    { kind: "NL application or patent", re: /\bNL[\s-]?(?:OA[\s-]?)?(\d)[\s.]?(\d{3})[\s.]?(\d{3})(?:\s?([ABC]\d?))?\b/g, make: function (m) {
      var n = m[1] + m[2] + m[3];
      return { std: "NL" + n + (m[4] || ""), notes: [+n >= 7000000 ? "Filed before 1995: the patent then got its own, shorter number. The register finds it by this application number." : "Application and patent have the same number in the Netherlands."], api: { "EPO OPS, legal events (not the NL register)": "legal/publication/epodoc/NL" + n }, links: [nlLink(n, "NP"), link("esp", "Espacenet", ESPACENET + q("pn=NL" + n + (m[4] || "")), "pn=NL" + n + (m[4] || ""), TEST)] }; } },
    { kind: "US publication", re: /\bUS[\s-]?(20\d{2})(?:[\s\/-]?(\d{7})(?:\s?(A\d))?|(\d{6})(A\d))\b/g, make: function (m) {
      var seven = m[2] || "0" + m[4], short = m[1] + seven.replace(/^0/, ""), k = m[3] || m[5] || "";
      return { std: "US " + m[1] + "/" + seven + (k ? " " + k : ""), notes: ["Espacenet leaves out the first zero of the serial number."], api: {}, links: [link("esp", "Espacenet", ESPACENET + q("pn=US" + short + k), "pn=US" + short + k, TEST)] }; } },
    { kind: "US patent", re: /\bUS[\s-]?(\d{1,2}[,.]\d{3}[,.]\d{3}|\d{7,8})(?:\s?([ABE]\d?))?\b/g, make: function (m) { var n = "US" + digits(m[1]) + (m[2] || ""); return { std: n, notes: [], api: {}, links: [link("esp", "Espacenet", ESPACENET + q("pn=" + n), "pn=" + n, TEST)] }; } }
  ];

  /** Every number once, in the order of the text. A piece of text belongs to one number only. */
  function find(source) {
    // Lower case counts only when letters and digits are written together, so that ordinary words are left alone. The length stays the same.
    var text = source.replace(/\bpct\s?[\/-]\s?[a-z]{2}(?=\s?\d)|\b(?:ep|wo|nl|us)-?(?=\d)|\d[abc]\d?\b/gi, function (x) { return x.toUpperCase(); }).replace(/\u00a0/g, " ");
    var out = [], taken = [], seen = {};
    KINDS.forEach(function (k) {
      var m; k.re.lastIndex = 0;
      while ((m = k.re.exec(text))) {
        var a = m.index, b = a + m[0].length; if (taken.some(function (t) { return a < t[1] && b > t[0]; })) { continue; }
        var r = k.make(m); if (!r) { continue; } taken.push([a, b]); r.kind = k.kind; r.raw = source.slice(a, b); r.at = a;
        if (!seen[r.kind + r.std]) { seen[r.kind + r.std] = r; r.also = []; out.push(r); } else if (seen[r.kind + r.std].raw !== r.raw) { seen[r.kind + r.std].also.push(r.raw); }
      }
    });
    return out.sort(function (x, y) { return x.at - y.at; });
  }
  return { find: find };
  })();

  /* ---------- Finding things in text (no Outlook needed) ---------- */

  var MONTHS = {};
  ["jan january januari januar", "feb february februari februar", "mar march maart märz mrt", "apr april", "may mei mai", "jun june juni", "jul july juli", "aug august augustus",
    "sep sept september", "oct october oktober okt", "nov november", "dec december dezember dez"].forEach(function (names, i) { names.split(" ").forEach(function (n) { MONTHS[n] = i + 1; }); });
  var MONTH = Object.keys(MONTHS).sort(function (a, b) { return b.length - a.length; }).join("|");
  var SIGNAL = /\b(deadline|due(?! to\b)|no later than|at the latest|time limit|respond by|response by|reply by|instructions? by|expir\w*|final date|termijn|uiterlijk|uiterste (?:datum|dag)|vervaldatum|verval\w*|frist|spätestens)\b/i;
  var QUOTE = /^\s*(?:>|-{2,}\s*(?:original message|oorspronkelijk bericht|forwarded message|ursprüngliche nachricht)|(?:from|van|von|de)\s*:\s*\S.*\n(?:.*\n)?\s*[^\s:][^\n:]{0,20}\s*:|on .{6,120} wrote:|op .{6,120} schreef)/im;
  var HEADER_LINE = /^\s*(?:sent|date|verzonden|datum|gesendet|received|ontvangen)\s*:/i;

  // Outlook's own plain text can lose line breaks. The formatted text keeps them, so it is converted here. Nothing in it is run or loaded.
  function htmlToText(html) {
    var doc = new DOMParser().parseFromString(html, "text/html"), out = "";
    (function walk(n) {
      if (n.nodeType === 3) { out += n.nodeValue.replace(/[ \t\r\n]+/g, " "); return; }
      if (n.nodeType !== 1 || /^(?:script|style|head|title|template)$/i.test(n.tagName) || /display\s*:\s*none/i.test(n.getAttribute("style") || "")) { return; }
      var t = n.tagName.toLowerCase(), block = /^(?:p|div|tr|li|ul|ol|table|blockquote|h[1-6]|hr|pre|section|article)$/.test(t);
      if (t === "br") { out += "\n"; return; }
      if (block && out && !/\n$/.test(out)) { out += "\n"; }
      Array.prototype.forEach.call(n.childNodes, walk);
      if (t === "p") { out += "\n\n"; } else if (block && !/\n$/.test(out)) { out += "\n"; } else if (t === "td" || t === "th") { out += " "; }
    })(doc.body);
    return out.replace(/\u00a0/g, " ").replace(/[ \t]*\n[ \t]*/g, "\n").replace(/\n{3,}/g, "\n\n").trim();
  }
  var BANNER = /(?:graag )?(?:niet op links (?:te )?klikken|klik niet op links)[^.\n]*\.?|(?:do not|don.t) click (?:on )?(?:any )?links[^.\n]*\.?|this (?:e-?mail|message) originated from outside[^.\n]*\.?/gi;
  /** Puts the header lines of earlier emails back on their own line where they were joined, and drops the security banner. */
  function tidyBody(body) {
    return body.replace(/\r\n?/g, "\n").replace(/\u00a0/g, " ").slice(0, MAX_TEXT).replace(BANNER, "")
      .replace(/(From|Van|Von): ?([^\n]{3,160}?)\s*(Sent|Verzonden|Gesendet|Date|Datum): ?/g, "\n$1: $2\n$3: ")
      .replace(/^((?:Sent|Verzonden|Gesendet|Date|Datum): [^\n]{0,60}?)(To|Aan|An): ?/gm, "$1\n$2: ")
      .replace(/^((?:To|Aan|An): [^\n]{0,600}?)(Cc|CC): ?/gm, "$1\n$2: ").replace(/^((?:To|Aan|An|Cc|CC): [^\n]{0,600}?)(Subject|Onderwerp|Betreff): ?/gm, "$1\n$2: ");
  }

  function splitQuoted(body) {
    var m = QUOTE.exec(body);
    return m ? { own: body.slice(0, m.index), earlier: body.slice(m.index) } : { own: body, earlier: "" };
  }
  function pad(n) { return (n < 10 ? "0" : "") + n; }
  function validDate(d, m, y) { var t = new Date(Date.UTC(y, m - 1, d)); return y >= 1900 && y <= 2099 && t.getUTCMonth() === m - 1 && t.getUTCDate() === d; }
  function show(d, m, y) { return pad(d) + "-" + pad(m) + "-" + y; }

  /** Adds a match once. The first place wins, in the order subject, message, attachment name, file, earlier email. */
  function collect(sources, find) {
    var seen = {}, out = [];
    sources.forEach(function (s) {
      find(s.text).forEach(function (x) {
        var k = x.key || x.value.toUpperCase().replace(/[\s,]/g, ""), old = seen[k];
        x.where = s.where + (s.file && s.text.indexOf("\f") >= 0 ? ", p. " + s.text.slice(0, x.at).split("\f").length : ""); x.file = !!s.file; x.earlier = !!s.earlier; x.src = s;
        if (!old) { seen[k] = x; out.push(x); }
        // The same date can return next to a deadline word. That place is the useful one.
        else if (x.near && !old.near && (!x.earlier || old.earlier)) { ["near", "where", "file", "earlier", "context", "note", "src", "at", "raw"].forEach(function (f) { old[f] = x[f]; }); }
      });
    });
    return out;
  }
  function all(re, text, fn) { var m, out = []; re.lastIndex = 0; while ((m = re.exec(text))) { var r = fn(m); if (r) {
    // The exact piece of text to mark in the source: the value itself, or the whole match when the value was tidied up.
    var i = m[0].lastIndexOf(r.value); r.raw = i >= 0 ? r.value : m[0].trim(); r.at = m.index + (i >= 0 ? i : m[0].search(/\S/)); out.push(r);
  } if (!m[0]) { re.lastIndex++; } } return out; }

  /** Cuts at whole words, so that a date or number is never shown half. */
  function snippet(text, from, to, a, b) {
    while (from > a && /\S/.test(text[from - 1])) { from--; }
    while (to < b && /\S/.test(text[to])) { to++; }
    return (from > a ? "\u2026 " : "") + text.slice(from, to).replace(/\s+/g, " ").trim() + (to < b ? " \u2026" : "");
  }
  function around(text, m) {
    var a = text.lastIndexOf("\n", m.index) + 1, b = text.indexOf("\n", m.index); if (b < 0) { b = text.length; }
    return snippet(text, Math.max(a, m.index - 60), Math.min(b, m.index + m[0].length + 60), a, b);
  }
  // P00001US00, T00001NL00, XX00001WW00, XXX00001BX00, P00001FREP (validation) and the short form P00001.
  var OWN = "(?:[A-Z]{1,3}\\d{5}(?:[A-Z]{2}\\d{2}|[A-Z]{2}(?:EP|EU|IM)(?:\\d{2})?)|P-?\\d{5,6})";
  var RELATED = /\b(divisional of|division of|parent (?:case|application|matter)|related (?:case|matter)|family member|same family as|see also|cf\.|previously filed as|priority from|priority application|earlier (?:case|matter)|afsplitsing van|moederaanvrage|gerelateerde zaak|zie ook)\b[^\n]{0,60}$/i;
  function findOwnRefs(text) {
    return all(new RegExp("\\b" + OWN + "\\b", "g"), text, function (m) { var r = RELATED.exec(text.slice(text.lastIndexOf("\n", m.index) + 1, m.index)); return { value: m[0], label: r ? "after \u201c" + r[1].toLowerCase() + "\u201d" : "", context: around(text, m) }; });
  }
  // Fixed words that hint at the kind of email. They are mentions, not a classification.
  // Third value: the document category of a file with such a name. Empty when the name does not decide it.
  var PTO = "PTO correspondence", AGENT = "Foreign agent correspondence";
  var TOPICS = [["Non-final office action", /\bnon[-\s\u2010-\u2014]*final (?:office ?action|rejection)\b/i, PTO], ["Final office action", /(?<!\bnon[-\s\u2010-\u2014]*)\bfinal (?:office ?action|rejection)\b/i, PTO], ["Office action", /\b(?:office ?action|examination report|communication (?:pursuant to|under) article 94 ?\(3\)|pr(?:\u00fc|ue)fungsbescheid)(?!\w)/i, PTO], ["Summons to oral proceedings", /\bsummons to (?:attend )?oral proceedings\b/i, PTO],
    ["Search report", /\bsearch ?report\b|\brecherchenbericht\b|\bonderzoeksrapport\b|\bISR\b/i, PTO], ["Written opinion", /\bwritten ?opinion\b|\bschriftelijke opinie\b/i, PTO], ["Preliminary report on patentability", /\bpreliminary report on patentability\b|\bIPRP\b|\bIPER\b/i, PTO],
    ["Rule 161/162", /\brules? ?161\b/i, PTO], ["Rule 71(3)", /\brule 71 ?\(3\)|\bintention to grant\b/i, PTO], ["Allowance or grant", /\bnotice of allowance\b|\bdecision to grant\b|\bissue notification\b|\bcertificate of grant\b|\bverleningsbesluit\w*/i, PTO],
    ["Filing receipt", /\bfiling ?receipt\b|\backnowledge?ment of receipt\b|\bontvangstbevestiging\b/i, PTO], ["Formal deficiency", /\binvitation to (?:correct|remedy)\b|\bnotice to file (?:corrected|missing)\b|\bdeficienc(?:y|ies)\b/i, PTO], ["Publication notice", /\bnotice of publication\b|\bpublication notice\b/i, PTO], ["Loss of rights", /\bloss of rights\b/i, PTO],
    ["Annuity or renewal", /\bannuit(?:y|ies)\b|\brenewal fees?\b|\bmaintenance fees?\b|\bjaartaks\w*|\binstandhoudingstaks\w*/i, "Annuity correspondence"], ["Invoice", /\binvoice\b|\bdebit ?note\b|\bfactuur\b|\brechnung\b/i, "General"], ["Cost estimate", /\bcost estimate\b|\bquotation\b|\bofferte\b/i, "General"],
    ["Power of attorney", /\bpower ?of ?attorney\b|\bPOA\b|\bvolmacht\b|\bvollmacht\b/i, "Forms"], ["Assignment", /\bdeed of assignment\b|\bassignment\b|\boverdracht\b/i, "Forms"], ["Declaration", /\bdeclaration\b/i, "Forms"], ["Application text", /\b(?:amended |clean |marked[- ]?up )?claims\b|\bspecification\b|\bdescription\b|\bconclusies\b|\bdruckexemplar\b/i, "Text"], ["Drawings", /\b(?:formal |informal )?drawings\b|\bfigures\b|\btekeningen\b/i, "Drawings"],
    ["Extension of time", /\bextension of (?:time|term)\b/i, ""], ["National or regional phase", /\b(?:national|regional)(?: \w+)? phase\b/i, ""], ["Reminder", /\breminder\b|\bherinnering\b/i, ""]];
  var PUBFILE = /^(?:D\d{1,2} )?(?:US|EP|WO|CN|JP|KR|DE|GB|FR) ?\d[\d ]{5,14}(?: ?[A-Z]\d?)?$/i; // The whole name, so not a letter that only starts with a patent number.
  function tidyName(n) { return n.replace(/\.[a-z0-9]{2,4}$/i, "").replace(/[_\-]+/g, " ").replace(/([a-z])([A-Z])/g, "$1 $2"); }
  function fileKind(name) {
    var n = tidyName(name), hit = null, letter = /\b(L\d{3})\b/.exec(n);
    if (letter && new RegExp("\\b" + OWN + "\\b").test(n)) { return { type: "OCNL letter " + letter[1], category: PTO }; }
    if (/\b(?:report(?:ing)? letter|letter report(?:ing)?|letter of report)\b/i.test(n)) { return { type: "Reporting letter", category: AGENT }; }
    TOPICS.forEach(function (t) { if (!hit && t[2] && t[1].test(n)) { hit = { type: t[0], category: t[2] }; } });
    return hit || (PUBFILE.test(n) ? { type: "Published document", category: "Literature" } : null);
  }
  function findTopics(text) { return TOPICS.map(function (t) { var m = t[1].exec(text); return m ? { value: t[0], context: around(text, m) } : null; }).filter(Boolean).filter(function (t, i, l) { return !(t.value === "Office action" && l.some(function (x) { return /final office action$/i.test(x.value); })) && t.value !== "Application text" && t.value !== "Drawings" && t.value !== "Declaration"; })
    .concat(/\bOCNL\b/.test(text) ? all(/\bL\d{3}\b/g, text, function (m) { return { value: "OCNL letter " + m[0], context: around(text, m) }; }) : []); }
  function findOtherRefs(text) {
    return all(/\b((?:our|your|client|agent|attorney|onze|uw|ihr|unser)\s+(?:ref(?:erence|erentie)?|docket|file|zeichen|kenmerk)(?:\s*(?:no|nr|number))?(?=\W)|(?:ref(?:erence|erentie)?|docket|kenmerk|zeichen)(?:\s*(?:no|nr|number))?(?=\.?\s*:))\.?\s*:?[ \t]*([^\s:;,][^\n\r;,|]{1,45}?)(?=\s+[-\u2013]\s|\s+(?:and|for|please|we|en|voor|und)\s|\s{2,}|\s*[\n\r;,|]|\s*$)/gi, text, function (m) {
      var v = m[2].trim().replace(/\s+\(.*$/, "").replace(/[.\])]+$/, "");
      // Without a colon, only a short value counts. This keeps out ordinary sentences such as "your file 3 pages are missing".
      if (!/:\s*$/.test(m[0].slice(0, m[0].lastIndexOf(m[2]))) && v.split(/\s+/).length > 2) { return null; }
      return /\d/.test(v) && !new RegExp("^" + OWN + "(?!\\d)").test(v) ? { value: v, label: m[1].replace(/\s+/g, " "), context: around(text, m) } : null;
    });
  }
  function findNumbers(text) {
    var known = Numbers.find(text).map(function (r) {
      var value = r.bad ? r.raw.replace(/\s+/g, " ") : r.shown || r.std;
      return { value: value, key: r.std.toUpperCase().replace(/\s/g, ""), label: r.kind, warn: r.bad ? r.bad.replace(/ Probably.*/, "") : "", links: r.links, at: r.at, raw: r.raw, context: around(text, { index: r.at, 0: r.raw }) };
    }), taken = known.map(function (x) { return [x.at, x.at + x.raw.length]; });
    // Without a register link: national and US application numbers.
    var rest = [["National application", /\b[A-Z]{2}\/[a-zA-Z]\/\d{4}\/\d{6}\b|\b[A-Z]{2}\d{4}-\d{6}\b/g], ["US application", /\b\d{2}\/\d{3},?\d{3}\b/g]].reduce(function (acc, d) {
      return acc.concat(all(d[1], text, function (m) { return taken.some(function (t) { return m.index < t[1] && m.index + m[0].length > t[0]; }) ? null : { value: m[0], label: d[0], context: around(text, m) }; }));
    }, []);
    return known.concat(rest).sort(function (x, y) { return x.at - y.at; });
  }
  function findDates(text) {
    var out = [];
    function add(m, value, note, key, onlyNear) {
      var a = text.lastIndexOf("\n", m.index) + 1, b = text.indexOf("\n", m.index + 1); if (b < 0) { b = text.length; }
      if (HEADER_LINE.test(text.slice(a, b))) { return; }
      var from = m.index + (m[1] ? Math.max(0, m[0].indexOf(m[1])) : 0), before = text.slice(Math.max(a, from - 200), from).split(/[.!?]\s/).pop(), after = text.slice(m.index + m[0].length, Math.min(b, m.index + m[0].length + 35)).split(/[.!?](?:\s|$)/)[0], near = null;
      // Only words in the same sentence count. In "the action dated X is due Y" the date X is not the deadline.
      if (!/\b(?:dated|mailed|issued|received|filed|sent|gedateerd|verzonden|ontvangen|ingediend|vom|d\.d\.)\s*(?:on|op|of|am)?\s*$/i.test(before)) { near = SIGNAL.exec(before.slice(-60)) || (/\b(?:of|van)\s*$/i.test(before) ? null : SIGNAL.exec(after)); }
      near = near ? near[1].toLowerCase() : "";
      if (!near && /\b(?:by|before|until|bis|v\u00f3\u00f3r|voor)\s*(?:the\s*)?$/i.test(before) && /\b(?:please|kindly|must|should|has to|have to|needs? to|graag|gelieve|moet|bitte|aub|svp|kun je|kunt u)\b/i.test(before)) { near = "please \u2026 by"; }
      // A date that the sender promises for its own work is not a deadline for us.
      if (near && /\b(?:we|wij|wir)\s+(?:will|shall|expect|aim|intend|plan|zullen|verwachten|werden)\b/i.test(before)) { near = ""; note = note || "The sender\u2019s own plan"; }
      if (near || !onlyNear) { out.push({ value: value, key: key || value, note: note, near: near, context: snippet(text, Math.max(a, m.index - 70), Math.min(b, m.index + m[0].length + 50), a, b), raw: m[0].replace(/^[^\w]/, ""), at: m.index + (/^[^\w]/.test(m[0]) ? 1 : 0) }); }
    }
    // Without a year or with two digits only next to a deadline word, because other numbers look the same.
    function noYear(m, d, word) { var mo = MONTHS[word.toLowerCase()]; if (word !== "may" && validDate(d, mo, 2028)) { add(m, d + " " + word, "Year not stated", "~" + d + "-" + mo, true); } }
    all(new RegExp("\\b(\\d{1,2})(?:st|nd|rd|th|\\.)?\\s+(?:of\\s+)?(" + MONTH + ")\\b(?!\\.?,?\\s*\\d{4})", "gi"), text, function (m) { noYear(m, +m[1], m[2]); });
    all(new RegExp("\\b(" + MONTH + ")\\.?\\s+(\\d{1,2})(?:st|nd|rd|th)?\\b(?!,?\\s*\\d{4})", "gi"), text, function (m) { noYear(m, +m[2], m[1]); });
    all(/(?:^|[^\d\/.-])((\d{1,2})([-\/.])(\d{1,2})\3(\d{2}))(?![\d\/-]|\.\d)/g, text, function (m) {
      var x = +m[2], y = +m[4], yr = 2000 + +m[5], dm = validDate(x, y, yr), md = validDate(y, x, yr);
      if (dm && md && x !== y) { add(m, m[1], "Unclear: " + show(x, y, yr) + " or " + show(y, x, yr), "?" + m[1], true); } else if (dm || md) { add(m, dm ? show(x, y, yr) : show(y, x, yr), "Written as " + m[1], null, true); }
    });
    all(new RegExp("\\b(\\d{1,2})(?:st|nd|rd|th|\\.)?\\s+(?:of\\s+)?(" + MONTH + ")\\.?,?\\s+(\\d{4})\\b", "gi"), text, function (m) { var mo = MONTHS[m[2].toLowerCase()]; if (validDate(+m[1], mo, +m[3])) { add(m, show(+m[1], mo, +m[3])); } });
    all(new RegExp("\\b(" + MONTH + ")\\.?\\s+(\\d{1,2})(?:st|nd|rd|th)?,?\\s+(\\d{4})\\b", "gi"), text, function (m) { var mo = MONTHS[m[1].toLowerCase()]; if (validDate(+m[2], mo, +m[3])) { add(m, show(+m[2], mo, +m[3])); } });
    all(/(?:^|[^\d\/.-])((\d{4})-(\d{2})-(\d{2}))(?![\d\/-])/g, text, function (m) { if (validDate(+m[4], +m[3], +m[2])) { add(m, show(+m[4], +m[3], +m[2])); } });
    all(/(?:^|[^\d\/.-])((\d{1,2})([-\/.])(\d{1,2})\3(\d{4}))(?![\d\/-])/g, text, function (m) {
      var x = +m[2], y = +m[4], yr = +m[5], dm = validDate(x, y, yr), md = validDate(y, x, yr);
      if (dm && md && x !== y) { add(m, m[1], "Unclear: " + show(x, y, yr) + " or " + show(y, x, yr), "?" + m[1]); }
      else if (dm) { add(m, show(x, y, yr)); }
      else if (md) { add(m, show(y, x, yr), "Written as month first: " + m[1]); }
    });
    return out.sort(function (p, q) { return p.at - q.at; });
  }

  /* ---------- Fixed rules for the overview, after the EP&C work type tables ---------- */

  var SIGNOFF = /(?:^|[.!?])\s*(?:(?:kind|best|warm|with kind|with best)?\s*regards(?=\s*(?:[,.!-]|\n|$))|(?:kind|best|warm) regards|yours (?:sincerely|faithfully|truly)|sincerely|met vriendelijke groet\w*|vriendelijke groet\w*|mit freundlichen gr\S*|best wishes|met groet|groet(?:en|jes)?(?=\s*(?:[,.!]|\n|$))|alvast (?:hartelijk )?(?:bedankt|dank)(?=\s*(?:[,.!]|\n|$))|mvg)\b/im;
  // "For information" as the first words of an email, after an optional greeting.
  var FYI = /^\s*(?:(?:hi|hello|hoi|hallo|dag|beste|dear|goedemorgen|goedemiddag)\b[^\n]{0,40}\n\s*)?(ter info(?:rmatie)?|ter kennisgeving|t\.?k\.?n\.?|f\.?y\.?i\.?|for (?:your )?info(?:rmation)?(?: only)?|zur (?:info(?:rmation)?|kenntnis(?:nahme)?))(?![a-z])/i;
  /** The text above a signature, also when there is no closing line such as "Kind regards". A sentence that mentions an address or phone number is no signature. */
  function message(text) {
    var lines = core(text).split("\n"), i, k;
    for (i = 0; i < lines.length; i++) {
      var rest = lines[i].replace(/[\w.+-]+@[\w.-]+\.\w+|(?:https?:\/\/|www\.)\S+|(?:\+|\b0)\d[\d ()-]{7,}/g, " ");
      if (!(rest !== lines[i] && (rest.match(/[a-z]{2,}/gi) || []).length <= 3) && !/^\s*(?:disclaimer\s*$|p\.?o\.? box\b)/i.test(lines[i])) { continue; }
      for (k = Math.max(0, i - 8); k < i; k++) { if (/^\s*[A-Z\u00c0-\u00de][A-Z\u00c0-\u00de'.-]+(?: [A-Z\u00c0-\u00de'.-]+){1,4}\s*$/.test(lines[k])) { break; } }
      return lines.slice(0, k).join("\n");
    }
    return lines.join("\n");
  }
  // Sentences that never ask for work, and polite openings that can be followed by a real request.
  var NO_ASK = /do not hesitate|don.t hesitate|(?:any|further) questions?|feel free|intended recipient|notify the sender|delete (?:this|the) (?:e-?mail|message)|before printing|contact (?:us|me) (?:if|should)|please accept|aarzel niet|\bals (?:er|je|u|jullie)\b.{0,60}\b(?:onduidelijk|vragen|vraag)\b|unsubscribe|as you requested|zoals (?:u|je) vroeg|\b(?:ik|wij|we)\b(?! vernemen| ontvangen| horen)[^.]{0,30}\bgraag\b/i;
  var OPENING = /\b(?:please|kindly)\s+(?:see|refer to|find)\b(?! out)/gi;
  var ASK = /\b(?:please|kindly|could you|can you|would you|(?:let|send|provide|give) (?:us|me) (?:know|have|your|with|the|a)|instruct you|(?:you are|u wordt) (?:kindly )?(?:requested|asked|verzocht)|we (?:kindly )?(?:request|ask) (?:that )?you|verzoeken? (?:ik|wij|we|u|je)|advise us|inform us|await(?:ing)? your|we need your|we require your|your instructions (?:are|by)|graag|aub|svp|gelieve|laat (?:het )?(?:ons|mij|me) weten|(?:kun|kunt|wil|wilt) (?:je|jij|u|jullie)|in afwachting van uw|houd ons op de hoogte|bitte|teilen sie uns|wir erwarten ihre)\b/i;
  var STATED = /\b(?:please|kindly) (?:be (?:advised|informed)|note)\b/i; // Tells something, asks nothing.
  var NO_ACTION = /\bno (?:further )?action (?:is )?(?:required|needed)\b|\bfor (?:your )?information(?: only)?\b|\bautomated notice\b|\bgeen actie (?:is )?(?:vereist|nodig)\b|\bter (?:info|informatie|kennisgeving)\b|\bfyi\b|\bnur zur information\b|\bkeine (?:weitere )?ma(?:\u00df|ss)nahme/i;
  var DECIDE = /instructions?\b|instructies|\bproceed\b|\badvise\b|\bwhether\b|\bdecision\b|\bapprov\w+|\?\s*$/i;
  var REPORTED = /\b(?:has|have) (?:now |already )?been (?:duly |successfully |timely )?(?:filed|submitted|lodged|paid|recorded|entered)\b|\bwe (?:have |confirm (?:that )?we have )?(?:duly |today |successfully )?(?:filed|submitted|lodged)\b|\bfiling report\b|\b(?:is|zijn|hebben|hebben wij|heb ik)\b[^.\n]{0,60}\bingediend\b|\beingereicht\b/i;
  var RECEIPT = /\b(?:we|i) (?:hereby )?(?:acknowledge|confirm)(?: with thanks)? (?:the )?(?:safe )?receipt\b|\b(?:wij|ik) bevestig(?:en)? (?:hierbij )?(?:de )?(?:goede )?ontvangst\b|\bhierbij bevestig\w* (?:wij|ik)\b|\bsafely received\b/i;
  var OFFICES = ["epo.org", "wipo.int", "uspto.gov", "rvo.nl", "boip.int", "jpo.go.jp", "kipo.go.kr", "cnipa.gov.cn", "dpma.de", "euipo.europa.eu"];
  var FIRM = /\b(?:LLP|law firm|law office|attorneys at law|patent attorneys|patent and trademark attorneys|IP firm|rechtsanw\S+|patentanw\S+|advogados|abogados|octrooigemachtigden)\b/i;
  var ACTS = [["filing", /\b(?:file|filing|refile|submit|lodge|indien\w*|einreich\w*)\b/i], ["validation", /\bvalidate\b|\bvalideer\w*|\bvalideren\b|\bvalidier\w*|\bvalidations? (?:in|of the (?:european )?patent|deadline|instructions?)\b|\b(?:national|patent) validations?\b/i], ["payment or status", /\b(?:pay|payment|fees?|annuity|renewal|betaal\w*|betalen|abandon\w*|withdraw\w*|lapse|intrekk\w*)\b/i], ["your instructions", /\b(?:your|further) instructions?\b|\binstruct us\b|\b(?:uw|je|jullie) instructies\b|\bhow (?:to|should we|you (?:wish|want|would like)(?: us)? to) proceed\b|\badvise (?:us|how|whether)\b/i], ["confirmation of receipt", /\b(?:confirm|acknowledge|bevestig\w*)\b[^.\n]{0,30}\b(?:receipt|ontvangst)\b/i]];

  function domain(address) { return String(address || "").toLowerCase().split("@")[1] || ""; }
  function under(d, list) { return list.some(function (x) { return d === x || d.slice(-x.length - 1) === "." + x; }); }
  function core(text) { var m = SIGNOFF.exec(text); return m && m.index > 0 ? text.slice(0, m.index + (/^[.!?]/.test(m[0]) ? 1 : 0)) : text; }
  function findAsks(text) {
    // Line breaks inside a paragraph are layout, an empty line ends a sentence.
    return message(text).split(/\n\s*\n|\n(?=\s*(?:[-\u2022*]|\d+[.)])\s)|(?<=[.!?])(?<![A-Z]\.[A-Z]\.)(?<!\b(?:No|Nr|Mr|Ms|Mrs|Dr|Art|Ref|Inc|Ltd)\.)\s+(?=[A-Z\u00c0-\u00dd])/).map(function (s) { return s.replace(/\s+/g, " ").trim(); }).filter(function (s) {
      return s.length > 8 && s.length < 600 && !NO_ASK.test(s) && (ASK.test(s.replace(OPENING, "")) || (/\?$/.test(s) && !/^https?:/.test(s)));
    }).filter(function (s, i, l) { return !(/:$/.test(s) && i < l.length - 1); }).slice(0, 8).map(function (s) { return { value: s, info: STATED.test(s), acts: STATED.test(s) ? ["for information"] : ACTS.filter(function (a) { return a[1].test(s); }).map(function (a) { return a[0]; }) }; });
  }

  /** The automatic mail that delivers a document of the patent office: label lines with their values. */
  function findPostItem(subject, text) {
    var office = (/\b(EPO|OCNL)[ -]poststuk\b/i.exec(text) || /^\s*(EPO|OCNL)[ -]poststuk\b/i.exec(subject) || [])[1]; if (!office) { return null; }
    var lines = text.split("\n"), fields = [], cur = null;
    lines.forEach(function (l) {
      var m = /^\s*(omschrijving|diary entry\s*\/\s*action|diary entry|actie[^:\n]{0,60})\s*(?::\s*(.*))?$/i.exec(l);
      if (m && (m[2] !== undefined || !/^actie\s+(?:is|van|voor|nodig)/i.test(l))) { cur = { label: m[1].trim(), value: (m[2] || "").trim(), gap: 0 }; fields.push(cur); }
      else if (cur && l.trim()) { if (SIGNOFF.test(l) || (cur.value && cur.gap)) { cur = null; } else { cur.value += (cur.value ? "; " : "") + l.trim(); } }
      else if (cur) { cur.gap = 1; }
    });
    fields = fields.filter(function (f) { return f.value; }); if (!fields.length) { return null; } // Without the label lines it is an ordinary email about such a letter.
    return { office: office.toUpperCase(), fields: fields, before: text.slice(0, Math.max(0, text.search(/\S[^\n]*\b(?:EPO|OCNL)[ -]poststuk\b/i))) };
  }

  /** The part of the email that really speaks: a colleague who only forwards something is skipped. */
  function speaker(mail, parts) {
    var home = domain(mail.me), from = domain((mail.from || {}).emailAddress), internal = !!home && from === home;
    var out = { text: parts.own, address: (mail.from || {}).emailAddress || "", internal: internal, forwarded: false, name: "" }, fyi = FYI.exec(parts.own), own = message(parts.own).replace(/\s+/g, " ").trim();
    out.fyi = fyi ? fyi[1] : "";
    if (!internal || !parts.earlier || own.length > 160 || findAsks(parts.own).length || !(fyi || /^\s*(?:\[[^\]]*\]\s*)*(?:fw|fwd|doorst|wg)\s*:/i.test(mail.subject || ""))) { return out; }
    var head = /^\s*(?:from|van|von|de)\s*:\s*(.*)$/im.exec(parts.earlier); if (!head) { return out; }
    var address = (/[\w.+-]+@[\w.-]+\w/.exec(head[1]) || [""])[0], rest = parts.earlier.slice(head.index + head[0].length).split("\n");
    while (rest.length && (!rest[0].trim() || /^\s*(?:to|aan|an|cc|sent|date|verzonden|datum|gesendet|subject|onderwerp|betreff|importance|attachments|bijlagen)\s*:/i.test(rest[0]))) { rest.shift(); }
    return { text: splitQuoted(rest.join("\n")).own, address: address, internal: !!address && domain(address) === home, forwarded: true, fyi: out.fyi, name: head[1].replace(/\s*[<\[(].*$/, "").trim() || address };
  }

  function overview(mail, sp, all, post, dates) {
    var asks = all.filter(function (x) { return !x.info; }), home = domain(mail.me), others = ((mail.to || []).length ? mail.to : mail.cc || []).map(function (x) { return domain(x.emailAddress); }).filter(Boolean);
    var d = domain(sp.address), r = {}, t = core(sp.text), m, decide = asks.some(function (x) { return DECIDE.test(x.value) && x.acts.join() !== "confirmation of receipt"; });
    if (!post && !sp.forwarded && /^(?:EPO|OCNL)[ -]?post\b/i.test((mail.from || {}).displayName || "")) { post = { office: /^\w+/.exec(mail.from.displayName)[0].toUpperCase() }; }
    if (post) { r.kind = "PTO communication"; r.category = PTO; r.why = "automatic delivery of an " + post.office + " document"; }
    else if (under(d, OFFICES)) { r.kind = "PTO communication"; r.category = PTO; r.why = "sent from " + d; }
    else if (sp.internal && !sp.forwarded && others.length && others.indexOf(home) < 0) { r.kind = "Outgoing email"; r.why = "sent from your own organisation to " + others.filter(function (x, i) { return others.indexOf(x) === i; }).slice(0, 3).join(", "); r.category = ""; }
    else if (sp.internal) { r.category = "Internal correspondence"; r.kind = asks.length ? "Internal instructions" : "Internal correspondence"; r.why = asks.length ? "a colleague asks something" : "sent by a colleague, no request found"; }
    else {
      var firm = FIRM.exec(sp.text);
      r.category = !d ? "" : firm ? AGENT : "";
      if (!decide && (m = REPORTED.exec(t))) { r.kind = "Filing report"; r.why = "the text says \u201c" + m[0].replace(/\s+/g, " ") + "\u201d"; }
      else if (!decide && (m = RECEIPT.exec(t))) { r.kind = "Confirmation"; r.why = "the text says \u201c" + m[0].replace(/\s+/g, " ") + "\u201d"; }
      else if (!d) { r.kind = "Not determined"; r.why = "no sender address available"; }
      else if (firm) { r.kind = "Agent correspondence"; r.why = "the text mentions \u201c" + firm[0] + "\u201d"; }
      else { r.kind = "Agent or client"; r.why = "external sender, the role is not stated"; }
    }
    if (sp.forwarded) { r.why += ", in the forwarded email"; r.forward = (sp.fyi ? "For information" : "Yes") + ", original from " + sp.name; }
    // A colleague who passes on or writes something "ter info" wants no action. An agent or office document keeps its own kind.
    if (sp.fyi && sp.internal && (sp.forwarded || !asks.length)) { r.kind = "Information only"; r.why = "a colleague " + (sp.forwarded ? "forwards" : "sends") + " this with \u201c" + sp.fyi + "\u201d"; }
    r.reply = sp.fyi && (sp.forwarded || !asks.length) ? (asks.length && !sp.internal ? "Check: sent with \u201c" : "No, sent with \u201c") + sp.fyi + "\u201d" + (asks.length ? ". The forwarded email does contain a request" : "") : asks.length ? "Yes, see the requests below" : (m = NO_ACTION.exec(t)) ? "No, the text says \u201c" + m[0] + "\u201d" : "No request found";
    // Urgency counts from the day of receipt and uses only dates that are stated next to a deadline word. The first date that has not passed wins.
    var base = mail.received || mail.created, best = null, day = base ? new Date(base) : null;
    if (day) {
      dates.forEach(function (x) {
        if (!x.near || x.earlier) { return; }
        var note = x.note || "", list = /^Unclear/.test(note) ? note.match(/\d\d-\d\d-\d{4}/g) : [x.value];
        if (x.key.charAt(0) === "~") { var q = x.key.slice(1).split("-"), y = day.getFullYear(); if (+q[1] < day.getMonth() + 1 || (+q[1] === day.getMonth() + 1 && +q[0] < day.getDate())) { y++; } list = [show(+q[0], +q[1], y)]; }
        list.forEach(function (v) {
          var q = v.split("-"), t = Date.UTC(+q[2], q[1] - 1, +q[0]), n = Math.round((t - Date.UTC(day.getFullYear(), day.getMonth(), day.getDate())) / 864e5), w = new Date(t).getUTCDay();
          if (!best || (n >= 0 && (best.days < 0 || n < best.days)) || (n < 0 && best.days < 0 && n > best.days)) { best = { days: n, date: v, shown: list.length > 1 ? list.join(" or ") : v, found: x, unclear: /^Unclear/.test(note) ? "day and month unclear" : /^Year/.test(note) ? "year not stated, next one assumed" : "", weekend: w === 6 ? "a Saturday" : w === 0 ? "a Sunday" : "", where: x.where }; }
        });
      });
    }
    if (best) { best.more = dates.filter(function (x) { return x.near && !x.earlier; }).length - 1; }
    r.deadline = best; r.urgency = !best ? "" : level(best.days);
    return r;
  }

  var LABELS = [["Applicant", "applicants?(?:\\(s\\))?|proprietors?|patentee|aanvragers?|octrooihouder|anmelder"], ["Inventor", "inventors?(?:\\(s\\))?|uitvinders?|erfinder"], ["Title", "title(?: of (?:the )?invention)?|titel"], ["Country", "country|land"], ["Application number", "(?:patent )?application (?:no|number|nr)\\.?|aanvra(?:ag|ge)?nummer|serial no\\.?"],
    ["Filing date", "filing date|date of filing|indieningsdatum|anmeldetag"], ["Priority", "priority(?: date| number| no\\.?| claimed)?|prioriteit(?:sdatum)?"], ["Publication date", "publication date|publicatiedatum"], ["Patent number", "patent (?:no|number|nr)\\.?|octrooinummer"], ["Grant date", "grant date|date of grant|verleningsdatum"], ["Client", "client(?: name)?|cli\u00ebnt"]];
  function findLabelled(text) {
    return LABELS.reduce(function (acc, l) {
      return acc.concat(all(new RegExp("^[ \\t\u2022*-]*(?:" + l[1] + ")[ \\t]*:[ \\t]*(\\S[^\\n]{1,140})$", "gim"), text, function (m) { var v = m[1].trim(); if (/_{4,}|\.{5,}/.test(v)) { return null; } return { value: v, key: l[0] + v.toUpperCase(), label: l[0], context: "" }; }).slice(0, 3));
    }, []);
  }
  /** Title and applicant in a table of a file, where no colon separates the label from the value. */
  function findTabled(text) {
    return all(/^[ \t]*(Title|Applicant|Titel|Aanvrager)[ \t]+([A-Z0-9\u00c0-\u00dd][^\n]{4,140}?)[ \t]*$/gm, text, function (m) {
      var v = m[2], title = /^Tit/.test(m[1]), label = title ? "Title" : "Applicant"; if (!/\s/.test(v) || (title ? v !== v.toUpperCase() : !/\b(?:AS|A\/S|B\.?V\.?|N\.?V\.?|Inc\.?|Ltd\.?|Limited|GmbH|AG|SE|S\.?A\.?|S\.?p\.?A\.?|LLC|Corp(?:oration|\.)?|AB|Oy|University|Universiteit|Holding|Company|Co\.)$/.test(v))) { return null; }
      return { value: v, key: label + v.toUpperCase(), label: label, context: "", table: true, raw: m[0].trim() };
    }).slice(0, 2);
  }
  function findPeriods(text) {
    return all(/\b(?:(?:within|period of|term of|time limit of|binnen|termijn van|innerhalb von|frist von)\s+(?:a (?:period|term) of\s+)?)((?:\d{1,3}|one|two|three|four|six|twelve|een|\u00e9\u00e9n|twee|drie|vier|zes|zwei|drei|vier|sechs)\s*(?:\(\w+\)\s*)?(?:calendar |working )?(?:days?|weeks?|months?|dagen|weken|maand(?:en)?|tagen?|wochen|monat(?:en)?))\b/gi, text, function (m) { return { value: m[1].replace(/\s+/g, " "), key: around(text, m), context: around(text, m) }; });
  }
  /** Publication numbers in a file that was read. Application numbers are left out. */
  function findPublications(text) {
    return all(/(?:\b(D\d{1,2})\s*[:=.)\-]?\s*)?\b(US|EP|WO|CN|JP|KR|DE|GB|FR|NL|CA|AU|TW)[\s-]?((?:19|20)\d{2}\s?[\/-]?\s?\d{5,8}|\d{2}\/\d{5}|\d{1,3}(?:[ ,.]\d{3}){2,3}|\d{6,9})(?:\s?([ABCUY]\d?))?(?![\d.]*\d)\b/g, text, function (m) {
      var n = m[3].replace(/\D/g, ""), c = m[2];
      if ((c === "EP" && n.length !== 7) || (c === "WO" && n.length < 7) || (c === "US" && n.length !== 11 && (n.length < 7 || n.length > 8)) || (!m[4] && !m[1] && c !== "EP" && c !== "WO" && c !== "US")) { return null; }
      return { value: c + n + (m[4] || ""), label: m[1] || "", context: around(text, m) };
    });
  }

  /** The language of a file, when that is not Dutch or English. By script, or by counting small words. Empty when unclear. */
  var SMALL = { "": /\b(?:the|and|of|for|with|you|your|this|please|is|het|een|van|voor|niet|met|wij|uw|deze|de)\b/gi, German: /\b(?:der|die|das|und|ist|nicht|mit|f\u00fcr|wird|von|den|dem|eine[rnms]?|zu)\b/gi, French: /\b(?:le|la|les|des|et|est|une|pour|dans|vous|votre|sur|du|par|au)\b/gi, Spanish: /\b(?:el|los|las|una|para|por|del|con|que|se|su|al|y|es)\b/gi, Italian: /\b(?:il|gli|una|per|della|del|che|con|di|si|sono|la|nel|e)\b/gi, Portuguese: /\b(?:os|as|uma|para|por|do|da|dos|com|que|n\u00e3o|ao|e|em)\b/gi, Polish: /(?:^|\s)(?:nie|jest|oraz|dla|przez|na|do|si\u0119|kt\u00f3ry|od|po|w|z|i)(?=\s)/gi };
  function foreignLanguage(text) {
    var t = String(text).slice(0, 20000), letters = (t.match(/\p{L}/gu) || []).length; if (letters < 20) { return ""; }
    function part(x) { return (t.match(x) || []).length / letters; }
    if (part(/[\u3040-\u30ff]/g) > 0.05) { return "Japanese"; } if (part(/[\uac00-\ud7af]/g) > 0.1) { return "Korean"; } if (part(/[\u3400-\u9fff]/g) > 0.1) { return "Chinese"; } if (part(/[\u0400-\u04ff]/g) > 0.3) { return "Cyrillic script"; } if (part(/[\u0600-\u06ff]/g) > 0.3) { return "Arabic script"; } if (part(/[^\u0000-\u024f\u1e00-\u1eff]/g) > 0.3) { return "another script"; }
    var best = "", most = (t.match(SMALL[""]) || []).length * 1.2; Object.keys(SMALL).forEach(function (k) { var n = k ? (t.match(SMALL[k]) || []).length : 0; if (n >= 5 && n > most) { most = n; best = k; } }); return best;
  }
  /** Counts small words. Only used for the language of the acknowledgement when the answer of the AI does not name one. */
  function isDutch(t) { function n(x) { return (t.match(x) || []).length; } return n(/\b(?:de|het|een|en|van|voor|niet|met|wij|uw|deze|bijgaand|graag|geachte|beste|groet|bijgevoegd|is er|aan)\b/gi) > n(/\b(?:the|a|and|of|for|not|with|we|you|your|this|please|dear|regards|enclosed|attached|to)\b/gi); }

  /** Sentences with their place. A sentence ends at a point, but not after a number or a short form such as No. or Ref. */
  function sentences(text) {
    var stop = /(?<!(?<!\d{3})\d|\b(?:No|Nr|Nos|Mr|Mrs|Ms|Dr|Ref|Art|Appl|Ser|Pat|incl|ca|e\.g|i\.e|p|pp|U\.S|S))[.](?=\s|$)|[!?;](?=\s|$)|[\u3002\uff01\uff1f]|\n(?![a-z(])/g, from = 0, out = [], m;
    do { m = stop.exec(text); out.push({ at: from, text: text.slice(from, m ? m.index : text.length) }); from = m ? m.index + m[0].length : 0; } while (m); return out;
  }

  /* Data that someone probably has to enter in the case system: something has happened, or a reference must be used. Only sentences that say so. */
  var USE_REF = /\b(?:quote|use|note|refer to|record|update|mention|vermeld\w*|gebruik\w*|noteer\w*)\b[^.\n]{0,50}\b(?:our|onze|unser\w*)\s+(?:new\s+|nieuwe\s+)?(?:ref\w*|docket|file|kenmerk)|\b(?:our|onze)\s+(?:new\s+|nieuwe\s+)?(?:ref\w*|docket|file|kenmerk)(?:\s+(?:no\.?|number|nummer))?\s+(?:for this (?:case|matter|application)\s+)?(?:is|will be|has changed|wordt|has been)\b/i;
  var EVENTS = [
    // [what, pattern, field for a date, field for a number]
    ["response filed", /\b(?:response|reply|amendments?|request|opposition|appeal|declaration|assignment|translations?|documents?|observations)\b[^.\n]{0,60}\b(?:was|were|been|have|has)\b[^.\n]{0,30}\b(?:filed|submitted|lodged|recorded)\b/i, "Response filed", ""],
    ["national phase filed", /\b(?:national|regional)\s+(?:phase|stage)\b[^.\n]{0,90}\b(?:filed|entered|lodged)\b|\b(?:filed|entered)\b[^.\n]{0,40}\b(?:national|regional)\s+(?:phase|stage)\b|\bnationale fase\b[^.\n]{0,90}\bingediend\b/i, "National phase filed", "Application number"],
    ["application filed", /\b(?:was|were|been|have|has)\b[^.\n]{0,60}\b(?:filed|lodged)\b|\bfiled\s+(?:on|under|with)\b|\b(?:is|zijn|werd|hebben|heeft)\b[^.\n]{0,80}\bingediend\b|\bwurde\b[^.\n]{0,80}\beingereicht\b/i, "Filing date", "Application number"],
    ["number given", /\b(?:application|serial|filing)\s+(?:number|no\.?)\b[^.\n]{0,40}\b(?:is|was|been)\b[^.\n]{0,20}(?:\bassigned|\ballotted|\baccorded|\d)|\b(?:assigned|allotted|accorded)\b[^.\n]{0,40}\bnumber\b/i, "", "Application number"],
    ["granted", /\b(?:was|were|been|is)\s+granted\b|\bgranted\s+(?:on|under)\b|\b(?:is|werd)\b[^.\n]{0,40}\bverleend\b/i, "Grant date", "Patent number"],
    ["published", /\b(?:application|patent)\b[^.\n]{0,40}\b(?:was|been)\s+published\b|\bgepubliceerd\b/i, "Publication date", "Publication number"],
    ["fee paid", /\b(?:annuit\w+|renewal|maintenance|fees?|jaartaks|taksen?)\b[^.\n]{0,80}\b(?:been|was|were|is|zijn)\s+(?:duly\s+)?(?:paid|betaald)\b/i, "Fee paid", ""]];
  // Not yet done, or only possible.
  var LATER = /\b(?:please|kindly|will|shall|would|could|can|must|should|need|intend|plan|if|unless|until|once|due|no later than|to be filed|not (?:yet )?(?:been )?filed|graag|zal|zullen|moet|moeten|indien|wilt|uiterlijk|nog niet)\b/i;
  var REF_VALUE = /\b(?:our|onze|unser\w*)\s+(?:new\s+|nieuwe\s+)?(?:ref\w*|docket|file|kenmerk)[.:]?(?:\s*(?:no\.?|number|nummer|as|is|will be|has changed to|wordt|:))*\s*((?=\S*\d)[A-Z0-9][\w.\/-]{2,40}(?:\s+[A-Z0-9]{2,4}\b)?)/i;
  function findEntries(sources, refs) {
    var out = [];
    function add(field, value, why, src, at, raw) {
      var old = out.filter(function (x) { return x.field === field && bare(x.value) === bare(value); })[0]; if (old) { var name = src.from && src.from.name; if (name && old.src !== src && old.also.indexOf(name) < 0) { old.also.push(name); } return; }
      out.push({ field: field, value: value, why: why, src: src, at: at, raw: raw, also: [] });
    }
    sources.forEach(function (src) {
      sentences(src.text).forEach(function (one) {
        var t = one.text; if (t.length > 700) { return; }
        if (USE_REF.test(t)) { var f = REF_VALUE.exec(t), v = f && f[1].replace(/\s+[a-z]\w*$/, "").replace(/[.\/-]+$/, ""); if (v && !new RegExp("^" + OWN + "(?!\\d)").test(v)) { add("Their reference", v, "asked to use it", src, one.at + f.index + f[0].length - f[1].length, v); } else if (refs[0]) { add("Their reference", refs[0].value, "asked to use it", refs[0].src, refs[0].at, refs[0].raw); } }
        var plain = t.replace(/\b(?:please|kindly)\s+(?=find|note|be |see)/gi, ""); if (LATER.test(plain)) { return; }
        var hit = EVENTS.filter(function (e) { return e[1].test(plain); })[0]; if (!hit) { return; }
        if (hit[2]) { findDates(t).slice(0, 1).forEach(function (d) { add(hit[2], d.value, hit[0], src, one.at + d.at, d.raw); }); }
        if (hit[3]) { findNumbers(t).filter(function (n) { return !n.warn && !(hit[0] === "national phase filed" && (/PCT/.test(n.label) || /^WO/.test(n.value))); }).slice(0, 2).forEach(function (n) { add(/PCT/.test(n.label) || /^WO/.test(n.value) ? "PCT number" : hit[3], n.value, hit[0], src, one.at + n.at, n.raw); }); }
      });
      // A receipt or report of filing has its data in lines with a label.
      if (src.file && /\b(?:filing receipt|acknowledge?ment (?:of )?receipt|filing (?:report|certificate|particulars)|notification of (?:the )?(?:application|filing))\b/i.test(src.text.slice(0, 3000))) {
        findLabelled(src.text).filter(function (x) { return x.label === "Filing date"; }).slice(0, 1).forEach(function (x) { var d = findDates(x.value)[0]; if (d) { add("Filing date", d.value, "in a filing document", src, x.at, x.raw); } });
        findNumbers(src.text.slice(0, 3000)).filter(function (n) { return !n.warn && /application/.test(n.label) && !/PCT/.test(n.label); }).slice(0, 1).forEach(function (n) { add("Application number", n.value, "in a filing document", src, n.at, n.raw); });
      }
    });
    return clash(out).slice(0, 12);
  }
  /** Different dates for the same thing in different sources need a look. A filing receipt does not say that it is about a national phase. */
  function clash(list) {
    function kind(x) { return !x.ai && x.field === "National phase filed" ? "Filing date" : x.field; }
    list.forEach(function (x) { x.clash = /date|filed|paid/i.test(x.field) && list.some(function (y) { return kind(y) === kind(x) && bare(y.value) !== bare(x.value) && (y.source || y.src) !== (x.source || x.src); }); }); return list;
  }

  var ACK = /\b(?:acknowledg\w*|confirm\w*)\b[^.\n]{0,40}\breceipt\b|\breceipt\b[^.\n]{0,25}\b(?:acknowledg|confirm)|\bbevestig\w*\b[^.\n]{0,40}\bontvangst\b|\bontvangst\b[^.\n]{0,40}\bbevestig|\bontvangstbevestiging\b|best\u00e4tig\w*[^.\n]{0,40}\b(?:empfang|erhalt)|\b(?:empfang|erhalt)\b[^.\n]{0,40}best\u00e4tig|accuser? r\u00e9ception|acusar? recibo/i;
  /** Does the sender ask to acknowledge receipt? "We acknowledge receipt" and "filing receipt" do not count. */
  function asksReceipt(text) {
    var part = /[^.!?\n]+(?:\n(?=[a-z])[^.!?\n]+)*/g, m;
    while ((m = part.exec(text))) { var t = m[0]; if (ACK.test(t) && !RECEIPT.test(t) && !/\b(?:filing|official|electronic|payment|acknowledge?ment)\s+receipt\b/i.test(t) && (ASK.test(t) || /\b(?:appreciate|look forward|must|required?|need|merci|veuillez|por favor)\b/i.test(t) || /^\s*(?:[-*\u2022]\s*)?(?:confirm|acknowledge|bevestig)/i.test(t))) { return { at: m.index + t.length - t.trimStart().length, raw: t.trim() }; } }
    return null;
  }

  function analyse(mail) {
    var body = tidyBody(mail.body || ""), parts = splitQuoted(body), sp = speaker(mail, parts), post = sp.forwarded ? null : findPostItem(mail.subject || "", parts.own);
    var spoken = [{ where: "subject", text: (mail.subject || "").replace(/_/g, " ") }, { where: "message", text: parts.own, base: 0 }].concat(sp.forwarded ? [{ where: "forwarded email", text: sp.text, base: Math.max(0, body.indexOf(sp.text, parts.own.length)) }] : []);
    var src = spoken.concat([{ where: "attachment name", text: mail.attachments.map(function (a) { return a.name; }).join("\n").replace(/_/g, " ") }]);
    var files = (mail.texts || []).map(function (t) { return { where: "in " + t.name, text: t.text, file: true, from: t }; }), last = [{ where: "earlier email", text: parts.earlier, base: parts.own.length, earlier: true }], everything = src.concat(files, last);
    var dates = collect(spoken.concat(files, last), findDates).filter(function (d) { return !d.file || d.near; }); // Files are full of bibliographic dates. Only the ones next to a deadline word are useful.
    dates.sort(function (a, b) { return (b.near ? 1 : 0) - (a.near ? 1 : 0); });
    var asks = findAsks(post ? post.before : sp.text), ownRefs = collect(everything, findOwnRefs), otherRefs = collect(everything, findOtherRefs), voice = spoken[spoken.length - 1];
    // Whole sentences and label values: find them back in the text, where line breaks may differ.
    function locate(text) { var w = text.split(/[\s;]+/).filter(Boolean).map(function (t) { return t.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"); }).join("[\\s;]+"), m = w && w.length < 5000 ? new RegExp(w).exec(voice.text) : null; return m ? { src: voice, at: m.index, raw: m[0] } : null; }
    asks.forEach(function (x) { Object.assign(x, locate(x.value)); }); if (post) { post.fields.forEach(function (f) { f.hit = locate(f.value); }); }
    // A file about another case than the email is worth a look.
    var view = overview(mail, sp, asks, post, dates);
    if (/^No\b/.test(view.reply) && view.category !== PTO && (mail.texts || []).some(function (t) { return findAsks(t.text).some(function (x) { return !x.info; }); })) { view.reply = "Not in the email, but an attachment contains a request"; }
    var receipt = null; if (view.kind !== "Outgoing email") { [voice].concat(files.filter(function (f) { return !official(f.text); })).some(function (x) { var h = asksReceipt(x.file ? x.text : message(x.text)); if (h) { receipt = { src: x, at: h.at, raw: h.raw, value: h.raw }; } return !!h; }); }
    var named = ownRefs.some(function (r) { return !r.file && !r.earlier; }); ownRefs.forEach(function (r) { r.warn = named && r.file ? "not named in the email" : ""; });
    return { ownRefs: ownRefs, otherRefs: otherRefs, numbers: collect(everything, findNumbers).filter(function (n) { return !n.file || /^(?:PCT|EP|US|National) application$/.test(n.label); }),
      dates: dates, topics: collect(src, findTopics), asks: asks, forwarded: sp.forwarded, post: post, facts: collect(spoken.concat(files), findLabelled).concat(collect(files, findTabled)).filter(function (x, i, l) { return !x.table || !l.some(function (y) { return !y.table && y.label === x.label; }); }), periods: collect(spoken.concat(files), findPeriods).slice(0, 12),
      publications: collect(files, findPublications).slice(0, 60), entries: view.kind === "Outgoing email" || post ? [] : findEntries([voice].concat(files), otherRefs.filter(function (x) { return !x.earlier && !x.file; })), receipt: receipt, dutch: isDutch(sp.text.length > 40 ? sp.text : body), overview: view, body: body, locate: locate, missing: !!mail.bodyError };
  }

  /* ---------- Copilot: one simple prompt to copy, about the email itself and not its attachments ---------- */

  var PROMPT = ["Vat de e-mail die nu open is kort samen in het Nederlands. Gebruik alleen de e-mail zelf, niet de bijlagen.", "",
    "Antwoord met deze regels. Laat een regel weg als de e-mail er niets over zegt.",
    "Samenvatting: 1 of 2 zinnen",
    "Afzender: Cli\u00ebnt, Agent, Collega of de octrooi-instantie",
    "Gevraagd: korte punten, wie vraagt wat",
    "Termijn: dd-mm-jjjj, wie moet wat doen",
    "Referenties en nummers: precies zoals in de e-mail",
    "Let op: alleen bij tegenstrijdigheden of iets dat onduidelijk is", "",
    "Beschrijf alleen wat er staat. Geef geen advies en reken geen termijnen uit."].join("\n");

  function bare(t) { return String(t).normalize("NFKC").toUpperCase().split(/\s+/).map(function (w) { return w.replace(/[^\p{L}\p{M}\p{N}]/gu, ""); }).join(" "); }

  /* ---------- ZIP contents, read locally from the file index ---------- */

  function listZip(b) {
    var v = new DataView(b.buffer, b.byteOffset, b.byteLength), e = -1, i;
    for (i = b.length - 22; i >= Math.max(0, b.length - 65557); i--) { if (v.getUint32(i, true) === 0x06054b50) { e = i; break; } }
    if (e < 0) { throw new Error("This is not a readable ZIP file."); }
    var n = v.getUint16(e + 10, true), p = v.getUint32(e + 16, true), out = [];
    if (p === 0xffffffff) { throw new Error("This ZIP format is too large to list."); }
    for (i = 0; i < n && p + 46 <= b.length; i++) {
      if (v.getUint32(p, true) !== 0x02014b50) { break; }
      var flags = v.getUint16(p + 8, true), len = v.getUint16(p + 28, true), name = new TextDecoder(flags & 0x800 ? "utf-8" : "windows-1252").decode(b.subarray(p + 46, p + 46 + len));
      if (!/\/$/.test(name)) { out.push({ name: name, size: v.getUint32(p + 24, true), locked: (flags & 1) === 1, method: v.getUint16(p + 10, true), packed: v.getUint32(p + 20, true), at: v.getUint32(p + 42, true) }); }
      p += 46 + len + v.getUint16(p + 30, true) + v.getUint16(p + 32, true);
    }
    return out;
  }

  /** Unpacks one file from a ZIP in memory. Stops when it grows larger than the limit. */
  async function unzip(b, f) {
    var v = new DataView(b.buffer, b.byteOffset, b.byteLength); if (f.locked) { throw new Error("password protected"); }
    if (f.at + 30 > b.length || v.getUint32(f.at, true) !== 0x04034b50) { throw new Error("damaged ZIP"); }
    var from = f.at + 30 + v.getUint16(f.at + 26, true) + v.getUint16(f.at + 28, true), data = b.subarray(from, from + f.packed);
    if (f.method === 0) { return data.slice(); }
    if (f.method !== 8 || typeof DecompressionStream !== "function") { throw new Error("this ZIP format cannot be unpacked here"); }
    var reader = new Blob([data]).stream().pipeThrough(new DecompressionStream("deflate-raw")).getReader(), chunks = [], total = 0;
    for (;;) { var r = await reader.read(); if (r.done) { break; } total += r.value.length; if (total > MAX_ZIP) { reader.cancel(); throw new Error("larger than 25 MB"); } chunks.push(r.value); }
    var out = new Uint8Array(total), p = 0; chunks.forEach(function (c) { out.set(c, p); p += c.length; }); return out;
  }

  /* ---------- Reading attachments, in this panel only ---------- */

  var pdfReader = null;
  /** Opens a PDF in memory. A copy goes to the reader, because the reader keeps what it gets. */
  var charTables = null;
  async function openPdf(bytes) {
    var here = new URL("pdf/", document.baseURI).href, lib;
    if (!pdfReader) { pdfReader = import("./pdf/pdf.min.mjs").then(function (l) { l.GlobalWorkerOptions.workerSrc = here + "pdf.worker.min.mjs"; return l; }); pdfReader.catch(function () { pdfReader = null; }); }
    try { lib = await pdfReader; } catch (e) { throw new Error("the PDF reader could not be loaded"); }
    // Chinese, Japanese and Korean files can need tables that say which character a code stands for. All tables are in one file, fetched when needed.
    function Tables() {}
    Tables.prototype.fetch = async function (x) {
      if (x.kind !== "cMapUrl") { var f = await fetch(here + x.filename); if (!f.ok) { throw new Error(x.filename); } return new Uint8Array(await f.arrayBuffer()); }
      if (!charTables) { charTables = fetch(here + "cmaps.json").then(function (q) { if (!q.ok) { throw new Error("cmaps.json"); } return q.json(); }); charTables.catch(function () { charTables = null; }); }
      var t = (await charTables)[x.filename.replace(/(?:\.bcmap)?$/, ".bcmap")]; if (!t) { throw new Error(x.filename); } return Uint8Array.from(atob(t), function (c) { return c.charCodeAt(0); });
    };
    var task = lib.getDocument({ data: bytes.slice(), wasmUrl: here, cMapUrl: here, cMapPacked: true, BinaryDataFactory: Tables });
    try { return { doc: await task.promise, close: function () { task.destroy(); } }; } catch (e) { task.destroy(); throw new Error(e && e.name === "PasswordException" ? "password protected" : "not a readable PDF"); }
  }
  async function pageItems(doc, n) { return (await (await doc.getPage(n)).getTextContent()).items.map(function (x) { return { text: (x.str || "") + (x.hasEOL ? "\n" : ""), len: (x.str || "").length, t: x.transform, w: x.width, h: x.height }; }); }
  /* Pages without text are scans. They are read on this computer with Tesseract, so the page image goes nowhere. */
  var MAX_SCAN = 15;
  /** An EP&C reference has a fixed form, so a letter O that OCR saw between its digits is a zero. Nothing else is repaired. */
  function scanWord(t) { return t.replace(/^(\W*P)([\dOoIl]{5})([A-Z]{2})([\dOoIl]{2})(?![A-Za-z\d])/, function (m, p, a, c, b) { function n(x) { return x.replace(/[Oo]/g, "0").replace(/[Il]/g, "1"); } return /\d{2}/.test(a) ? p + n(a) + c + n(b) : m; }); }
  /* Two readers that stay ready, or one on a computer with few processors. They take one page at a time, and the email in view goes first. */
  var readers = (navigator.hardwareConcurrency || 2) >= 4 ? [null, null] : [null], taken = [], turns = [];
  function scanWorker(n) {
    if (!readers[n]) {
      var here = new URL("ocr/", document.baseURI).href;
      readers[n] = import("./ocr/tesseract.esm.min.js").then(function (lib) { return (lib.default || lib).createWorker("eng", 1, { workerPath: here + "worker.min.js", corePath: here + "tesseract-core-simd-lstm.wasm.js", langPath: here.replace(/\/$/, ""), workerBlobURL: false, gzip: true, cacheMethod: "none", errorHandler: function () {} }); });
      readers[n].catch(function () { readers[n] = null; });
    }
    return readers[n];
  }
  function takeTurn(owner, work) { return new Promise(function (ok, no) { turns.push({ owner: owner, work: work, ok: ok, no: no }); nextTurn(); }); }
  async function nextTurn() {
    var n = readers.findIndex(function (x, k) { return !taken[k]; }); if (n < 0 || !turns.length) { return; } taken[n] = true;
    var i = turns.findIndex(function (t) { return t.owner && t.owner === current; }), t = turns.splice(Math.max(i, 0), 1)[0];
    try { t.ok(await t.work(n)); } catch (e) { t.no(e); } taken[n] = false; nextTurn();
  }
  /** job: {tell, alive, owner, scans}. Pages that were read before come from scans. */
  async function scanPages(doc, pages, job, id) {
    var out = job.scans[id] = job.scans[id] || {}, todo = pages.filter(function (n) { return !out[n]; }), ready = pages.length - todo.length;
    function count() { job.tell("Reading scan, page " + Math.min(ready + 1, pages.length) + " of " + pages.length); }
    if (todo.length) { count(); }
    await Promise.all(todo.map(function (page) {
      return takeTurn(job.owner, async function (n) {
        if (!job.alive()) { return; }
        var worker = await scanWorker(n), pg = await doc.getPage(page), one = pg.getViewport({ scale: 1 }), view = pg.getViewport({ scale: Math.min(4, 2200 / Math.max(one.width, one.height)) * 1.15 }), canvas = el("canvas", { width: Math.floor(view.width), height: Math.floor(view.height) });
        await pg.render({ canvas: canvas, viewport: view }).promise;
        var words = [], got = (await worker.recognize(canvas, {}, { blocks: true, text: false })).data;
        (got.blocks || []).forEach(function (b) { b.paragraphs.forEach(function (q) { q.lines.forEach(function (l) {
          var good = l.words.filter(function (w) { return w.confidence > 20 && w.text.trim(); });
          good.forEach(function (w, n) { words.push({ text: scanWord(w.text) + (n < good.length - 1 ? " " : "\n"), len: w.text.length, sure: Math.round(w.confidence), box: [w.bbox.x0 / canvas.width, w.bbox.y0 / canvas.height, w.bbox.x1 / canvas.width, w.bbox.y1 / canvas.height] }); });
        }); if (words.length) { words[words.length - 1].text += "\n"; } }); });
        canvas.width = canvas.height = 0; out[page] = words; ready++; if (ready < pages.length) { count(); }
      });
    }));
    return out;
  }
  async function pdfText(name, bytes, job) {
    var pdf = await openPdf(bytes), total = pdf.doc.numPages, n = Math.min(total, MAX_PAGES), pages = [], empty = [], scan = null, why = "", read = 0;
    try {
      for (var i = 1; i <= n; i++) { pages[i] = (await pageItems(pdf.doc, i)).map(function (x) { return x.text; }).join(""); if (pages[i].replace(/\s/g, "").length < 25) { empty.push(i); } }
      // One empty page in a letter is no scan. Half of the pages is.
      if (empty.length * 2 >= n) {
        try { scan = await scanPages(pdf.doc, empty.slice(0, MAX_SCAN), job, name + "|" + bytes.length); } catch (e) { why = "scan, text recognition did not start"; }
        Object.keys(scan || {}).forEach(function (k) { read++; pages[k] = scan[k].map(function (w) { return w.text; }).join(""); });
      }
    } finally { pdf.close(); }
    // The reader for scans knows English letters. Other scripts give nonsense with low scores.
    var sure = []; Object.keys(scan || {}).forEach(function (k) { scan[k].forEach(function (w) { sure.push(w.sure === undefined ? 90 : w.sure); }); }); sure.sort(function (x, y) { return x - y; });
    var vague = sure.length > 0 && sure[Math.floor(sure.length / 2)] < 60;
    return { vague: vague, text: pages.slice(1).map(function (t) { return t + "\f\n"; }).join(""), scan: scan, why: why, note: scan ? "scan, " + read + " of " + total + " pages read with OCR" : total > n ? "first " + n + " of " + total + " pages" : total + (total === 1 ? " page" : " pages") };
  }
  async function wordText(bytes) {
    var f = listZip(bytes).filter(function (x) { return x.name === "word/document.xml"; })[0]; if (!f) { throw new Error("not a readable Word file"); }
    var xml = new DOMParser().parseFromString(new TextDecoder().decode(await unzip(bytes, f)), "application/xml"), out = "";
    Array.prototype.forEach.call(xml.getElementsByTagName("*"), function (n) { if (n.localName === "p") { out += "\n"; } else if (n.localName === "t") { out += n.textContent; } else if (n.localName === "tab") { out += " "; } });
    return { text: out, note: "Word" };
  }
  /** Reads one file, or every PDF and Word file in a ZIP. Returns [{name, text, note} or {name, error}]. */
  async function readFile(name, bytes, room, job) {
    job = job || { tell: function () {}, alive: function () { return true; }, owner: null, scans: {} };
    if (/\.zip$/i.test(name)) {
      var out = [], index = listZip(bytes), list = index.filter(function (f) { return /\.(pdf|docx)$/i.test(f.name); }), rest = index.filter(function (f) { return list.indexOf(f) < 0; });
      for (var i = 0; i < list.length; i++) {
        var inner = list[i].name; if (out.length >= room) { out.push({ name: name, error: (list.length - i) + " more file(s), limit reached" }); break; }
        try { skipped(inner); out = out.concat(await readFile(inner, await unzip(bytes, list[i]), 1, job)); } catch (e) { out.push({ name: inner, error: e.message }); }
      }
      if (rest.length) { out.push({ name: name, error: "also inside, other file types: " + rest.slice(0, 20).map(function (f) { return f.name; }).join(", ") + (rest.length > 20 ? " and " + (rest.length - 20) + " more" : "") }); }
      return out.length ? out : [{ name: name, error: "empty ZIP" }];
    }
    var r = await (/\.pdf$/i.test(name) ? pdfText(name, bytes, job) : wordText(bytes)), text = r.text.replace(/[\r\u00a0]/g, " ").slice(0, MAX_TEXT); // Same length, so that a position in the text stays a position in the file.
    if (r.vague) { return [{ name: name.split("/").pop(), error: "scan, not readable with OCR, perhaps another language", bytes: bytes }]; }
    if (text.replace(/\s/g, "").length < 40) { return [{ name: name.split("/").pop(), error: r.scan ? "scan, no text found with OCR" : "no readable text, probably a scan" + (r.why ? ", OCR did not start" : ""), bytes: bytes }]; }
    return [{ name: name.split("/").pop(), text: text, note: r.note, bytes: bytes, scan: r.scan || null, language: foreignLanguage(text) }];
  }
  // Claims, descriptions, drawings and cited publications hold nothing that this panel looks for.
  function skipped(name) { var k = fileKind(name.split("/").pop()); if (k && /^(?:Text|Drawings|Literature)$/.test(k.category)) { throw new Error(k.type.toLowerCase() + ", skipped"); } }
  function routineFile(name) { var k = fileKind(name.split("/").pop()); return !!k && /^(?:Text|Drawings|Literature)$/.test(k.category); }
  function readable(a) { return !a.inline && a.type === "file" && /\.(pdf|docx|zip)$/i.test(a.name); }

  /* ---------- What is kept on this computer: answers of checks and the text of scans, for 7 days ---------- */

  var KEEP_DAYS = 7, Saved = (function () {
    var db = null;
    function open() {
      if (!db) {
        db = new Promise(function (ok, no) {
          var q = indexedDB.open("epc-mail-info", 1); q.onupgradeneeded = function () { q.result.createObjectStore("checks", { keyPath: "key" }); }; q.onerror = q.onblocked = function () { no(q.error || new Error("blocked")); };
          q.onsuccess = function () { ok(q.result); };
        }).then(function (d) {
          var old = Date.now() - KEEP_DAYS * 864e5, c = d.transaction("checks", "readwrite").objectStore("checks").openCursor(); c.onsuccess = function () { if (c.result) { if (!(c.result.value.at > old)) { c.result.delete(); } c.result.continue(); } }; return d;
        });
      }
      return db;
    }
    // Without storage the panel works as usual, but forgets.
    async function run(mode, work) { try { var d = await open(); return await new Promise(function (ok, no) { var t = d.transaction("checks", mode), q = work(t.objectStore("checks")); t.oncomplete = function () { ok(q.result); }; t.onerror = t.onabort = function () { no(t.error); }; }); } catch (e) { return null; } }
    return {
      get: async function (key) { var x = key && await run("readonly", function (s) { return s.get(key); }); return x && x.at > Date.now() - KEEP_DAYS * 864e5 ? x : null; },
      put: function (x) { return x.key ? run("readwrite", function (s) { return s.put(x); }) : null; },
      clear: function () { return run("readwrite", function (s) { return s.clear(); }); }
    };
  })();

  /* ---------- One case per email. Work goes on when the user looks at another email. ---------- */

  var cases = new Map(), current = null, MAX_CASES = 8;
  function kindOf(name) { return (/\.([a-z0-9]{1,5})$/i.exec(name) || ["", "file"])[1].toLowerCase(); }
  function tellCase(c, text) { c.status = text; if (current === c && c.show) { c.show(text); } }
  function saveCase(c) { if (!c.forgotten) { Saved.put({ key: c.key, at: Date.now(), claude: c.mail.claude || null, scans: c.scans }); } }
  function refresh(c) { if (current !== c) { return; } if (viewer || app.querySelector(".claude input")) { c.dirty = true; return; } render(c); }
  /** Gets the files from Outlook. That only works while the email is in view, so it stops when the user leaves and goes on when he comes back. */
  async function loadFiles(c, list) {
    for (var i = 0; i < list.length; i++) {
      var a = list[i]; if (c.got[a.id]) { continue; } if (current !== c) { return false; }
      tellCase(c, "Reading attachments");
      try {
        skipped(a.name); if (a.size > MAX_ZIP) { throw new Error("larger than 25 MB"); }
        var gone = new Promise(function (ok, no) { c.leave = function () { no(new Error("left")); }; });
        var began = Date.now(); try { c.got[a.id] = { bytes: await Promise.race([content(c.item, a), gone]) }; log("attachment " + (i + 1) + " (" + kindOf(a.name) + ") received in " + (Date.now() - began) + " ms"); } catch (e) { log("attachment " + (i + 1) + " (" + kindOf(a.name) + ") not received: " + (current !== c ? "other email selected" : e.message)); if (current !== c) { return false; } c.failed = true; throw e; }
      } catch (e) { c.got[a.id] = { error: e.message }; }
    }
    return true;
  }
  async function readFiles(c, list) {
    var out = [], job = { owner: c, scans: c.scans, alive: function () { return !c.dropped; }, tell: function (t) { tellCase(c, t); } }, before = JSON.stringify(Object.keys(c.scans));
    for (var i = 0; i < list.length; i++) {
      var a = list[i], g = c.got[a.id];
      try {
        if (g.error) { throw new Error(g.error); } if (out.length >= MAX_FILES) { throw new Error("limit of " + MAX_FILES + " files reached"); }
        var got = await readFile(a.name, g.bytes, MAX_FILES - out.length, job); got.forEach(function (x) { x.id = a.id; }); out = out.concat(got);
      } catch (e) { out.push({ name: a.name, id: a.id, error: e.message }); }
    }
    log("attachments read: " + out.map(outcome).join(", ")); c.mail.read = out; c.mail.texts = out.filter(function (x) { return !x.error; }); c.got = {}; c.read = true; if (JSON.stringify(Object.keys(c.scans)) !== before) { saveCase(c); }
  }
  function outcome(x) { return kindOf(x.name) + " " + (x.error ? (/skipped$/.test(x.error) ? "skipped" : /^also inside|more file/.test(x.error) ? "other files inside" : x.error) : x.text.length + " characters" + (x.scan ? ", " + x.note : "") + (x.language ? ", " + x.language : "")); }
  async function checkCase(c) {
    var mail = c.mail, a = analyse(mail), list = claims(a), msg = buildContent(mail, a, list), from = Date.now();
    tellCase(c, "AI is checking");
    log("check started: " + JSON.stringify(msg.content).length + " characters, " + msg.sent.length + " attachments, " + msg.cut.length + " cut");
    var answer = await askClaude(msg.content);
    log("check answered in " + Math.round((Date.now() - from) / 1000) + " s: " + answer.items.length + " items, " + answer.evidence.length + " quotes, " + answer.foreign.length + " other language, " + (answer.entry ? answer.entry.length + " to enter" : "no data entry part"));
    mail.claude = { answer: answer, list: list, left: msg.left, cut: msg.cut, part: msg.cut.concat(mail.read.map(function (f) { return f.name; }).filter(function (n) { return msg.sent.indexOf(n) < 0; })), sent: msg.sent, time: Math.round((Date.now() - from) / 1000), at: Date.now() };
    c.forgotten = false; saveCase(c);
  }
  async function work(c) {
    if (c.working) { return; } c.working = true; c.since = Date.now();
    try {
      if (!c.read) {
        // Who only clicks through a list of emails does not start anything.
        if (!c.asked && !c.mail.claude) { await new Promise(function (go) { setTimeout(go, 500); }); }
        var list = c.mail.attachments.filter(readable);
        do { if (current !== c) { return; } } while (!(await loadFiles(c, list)));
        c.loaded = true; await readFiles(c, list); if (!c.asked) { c.status = ""; refresh(c); }
      }
      while (c.asked && !c.dropped) { c.since = c.since || Date.now(); c.mail.claudeError = ""; try { await checkCase(c); } catch (e) { c.mail.claudeError = String(e.message || e); log("check failed after " + Math.round((Date.now() - c.since) / 1000) + " s: " + c.mail.claudeError); } c.asked = false; c.status = ""; refresh(c); }
    } catch (e) { log("ERROR while reading: " + (e.message || e)); c.read = true; c.asked = false; c.status = ""; c.mail.claudeError = "Something went wrong while reading this email."; refresh(c); }
    finally { c.working = false; c.status = ""; }
  }

  /* ---------- Outlook access ---------- */

  function call(start, ms) {
    return new Promise(function (resolve, reject) {
      var t = setTimeout(function () { reject(new Error("Outlook did not answer in time.")); }, ms || 20000);
      try { start(function (r) { clearTimeout(t); if (r && r.status === "succeeded") { resolve(r.value); } else { reject(new Error((r && r.error && r.error.message) || "Outlook returned an error.")); } }); } catch (e) { clearTimeout(t); reject(e); }
    });
  }
  function supports(v) { try { return Office.context.requirements.isSetSupported("Mailbox", v); } catch (e) { return false; } }
  function orNull(p) { return p.catch(function () { return null; }); }

  async function content(item, att) {
    var c = await call(function (cb) { item.getAttachmentContentAsync(att.id, cb); }, 60000); if (c.format !== "base64") { throw new Error("Outlook does not supply this as a file"); }
    var bin = atob(c.content), bytes = new Uint8Array(bin.length); for (var i = 0; i < bin.length; i++) { bytes[i] = bin.charCodeAt(i); } return bytes;
  }

  /** Formatted text first, plain text second, and the same again after a short wait. */
  async function readBody(item) {
    var mine = seq, error = "", waits = [0, 600, 1800];
    for (var i = 0; i < waits.length && mine === seq; i++) {
      if (waits[i]) { await new Promise(function (go) { setTimeout(go, waits[i]); }); if (mine !== seq) { break; } }
      try { var text = htmlToText(await call(function (cb) { item.body.getAsync("html", cb); }) || ""); if (text) { return { text: text }; } } catch (e) { error = e.message; }
      try { return { text: await call(function (cb) { item.body.getAsync("text", cb); }) || "" }; } catch (e) { error = e.message; }
    }
    return { error: error || "Outlook did not supply the text." };
  }

  async function readMail(item) {
    var box = Office.context.mailbox;
    // One call after the other: the installed Outlook can fail with "internal error" when it is still busy with the email.
    var r = [await readBody(item), supports("1.8") ? await orNull(call(function (cb) { item.getAllInternetHeadersAsync(cb); }, 8000)) : null];
    var m = /^Received:([\s\S]*?)(?=\r?\n[^\s])/im.exec(String(r[1] || "") + "\nX"), received = m ? new Date(m[1].replace(/\s+/g, " ").split(";").pop().trim()) : null;
    return {
      me: (box.userProfile && box.userProfile.emailAddress) || "", texts: [], read: [], subject: item.subject, from: item.from || {}, to: item.to || [], cc: item.cc || [], body: r[0].text || "", bodyError: r[0].error || "",
      received: received && !isNaN(received) ? received : null, created: item.dateTimeCreated || null,
      attachments: (item.attachments || []).map(function (a) { return { id: a.id, name: a.name || "(no name)", size: a.size, inline: a.isInline === true, type: String(a.attachmentType) }; })
    };
  }

  /* ---------- Screen ---------- */

  function el(tag, props) {
    var n = document.createElement(tag); Object.keys(props || {}).forEach(function (k) { if (k in n) { n[k] = props[k]; } else { n.setAttribute(k, props[k]); } });
    for (var i = 2; i < arguments.length; i++) { if (arguments[i]) { n.append(arguments[i]); } } return n;
  }
  async function copy(text, btn) {
    var ok = false, old = btn.textContent;
    try { await navigator.clipboard.writeText(text); ok = true; } catch (e) {
      var t = el("textarea", { value: text }); t.style.cssText = "position:fixed;opacity:0"; document.body.append(t); t.select(); try { ok = document.execCommand("copy"); } catch (x) { ok = false; } t.remove(); btn.focus();
    }
    btn.textContent = ok ? "Copied" : "Not copied"; btn.classList.toggle("done", ok);
    setTimeout(function () { btn.textContent = old; btn.classList.remove("done"); }, 1300);
  }
  function badge(value) { var b = el("button", { type: "button", className: "badge", textContent: "P", title: "Copy " + value, "aria-label": "Copy " + value }); b.onclick = function () { copy(value, b); }; return b; }
  function tag(text, cls) { return el("span", { className: "tag " + (cls || ""), textContent: text }); }
  function section(title, rows, into) { if (rows.length) { var ul = el("ul"); rows.forEach(function (r) { ul.append(r); }); (into || app).append(el("section", {}, el("h2", { textContent: title }), ul)); } }
  function size(n) { return typeof n !== "number" ? "" : n < 1024 ? n + " B" : n < 1048576 ? Math.round(n / 1024) + " KB" : (n / 1048576).toFixed(1) + " MB"; }
  function when(d) { return d ? show(d.getDate(), d.getMonth() + 1, d.getFullYear()) + " " + pad(d.getHours()) + ":" + pad(d.getMinutes()) : ""; }
  function person(p) { return p.displayName && p.displayName !== p.emailAddress ? p.displayName + " <" + p.emailAddress + ">" : p.emailAddress || ""; }
  function registerLinks(x) {
    if (!x || !x.links || !x.links.length) { return null; }
    var s = el("span", { className: "links" }); x.links.forEach(function (l) { s.append(el("a", { href: l.url, target: "_blank", rel: "noreferrer noopener", textContent: l.name, title: "Open " + x.value + " in the browser. Only finds published cases." })); }); return s;
  }
  function found(x, open) { return el("li", {}, valueNode(x.value, open), /^(?:Unclear|Year)/.test(x.note || "") ? null : badge(x.value), x.near ? tag("near \u201c" + x.near + "\u201d", "near") : null, x.label ? tag(x.label) : null, x.note || x.warn ? tag(x.note || x.warn, "warn") : null, tag(x.where), registerLinks(x), x.context && x.where !== "subject" && x.context !== x.value ? el("span", { className: "context", textContent: x.context }) : null); }

  /* ---------- Check with AI, through a flow of the user ---------- */

  var KEY = "epc-mail-info-flow", flow = "", MAX_SEND = 60000, WAIT = 125000; // The task accepts 65,536 characters, including the callback address that the flow adds.
  /** Only an address of Power Automate is accepted, so that an email can never go to another website by mistake. */
  function flowAddress(text) { try { var u = new URL(String(text).trim()); return u.protocol === "https:" && !u.username && /\.(?:api\.powerplatform\.com|logic\.azure\.com)$/.test(u.hostname) ? u.href : ""; } catch (e) { return ""; } }

  // Remembered on this computer only, until the user removes it. Never in the code: this website is public.
  function remember(address) { flow = address; try { if (address) { localStorage.setItem(KEY, address); } else { localStorage.removeItem(KEY); } return localStorage.getItem(KEY) === (address || null); } catch (e) { return false; } }
  try { flow = flow || flowAddress(localStorage.getItem(KEY) || ""); } catch (e) { /* Without storage the address is kept until the panel closes. */ }

  /** What the panel found, numbered, so that Claude can answer per item. */
  function claims(a) {
    var out = [], o = a.overview;
    function put(field, x, value) { if (x && !x.earlier && out.length < 60) { out.push({ id: String(out.length + 1), field: field, value: value || x.value, found_in: x.where || "" }); } }
    a.ownRefs.forEach(function (x) { put("EP&C ref.", x); }); a.otherRefs.forEach(function (x) { put("Their ref.", x); }); a.numbers.forEach(function (x) { put("Number", x); });
    a.facts.forEach(function (x) { var f = { "Application number": "Number", "Patent number": "Number" }[x.label] || x.label; if (/^(?:Number|Title|Applicant|Inventor|Filing date|Priority|Grant date)$/.test(f) && !out.some(function (c) { return c.field === f && c.value === x.value; })) { put(f, x); } });
    if (o.deadline) { put("Deadline", o.deadline.found, o.deadline.shown.replace(" or ", " of ")); }
    return out;
  }
  /** Length as it is sent: a line break or a quotation mark takes two characters. */
  function sentLength(t) { return JSON.stringify(t).length; }
  function fit(t, max) { while (sentLength(t) > max) { t = t.slice(0, Math.floor(t.length * Math.min(0.98, max / sentLength(t)))).replace(/[\uD800-\uDBFF]$/, ""); } return t; }

  /** The message for Claude, text only: email, text of attachments, found data. The instruction itself is in the scheduled task. Returns {content, sent, left, cut}. */
  function buildContent(mail, a, list) {
    var head = "EMAIL\nSubject: " + mail.subject + "\nFrom: " + person(mail.from) + "\nTo: " + fit((mail.to || []).map(person).join("; "), 1000) + "\nReceived: " + when(mail.received || mail.created) + "\n\n", data = "DATA FOUND BY THE PROGRAM\n" + JSON.stringify(list);
    var left = [], cut = [], files = mail.read.filter(function (f) { if (!f.text) { left.push(f.name + ": " + f.error); } return f.text; }).map(function (f) { return { name: f.name, scan: !!f.scan, language: f.language || "", text: f.text.replace(/[ \t]+/g, " ").replace(/\s*[\n\f]\s*/g, "\n").trim() }; });
    mail.attachments.forEach(function (x) { if (!x.inline && !readable(x)) { left.push(x.name + ": this file type is not read"); } });
    // The email goes first. The attachments share the rest: small ones go whole, long ones are cut.
    var room = MAX_SEND - 3000 - sentLength(head) - sentLength(data), need = files.reduce(function (n, f) { return n + sentLength(f.text) + sentLength(f.name) + 350; }, 0), body = fit(a.body, Math.max(room - need, Math.floor(room * 0.6))); if (body !== a.body) { cut.push("email"); } room -= sentLength(body);
    files.slice().sort(function (x, y) { return sentLength(x.text) - sentLength(y.text); }).forEach(function (f, i) {
      var share = Math.floor(room / (files.length - i)) - 350 - sentLength(f.name), t = share < 400 ? "" : fit(f.text, share);
      if (!t) { f.text = ""; left.push(f.name + ": no room left"); return; }
      if (t !== f.text) { cut.push(f.name); } f.text = t; room -= sentLength(t) + sentLength(f.name) + 350;
    });
    files = files.filter(function (f) { return f.text; });
    var content = [{ type: "text", text: head + body }].concat(files.map(function (f) { return { type: "text", text: "ATTACHMENT: " + f.name + (f.scan ? "\nThis is a scan, read with OCR. Single characters can be wrong. Quote it as it stands here." : "") + (f.language ? "\nNot in Dutch or English, according to the program: " + f.language + "." : "") + "\n\n" + f.text }; }));
    content.push({ type: "text", text: (left.length ? "Attachments that you do not get: " + fit(left.join("; "), 1500) + "\n\n" : "") + (cut.length ? "Only the first part is included of: " + fit(cut.join("; "), 1000) + "\n\n" : "") + data });
    return { content: content, sent: files.map(function (f) { return f.name; }), left: left, cut: cut };
  }

  /** Sends the message. As plain text, because a browser first asks permission for JSON and a flow does not answer that question. */
  async function askClaude(content) {
    var stop = new AbortController(), timer = setTimeout(function () { stop.abort(); }, WAIT), r, text, d;
    try { r = await fetch(flow, { method: "POST", headers: { "Content-Type": "text/plain;charset=UTF-8" }, body: JSON.stringify({ action: "CHECK_EMAIL", content: content }), signal: stop.signal, credentials: "omit", referrerPolicy: "no-referrer", redirect: "error" }); text = await r.text(); }
    catch (e) { throw new Error(stop.signal.aborted ? "No answer within two minutes. Look at the run in Power Automate." : "The flow could not be reached, or its answer was blocked. Check the address and the header Access-Control-Allow-Origin in the Response action."); }
    finally { clearTimeout(timer); }
    try { d = JSON.parse(text); } catch (e) { throw new Error(text ? "The flow gave no readable answer (status " + r.status + "). Look at the run in Power Automate." : "The flow gave an empty answer (status " + r.status + "). The AI probably did not answer in time. Look at the run in Power Automate."); }
    var why = d && d.error && (typeof d.error === "string" ? d.error : d.error.message || "unknown reason");
    if (why === "No answer from the routine") { throw new Error("The AI did not answer in time, or could not deliver the answer. Look at the last run of the scheduled task."); }
    if (why || !r.ok) { throw new Error("The flow reported an error (status " + r.status + ")" + (why ? ": " + String(why).slice(0, 300) : ".")); }
    try { return cleanAnswer(d); } catch (e) { throw new Error("The answer of the AI does not have the agreed form."); }
  }
  // The words of the EP&C mail assessment skill: the role of the sender, never a name, and the kind of work.
  var ROLE = /^(?:Client|Agent|Colleague|EPO(?: \((?:ISA|IPEA)\))?|OCNL|USPTO|WIPO|[A-Z]{2} patent authority)$/;
  var TYPES = { "Instructions": "instructies", "Request": "verzoek", "Filing report": "indieningsrapport", "Confirmation": "bevestiging", "Office communication": "offici\u00eble mededeling", "Correspondence": "correspondentie", "Information only": "ter informatie" };
  /** Takes over only the agreed fields, as text. */
  function cleanAnswer(d) {
    function t(v) { return typeof v === "string" ? v.trim().slice(0, 2000) : ""; } if (!d || !Array.isArray(d.items)) { throw new Error("form"); }
    return { language: /^(?:nl|en|other)$/.test(t(d.language)) ? t(d.language) : "", role: ROLE.test(t(d.role)) ? t(d.role) : "", type: TYPES[t(d.type)] ? t(d.type) : "", samenvatting: t(d.samenvatting), document: t(d.document), gevraagd: t(d.gevraagd), let_op: t(d.let_op), evidence: (Array.isArray(d.evidence) ? d.evidence : []).slice(0, 40).map(function (x) { x = x || {}; return { of: t(x["for"]).toLowerCase(), quote: t(x.quote), source: t(x.source) }; }).filter(function (x) { return x.of && x.quote; }), entry: Array.isArray(d.entry) ? d.entry.slice(0, 20).map(function (x) { x = x || {}; return { field: t(x.field).slice(0, 40), value: t(x.value), why: t(x.why), quote: t(x.quote), source: t(x.source) }; }).filter(function (x) { return x.field && x.value; }) : null, foreign: Array.isArray(d.foreign) ? d.foreign.slice(0, 20).map(function (x) { x = x || {}; return { source: t(x.source), language: t(x.language).slice(0, 40), relevant: t(x.relevant), quote: t(x.quote) }; }).filter(function (x) { return x.source; }) : [], unread: Array.isArray(d.unread) ? d.unread.map(t).filter(Boolean) : [],
      items: d.items.slice(0, 200).map(function (x) { return { id: t(x.id), field: t(x.field), verdict: t(x.verdict), value: t(x.value), quote: t(x.quote), source: t(x.source), reason: t(x.reason) }; }).filter(function (x) { return x.value && /^(?:confirmed|corrected|not_supported|added)$/.test(x.verdict); }) };
  }

  /** Looks up a quote. Returns {state: found or missing, open}. Claude's own word is never enough. */
  function lookUp(quote, source, mail, a) {
    function tight(t) { return bare(t).replace(/ /g, ""); }
    var key = tight(quote), head = "Subject: " + (mail.subject || "") + "\nFrom: " + person(mail.from || {}) + "\n\n", texts = [{ name: "email", text: head + a.body }].concat(mail.read.filter(function (f) { return f.text; }).map(function (f) { return { name: f.name, text: f.text, file: f }; }));
    if (key.length < (/[\u3040-\u30ff\u3400-\u9fff\uac00-\ud7af]/.test(key) ? 2 : 4)) { return { state: "missing" }; }
    texts.sort(function (x, y) { return (y.name === source ? 1 : 0) - (x.name === source ? 1 : 0); });
    for (var i = 0; i < texts.length; i++) {
      var x = texts[i]; if (tight(x.text).indexOf(key) < 0) { continue; }
      // Line breaks and spaces may differ between the file and the quote.
      var parts = quote.split(/\s+/).filter(Boolean).map(function (w) { return w.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"); }), m = new RegExp(parts.join("\\s+")).exec(x.text) || new RegExp(Array.from(quote.replace(/\s/g, "")).map(function (w) { return w.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"); }).join("\\s*"), "u").exec(x.text);
      return { state: "found", where: x.name, scan: !!(x.file && x.file.scan), open: (function (x, at, n) { return function () { if (x.file) { showFile(x.file, at, n); } else { showText("Email", x.text, at, n); } }; })(x, m ? m.index : 0, m ? m[0].length : 0) };
    }
    return { state: "missing" };
  }
  /** Is the value itself in the quote? Dates and patent numbers may be written in another form. */
  var MONTHS_ABROAD = ["janvier|enero|gennaio|janeiro|stycznia", "f\u00e9vrier|febrero|febbraio|fevereiro|lutego", "mars|marzo|mar\u00e7o|marca", "avril|abril|aprile|kwietnia", "mai|mayo|maggio|maio|maja", "juin|junio|giugno|junho|czerwca", "juillet|julio|luglio|julho|lipca", "ao\u00fbt|agosto|sierpnia", "septembre|septiembre|settembre|setembro|wrze\u015bnia", "octobre|octubre|ottobre|outubro|pa\u017adziernika", "novembre|noviembre|novembro|listopada", "d\u00e9cembre|diciembre|dicembre|dezembro|grudnia"];
  function datesAbroad(t) {
    var out = [], m, a = /(\d{4})\s*[\u5e74\ub144]\s*(\d{1,2})\s*[\u6708\uc6d4]\s*(\d{1,2})\s*[\u65e5\uc77c]/g; t = t.normalize("NFKC"); while ((m = a.exec(t))) { out.push(show(+m[3], +m[2], +m[1])); }
    MONTHS_ABROAD.forEach(function (w, i) { var b = new RegExp("(\\d{1,2})(?:er|\\u00ba|\\.)?\\s+(?:de\\s+)?(?:" + w + ")\\s+(?:de(?:l)?\\s+)?(\\d{4})", "gi"); while ((m = b.exec(t))) { out.push(show(+m[1], i + 1, +m[2])); } }); return out;
  }
  function inQuote(value, quote) {
    if (bare(quote).replace(/ /g, "").indexOf(bare(value).replace(/ /g, "")) >= 0) { return true; }
    function dates(t) { var o = {}; findDates(t).forEach(function (d) { var m = /^Unclear: (.*) or (.*)$/.exec(d.note || ""); (m ? [m[1], m[2]] : [d.value]).forEach(function (v) { o[v] = true; }); }); datesAbroad(t).forEach(function (v) { o[v] = true; }); return o; }
    var have = dates(quote), want = value.match(/\d\d-\d\d-\d{4}/g); if (want) { return want.every(function (v) { return have[v]; }); }
    var n = Numbers.find(value)[0]; return !!n && Numbers.find(quote).some(function (q) { return q.std.replace(/ ?[ABC]\d?$/, "") === n.std.replace(/ ?[ABC]\d?$/, ""); });
  }
  /** The same value in another form, such as March 4, 2024 and 04-03-2024. */
  function sameValue(value, old) {
    if (bare(value).replace(/ /g, "") === bare(old).replace(/ /g, "")) { return true; }
    var d = findDates(old), n = Numbers.find(value), o = Numbers.find(old);
    if (d.length === 1 && !d[0].note && d[0].raw === old.trim()) { return d[0].value === value; }
    return n.length === 1 && o.length === 1 && n[0].std === o[0].std;
  }
  /** Was this only found in files, or in a cut email, that Claude did not get completely? */
  function notSent(where, part) {
    var rest = where.replace(/, p\. \d+/g, ""); part.forEach(function (n) { rest = rest.split("in " + n).join(""); }); if (part.indexOf("email") >= 0) { rest = rest.replace(/forwarded email|earlier email|message/g, ""); }
    return rest !== where && !/[a-z]/i.test(rest.replace(/\band\b/g, ""));
  }
  /** Joins Claude's items with the panel's own list and with the local check of every quote. */
  function review(answer, list, mail, a, part) {
    var seen = {}, rows = [];
    answer.items.forEach(function (x) {
      var own = list.filter(function (c) { return c.id === x.id; })[0] || (x.verdict === "added" && list.filter(function (c) { return c.field === x.field && !seen[c.id] && !answer.items.some(function (y) { return y.id === c.id; }) && sameValue(x.value, c.value); })[0]), id = own && own.id, r = { field: own ? own.field : x.field, old: own ? own.value : "", value: x.value, verdict: own ? (x.verdict === "added" ? "confirmed" : x.verdict) : "added", quote: x.quote, reason: x.reason, proof: null, warn: "" };
      if (own) { if (seen[id]) { return; } seen[id] = true;
        // Claude's word is not enough: a changed value is a correction, another way of writing is not.
        if (r.verdict !== "not_supported") { r.verdict = sameValue(x.value, own.value) ? "confirmed" : "corrected"; } }
      // Claude cannot judge data from a part that it did not get.
      if (own && r.verdict === "not_supported" && notSent(own.found_in, part)) { r.verdict = "skipped"; r.reason = ""; r.value = own.value; r.warn = "from a part that was not sent"; rows.push(r); return; }
      // "Not supported" means that there is nothing to quote.
      if (r.verdict !== "not_supported") {
        r.proof = lookUp(x.quote, x.source, mail, a);
        r.warn = r.proof.state === "missing" ? "quote not found" : !inQuote(x.value, x.quote) ? "value is not in the quote" : "";
      }
      rows.push(r);
    });
    list.forEach(function (c) { if (!seen[c.id]) { rows.push({ field: c.field, old: c.value, value: c.value, verdict: "skipped", quote: "", reason: "", proof: null, warn: "not checked by AI" }); } });
    return rows;
  }
  /** "a; b" as separate points. Nothing asked gives an empty list. */
  function points(text) { return text.split(/\s*;\s*|\s*\n\s*/).map(function (x) { return x.replace(/^[-\u2022]\s*/, "").replace(/\.$/, "").trim(); }).map(function (x) { return x.charAt(0).toUpperCase() + x.slice(1); }).filter(function (x) { return x && !/^niets$/i.test(x); }); }
  function claudeText(a, answer, rows) {
    var use = rows.filter(function (r) { return r.verdict !== "not_supported" && r.verdict !== "skipped"; }), ask = points(answer.gevraagd), out = [];
    var DUTCH = { "EP&C ref.": "EP&C-ref.", "Their ref.": "Ref. afzender", Number: "Nummer", Title: "Titel", Applicant: "Aanvrager", Inventor: "Uitvinder", "Filing date": "Indieningsdatum", Priority: "Prioriteit", "Grant date": "Verleningsdatum", Costs: "Kosten" }, role = { Client: "Cli\u00ebnt", Colleague: "Collega" }[answer.role] || answer.role.replace(/^([A-Z]{2}) patent authority$/, "octrooi-instantie $1");
    function mark(r) { return r.warn ? " [controleren]" : r.proof && r.proof.scan ? " [uit scan]" : ""; }
    if (answer.samenvatting) { out.push("Samenvatting: " + answer.samenvatting); }
    if (role) { out.push("Afzender: " + role + (answer.type ? ", " + TYPES[answer.type] : "")); } if (answer.document) { out.push("Document: " + answer.document); }
    if (ask.length) { out.push("Gevraagd:"); ask.forEach(function (x) { out.push("- " + x); }); }
    use.filter(function (r) { return r.field === "Deadline"; }).forEach(function (r) { out.push("Termijn: " + r.value + (r.reason ? ", " + r.reason : "") + mark(r)); });
    Object.keys(DUTCH).forEach(function (f) { var l = use.filter(function (r) { return r.field === f; }); if (l.length) { out.push(DUTCH[f] + ": " + l.map(function (r) { return r.value + mark(r); }).join(", ")); } });
    (answer.foreign || []).filter(function (x) { return x.relevant; }).forEach(function (x) { out.push("Anderstalige bijlage " + x.source + (x.language ? " (" + x.language + ")" : "") + ": " + x.relevant); });
    if ((answer.entry || []).length) { out.push("Invoer:"); answer.entry.forEach(function (x) { out.push("- " + x.field + ": " + x.value + (x.why ? ", " + x.why : "")); }); }
    if (answer.let_op) { out.push("Let op: " + answer.let_op); } return out.join("\n");
  }

  /** The info box after the check: what the panel found and what Claude confirmed, corrected or added, in one list. Same rows as glanceRows, with {open, links, tags, old, list} as last part. */
  function mergedRows(mail, a) {
    var c = mail.claude, ans = c.answer, base = glanceRows(a), all = review(ans, c.list, mail, a, c.part), rows = [], aside = [], kind = base.filter(function (r) { return r[0] === "Kind"; })[0], AI = ["AI", "ai", "From AI"];
    /** The marks behind a sentence of Claude: one button for each quote that was found, a red mark for a quote that was not. */
    function marks(of) {
      var list = ans.evidence.filter(function (x) { return x.of === of; }).slice(0, 4).map(function (x) { return lookUp(x.quote, x.source, mail, a); }), good = list.filter(function (x) { return x.state === "found"; });
      var out = good.length ? good.map(function (x, i) { return ["AI" + (good.length > 1 ? " " + (i + 1) : ""), "ai", "From AI. Click to see the source", x.open]; }) : [AI]; if (list.length > good.length) { out.push(["quote not found", "bad"]); } return out;
    }
    var known = a.ownRefs.concat(a.otherRefs, a.numbers, a.facts), ORDER = ["Deadline", "EP&C ref.", "Their ref.", "Number", "Title", "Applicant", "Inventor", "Filing date", "Priority", "Grant date", "Costs"];
    if (ans.samenvatting) { rows.push(["Summary", "", ans.samenvatting, "", false, null, false, { tags: marks("samenvatting") }]); }
    rows.push(ans.role ? ["Kind", ans.role + (ans.type ? ", " + ans.type.toLowerCase() : ""), a.overview.forward ? "forwarded by a colleague" : "", "", false, null, false, { tags: marks("role") }] : kind);
    if (ans.document) { rows.push(["Document", "", ans.document, "", false, null, false, { tags: marks("document") }]); }
    var ask = points(ans.gevraagd); rows.push(["Requested", "", ask.length ? "" : "nothing", "", false, null, false, { tags: ask.length ? [] : [AI], list: ask.map(function (x, i) { return { text: x, tags: marks("gevraagd " + (i + 1)) }; }) }]);
    // Attachments in another language: what is in them, and a warning when the AI passed over one.
    var other = (ans.foreign || []).filter(function (x) { return mail.read.some(function (f) { return f.name === x.source; }); }).map(function (x) {
      var hit = x.relevant && x.quote ? lookUp(x.quote, x.source, mail, a) : null, tags = !x.relevant ? [AI] : hit && hit.state === "found" ? [["AI", "ai", "From AI. Click to see the source", hit.open]] : [AI].concat(hit ? [["quote not found", "bad"]] : []);
      return { text: x.source + (x.language ? " (" + x.language + ")" : "") + ": " + (x.relevant || "niets relevants gevonden"), tags: tags };
    });
    mail.read.forEach(function (f) { if (f.language && !(ans.foreign || []).some(function (x) { return x.source === f.name; })) { other.push({ text: f.name + " (" + f.language + ")", tags: [["not assessed", "warn", "The AI did not say what is in this attachment"]] }); } });
    if (other.length) { rows.push(["Other language", "", "", "", false, null, false, { tags: [], list: other }]); }
    all.forEach(function (r) { if (ORDER.indexOf(r.field) < 0) { ORDER.push(r.field); } });
    ORDER.forEach(function (f) {
      var n = 0, d = a.overview.deadline;
      all.filter(function (r) { return r.field === f; }).forEach(function (r) {
        var x = f === "Deadline" ? (r.old && d ? d.found : null) : known.filter(function (k) { return r.old && k.value === r.old; })[0], own = r.verdict === "confirmed" || r.verdict === "skipped", e = { tags: [], open: own && x ? sourceOf(x, mail, a) : r.proof && r.proof.open }, why = "";
        if (r.verdict === "not_supported") { if (x) { x.top = true; } aside.push({ value: r.value, field: f, reason: r.reason, open: x && sourceOf(x, mail, a) }); return; }
        // Extra data that only confirms the panel stays under "More from this email".
        if (own && !r.warn && x && !x.top && f !== "Deadline") { return; } if (r.verdict === "skipped" && x && !x.top && f !== "Deadline") { return; }
        if (x) { x.top = true; }
        if (r.verdict === "confirmed") { e.tags.push(["\u2713", "ok", "Confirmed by AI"]); } else if (r.verdict !== "skipped") { e.tags.push(e.open ? ["AI", "ai", "From AI. Click to see the source", e.open] : AI); } if (r.verdict === "corrected") { e.old = r.old; why = r.reason; }
        if (r.proof && r.proof.scan) { e.tags.push(["scan", "warn", "Read with OCR. Compare it with the page."]); }
        if (r.warn) { e.tags.push([r.warn, r.verdict === "skipped" ? "warn" : "bad"]); }
        if (f === "Number") { var m = own ? x : Numbers.find(r.value)[0]; e.links = !r.warn || r.verdict === "skipped" ? m : null; }
        var hot = "";
        if (f === "Deadline") { var q = /^(\d\d)-(\d\d)-(\d{4})$/.exec(r.value), t = q && daysLeft(mail, r.value); if (t) { hot = /^Normal/.test(t.level) ? "" : "hot"; } why = [t ? t.level + ", " + t.text : "", own && d ? d.unclear : "", r.reason].filter(Boolean).join(". "); }
        rows.push([n++ ? "" : f, r.value, why, hot, true, null, false, e]);
      });
      if (f === "Deadline" && ans.let_op) { n = n || (noCase(a) ? 0 : (rows.push([f, "", a.missing ? "unknown, the text is missing" : "not found"]), 1)); rows.push(["Note", "", ans.let_op, "strong", false, null, false, { tags: marks("let_op") }]); return; }
      if (!n && (f === "EP&C ref." || f === "Deadline") && !noCase(a)) { rows.push([f, "", a.missing ? "unknown, the text is missing" : "not found"]); }
    });
    if (a.post) { rows = rows.concat(base.filter(function (r) { return a.post.fields.some(function (f) { return f.label === r[0] && f.value === r[1]; }); })); }
    // Data for the case system. An answer from before this part existed keeps what the rules found.
    var entries = !ans.entry ? null : clash(ans.entry.map(function (x) { var look = x.quote ? lookUp(x.quote, x.source, mail, a) : { state: "missing" }; return { field: x.field, value: x.value, why: x.why, source: x.source, open: look.open, scan: look.scan, also: [], ai: true, warn: look.state !== "found" ? "quote not found" : inQuote(x.value, x.quote) ? "" : "value is not in the quote" }; }));
    return { rows: rows, aside: aside, all: all, entries: entries };
  }

  /** The status of this email in up to three steps, with the button. The colour follows: grey is waiting, blue is busy, green is done, red is failed. */
  function claudeCheck(c) {
    var mail = c.mail, files = mail.attachments.filter(readable).length, good = mail.read.filter(function (f) { return f.text; }), skip = mail.read.filter(function (f) { return /skipped$/.test(f.error || ""); }).length, bad = mail.read.filter(function (f) { return f.error && !/skipped$|^also inside/.test(f.error); }).length, scans = good.filter(function (f) { return f.scan; }).length;
    var status = el("div"), progress = el("div"), steps = el("ul", { className: "steps" }), box = el("div", { className: "claude", role: "status" }), go = el("button", { type: "button", className: "primary", textContent: "Check with AI", title: "Sends the text of this email and its attachments to your flow" });
    function many(n, word) { return n + " " + word + (n === 1 ? "" : "s"); }
    function step(state, text, more) { steps.append(el("li", { className: state }, el("span", { className: "sign", textContent: { done: "\u2713", busy: "\u2026", failed: "!", partly: "!", todo: "" }[state] }), el("span", {}, el("strong", { textContent: text }), more ? el("span", { className: "context", textContent: more }) : null))); }
    function draw(text) {
      var reading = !!text && !c.read, checking = !!text && c.asked && c.read; steps.replaceChildren();
      // Once checked, checking again is not needed. That button is under Technical options.
      go.hidden = !!c.asked || (!!mail.claude && c.read && !mail.claudeError);
      box.className = "claude " + (go.hidden ? "" : "action ") + (text ? "busy" : mail.claudeError ? "failed" : mail.claude && c.read ? "done" : "idle");
      var notes = c.read ? [bad ? bad + " not readable, see below" : "", scans ? many(scans, "scan") + " (OCR)" : "", skip ? skip + " skipped" : ""].filter(Boolean).join(", ") : "", got = files && c.read && mail.read.length ? many(good.length, "attachment") : "";
      if (mail.bodyError) { step("failed", "Email text not received"); if (got) { step(bad ? "partly" : "done", got + " read", notes); } }
      else { step(got && bad ? "partly" : "done", "Email " + (got ? "and " + got + " " : "") + "read", got ? notes : files && c.read ? "Attachments cannot be read in this Outlook" : ""); }
      if (notes && skip) { steps.lastChild.title = "Skipped: claims, description, drawings and cited patents"; }
      if (files && !c.read) { step(reading ? "busy" : "todo", reading ? text : "Attachments"); }
      var k = mail.claude;
      if (checking) { step("busy", text, "Usually less than a minute. You can look at other emails."); } else if (c.asked) { step("todo", "AI check starts after reading"); } else if (mail.claudeError) { step("failed", "AI check failed", mail.claudeError); }
      else if (k && c.read) {
        // What the AI did not see, apart from the files that step 2 already mentions.
        var unseen = k.left.map(function (x) { return x.split(": ")[0]; }).concat(k.answer.unread).filter(function (n, i, l) { return l.indexOf(n) === i && !routineFile(n) && !mail.read.some(function (f) { return f.name === n && f.error; }); });
        step("done", "Checked by AI in " + k.time + " s" + (k.at ? ", " + when(new Date(k.at)) : ""), (k.cut.length ? "Only the first part was sent of: " + k.cut.join(", ") + ". " : "") + (unseen.length ? "Not seen by AI: " + unseen.join(", ") + "." : ""));
      }
      else { step("todo", "Not checked by AI"); }
    }
    /** A moving bar with the seconds. No percentage, because Claude does not report how far it is. */
    var busy = null;
    c.show = function (t) {
      draw(t);
      if (!busy) {
        busy = el("span", { className: "time" }); busy.setAttribute("aria-hidden", "true"); var bar = el("div", { className: "loading" }, el("div")); bar.setAttribute("role", "progressbar"); bar.setAttribute("aria-label", "Busy"); progress.replaceChildren(bar);
        var count = function () { busy.textContent = Math.round((Date.now() - c.since) / 1000) + " s"; }, clock = setInterval(function () { if (!progress.isConnected) { clearInterval(clock); return; } count(); }, 1000); count();
      }
      var now = steps.querySelector("li.busy strong"); if (now) { now.after(busy); }
    };
    function run() { mail.claudeError = ""; c.asked = true; c.since = Date.now(); status.replaceChildren(); c.show(c.status || "Starting"); work(c); }
    function connect() {
      var field = el("input", { type: "password", autocomplete: "off", placeholder: "https://\u2026api.powerplatform.com/\u2026", "aria-label": "Address of your flow" }), ok = el("button", { type: "button", textContent: "Connect" }), wrong = el("p", { className: "muted" });
      ok.onclick = function () { var address = flowAddress(field.value); if (address) { ready(remember(address)); if (c.dirty) { render(c); } } else { wrong.textContent = "This is not an address of a Power Automate flow."; } };
      status.replaceChildren(el("p", { className: "muted", textContent: "Paste the address of your flow once. It is remembered on this computer only, until you remove it under Other, Technical options." }), field, el("div", { className: "bar" }, ok), wrong); field.focus();
    }
    function ready(kept) { status.replaceChildren(el("p", { className: "muted", textContent: kept === false ? "Connected. Outlook does not let the panel remember the address." : "Connected. You can check this email now." })); }
    go.onclick = function () { if (flow) { run(); } else { connect(); } };
    draw(""); if (c.status) { c.show(c.status); }
    if (mail.claudeError && !c.asked) { var send = el("button", { type: "button", textContent: "Copy report" }); send.onclick = function () { copy(report(c), send); }; status.append(el("div", { className: "bar" }, send)); }
    box.append(steps, go, progress, status);
    // Out of the way: settings that are hardly ever needed.
    var tech = el("details", { className: "more tech wide", id: "tech" }, el("summary", { textContent: "Technical options" })), state = el("p", { className: "muted" }), forget = el("button", { type: "button", textContent: "Forget flow address" });
    function known() { state.textContent = flow ? "Connected to your flow. The address is kept on this computer only." : "Not connected to a flow."; forget.hidden = !flow; }
    forget.onclick = function () { remember(""); known(); status.replaceChildren(); }; tech.ontoggle = known; known();
    var both = el("input", { type: "checkbox", checked: wantsWindow() }), choice = el("label", { className: "muted", hidden: !canWindow() }, both, " Show sources in a separate window");
    both.onchange = function () { try { if (both.checked) { localStorage.removeItem(WINDOW); } else { localStorage.setItem(WINDOW, "no"); } } catch (e) { both.checked = true; } if (!both.checked) { closeWindow(); } };
    var wipe = el("button", { type: "button", textContent: "Delete saved results" });
    wipe.onclick = async function () { await Saved.clear(); cases.forEach(function (x) { x.mail.claude = null; x.scans = {}; x.forgotten = true; }); refresh(c); };
    var help = el("button", { type: "button", textContent: "Copy report" }); help.onclick = function () { copy(report(c), help); };
    var again = el("button", { type: "button", textContent: "Check with AI again", hidden: !mail.claude || !!c.asked }); again.onclick = function () { again.hidden = true; go.onclick(); };
    var pick = el("select", {}, el("option", { value: "", textContent: "Outlook" }), el("option", { value: "epc", textContent: "EP&C colours" })); pick.value = look(); pick.onchange = function () { look(pick.value); };
    // Outlook decides how narrow a panel can be. Where it lets an add-in ask for less, there is a button.
    var thin = el("button", { type: "button", textContent: "Narrow panel", hidden: !canNarrow() }); thin.onclick = function () { try { Office.extensionLifeCycle.taskpane.setWidth(260); } catch (e) { log("narrow panel: " + e.message); } };
    tech.append(el("label", {}, "Look ", pick), el("div", { className: "bar", hidden: thin.hidden }, thin), el("div", { className: "bar", hidden: again.hidden }, again), el("p", { className: "muted", textContent: "Something wrong? Copy a report and send it to the administrator. It holds versions, times, sizes and errors, and no names, numbers or text from the email." }), help, state, forget, el("p", { className: "muted", textContent: "Results of checks and scans are kept on this computer for " + KEEP_DAYS + " days." }), wipe, el("div", {}, choice), el("p", { className: "muted", textContent: "Read-only: this panel cannot change, move or send email." }));
    return { box: box, tech: tech };
  }

  /* ---------- Questions about this email, answered by searching. No AI: words, their translations and the found data ---------- */

  // Words that mean the same, Dutch and English. The first entry of a group names the row of the info box that answers it.
  var SAME = [["Deadline", "termijn", "termijnen", "deadline", "wanneer", "uiterlijk", "when", "due", "no later than", "time limit", "frist"], ["Costs", "kosten", "kost", "bedrag", "prijs", "taks", "taksen", "cost", "costs", "fee", "fees", "amount", "eur", "usd", "\u20ac", "$"], ["", "factuur", "facturen", "invoice", "debit note", "rechnung"], ["", "betalen", "betaling", "betaald", "pay", "paid", "payment"],
    ["Applicant", "aanvrager", "applicant", "houder", "proprietor", "anmelder"], ["Inventor", "uitvinder", "uitvinders", "inventor", "inventors"], ["Title", "titel", "title"], ["Priority", "prioriteit", "priority"], ["Filing date", "indieningsdatum", "ingediend", "filing date", "filed"], ["Grant date", "verlening", "verleend", "grant", "granted"], ["Number", "nummer", "nummers", "aanvraagnummer", "number", "application no"], ["EP&C ref.", "referentie", "kenmerk", "dossier", "reference", "your ref"], ["Their ref.", "referentie", "kenmerk", "reference", "our ref"],
    ["Requested", "gevraagd", "vraagt", "verzoek", "doen", "actie", "asked", "request", "requested", "please", "instructions", "instructies"], ["Kind", "afzender", "sender"], ["", "volmacht", "power of attorney", "poa", "vollmacht"], ["", "handtekening", "ondertekenen", "ondertekend", "tekenen", "sign", "signed", "signature"], ["", "verklaring", "declaration", "oath"], ["", "vertaling", "vertalingen", "vertalen", "translation", "translations", "translate"], ["", "overdracht", "assignment", "akte", "deed"], ["", "uitstel", "verlenging", "verlengen", "extension", "extend"], ["", "conclusie", "conclusies", "claim", "claims"], ["", "tekening", "tekeningen", "drawing", "drawings"], ["", "jaartaks", "instandhouding", "renewal", "annuity", "maintenance fee"], ["", "oppositie", "opposition"], ["", "bevestigen", "bevestiging", "ontvangst", "confirm", "acknowledge", "receipt"], ["", "afgewezen", "afwijzing", "geweigerd", "rejection", "rejected", "refusal", "refused"], ["", "bijlage", "bijlagen", "attachment", "attached", "enclosed"], ["", "validatie", "valideren", "validation", "validate"], ["", "eenheidsoctrooi", "eenheidswerking", "unitary"]];
  var IDLE = /^(?:de|het|een|en|of|is|zijn|er|wat|wie|waar|welke|welk|hoe|hoeveel|moet|moeten|ik|wij|we|in|op|van|voor|aan|met|te|om|dit|deze|dat|die|staat|staan|iets|over|the|a|an|and|or|are|there|what|who|where|which|how|much|many|must|should|do|does|did|i|to|on|of|for|with|this|that|it|be|was|has|have|any|about|email|e-mail|mail)$/;
  function wordy(w) { return w.replace(/[.*+?^${}()|[\]\\]/g, "\\$&").replace(/ /g, "\\s+"); }
  /** Returns {fields, hits: [{text, name, open, score}]}. */
  function ask(question, mail, a) {
    var q = question.toLowerCase().replace(/[?!,;:"\u201c\u201d]/g, " ").replace(/\.(?=\s|$)/g, " ").replace(/\s+/g, " ").trim(), fields = [], tests = [], rest = " " + q + " ";
    SAME.forEach(function (g) {
      var hit = g.slice(1).filter(function (w) { return (" " + q + " ").indexOf(" " + w + " ") >= 0; }); if (!hit.length) { return; } if (g[0]) { fields.push(g[0]); }
      hit.forEach(function (w) { rest = rest.replace(" " + w + " ", "  "); }); tests.push(new RegExp("(?<![\\p{L}\\p{N}])(?:" + g.slice(1).map(wordy).join("|") + ")(?![\\p{L}])", "iu"));
    });
    // Two groups with the same words, such as our and their reference, count once.
    tests = tests.filter(function (t, i) { return i === tests.findIndex(function (o) { return o.source === t.source; }); });
    rest.split(" ").forEach(function (w) { if (w.length > 1 && !IDLE.test(w)) { tests.push(new RegExp((/^[a-z\d\u00c0-\u024f]/.test(w) ? "(?<![\\p{L}\\p{N}])" : "") + wordy(w.length > 6 && /^[a-z\u00c0-\u024f]+$/.test(w) ? w.slice(0, -2) : w), "iu")); } });
    var texts = [{ name: "email", text: "Subject: " + (mail.subject || "") + "\n\n" + a.body }].concat(mail.read.filter(function (f) { return f.text; }).map(function (f) { return { name: f.name, text: f.text, file: f }; })), hits = [], seen = {};
    if (tests.length) {
      texts.forEach(function (x) {
        sentences(x.text).forEach(function (one) {
          var t = one.text, begin = one.at, score = tests.filter(function (y) { return y.test(t); }).length, key = bare(t); if (hits.length > 2000 || !score || seen[key]) { return; } seen[key] = true;
          var lead = t.length - t.trimStart().length, clean = t.trim(); hits.push({ score: score, text: clean.replace(/\s+/g, " "), name: x.name, open: (function (x, at, n) { return function () { if (x.file) { showFile(x.file, at, n); } else { showText("Email", x.text, at, n); } }; })(x, begin + lead, clean.length) });
        });
      });
    }
    var best = hits.reduce(function (n, h) { return Math.max(n, h.score); }, 0); return { fields: fields, hits: hits.filter(function (h) { return h.score === best; }).slice(0, 5) };
  }
  function askBox(c, a, rows) {
    var mail = c.mail, field = el("input", { type: "search", value: c.question || "", placeholder: "Search a word, for example: volmacht", "aria-label": "Search in this email and its attachments" }), go = el("button", { type: "submit", textContent: "Search" }), out = el("div", { role: "status" }), form = el("form", { className: "ask" }, field, go);
    function answer() {
      c.question = field.value.trim(); if (!c.question) { out.replaceChildren(); return; }
      var r = ask(c.question, mail, a), list = [], label = "";
      rows.forEach(function (x) {
        label = x[0] || label; if (r.fields.indexOf(label) < 0) { return; } var e = x[7] || {}, value = x[1] || (e.list && e.list.length ? e.list.map(function (y) { return y.text; }).join("; ") : x[2]); if (!value || /^not found$/.test(value)) { return; }
        list.push(el("li", {}, el("span", { className: "muted", textContent: label + ": " }), valueNode(value, x[1] ? e.open || sourceOf(x[5], mail, a) : null)));
      });
      r.hits.forEach(function (h) { list.push(el("li", {}, valueNode(h.text.length > 220 ? h.text.slice(0, 220) + "\u2026" : h.text, h.open, "ask"), el("span", { className: "context", textContent: h.name }))); });
      out.replaceChildren(list.length ? el("ul", {}) : el("p", { className: "muted", textContent: "Nothing found in the email or the attachments that were read." }), el("p", { className: "muted", textContent: "Found by searching, without AI." })); if (list.length) { out.firstChild.append.apply(out.firstChild, list); }
    }
    form.onsubmit = function (ev) { ev.preventDefault(); answer(); }; field.oninput = function () { if (!field.value) { answer(); } }; if (c.question) { answer(); }
    return { box: el("div", {}, form, out), field: field };
  }

  /* ---------- Look: the colours of Outlook, with or without the EP&C frame ---------- */

  var LOOK = "epc-mail-info-look";
  /** Without a value: the present choice. With a value: keeps and shows it. */
  function look(to) {
    var now = ""; try { if (to !== undefined) { if (to) { localStorage.setItem(LOOK, to); } else { localStorage.removeItem(LOOK); } } now = localStorage.getItem(LOOK) || ""; } catch (e) { now = to || document.documentElement.getAttribute("data-look") || ""; }
    now = now === "epc" ? "epc" : ""; if (now) { document.documentElement.setAttribute("data-look", now); } else { document.documentElement.removeAttribute("data-look"); } return now;
  }
  function light(hex) { var m = /^#?([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i.exec(hex || ""); if (!m) { return -1; } var v = m.slice(1).map(function (x) { x = parseInt(x, 16) / 255; return x <= 0.04045 ? x / 12.92 : Math.pow((x + 0.055) / 1.055, 2.4); }); return 0.2126 * v[0] + 0.7152 * v[1] + 0.0722 * v[2]; }
  /** Follows the theme of Outlook. An older Outlook does not tell it, then the panel stays light. */
  function theme(t) {
    var root = document.documentElement, l = light(t && t.bodyBackgroundColor), dark = l >= 0 ? l < 0.3 : /[?&]dark=1/.test(location.search); if (dark) { root.setAttribute("data-dark", ""); } else { root.removeAttribute("data-dark"); }
    // The background of Outlook itself, when the text stays easy to read on it.
    if (l >= 0 && (dark ? 1.05 / (l + 0.05) : (l + 0.05) / (light("#5c5c5c") + 0.05)) >= (dark ? 10 : 5.5)) { root.style.setProperty("--bg", "#" + t.bodyBackgroundColor.replace("#", "")); } else { root.style.removeProperty("--bg"); }
  }
  function dress() {
    look(); try { theme(Office.context.officeTheme); } catch (e) { theme(null); }
    try { if (!child && supports("1.14")) { Office.context.mailbox.addHandlerAsync(Office.EventType.OfficeThemeChanged, function (x) { theme(x && x.officeTheme); }); } } catch (e) { /* Then the colours change when the panel opens again. */ }
  }

  function canNarrow() { try { return !!Office.extensionLifeCycle.taskpane.setWidth && Office.context.requirements.isSetSupported("TaskPaneApi", "1.1"); } catch (e) { return false; } }
  function report(c) {
    var o = [], mail = c && c.mail, d = {}; function add(k, v) { o.push(k + ": " + v); } function has(v) { try { return Office.context.requirements.isSetSupported("Mailbox", v); } catch (e) { return false; } }
    try { d = Office.context.diagnostics || {}; } catch (e) { d = {}; }
    add("EP&C Mail Info", VERSION + ", " + new Date().toISOString()); add("Outlook", [d.host, d.platform, d.version].filter(Boolean).join(", ") || "unknown"); add("Mailbox versions", ["1.1", "1.3", "1.5", "1.8", "1.10", "1.13", "1.15"].filter(has).join(", ") || "none"); add("Browser", clean(navigator.userAgent)); add("Processors", navigator.hardwareConcurrency || "unknown"); add("Panel width", window.innerWidth + (canNarrow() ? ", can be set" : ", set by Outlook")); add("Look", (look() || "outlook") + (document.documentElement.hasAttribute("data-dark") ? ", dark" : ", light"));
    var kept = "no"; try { localStorage.setItem("epc-mail-info-try", "1"); localStorage.removeItem("epc-mail-info-try"); kept = "yes"; } catch (e) { /* no */ } add("Can remember", kept); add("Flow", flow ? "connected, " + new URL(flow).hostname.split(".").slice(-3).join(".") : "not connected"); add("Source window", canWindow() ? (wantsWindow() ? "on" : "off") : "not available");
    if (mail) {
      add("Email text", mail.bodyError ? "not received: " + clean(mail.bodyError) : mail.body.length + " characters"); add("Attachments", mail.attachments.length ? mail.attachments.map(function (a) { return kindOf(a.name) + " " + size(a.size) + (a.inline ? " inline" : "") + (a.type === "file" ? "" : " " + clean(a.type)); }).join(", ") : "none"); add("Reading", c.read ? mail.read.map(outcome).map(clean).join(", ") || "nothing to read" : c.status || "not finished");
      var k = mail.claude; add("AI check", k ? k.time + " s, " + (k.at ? new Date(k.at).toISOString() : "") + ", " + k.answer.items.length + " items, role " + (k.answer.role ? "given" : "missing") + ", language " + (k.answer.language || "missing") : "none"); if (mail.claudeError) { add("Last error", clean(mail.claudeError)); }
    }
    return o.concat("", "Steps:", LOG.length ? LOG : ["none"]).join("\n");
  }

  /* ---------- Source view: the email text or the file, with the value marked ---------- */

  var viewer = null;
  function closeViewer() { if (viewer) { var v = viewer; viewer = null; document.removeEventListener("keydown", v.key); if (v.pdf) { v.pdf.close(); } v.box.remove(); if (v.back && v.back.isConnected) { v.back.focus(); } } }
  function leaveViewer() { closeViewer(); if (current && current.dirty) { render(current); } }
  function openViewer(title) {
    closeViewer(); var body = el("div", { className: "vbody", tabIndex: 0 }), bar = el("div", { className: "vbar" }), back = el("button", { type: "button", textContent: child ? "Close" : "Back" });
    var v = viewer = { back: document.activeElement, bar: bar, body: body, pdf: null, box: el("div", { className: "viewer", role: "dialog", "aria-label": title }, el("div", { className: "vhead" }, back, el("strong", { textContent: title, title: title })), bar, body) };
    v.key = function (e) { if (e.key === "Escape") { leave(); } }; document.addEventListener("keydown", v.key);
    function leave() { if (child) { Office.context.ui.messageParent("close"); } else { leaveViewer(); } }
    back.onclick = leave; document.body.append(v.box); back.focus(); return v;
  }
  /* The second window. It shows the same view as the panel, but next to it. Outlook decides where it opens, the user can move it. */
  var child = /[?&]source=1(?:&|$)/.test(location.search), win = null, WINDOW = "epc-mail-info-window";
  function canWindow() { try { return !child && typeof Office.context.ui.displayDialogAsync === "function" && Office.context.requirements.isSetSupported("DialogApi", "1.2"); } catch (e) { return false; } }
  function wantsWindow() { try { return canWindow() && localStorage.getItem(WINDOW) !== "no"; } catch (e) { return canWindow(); } }
  function closeWindow() { if (win) { var w = win; win = null; clearTimeout(w.timer); try { if (w.dialog) { w.dialog.close(); } } catch (e) { /* Already closed. */ } } }
  /** Sends a view to the second window and opens it when needed. here() shows it in the panel when the window does not work. */
  function toWindow(view, here) {
    if (!wantsWindow()) { return false; }
    if (win) { win.view = view; win.here = here; if (win.ready) { sendView(win); } return true; }
    var w = win = { view: view, here: here, dialog: null, ready: false, files: [] };
    function fail() { if (win === w) { var show = w.here; closeWindow(); show(); } }
    w.timer = setTimeout(fail, 12000);
    try {
      Office.context.ui.displayDialogAsync(new URL("mailinfo.html?source=1" + (document.documentElement.hasAttribute("data-dark") ? "&dark=1" : ""), document.baseURI).href, { height: 80, width: 45, displayInIframe: false }, function (r) {
        if (r.status !== "succeeded") { fail(); return; } if (win !== w) { r.value.close(); return; } w.dialog = r.value;
        w.dialog.addEventHandler("dialogMessageReceived", function (m) { if (win !== w) { return; } if (m.message === "ready") { clearTimeout(w.timer); w.ready = true; w.files = []; sendView(w); } else if (m.message === "close") { closeWindow(); } });
        w.dialog.addEventHandler("dialogEventReceived", function () { if (win === w) { clearTimeout(w.timer); win = null; } });
      });
    } catch (e) { fail(); } return true;
  }
  function sendView(w) {
    try {
      var v = w.view, bytes = v.bytes, out = {}; Object.keys(v).forEach(function (k) { if (k !== "bytes") { out[k] = v[k]; } });
      if (bytes) {
        var id = w.files.indexOf(bytes);
        if (id < 0) { id = w.files.push(bytes) - 1; var size = 240000, n = Math.ceil(bytes.length / size) || 1; for (var i = 0; i < n; i++) { var part = bytes.subarray(i * size, (i + 1) * size), t = ""; for (var j = 0; j < part.length; j += 8192) { t += String.fromCharCode.apply(null, part.subarray(j, j + 8192)); } w.dialog.messageChild(JSON.stringify({ kind: "part", id: id, i: i, n: n, data: btoa(t) })); } }
        out.file = id;
      }
      w.dialog.messageChild(JSON.stringify(out));
    } catch (e) { var show = w.here; closeWindow(); show(); }
  }
  /** Another email: nothing of the previous one stays in the second window. */
  function clearWindow() { if (win) { win.view = { kind: "clear" }; win.here = function () {}; if (win.ready) { sendView(win); if (win) { win.files = []; } } } }
  function startChild() {
    var files = [], last = null;
    function draw() {
      if (!last) { return; } if (last.kind === "text") { textHere(last.title, last.text, last.at, last.length); return; }
      var f = files[last.file]; if (last.kind === "pdf" && f && f.got === f.parts.length) {
        var raw = f.parts.map(atob).join(""), bytes = new Uint8Array(raw.length); for (var i = 0; i < raw.length; i++) { bytes[i] = raw.charCodeAt(i); } pdfHere(last.title, bytes, last.page, last.from, last.length, last.boxes); last = null;
      }
    }
    function empty() { files = []; last = null; notice("No source selected", "Click a value or an AI mark in the panel to see its source here."); }
    Office.context.ui.addHandlerAsync(Office.EventType.DialogParentMessageReceived, function (m) {
      var d; try { d = JSON.parse(m.message); } catch (e) { return; }
      if (d.kind === "part") { if (!files[d.id] || files[d.id].parts.length !== d.n) { files[d.id] = { parts: new Array(d.n), got: 0 }; } if (files[d.id].parts[d.i] === undefined) { files[d.id].got++; } files[d.id].parts[d.i] = d.data; draw(); }
      else if (d.kind === "clear") { empty(); } else if (d.kind === "text" || d.kind === "pdf") { last = d; draw(); }
    }, function () { Office.context.ui.messageParent("ready"); });
  }
  function showText(title, text, at, length) { function here() { textHere(title, text, at, length); } if (!toWindow({ kind: "text", title: title, text: text, at: at, length: length }, here)) { here(); } }
  function showPdf(name, bytes, page, from, length, boxes) { function here() { pdfHere(name, bytes, page, from, length, boxes); } if (!toWindow({ kind: "pdf", title: name, bytes: bytes, page: page || 1, from: from || 0, length: length || 0, boxes: boxes || null }, here)) { here(); } }
  function textHere(title, text, at, length) {
    var v = openViewer(title), mark = el("mark", { textContent: text.slice(at, at + length) });
    v.bar.remove(); v.body.append(el("div", { className: "vtext" }, text.slice(0, at), length ? mark : null, text.slice(at + length))); if (length) { mark.scrollIntoView({ block: "center" }); }
  }
  async function pdfHere(name, bytes, page, from, length, boxes) {
    var v = openViewer(name), now = page || 1, scale = 0, turn = 0, label = el("span", { className: "muted" }), sheet = el("div", { className: "sheet" });
    function button(text, name, fn) { var b = el("button", { type: "button", textContent: text, "aria-label": name, title: name }); b.onclick = fn; v.bar.append(b); return b; }
    var prev = button("\u2039", "Previous page", function () { now--; draw(); }), next = button("\u203a", "Next page", function () { now++; draw(); }); v.bar.append(label);
    button("\u2212", "Smaller", function () { scale = Math.max(0.4, scale / 1.25); draw(); }); button("+", "Larger", function () { scale = Math.min(4, scale * 1.25); draw(); });
    v.body.append(el("p", { className: "muted", textContent: "Opening" }));
    // Letters differ in width. A general font gives the proportions, which is close enough to mark a word.
    var pen = document.createElement("canvas").getContext("2d"); pen.font = "40px Arial, sans-serif";
    function part(text, n, len) { var all = pen.measureText(text.slice(0, len)).width; return all ? pen.measureText(text.slice(0, n)).width / all : n / len; }
    async function draw() {
      var mine = ++turn, doc = v.pdf.doc; prev.disabled = now <= 1; next.disabled = now >= doc.numPages; label.textContent = "p. " + now + " of " + doc.numPages;
      try {
        var pg = await doc.getPage(now), base = pg.getViewport({ scale: 1 }), fit = (v.body.clientWidth - 16) / base.width;
        // Fit to the panel, but never so small that the text cannot be read.
        if (!scale) { scale = Math.min(2, Math.max(fit, 1.1)); }
        var ratio = Math.min(2, window.devicePixelRatio || 1), view = pg.getViewport({ scale: scale }), big = pg.getViewport({ scale: scale * ratio }), canvas = el("canvas", { width: Math.floor(big.width), height: Math.floor(big.height) });
        canvas.style.width = view.width + "px"; canvas.style.height = view.height + "px";
        await pg.render({ canvas: canvas, viewport: big }).promise; if (viewer !== v || mine !== turn) { return; }
        sheet.replaceChildren(canvas); sheet.style.width = view.width + "px"; v.body.replaceChildren(sheet);
        if (now === page && length) {
          var items = await pageItems(doc, now), pos = 0, first = null; if (viewer !== v || mine !== turn) { return; }
          if (boxes && boxes.length) { items = []; boxes.forEach(function (q) { var hit = el("div", { className: "hit" }); hit.style.left = q[0] * view.width - 1 + "px"; hit.style.top = q[1] * view.height - 1 + "px"; hit.style.width = (q[2] - q[0]) * view.width + 2 + "px"; hit.style.height = (q[3] - q[1]) * view.height + 2 + "px"; sheet.append(hit); first = first || hit; }); }
          items.forEach(function (x) {
            var a = Math.max(from, pos) - pos, b = Math.min(from + length, pos + x.len) - pos; pos += x.text.length; if (b <= a || !x.w) { return; }
            // Corners of the marked part, from page to screen. Works for turned pages too.
            var t = x.t, size = Math.hypot(t[0], t[1]) || 1, ux = t[0] / size, uy = t[1] / size, h = x.h || Math.hypot(t[2], t[3]), vx = -uy, vy = ux, m = view.transform, xs = [], ys = [];
            [[a, -0.25], [b, -0.25], [a, 1], [b, 1]].forEach(function (c) { var along = part(x.text, c[0], x.len) * x.w, px = t[4] + ux * along + vx * c[1] * h, py = t[5] + uy * along + vy * c[1] * h; xs.push(m[0] * px + m[2] * py + m[4]); ys.push(m[1] * px + m[3] * py + m[5]); });
            var hit = el("div", { className: "hit" }); hit.style.left = Math.min.apply(null, xs) - 2 + "px"; hit.style.top = Math.min.apply(null, ys) + "px"; hit.style.width = Math.max.apply(null, xs) - Math.min.apply(null, xs) + 4 + "px"; hit.style.height = Math.max.apply(null, ys) - Math.min.apply(null, ys) + "px"; sheet.append(hit); first = first || hit;
          });
          if (first) { first.scrollIntoView({ block: "center", inline: "center" }); }
        }
      } catch (e) { if (viewer === v && mine === turn) { v.body.replaceChildren(el("p", { className: "muted", textContent: "This page could not be shown. Open the file in Outlook." })); } }
    }
    try { var pdf = await openPdf(bytes); if (viewer !== v) { pdf.close(); return; } v.pdf = pdf; await draw(); }
    catch (e) { if (viewer === v) { v.body.replaceChildren(el("p", { className: "muted", textContent: "This file could not be shown: " + e.message + "." })); } }
  }
  /** The marked words of a scan, as parts of the page. */
  function scanBoxes(words, from, length) { var pos = 0, out = []; (words || []).forEach(function (w) { if (length && pos + w.len > from && pos < from + length) { out.push(w.box); } pos += w.text.length; }); return out.slice(0, 400); }
  function showFile(f, at, length) {
    if (!/\.pdf$/i.test(f.name)) { showText(f.name, f.text || "", at || 0, length || 0); return; }
    var before = (f.text || "").slice(0, at || 0), cut = before.lastIndexOf("\f"); showPdf(f.name, f.bytes, before.split("\f").length, cut < 0 ? before.length : before.length - cut - 2, length || 0, f.scan && scanBoxes(f.scan[before.split("\f").length], cut < 0 ? before.length : before.length - cut - 2, length || 0));
  }
  /** Opens the place where a value was found. Returns null when there is nothing to open. */
  function sourceOf(x, mail, a) {
    var s = x && x.src; if (!s || !x.raw) { return null; }
    if (s.from) { return function () { showFile(s.from, x.at, x.raw.length); }; }
    var head = "Subject: " + (mail.subject || "") + "\n\n";
    if (s.where === "subject") { return function () { showText("Email", head + a.body, 9 + x.at, x.raw.length); }; }
    return typeof s.base === "number" ? function () { showText("Email", head + a.body, head.length + s.base + x.at, x.raw.length); } : null;
  }
  function valueNode(text, open, cls) { if (!open) { return el("span", { className: cls || "value", textContent: text }); } var b = el("button", { type: "button", className: (cls || "value") + " open", textContent: text, title: "Show where this was found" }); b.onclick = open; return b; }

  function notice(title, text, help) {
    closeViewer(); var box = el("div", { className: "notice", role: "status" }, el("strong", { textContent: title }), el("div", { textContent: text })); app.replaceChildren(box);
    if (help) { log("shown: " + title + ". " + text); var b = el("button", { type: "button", textContent: "Copy report" }); b.onclick = function () { copy(report(current), b); }; box.append(el("div", { className: "bar" }, b)); }
  }

  function dayText(n, weekend) { return Math.abs(n) + (Math.abs(n) === 1 ? " day " : " days ") + (n < 0 ? "before" : "after") + " receipt" + (weekend ? ", " + weekend : ""); }
  function level(n) { return n < 0 ? "Check, already passed" : n <= 14 ? "Urgent" : n <= 30 ? "Due soon" : "Normal"; }
  function deadlineText(d) { return [dayText(d.days, d.weekend), d.unclear, /^(?:message|subject)$/.test(d.where) ? "" : d.where, d.more ? d.more + " more below" : ""].filter(Boolean).join(", "); }
  function daysLeft(mail, value) {
    var base = mail.received || mail.created, q = value.split("-"), t = Date.UTC(+q[2], q[1] - 1, +q[0]), w = new Date(t).getUTCDay(); if (!base) { return null; } base = new Date(base);
    var n = Math.round((t - Date.UTC(base.getFullYear(), base.getMonth(), base.getDate())) / 864e5); return { level: level(n), text: dayText(n, w === 6 ? "a Saturday" : w === 0 ? "a Sunday" : "") };
  }

  /** True when nothing ties the email to a case. A hint only, because a sender can forget the reference. */
  function noCase(a) { return !a.missing && !a.post && !a.overview.deadline && !a.ownRefs.length && !a.otherRefs.length && !a.numbers.some(function (n) { return /application/.test(n.label); }); }

  /** The info box: [label, value, explanation, class, false when there is nothing sure to copy, source, true when it belongs under "More"]. */
  function glanceRows(a) {
    var o = a.overview, rows = [], loose = noCase(a);
    if (loose) { rows.push(["Case", "", "no reference or deadline found, probably not about a specific case"]); }
    function put(label, x, i) { x.top = true; rows.push([i ? "" : label, x.value, x.where === "subject" || x.where === "message" ? "" : x.file ? "from an attachment" : x.where, "", true, x]); }
    function refs(label, list, must) { var now = list.filter(function (x) { return !x.earlier && !x.warn && !/^after/.test(x.label || ""); }).slice(0, 3); if (!now.length && must) { rows.push([label, "", "not found"]); } now.forEach(function (x, i) { put(label, x, i); }); }
    if (!loose) {
      refs("EP&C ref.", a.ownRefs, true); refs(o.kind === "Outgoing email" ? "Other ref." : "Their ref.", a.otherRefs);
      // The first two case numbers in the email itself. Cited patents and numbers from files stay in the list below.
      a.numbers.filter(function (n) { return !n.earlier && !n.file && !n.warn && !/^US (?:patent|publication)$/.test(n.label); }).slice(0, 2).forEach(function (x, i) { put("Number", x, i); });
      ["Title", "Applicant", "Filing date"].forEach(function (l) { var x = a.facts.filter(function (f) { return f.label === l; })[0]; if (x) { put(l, x, 0); } });
    }
    if (a.post) { a.post.fields.forEach(function (f) { rows.push([f.label, f.value, "", "", true, f.hit]); }); }
    if (!loose) { rows.push(o.deadline ? ["Deadline", o.deadline.shown, o.urgency + ", " + deadlineText(o.deadline), /^(?:Urgent|Due|Check)/.test(o.urgency) ? "hot" : "", !o.deadline.unclear, o.deadline.found] : ["Deadline", "", a.missing ? "unknown, the text is missing" : "not found"]); }
    if (o.kind !== "Outgoing email") { rows.push(["Reply asked", "", a.missing ? "unknown, the text is missing" : o.reply, /^(?:Yes|Check|Not)/.test(o.reply) ? "strong" : ""]); }
    var said = /\u201c(.+?)\u201d/.exec(o.why); rows.push(["Kind", o.kind, "", "", false, said ? a.locate(said[1]) : null]);
    rows.push(["Why", "", o.why, "", false, null, true]);
    if (o.forward) { rows.push(["Forwarded", "", o.forward, "", false, null, true]); }
    if (a.topics.length) { rows.push(["About", "", a.topics.map(function (t) { return t.value; }).join(", "), "", false, null, true]); }
    return rows;
  }

  /** The document category for Patricia, in the words of the dashboard. For an email the sender decides, for an attachment what the file is. */
  function emailCategory(a, mail, role) {
    if (a.overview.kind === "Outgoing email") { return ""; }
    if (/\bannuit(?:y|ies)\b|\brenewal fees?\b|\bmaintenance fees?\b|\bjaartaks\w*|\binstandhoudingstaks\w*/i.test(mail.subject || "")) { return "Annuity correspondence"; }
    return !role ? a.overview.category || "" : role === "Agent" ? AGENT : role === "Client" ? "Client correspondence" : role === "Colleague" ? "Internal correspondence" : PTO;
  }
  function categoryRow(a, mail, role) {
    if (a.overview.kind === "Outgoing email" || a.missing && !role) { return null; }
    var value = emailCategory(a, mail, role), files = mail.attachments.filter(function (x) { return !x.inline && !isInvoice(x.name); }), agent = role ? role === "Agent" : a.overview.category === AGENT, list = [], open = 0;
    if (!agent) { files.forEach(function (f) { var k = fileKind(f.name); if (k && k.category) { list.push({ text: f.name + ": " + k.category, tags: [] }); } else { open += 1; } }); }
    if (!value) { list.unshift({ text: "Email: depends on agent or client", tags: [] }); }
    var why = !value ? "" : agent && files.length ? "also for the attachments" : open && (value || list.length) ? open + (open === 1 ? " attachment" : " attachments") + " not determined" : "";
    return ["Category", value, why, "", true, null, false, { tags: role && value !== a.overview.category ? [["AI", "ai", "Follows from the sender that the AI found"]] : [], list: list.slice(0, 8) }];
  }

  /** The kind of document that the first pages name first. */
  function official(text) {
    var first = null; text = text.slice(0, 4000);
    TOPICS.forEach(function (t) { var m = t[2] === PTO ? t[1].exec(text) : null; if (m && (!first || m.index < first.at)) { first = { at: m.index, name: t[0] }; } }); return first ? ", mentions " + first.name.toLowerCase() : "";
  }
  function isInvoice(name) { var k = fileKind(name); return /(?:^|[ _-])nota(?:[ _.-]|$)/i.test(name) || (!!k && k.type === "Invoice"); }
  function attachmentRow(item, att, mail, mySeq, agent) {
    // House rule: everything that arrives in an email of an agent is filed as foreign agent correspondence, also a document of a patent office.
    var k = fileKind(att.name); if (agent) { k = { type: k ? k.type : "", category: AGENT }; }
    var nota = isInvoice(att.name);
    var open = /\.pdf$/i.test(att.name) && att.type === "file" && supports("1.8") ? async function () {
      var had = mail.read.filter(function (t) { return t.id === att.id && t.bytes; })[0], b = this; if (had) { showFile(had); return; }
      b.disabled = true; try { var bytes = await content(item, att); if (mySeq === seq) { showPdf(att.name, bytes); } } catch (e) { if (mySeq === seq) { showText(att.name, "This file could not be opened: " + e.message, 0, 0); } } b.disabled = false;
    } : null;
    var li = el("li", {}, valueNode(att.name, open), badge(att.name), tag(att.type === "item" ? "attached email" : att.type === "cloud" ? "cloud file" : size(att.size)),
      nota ? tag("possibly an invoice", "warn") : k && k.type ? tag(k.type) : null, k && !nota && k.category !== k.type ? tag(k.category) : null);
    mail.read.forEach(function (t) { if (t.id === att.id) { var inside = t.name !== att.name; li.append(el("span", { className: "context" }, inside ? valueNode(t.name, t.bytes ? function () { showFile(t); } : null, "plain") : null, (inside ? ": " : "") + (t.error || "read, " + (t.language ? "in " + t.language + ", " : "") + t.note + official(t.text)))); } });
    return li;
  }

  var REPLY = { en: "Dear recipient,\n\nWe acknowledge safe receipt of your e-mail with thanks.\n\nKind regards,", nl: "Geachte meneer, mevrouw,\n\nHartelijk dank voor uw e-mail, wij bevestigen bij deze de ontvangst.\n\nMet vriendelijke groet," };
  /* Where a tool stands: "main" is under the info box, "other" is under Other. Change the word to move it. */
  var PLACE = { receipt: "main", search: "other", translate: "other", copilot: "other", result: "other", more: "other", tech: "other" };
  // The info box in three parts. A label that is not named here belongs to the case.
  var PARTS = [["", ["Summary", "Requested", "Deadline", "Note"]], ["Case information", []], ["Information for data entry", []], ["This email", ["Kind", "Category", "Document", "Other language"]]];
  function render(c) { try { drawPanel(c); } catch (e) { log("ERROR while drawing: " + (e.message || e) + " " + ((String(e.stack || "").match(/:(\d+):\d+/) || [])[1] || "")); notice("The panel could not show this email", "Copy the report and send it to the administrator.", true); } }
  function drawPanel(c) {
    var item = c.item, mail = c.mail, mySeq = seq, opened = c.drawn ? Array.from(app.querySelectorAll("details[open]")).map(function (d) { return d.id; }) : [], typing = c.drawn && document.activeElement && document.activeElement.closest && document.activeElement.closest(".ask input"), draft = typing ? typing.value : ""; c.drawn = true; c.dirty = false; closeViewer();
    // A saved check is shown when the attachments are read again, because its sources are looked up in them.
    var a = analyse(mail), done = mail.claude && c.read ? mergedRows(mail, a) : null, rows = done ? done.rows : glanceRows(a), files = mail.attachments.filter(function (x) { return !x.inline; });
    var place = PARTS.map(function (x, i) { return el("dl", { className: "meta" + (i ? "" : " stack") }); }), label = "", asking = done && mail.claude.answer.type === "Instructions" ? "Instructions" : "Requests";
    var info = el("dl", { className: "meta" });
    function row(r, into) {
      function mark(t) { var n = t[3] ? el("button", { type: "button", className: "tag " + t[1], textContent: t[0] }) : tag(t[0], t[1]); if (t[2]) { n.title = t[2]; } if (t[3]) { n.onclick = t[3]; } return n; }
      var e = r[7] || {}, tags = (e.tags || []).map(mark), dd = el("dd", { className: r[3] || "" }, e.old ? el("s", { className: "muted", textContent: e.old }) : null, e.old ? " " : null, r[1] ? valueNode(r[1], e.open || sourceOf(r[5], mail, a)) : null, r[1] && r[4] !== false ? badge(r[1]) : null);
      if (e.list && e.list.length) { var ul = el("ul", { className: "points" }); e.list.forEach(function (x) { var li = el("li", {}, x.node || x.text); li.append.apply(li, x.tags.map(mark)); ul.append(li); }); dd.append(ul); }
      if (r[1]) { dd.append.apply(dd, tags); } dd.append.apply(dd, [registerLinks(e.links || r[5]), r[2] ? el("span", { className: r[1] || (e.list && e.list.length) ? "context" : "", textContent: r[2] }) : null].filter(Boolean)); if (!r[1]) { dd.append.apply(dd, tags); }
      label = r[0] || label; var part = PARTS.findIndex(function (x) { return x[1].indexOf(label) >= 0; }); if (part < 0) { part = a.post && a.post.fields.some(function (f) { return f.label === label; }) ? 0 : 1; }
      (r[6] ? info : place[into || part]).append(el("dt", { textContent: r[0] === "Requested" ? asking : r[0] }), dd);
    }
    // Without AI the requests stand in the same place, as literal sentences.
    if (!done) { rows = rows.map(function (x) { return x[0] !== "Reply asked" ? x : ["Requested", "", a.asks.length ? (/^Yes/.test(a.overview.reply) ? "" : a.overview.reply + ". ") + (a.forwarded ? "In the forwarded email" : "") : x[2], a.asks.length ? "" : x[3], false, null, false, { tags: [], list: a.asks.map(function (y) { return { text: "", node: valueNode(y.value, sourceOf(y, mail, a), "ask"), tags: y.acts.filter(function (t) { return t !== "confirmation of receipt"; }).map(function (t) { return [t, ""]; }) }; }) }]; }); }
    if (!done) { rows.sort(function (x, y) { return (x[0] === "Requested" ? 0 : 1) - (y[0] === "Requested" ? 0 : 1); }); }
    var filing = categoryRow(a, mail, done ? mail.claude.answer.role : ""); if (filing) { rows = rows.concat([filing]); }
    rows.concat(done ? glanceRows(a).filter(function (r) { return r[6]; }) : []).forEach(function (x) { row(x); });
    // Outlook draws its own bar above the panel, without a logo. This one belongs to the panel.
    app.replaceChildren(el("div", { className: "brand" }, el("img", { src: "assets/mail-info-64.png", alt: "", width: 20, height: 20 }), el("strong", { textContent: "EP&C Mail Info" })), el("p", { className: "subject", textContent: mail.subject || "(no subject)", title: mail.subject || "" }));
    ((done && done.entries) || a.entries).forEach(function (x, i, l) {
      var tags = (x.ai ? [x.open ? ["AI", "ai", "From AI. Click to see the source", x.open] : ["AI", "ai", "From AI"]] : []).concat(x.scan || (x.src && x.src.from && x.src.from.scan) ? [["scan", "warn", "Read with OCR. Compare it with the page."]] : [], x.clash ? [["two dates, check", "warn", "The email and attachments give different dates for this"]] : [], x.warn ? [[x.warn, "bad"]] : []);
      row([i && l[i - 1].field === x.field ? "" : x.field, x.value, x.why + (x.also.length ? ", also in " + x.also.join(", ") : ""), "", true, x.src ? x : null, false, { tags: tags, open: x.open }], 2);
    });
    if (place[2].childNodes.length) { place[2].append(el("dd", { className: "context whole", textContent: "Not compared with Patricia." })); }
    var again = el("button", { type: "button", textContent: "Try again" }); again.onclick = update;
    if (mail.bodyError) { app.append(el("div", { className: "notice", role: "status" }, el("strong", { textContent: "Incomplete: Outlook did not supply the text of this email" }), el("div", { textContent: "Only the subject and attachment names were searched. Outlook says: " + mail.bodyError }), el("div", { className: "bar" }, again))); }
    var check = claudeCheck(c);
    app.append(check.box); var card = el("div", { className: "card" }); app.append(card);
    PARTS.forEach(function (x, i) { if (place[i].childNodes.length) { card.append(el("section", {}, x[0] ? el("h2", { textContent: x[0] }) : null, place[i])); } });
    /* The tools. Each one is made here and stands where PLACE says. */
    var main = el("div", { className: "bar tools" }), rest = el("div", { className: "bar tools" }), other = el("details", { className: "more other", id: "other" }, el("summary", { textContent: "Other" }), rest);
    function tool(name, node) { (PLACE[name] === "main" ? main : rest).append(node); }
    function button(text, work, title) { var b = el("button", { type: "button", textContent: text, title: title || "" }); b.onclick = function () { work(b); }; return b; }
    // The acknowledgement only copies a text. The rules find a request for it, the AI also decides the language: Dutch for a Dutch email, English for every other one.
    var speaks = done ? ((mail.claude.answer.language || (a.dutch ? "nl" : "en")) === "nl" ? "nl" : "en") : "", fits = speaks || (a.dutch ? "nl" : "en");
    var wanted = !!a.receipt || (done && points(mail.claude.answer.gevraagd).some(function (x) { return /ontvangst\S*(?:\s+\S+){0,4}\s+(?:te\s+)?bevestig|bevestig\S*(?:\s+\S+){0,4}\s+ontvangst|ontvangstbevestiging/i.test(x); }));
    [["en", "Acknowledge receipt"], ["nl", "Ontvangstbevestiging"]].forEach(function (x) {
      if (speaks && speaks !== x[0]) { return; } var hit = wanted && fits === x[0], b = button(x[1], function (me) { copy(REPLY[x[0]], me); }, "Copies the text of the acknowledgement"); b.lang = x[0]; if (hit) { b.className = "wanted"; } tool("receipt", b);
      if (hit) { tool("receipt", a.receipt ? valueNode("asked for", sourceOf(a.receipt, mail, a), "tag warn") : tag("asked for", "warn")); }
    });
    var search = askBox(c, a, rows); search.box.className = "wide"; tool("search", search.box);
    if (files.length) { tool("translate", button("Translate attachments", function (b) { later.textContent = "Translate attachments is not available yet. Nothing was sent."; }, "Not available yet")); rest.lastChild.className = "later"; }
    tool("copilot", button("Copy simple prompt for Copilot", function (b) { copy(PROMPT, b); }));
    if (done) { tool("result", button("Copy result", function (b) { copy(claudeText(a, mail.claude.answer, done.all), b); }, "Copies the whole result in Dutch")); }
    var later = el("p", { className: "muted wide", role: "status" }); rest.append(later); if (main.childNodes.length) { app.append(main); }
    var asked = a.asks.map(function (x) { var li = el("li", {}, valueNode(x.value, sourceOf(x, mail, a), "ask"), badge(x.value)); x.acts.forEach(function (t) { li.append(tag(t)); }); return li; });
    function shown(x) { return found(x, sourceOf(x, mail, a)); }
    function left(x) { return !x.top; }
    function alarm(x) { return !!x.warn; }
    // In view: what needs a look. Everything else that was found is one click away.
    var soon = a.dates.filter(function (d) { return d.near && !d.earlier && !(a.overview.deadline && d === a.overview.deadline.found) && !(done && done.rows.some(function (r) { return r[1] === d.value; })); }), refs = a.ownRefs.concat(a.otherRefs).filter(left), nums = a.numbers.filter(left);
    section("Other deadline dates", soon.map(shown)); section("Check these", (done ? done.aside.map(function (x) { return el("li", {}, el("span", { className: "muted", textContent: x.field + ": " }), valueNode(x.value, x.open), tag("not supported", "bad"), x.reason ? el("span", { className: "context", textContent: x.reason }) : null); }) : []).concat(refs.concat(nums).filter(alarm).map(shown)));
    var dates = a.dates.filter(function (d) { return soon.indexOf(d) < 0 && !(a.overview.deadline && d === a.overview.deadline.found); }).slice(0, 25), calm = function (x) { return !x.warn; }, facts = a.facts.filter(left);
    refs = refs.filter(calm); nums = nums.filter(calm);
    var count = refs.length + nums.length + dates.length + a.periods.length + facts.length + a.publications.length + files.filter(function (f) { return !special(f); }).length, more = el("details", { className: "more wide", id: "more" }, el("summary", { textContent: "More from this email" + (count ? " (" + count + ")" : "") }), info);
    section("Other references", refs.map(shown), more); section("Patent numbers", nums.map(shown), more); section("Dates", dates.map(shown), more); section("Periods, not calculated", a.periods.map(shown), more); section("Case data", facts.map(shown), more);
    var pubs = a.publications.filter(function (x) { var n = Numbers.find(x.value)[0], k = n && n.std.replace(/ ?[ABC]\d?$/, ""); return !k || !a.numbers.some(function (y) { return (y.key || y.value).toUpperCase().replace(/\s/g, "").replace(/[ABC]\d?$/, "") === k.toUpperCase().replace(/\s/g, ""); }); });
    if (done) { section("Requests, literally", asked, more); }
    section("Publications in files", pubs.map(function (x) { var li = shown(x); var n = Numbers.find(x.value)[0], e = n && n.links.filter(function (l) { return l.id === "esp"; })[0]; li.insertBefore(el("a", { href: e ? e.url : "https://worldwide.espacenet.com/patent/search?q=pn=" + x.value, target: "_blank", rel: "noreferrer noopener", textContent: "Espacenet" }), li.children[2]); return li; }), more);
    // Outlook lists the attachments itself. In view: what it does not show, so the contents of a ZIP, a possible invoice and files that could not be read.
    function special(f) { var got = mail.read.filter(function (t) { return t.id === f.id; }); return isInvoice(f.name) || (/\.zip$/i.test(f.name) && got.length > 0) || got.some(function (t) { return t.language || (t.error && !/skipped$/.test(t.error)); }); }
    function fileRow(f) { return attachmentRow(item, f, mail, mySeq, done && mail.claude.answer.role ? mail.claude.answer.role === "Agent" : a.overview.category === AGENT); }
    section("Attachments to note", files.filter(special).map(fileRow)); section("Attachments", files.filter(function (f) { return !special(f); }).map(fileRow), more);
    tool("more", more); tool("tech", check.tech); app.append(other, el("p", { className: "muted", textContent: "Click a value to see its source." + (done ? "" : " Found with fixed rules, without AI.") }));
    opened.forEach(function (id) { var d = document.getElementById(id); if (d) { d.open = true; } }); if (typing) { search.field.value = draft; search.field.focus(); }
  }

  function mail0(c) { return (c.mail.bodyError ? "no text" : c.mail.body.length + " characters") + ", " + c.mail.attachments.length + " attachments" + (c.mail.claude ? ", saved check" : ""); }
  async function update() {
    var mySeq = ++seq, item = null, c = null; clearWindow(); if (current && current.leave) { current.leave(); } current = null;
    try { item = Office.context.mailbox.item; } catch (e) { item = null; }
    if (!item) { notice("No email selected", "Select one email to see its details."); return; }
    if (item.itemType !== "message" || typeof item.subject !== "string") { notice("Not an email", "This panel only works with emails, not with drafts or appointments."); return; }
    var key = item.internetMessageId || item.itemId || ""; c = key && cases.get(key); if (c && c.mail.bodyError && !c.working) { cases.delete(key); c = null; }
    if (!c) {
      app.replaceChildren(el("p", { className: "muted", role: "status", textContent: "Reading email" }));
      try { var saved = await Saved.get(key), mail = await readMail(item); } catch (e) { if (mySeq === seq) { notice("This email could not be read", String(e.message || e), true); } return; }
      if (mySeq !== seq) { return; }
      mail.claude = saved && saved.claude; c = { key: key, mail: mail, scans: (saved && saved.scans) || {}, got: {}, read: !supports("1.8") || !mail.attachments.some(readable), status: "" };
    }
    c.item = item; c.drawn = false; if (c.failed && !c.working) { c.failed = false; c.read = false; c.got = {}; }
    if (key) { cases.delete(key); cases.set(key, c); if (cases.size > MAX_CASES) { var old = Array.from(cases.values()).filter(function (x) { return x !== c && !x.asked && !(x.working && x.loaded); })[0]; if (old) { old.dropped = true; cases.delete(old.key); } } }
    current = c; log("email opened: " + mail0(c)); render(c); work(c);
  }

  async function begin(info) {
    if (live) { return; } if (info && info.host) { dress(); } if (child && info && info.host) { live = true; startChild(); return; }
    if (!info || info.host !== "Outlook" || !Office.context.mailbox) { notice("Open this from Outlook", "This page only works as an add-in inside Outlook."); return; }
    live = true;
    try { Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, update, function () { /* Without this event the panel still works for the email it was opened on. */ }); } catch (e) { /* Same. */ }
    update();
  }
  function start() {
    app.before(el("div", { className: "version", textContent: VERSION, title: "Version of EP&C Mail Info" })); // Always in view, also when something goes wrong.
    if (!window.Office || typeof Office.onReady !== "function") { notice("Outlook connection not loaded", "The Microsoft file that this panel needs could not be loaded. Check the internet connection and open the panel again.", true); return; }
    app.replaceChildren(el("p", { className: "muted", role: "status", textContent: "Connecting to Outlook" }));
    setTimeout(function () { if (!live && !app.querySelector(".notice")) { notice("Outlook does not supply this email", "This is a known problem with some shared mailboxes in the installed Outlook. Open the same email in Outlook on the web and use the panel there.", true); } }, START_LIMIT);
    Office.onReady().then(begin);
  }
  window.EPCMailInfo = { theme: theme, analyse: analyse, inQuote: inQuote, asksReceipt: asksReceipt, report: function () { return report(current); }, listZip: listZip, prompt: PROMPT, claims: claims, buildContent: buildContent, review: review, notSent: notSent, mergedRows: mergedRows, flowAddress: flowAddress, glanceRows: glanceRows, readFile: readFile, showFile: showFile, htmlToText: htmlToText, fileKind: fileKind, numbers: Numbers.find }; // For tests only.
  start();
})();
