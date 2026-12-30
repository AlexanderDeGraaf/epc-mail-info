import { nearestDeadline, urgency } from "./deadline.js";
import { AGENT, INTERNAL, OUTGOING, PTO } from "./documents.js";
import { splitQuoted } from "./text.js";

const SIGNOFF =
  /(?:^|[.!?])\s*(?:(?:kind|best|warm|with kind|with best)?\s*regards(?=\s*(?:[,.!-]|\n|$))|(?:kind|best|warm) regards|yours (?:sincerely|faithfully|truly)|sincerely|met vriendelijke groet\w*|vriendelijke groet\w*|mit freundlichen gr\S*|best wishes|met groet|groet(?:en|jes)?(?=\s*(?:[,.!]|\n|$))|alvast (?:hartelijk )?(?:bedankt|dank)(?=\s*(?:[,.!]|\n|$))|mvg)\b/im;

// "For information" as the first words of an email, after an optional greeting.
const FYI =
  /^\s*(?:(?:hi|hello|hoi|hallo|dag|beste|dear|goedemorgen|goedemiddag)\b[^\n]{0,40}\n\s*)?(ter info(?:rmatie)?|ter kennisgeving|t\.?k\.?n\.?|f\.?y\.?i\.?|for (?:your )?info(?:rmation)?(?: only)?|zur (?:info(?:rmation)?|kenntnis(?:nahme)?))(?![a-z])/i;

/** The text above a signature, also when there is no closing line such as "Kind regards". A sentence that mentions an address or phone number is no signature. */
export function message(text) {
  const lines = core(text).split("\n");
  let i;
  let k;
  for (i = 0; i < lines.length; i++) {
    const rest = lines[i].replace(/[\w.+-]+@[\w.-]+\.\w+|(?:https?:\/\/|www\.)\S+|(?:\+|\b0)\d[\d ()-]{7,}/g, " ");
    if (!(rest !== lines[i] && (rest.match(/[a-z]{2,}/gi) || []).length <= 3) && !/^\s*(?:disclaimer\s*$|p\.?o\.? box\b)/i.test(lines[i])) {
      continue;
    }
    for (k = Math.max(0, i - 8); k < i; k++) {
      if (/^\s*[A-Z\u00c0-\u00de][A-Z\u00c0-\u00de'.-]+(?: [A-Z\u00c0-\u00de'.-]+){1,4}\s*$/.test(lines[k])) {
        break;
      }
    }
    return lines.slice(0, k).join("\n");
  }
  return lines.join("\n");
}

// Sentences that never ask for work, and polite openings that can be followed by a real request.
const NO_ASK =
  /do not hesitate|don.t hesitate|(?:any|further) questions?|feel free|intended recipient|notify the sender|delete (?:this|the) (?:e-?mail|message)|before printing|contact (?:us|me) (?:if|should)|please accept|aarzel niet|\bals (?:er|je|u|jullie)\b.{0,60}\b(?:onduidelijk|vragen|vraag)\b|unsubscribe|as you requested|zoals (?:u|je) vroeg|\b(?:ik|wij|we)\b(?! vernemen| ontvangen| horen)[^.]{0,30}\bgraag\b/i;

const OPENING = /\b(?:please|kindly)\s+(?:see|refer to|find)\b(?! out)/gi;

const ASK =
  /\b(?:please|kindly|could you|can you|would you|(?:let|send|provide|give) (?:us|me) (?:know|have|your|with|the|a)|instruct you|(?:you are|u wordt) (?:kindly )?(?:requested|asked|verzocht)|we (?:kindly )?(?:request|ask) (?:that )?you|verzoeken? (?:ik|wij|we|u|je)|advise us|inform us|await(?:ing)? your|we need your|we require your|your instructions (?:are|by)|graag|aub|svp|gelieve|laat (?:het )?(?:ons|mij|me) weten|(?:kun|kunt|wil|wilt) (?:je|jij|u|jullie)|in afwachting van uw|houd ons op de hoogte|bitte|teilen sie uns|wir erwarten ihre)\b/i;

const STATED = /\b(?:please|kindly) (?:be (?:advised|informed)|note)\b/i;

// Tells something, asks nothing.
const NO_ACTION =
  /\bno (?:further )?action (?:is )?(?:required|needed)\b|\bfor (?:your )?information(?: only)?\b|\bautomated notice\b|\bgeen actie (?:is )?(?:vereist|nodig)\b|\bter (?:info|informatie|kennisgeving)\b|\bfyi\b|\bnur zur information\b|\bkeine (?:weitere )?ma(?:\u00df|ss)nahme/i;

const DECIDE = /instructions?\b|instructies|\bproceed\b|\badvise\b|\bwhether\b|\bdecision\b|\bapprov\w+|\?\s*$/i;

const REPORTED =
  /\b(?:has|have) (?:now |already )?been (?:duly |successfully |timely )?(?:filed|submitted|lodged|paid|recorded|entered)\b|\bwe (?:have |confirm (?:that )?we have )?(?:duly |today |successfully )?(?:filed|submitted|lodged)\b|\bfiling report\b|\b(?:is|zijn|hebben|hebben wij|heb ik)\b[^.\n]{0,60}\bingediend\b|\beingereicht\b/i;

const RECEIPT =
  /\b(?:we|i) (?:hereby )?(?:acknowledge|confirm)(?: with thanks)? (?:the )?(?:safe )?receipt\b|\b(?:wij|ik) bevestig(?:en)? (?:hierbij )?(?:de )?(?:goede )?ontvangst\b|\bhierbij bevestig\w* (?:wij|ik)\b|\bsafely received\b/i;

const OFFICES = [
  "epo.org",
  "wipo.int",
  "uspto.gov",
  "rvo.nl",
  "boip.int",
  "jpo.go.jp",
  "kipo.go.kr",
  "cnipa.gov.cn",
  "dpma.de",
  "euipo.europa.eu",
];

const FIRM =
  /\b(?:LLP|law firm|law office|attorneys at law|patent attorneys|patent and trademark attorneys|IP firm|rechtsanw\S+|patentanw\S+|advogados|abogados|octrooigemachtigden)\b/i;

const ACTS = [
  ["filing", /\b(?:file|filing|refile|submit|lodge|indien\w*|einreich\w*)\b/i],
  [
    "validation",
    /\bvalidate\b|\bvalideer\w*|\bvalideren\b|\bvalidier\w*|\bvalidations? (?:in|of the (?:european )?patent|deadline|instructions?)\b|\b(?:national|patent) validations?\b/i,
  ],
  ["payment or status", /\b(?:pay|payment|fees?|annuity|renewal|betaal\w*|betalen|abandon\w*|withdraw\w*|lapse|intrekk\w*)\b/i],
  [
    "your instructions",
    /\b(?:your|further) instructions?\b|\binstruct us\b|\b(?:uw|je|jullie) instructies\b|\bhow (?:to|should we|you (?:wish|want|would like)(?: us)? to) proceed\b|\badvise (?:us|how|whether)\b/i,
  ],
  ["confirmation of receipt", /\b(?:confirm|acknowledge|bevestig\w*)\b[^.\n]{0,30}\b(?:receipt|ontvangst)\b/i],
];

function domain(address) {
  return (
    String(address || "")
      .toLowerCase()
      .split("@")[1] || ""
  );
}

function under(d, list) {
  return list.some((x) => d === x || d.slice(-x.length - 1) === `.${x}`);
}

function core(text) {
  const m = SIGNOFF.exec(text);
  return m && m.index > 0 ? text.slice(0, m.index + (/^[.!?]/.test(m[0]) ? 1 : 0)) : text;
}

export function findAsks(text) {
  // Line breaks inside a paragraph are layout, an empty line ends a sentence.
  return message(text)
    .split(
      /\n\s*\n|\n(?=\s*(?:[-\u2022*]|\d+[.)])\s)|(?<=[.!?])(?<![A-Z]\.[A-Z]\.)(?<!\b(?:No|Nr|Mr|Ms|Mrs|Dr|Art|Ref|Inc|Ltd)\.)\s+(?=[A-Z\u00c0-\u00dd])/,
    )
    .map((s) => s.replace(/\s+/g, " ").trim())
    .filter(
      (s) =>
        s.length > 8 && s.length < 600 && !NO_ASK.test(s) && (ASK.test(s.replace(OPENING, "")) || (/\?$/.test(s) && !/^https?:/.test(s))),
    )
    .filter((s, i, l) => !(/:$/.test(s) && i < l.length - 1))
    .slice(0, 8)
    .map((s) => ({
      value: s,
      info: STATED.test(s),
      acts: STATED.test(s) ? ["for information"] : ACTS.filter((a) => a[1].test(s)).map((a) => a[0]),
    }));
}

/** The automatic mail that delivers a document of the patent office: label lines with their values. */
export function findPostItem(subject, text) {
  const office = (/\b(EPO|OCNL)[ -]poststuk\b/i.exec(text) || /^\s*(EPO|OCNL)[ -]poststuk\b/i.exec(subject) || [])[1];
  if (!office) {
    return null;
  }
  const lines = text.split("\n");
  let fields = [];
  let cur = null;
  lines.forEach((l) => {
    const m = /^\s*(omschrijving|diary entry\s*\/\s*action|diary entry|actie[^:\n]{0,60})\s*(?::\s*(.*))?$/i.exec(l);
    if (m && (m[2] !== undefined || !/^actie\s+(?:is|van|voor|nodig)/i.test(l))) {
      cur = { label: m[1].trim(), value: (m[2] || "").trim(), gap: 0 };
      fields.push(cur);
    } else if (cur && l.trim()) {
      if (SIGNOFF.test(l) || (cur.value && cur.gap)) {
        cur = null;
      } else {
        cur.value += (cur.value ? "; " : "") + l.trim();
      }
    } else if (cur) {
      cur.gap = 1;
    }
  });
  fields = fields.filter((f) => f.value);
  if (!fields.length) {
    return null;
  } // Without the label lines it is an ordinary email about such a letter.
  return { office: office.toUpperCase(), fields, before: text.slice(0, Math.max(0, text.search(/\S[^\n]*\b(?:EPO|OCNL)[ -]poststuk\b/i))) };
}

/** The part of the email that really speaks: a colleague who only forwards something is skipped. */
export function findSpeaker(mail, parts) {
  const home = domain(mail.me);
  const from = domain((mail.from || {}).emailAddress);
  const internal = !!home && from === home;
  const out = { text: parts.own, address: (mail.from || {}).emailAddress || "", internal, forwarded: false, name: "" };
  const fyi = FYI.exec(parts.own);
  const own = message(parts.own).replace(/\s+/g, " ").trim();
  out.fyi = fyi ? fyi[1] : "";
  if (
    !internal ||
    !parts.earlier ||
    own.length > 160 ||
    findAsks(parts.own).length ||
    !(fyi || /^\s*(?:\[[^\]]*\]\s*)*(?:fw|fwd|doorst|wg)\s*:/i.test(mail.subject || ""))
  ) {
    return out;
  }
  const head = /^\s*(?:from|van|von|de)\s*:\s*(.*)$/im.exec(parts.earlier);
  if (!head) {
    return out;
  }
  const address = (/[\w.+-]+@[\w.-]+\w/.exec(head[1]) || [""])[0];
  const rest = parts.earlier.slice(head.index + head[0].length).split("\n");
  while (
    rest.length &&
    (!rest[0].trim() ||
      /^\s*(?:to|aan|an|cc|sent|date|verzonden|datum|gesendet|subject|onderwerp|betreff|importance|attachments|bijlagen)\s*:/i.test(
        rest[0],
      ))
  ) {
    rest.shift();
  }
  return {
    text: splitQuoted(rest.join("\n")).own,
    address,
    internal: !!address && domain(address) === home,
    forwarded: true,
    fyi: out.fyi,
    name: head[1].replace(/\s*[<\[(].*$/, "").trim() || address,
  };
}

const quoted = (match) => `\u201c${match[0].replace(/\s+/g, " ")}\u201d`;

/** An unknown sender from outside is an agent or a client: the rules cannot tell. */
function kindFromOutside(speaker, asks) {
  const from = domain(speaker.address);
  const text = core(speaker.text);
  const firm = FIRM.exec(speaker.text);
  const category = from && firm ? AGENT : "";
  const decisionAsked = asks.some((x) => DECIDE.test(x.value) && x.acts.join() !== "confirmation of receipt");
  const reported = !decisionAsked && REPORTED.exec(text);
  const receipt = !decisionAsked && RECEIPT.exec(text);
  if (reported || receipt) {
    return { kind: reported ? "Filing report" : "Confirmation", category, why: `the text says ${quoted(reported || receipt)}` };
  }
  if (!from) {
    return { kind: "Not determined", category, why: "no sender address available" };
  }
  return firm
    ? { kind: "Agent correspondence", category, why: `the text mentions \u201c${firm[0]}\u201d` }
    : { kind: "Agent or client", category, why: "external sender, the role is not stated" };
}

/** Who wrote it and what sort of message it is. */
function kindOfEmail(mail, speaker, asks, post) {
  const from = domain(speaker.address);
  const receivers = [...new Set(((mail.to || []).length ? mail.to : mail.cc || []).map((x) => domain(x.emailAddress)).filter(Boolean))];
  const automatic = !speaker.forwarded && /^(EPO|OCNL)[ -]?post\b/i.exec((mail.from || {}).displayName || "");
  if (post || automatic) {
    return {
      kind: "PTO communication",
      category: PTO,
      why: `automatic delivery of an ${post ? post.office : automatic[1].toUpperCase()} document`,
    };
  }
  if (under(from, OFFICES)) {
    return { kind: "PTO communication", category: PTO, why: `sent from ${from}` };
  }
  if (speaker.internal && !speaker.forwarded && receivers.length && !receivers.includes(domain(mail.me))) {
    return { kind: OUTGOING, category: "", why: `sent from your own organisation to ${receivers.slice(0, 3).join(", ")}` };
  }
  if (speaker.internal) {
    return asks.length
      ? { kind: "Internal instructions", category: INTERNAL, why: "a colleague asks something" }
      : { kind: "Internal correspondence", category: INTERNAL, why: "sent by a colleague, no request found" };
  }
  return kindFromOutside(speaker, asks);
}

function replyAsked(speaker, asks) {
  if (speaker.fyi && (speaker.forwarded || !asks.length)) {
    const start = asks.length && !speaker.internal ? "Check:" : "No,";
    return `${start} sent with \u201c${speaker.fyi}\u201d${asks.length ? ". The forwarded email does contain a request" : ""}`;
  }
  if (asks.length) {
    return "Yes, see the requests below";
  }
  const none = NO_ACTION.exec(core(speaker.text));
  return none ? `No, the text says \u201c${none[0]}\u201d` : "No request found";
}

export function overview(mail, speaker, found, post, dates) {
  const asks = found.filter((x) => !x.info);
  const view = kindOfEmail(mail, speaker, asks, post);
  if (speaker.forwarded) {
    view.why += ", in the forwarded email";
    view.forward = `${speaker.fyi ? "For information" : "Yes"}, original from ${speaker.name}`;
  }
  // A colleague who passes on or writes something "ter info" wants no action. An agent or office document keeps its own kind.
  if (speaker.fyi && speaker.internal && (speaker.forwarded || !asks.length)) {
    view.kind = "Information only";
    view.why = `a colleague ${speaker.forwarded ? "forwards" : "sends"} this with \u201c${speaker.fyi}\u201d`;
  }
  const deadline = nearestDeadline(mail, dates);
  return { ...view, reply: replyAsked(speaker, asks), deadline, urgency: deadline ? urgency(deadline.days) : "" };
}

const ACK =
  /\b(?:acknowledg\w*|confirm\w*)\b[^.\n]{0,40}\breceipt\b|\breceipt\b[^.\n]{0,25}\b(?:acknowledg|confirm)|\bbevestig\w*\b[^.\n]{0,40}\bontvangst\b|\bontvangst\b[^.\n]{0,40}\bbevestig|\bontvangstbevestiging\b|best\u00e4tig\w*[^.\n]{0,40}\b(?:empfang|erhalt)|\b(?:empfang|erhalt)\b[^.\n]{0,40}best\u00e4tig|accuser? r\u00e9ception|acusar? recibo/i;

/** Does the sender ask to acknowledge receipt? "We acknowledge receipt" and "filing receipt" do not count. */
export function asksReceipt(text) {
  const part = /[^.!?\n]+(?:\n(?=[a-z])[^.!?\n]+)*/g;
  let m;
  while ((m = part.exec(text))) {
    const t = m[0];
    if (
      ACK.test(t) &&
      !RECEIPT.test(t) &&
      !/\b(?:filing|official|electronic|payment|acknowledge?ment)\s+receipt\b/i.test(t) &&
      (ASK.test(t) ||
        /\b(?:appreciate|look forward|must|required?|need|merci|veuillez|por favor)\b/i.test(t) ||
        /^\s*(?:[-*\u2022]\s*)?(?:confirm|acknowledge|bevestig)/i.test(t))
    ) {
      return { at: m.index + t.length - t.trimStart().length, raw: t.trim() };
    }
  }
  return null;
}
