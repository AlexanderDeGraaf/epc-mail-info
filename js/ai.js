/* "Check with AI": what goes to the Power Automate flow of the user, and what comes back. The instruction itself is in the scheduled task. */
import { MAX_SEND, WAIT } from "./config.js";
import { receivedOn } from "./deadline.js";
import { isReadable } from "./files.js";
import { currentFlow } from "./storage.js";
import { dateAndTime, person } from "./text.js";

/** What the rules found, numbered, so that the AI can answer per item. */
export function claims(a) {
  const list = [];
  const add = (field, found, value = found.value) => {
    if (!found.earlier && list.length < 60) {
      list.push({ id: String(list.length + 1), field, value, found_in: found.where || "" });
    }
  };
  a.ownRefs.slice(0, 20).forEach((x) => add("EP&C ref.", x)); // A list of a whole family must leave room for the other data.
  a.otherRefs.forEach((x) => add("Their ref.", x));
  a.numbers.forEach((x) => add("Number", x));
  a.facts.forEach((x) => {
    const field = /^(?:Application|Patent) number$/.test(x.label) ? "Number" : x.label;
    const known = list.some((claim) => claim.field === field && claim.value === x.value);
    if (/^(?:Number|Title|Applicant|Inventor|Filing date|Priority|Grant date)$/.test(field) && !known) {
      add(field, x);
    }
  });
  const { deadline } = a.overview;
  if (deadline) {
    add("Deadline", deadline.found, deadline.shown.replace(" or ", " of "));
  }
  return list;
}

/** Length as it is sent: a line break or a quotation mark takes two characters. */
const sentLength = (text) => JSON.stringify(text).length;
function shorten(text, max) {
  let short = text;
  while (sentLength(short) > max) {
    const ratio = Math.min(0.98, max / sentLength(short));
    short = short.slice(0, Math.floor(short.length * ratio)).replace(/[\uD800-\uDBFF]$/, ""); // No half emoji at the end.
  }
  return short;
}

const HEADING = 350; // Room for the lines above the text of an attachment.

/** Small files go whole, long ones share the room that is left. */
function divideRoom(files, room) {
  const sent = new Map();
  let left = room;
  [...files]
    .sort((x, y) => sentLength(x.text) - sentLength(y.text))
    .forEach((file, i) => {
      const share = Math.floor(left / (files.length - i)) - HEADING - sentLength(file.name);
      const text = share < 400 ? "" : shorten(file.text, share);
      if (text) {
        left -= sentLength(text) + sentLength(file.name) + HEADING;
      }
      sent.set(file, text);
    });
  return sent;
}

function attachmentText(file, text) {
  return [
    `ATTACHMENT: ${file.name}`,
    file.scan ? "\nThis is a scan, read with OCR. Single characters can be wrong. Quote it as it stands here." : "",
    file.language ? `\nNot in Dutch or English, according to the program: ${file.language}.` : "",
    `\n\n${text}`,
  ].join("");
}

/** The email and the text of the attachments, shortened to fit in the room. Returns { body, files: [{ file, text }], left, cut }. */
export function fitTexts(mail, a, room) {
  const files = mail.read
    .filter((file) => file.text)
    .map((file) => ({
      ...file,
      text: file.text
        .replace(/[ \t]+/g, " ")
        .replace(/\s*[\n\f]\s*/g, "\n")
        .trim(),
    }));
  const left = [
    ...mail.read.filter((file) => !file.text).map((file) => `${file.name}: ${file.error}`),
    ...mail.attachments.filter((file) => !file.inline && !isReadable(file)).map((file) => `${file.name}: this file type is not read`),
  ];
  const cut = [];

  // The email goes first. It is only cut when the attachments need the room too, and keeps at least 60%.
  const needed = files.reduce((total, file) => total + sentLength(file.text) + sentLength(file.name) + HEADING, 0);
  const body = shorten(a.body, Math.max(room - needed, Math.floor(room * 0.6)));
  if (body !== a.body) {
    cut.push("email");
  }
  const texts = divideRoom(files, room - sentLength(body));
  texts.forEach((text, file) => {
    if (!text) {
      left.push(`${file.name}: no room left`);
    } else if (text !== file.text) {
      cut.push(file.name);
    }
  });
  const sent = files.filter((file) => texts.get(file)).map((file) => ({ file, text: texts.get(file) }));
  return { body, files: sent, left, cut };
}

/** Text only: the email, the text of the attachments and the found data. Returns { content, sent, left, cut }. */
export function buildMessage(mail, a, list) {
  const to = shorten((mail.to || []).map(person).join("; "), 1000);
  const head = `EMAIL\nSubject: ${mail.subject}\nFrom: ${person(mail.from)}\nTo: ${to}\nReceived: ${dateAndTime(receivedOn(mail))}\n\n`;
  const data = `DATA FOUND BY THE PROGRAM\n${JSON.stringify(list)}`;
  const room = MAX_SEND - 3000 - sentLength(head) - sentLength(data);
  const { body, files, left, cut } = fitTexts(mail, a, room);
  const notes = [
    left.length ? `Attachments that you do not get: ${shorten(left.join("; "), 1500)}\n\n` : "",
    cut.length ? `Only the first part is included of: ${shorten(cut.join("; "), 1000)}\n\n` : "",
  ].join("");
  const parts = [head + body, ...files.map(({ file, text }) => attachmentText(file, text)), notes + data];
  return { content: parts.map((text) => ({ type: "text", text })), sent: files.map(({ file }) => file.name), left, cut };
}

/** signal stops it when the user no longer wants to wait. As plain text, because a browser first asks permission for JSON and a flow does not answer that question. */
async function callFlow(content, signal) {
  const stop = new AbortController();
  const timer = setTimeout(() => stop.abort(), WAIT);
  signal.addEventListener("abort", () => stop.abort());
  try {
    const answer = await fetch(currentFlow(), {
      method: "POST",
      headers: { "Content-Type": "text/plain;charset=UTF-8" },
      body: JSON.stringify({ action: "CHECK_EMAIL", content }),
      signal: stop.signal,
      credentials: "omit",
      referrerPolicy: "no-referrer",
      redirect: "error",
    });
    return { ok: answer.ok, status: answer.status, text: await answer.text() };
  } catch {
    throw new Error(
      stop.signal.aborted
        ? "No answer within two minutes. Look at the run in Power Automate."
        : "The flow could not be reached, or its answer was blocked. Check the address and the header Access-Control-Allow-Origin in the Response action.",
    );
  } finally {
    clearTimeout(timer);
  }
}

export async function askAI(content, signal) {
  const { ok, status, text } = await callFlow(content, signal);
  let data;
  try {
    data = JSON.parse(text);
  } catch {
    throw new Error(
      text
        ? `The flow gave no readable answer (status ${status}). Look at the run in Power Automate.`
        : `The flow gave an empty answer (status ${status}). The AI probably did not answer in time. Look at the run in Power Automate.`,
    );
  }
  const error = data && data.error;
  const reason = error && (typeof error === "string" ? error : error.message || "unknown reason");
  if (reason === "No answer from the routine") {
    throw new Error("The AI did not answer in time, or could not deliver the answer. Look at the last run of the scheduled task.");
  }
  if (reason || !ok) {
    throw new Error(`The flow reported an error (status ${status})${reason ? `: ${String(reason).slice(0, 300)}` : "."}`);
  }
  if (!data || !Array.isArray(data.items)) {
    throw new Error("The answer of the AI does not have the agreed form.");
  }
  return readAnswer(data);
}

// The words of the EP&C mail assessment skill: the role of the sender, never a name, and the kind of work.
const ROLE = /^(?:Client|Agent|Colleague|EPO(?: \((?:ISA|IPEA)\))?|OCNL|USPTO|WIPO|[A-Z]{2} patent authority)$/;
const TYPE = /^(?:Instructions|Request|Filing report|Confirmation|Office communication|Correspondence|Information only)$/;
const VERDICT = /^(?:confirmed|corrected|not_supported|added)$/;

const asText = (value) => (typeof value === "string" ? value.trim().slice(0, 2000) : "");
const allowed = (value, pattern) => (pattern.test(asText(value)) ? asText(value) : "");
/** A list of objects of which only the named fields are taken over, as text. */
function readList(list, max, fields) {
  return (Array.isArray(list) ? list : []).slice(0, max).map((x) => Object.fromEntries(fields.map((name) => [name, asText(x && x[name])])));
}

/** Takes over only the agreed fields. */
export function readAnswer(data) {
  return {
    role: allowed(data.role, ROLE),
    type: allowed(data.type, TYPE),
    language: allowed(data.language, /^(?:nl|en|other)$/),
    samenvatting: asText(data.samenvatting),
    document: asText(data.document),
    gevraagd: asText(data.gevraagd),
    let_op: asText(data.let_op),
    items: readList(data.items, 200, ["id", "field", "verdict", "value", "quote", "source", "reason"]).filter(
      (x) => x.value && VERDICT.test(x.verdict),
    ),
    evidence: readList(data.evidence, 40, ["for", "quote", "source"]).filter((x) => x.for && x.quote),
    // An answer from before this part existed has no "entry". An empty list means that there is nothing to enter.
    entry: Array.isArray(data.entry)
      ? readList(data.entry, 20, ["field", "value", "why", "quote", "source"]).filter((x) => x.field && x.value)
      : null,
    foreign: readList(data.foreign, 20, ["source", "language", "relevant", "quote"]).filter((x) => x.source),
    unread: (Array.isArray(data.unread) ? data.unread : []).map(asText).filter(Boolean),
  };
}
