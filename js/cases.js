/* One case per email: reading its attachments and checking it with AI. Work goes on when the user looks at another email. */
import { askAI, buildMessage, claims, readAnswer } from "./ai.js";
import { analyse } from "./analyse.js";
import { MAX_CASES, MAX_FILES, MAX_ZIP } from "./config.js";
import { whyNotRead } from "./documents.js";
import { app, el } from "./dom.js";
import { extension, isReadable, readFile } from "./files.js";
import { log } from "./log.js";
import { notice } from "./notice.js";
import { attachmentBytes, pause, readMail, supports } from "./outlook.js";
import { outcome } from "./report.js";
import { session } from "./state.js";
import { deleteChecks, keepCheck, readCheck } from "./storage.js";
import { clearReference } from "./topbar.js";
import { clearWindow } from "./window.js";

const cases = new Map(); // By the id of the email, the oldest first.
let draw = () => {};

/** The panel tells how a case is drawn: draw(c, isNew). */
export function whenCaseChanges(action) {
  draw = action;
}

function refresh(c) {
  if (session.current === c) {
    draw(c);
  }
}
function setStatus(c, text) {
  c.status = text;
  if (session.current === c && c.showStatus) {
    c.showStatus(text);
  }
}
function keep(c) {
  if (!c.forgotten) {
    keepCheck({ key: c.key, at: Date.now(), claude: c.mail.check, scans: c.scans, edits: c.mail.edits }); // The name "claude" is that of the results that users already have.
  }
}
const seconds = (since) => Math.round((Date.now() - since) / 1000);

/** Gets one file from Outlook. That only works while the email is in view. Returns null when the user left. */
async function loadFile(c, file, name) {
  const left = new Promise((resolve) => {
    c.leave = () => resolve(null);
  });
  const started = Date.now();
  try {
    const bytes = await Promise.race([attachmentBytes(c.item, file), left]);
    log(bytes ? `${name} received in ${Date.now() - started} ms` : `${name} not received: other email selected`);
    return bytes && { bytes };
  } catch (error) {
    log(`${name} not received: ${error.message}`);
    return { error: error.message, failed: true };
  }
}

/** Returns false when the user left. Then it goes on when the user comes back. */
async function loadFiles(c, files) {
  for (const [i, file] of files.entries()) {
    if (c.loadedFiles[file.id]) {
      continue;
    }
    if (session.current !== c) {
      return false;
    }
    setStatus(c, "Reading attachments");
    const reason = whyNotRead(file.name) || (file.size > MAX_ZIP ? "larger than 25 MB" : "");
    const loaded = reason ? { error: reason } : await loadFile(c, file, `attachment ${i + 1} (${extension(file.name)})`);
    if (!loaded || (loaded.failed && session.current !== c)) {
      return false;
    }
    c.failed ||= !!loaded.failed;
    c.loadedFiles[file.id] = loaded;
  }
  return true;
}

async function readFiles(c, files) {
  const job = { urgent: () => session.current === c, stopped: () => c.dropped, tell: (text) => setStatus(c, text), scans: c.scans };
  const scansBefore = Object.keys(c.scans).length;
  const read = [];
  for (const file of files) {
    const { bytes, error } = c.loadedFiles[file.id];
    try {
      if (error) {
        throw new Error(error);
      }
      if (read.length >= MAX_FILES) {
        throw new Error(`limit of ${MAX_FILES} files reached`);
      }
      const parts = await readFile(file.name, bytes, MAX_FILES - read.length, job);
      read.push(...parts.map((part) => ({ ...part, id: file.id })));
    } catch (problem) {
      read.push({ name: file.name, id: file.id, error: problem.message });
    }
  }
  log(`attachments read: ${read.map(outcome).join(", ")}`);
  c.mail.read = read;
  c.mail.texts = read.filter((file) => !file.error);
  c.loadedFiles = {};
  c.read = true;
  if (Object.keys(c.scans).length !== scansBefore) {
    keep(c);
  }
}

async function check(c, signal) {
  const { mail } = c;
  const a = analyse(mail);
  const list = claims(a);
  const message = buildMessage(mail, a, list);
  const started = Date.now();
  setStatus(c, "AI is checking");
  log(`check started: ${JSON.stringify(message.content).length} characters, ${message.sent.length} attachments, ${message.cut.length} cut`);
  const answer = await askAI(message.content, signal);
  const entries = answer.entry ? `${answer.entry.length} to enter` : "no data entry part";
  log(
    `check answered in ${seconds(started)} s: ${answer.items.length} items, ${answer.evidence.length} quotes, ${answer.foreign.length} other language, ${entries}`,
  );
  const notSent = mail.read.map((file) => file.name).filter((name) => !message.sent.includes(name));
  mail.check = {
    answer,
    list,
    left: message.left,
    cut: message.cut,
    part: [...message.cut, ...notSent],
    time: seconds(started),
    at: Date.now(),
  };
  c.forgotten = false;
  keep(c);
}

async function readAttachments(c) {
  if (!c.asked && !c.mail.check) {
    await pause(500); // Who only clicks through a list of emails does not start anything.
  }
  const files = c.mail.attachments.filter(isReadable);
  if (session.current !== c || !(await loadFiles(c, files))) {
    return;
  }
  c.loaded = true;
  await readFiles(c, files);
  if (!c.asked) {
    c.status = "";
    refresh(c);
  }
}

async function checkWhenAsked(c) {
  while (c.asked && !c.dropped) {
    const stop = new AbortController();
    c.stop = stop;
    c.since ||= Date.now();
    c.mail.checkError = "";
    try {
      await check(c, stop.signal);
    } catch (error) {
      if (stop.signal.aborted) {
        continue; // Stopped by the user, who may have started again by now.
      }
      c.mail.checkError = String(error.message || error);
      log(`check failed after ${seconds(c.since)} s: ${c.mail.checkError}`);
    }
    c.asked = false;
    c.status = "";
    refresh(c);
  }
}

async function work(c) {
  if (c.working) {
    return;
  }
  c.working = true;
  c.since = Date.now();
  try {
    // Left and come back while a file was loading: then the reading starts again where it stopped.
    while (!c.read && session.current === c) {
      await readAttachments(c);
    }
    if (c.read) {
      await checkWhenAsked(c);
    }
  } catch (error) {
    log(`ERROR while reading: ${error.message || error}`);
    Object.assign(c, { read: true, asked: false, status: "" });
    c.mail.checkError = "Something went wrong while reading this email.";
    refresh(c);
  } finally {
    c.working = false;
    c.status = "";
  }
}

export function startCheck(c) {
  c.mail.checkError = "";
  c.asked = true;
  c.since = Date.now();
  c.showStatus(c.status || "Starting");
  work(c);
}

/** Keeps a value that the user changed, as long as the results are kept. It goes nowhere else. */
export function saveEdits(c, edits) {
  log(`values changed by the user: ${edits.length}`);
  c.mail.edits = edits;
  c.forgotten = false;
  keep(c);
  refresh(c);
}

/** Stops waiting for the AI. What was already sent stays sent, only its answer is not used. */
export function stopCheck(c) {
  log(`check stopped by the user after ${seconds(c.since)} s`);
  c.asked = false;
  if (c.stop) {
    c.stop.abort();
  }
  if (c.read) {
    c.status = "";
  }
  refresh(c);
}

export async function forgetResults() {
  await deleteChecks();
  cases.forEach((c) => {
    c.mail.check = null;
    c.mail.edits = [];
    c.scans = {};
    c.forgotten = true;
  });
  refresh(session.current);
}

/** Keeps the last few emails. One that is still being checked stays. */
function remember(c) {
  if (!c.key) {
    return;
  }
  cases.delete(c.key);
  cases.set(c.key, c);
  if (cases.size > MAX_CASES) {
    const oldest = [...cases.values()].find((x) => x !== c && !x.asked && !(x.working && x.loaded));
    if (oldest) {
      oldest.dropped = true;
      cases.delete(oldest.key);
    }
  }
}

/** Results that were saved by version 1.15 or older have "of" where it is now "for". Can go in February 2027. */
function restoreCheck(saved) {
  const evidence = (saved.answer.evidence || []).map((x) => ({ ...x, for: x.for || x.of }));
  return { ...saved, answer: readAnswer({ ...saved.answer, evidence }) };
}

async function openCase(item, key, stillOpen) {
  const saved = await readCheck(key);
  const mail = await readMail(item, stillOpen);
  mail.check = saved && saved.claude ? restoreCheck(saved.claude) : null;
  mail.edits = (saved && saved.edits) || [];
  const nothingToRead = !supports("1.8") || !mail.attachments.some(isReadable);
  return { key, mail, scans: (saved && saved.scans) || {}, loadedFiles: {}, read: nothingToRead, status: "" };
}

function selectedItem() {
  try {
    return Office.context.mailbox.item;
  } catch {
    return null;
  }
}

/** Returns a function that tells whether the user is still at the email that is opened now. */
function leaveCurrent() {
  session.visit += 1;
  const { visit, current } = session;
  if (current && current.leave) {
    current.leave();
  }
  session.current = null;
  clearReference();
  clearWindow();
  return () => visit === session.visit;
}

/** Another email was selected, or the user asks to try again. */
export async function openSelected() {
  const stillOpen = leaveCurrent();
  const item = selectedItem();
  if (!item) {
    notice("No email selected", "Select one email to see its details.");
    return;
  }
  if (item.itemType !== "message" || typeof item.subject !== "string") {
    notice("Not an email", "This panel only works with emails, not with drafts or appointments.");
    return;
  }
  const key = item.internetMessageId || item.itemId || "";
  let c = key && cases.get(key);
  if (!c || (c.mail.bodyError && !c.working)) {
    app.replaceChildren(el("p", { className: "muted", role: "status", textContent: "Reading email" }));
    try {
      c = await openCase(item, key, stillOpen);
    } catch (error) {
      if (stillOpen()) {
        notice("This email could not be read", String(error.message || error), true);
      }
      return;
    }
    if (!stillOpen()) {
      return;
    }
  }
  c.item = item;
  c.drawn = false;
  if (c.failed && !c.working) {
    Object.assign(c, { failed: false, read: false, loadedFiles: {} });
  }
  remember(c);
  session.current = c;
  const text = c.mail.bodyError ? "no text" : `${c.mail.body.length} characters`;
  log(`email opened: ${text}, ${c.mail.attachments.length} attachments${c.mail.check ? ", saved check" : ""}`);
  draw(c, true);
  work(c);
}
