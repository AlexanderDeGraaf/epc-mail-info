/* The status block at the top, with the button "Check with AI". Grey is waiting, blue is busy, green is done, red is failed. */
import { startCheck, stopCheck } from "./cases.js";
import { whyNotRead } from "./documents.js";
import { button, context, el, small } from "./dom.js";
import { isReadable } from "./files.js";
import { reportButton } from "./notice.js";
import { currentFlow, flowAddress, rememberFlow } from "./storage.js";
import { dateAndTime } from "./text.js";

const SIGNS = { done: "\u2713", busy: "\u2026", failed: "!", partly: "!", todo: "" };
const isSkipped = (file) => /skipped$/.test(file.error || "");
const count = (number, word) => `${number} ${word}${number === 1 ? "" : "s"}`;

function readingStep(c) {
  const { mail } = c;
  const hasFiles = mail.attachments.some(isReadable);
  const good = mail.read.filter((file) => file.text);
  const bad = mail.read.filter((file) => file.error && !isSkipped(file) && !file.error.startsWith("also inside"));
  const scans = good.filter((file) => file.scan);
  const skipped = mail.read.filter(isSkipped);
  const partial = good.filter((file) => file.partial);
  const done = c.read && hasFiles && mail.read.length > 0;
  const attachments = done ? count(good.length, "attachment") : "";
  const notes = [
    bad.length ? `${bad.length} not readable, see below` : "",
    scans.length ? `${count(scans.length, "scan")} (OCR)` : "",
    partial.length ? `${partial.length} only the first part` : "",
    skipped.length ? `${skipped.length} skipped` : "",
  ];
  const note = done ? notes.filter(Boolean).join(", ") : "";
  const title = done && skipped.length ? "Skipped: claims, description, drawings and cited patents" : "";
  const state = (bad.length || partial.length) && done ? "partly" : "done";
  if (mail.bodyError) {
    return [
      { state: "failed", text: "Email text not received" },
      ...(attachments ? [{ state, text: `${attachments} read`, note, title }] : []),
    ];
  }
  if (attachments) {
    return [{ state, text: `Email and ${attachments} read`, note, title }];
  }
  return [{ state: "done", text: "Email read", note: hasFiles && c.read ? "Attachments cannot be read in this Outlook" : "" }];
}

/** What the AI did not see, apart from the files that the first step already mentions. */
function checkNote({ cut, left, answer }, mail) {
  const mentioned = (name) => whyNotRead(name) || mail.read.some((file) => file.name === name && file.error);
  const unseen = [...new Set([...left.map((line) => line.split(": ")[0]), ...answer.unread])].filter((name) => !mentioned(name));
  return [
    cut.length ? `Only the first part was sent of: ${cut.join(", ")}.` : "",
    unseen.length ? `Not seen by AI: ${unseen.join(", ")}.` : "",
  ]
    .filter(Boolean)
    .join(" ");
}

function checkStep(c, busyWith) {
  const { check, checkError } = c.mail;
  if (busyWith && c.asked && c.read) {
    return { state: "busy", text: busyWith, note: "Usually less than a minute. You can look at other emails." };
  }
  if (c.asked) {
    return { state: "todo", text: "AI check starts after reading" };
  }
  if (checkError) {
    return { state: "failed", text: "AI check failed", note: checkError };
  }
  if (check && c.read) {
    const moment = check.at ? `, ${dateAndTime(new Date(check.at))}` : "";
    return { state: "done", text: `Checked by AI in ${check.time} s${moment}`, note: checkNote(check, c.mail) };
  }
  return { state: "todo", text: "Not checked by AI" };
}

function steps(c, busyWith) {
  const attachments = busyWith ? { state: "busy", text: busyWith } : { state: "todo", text: "Attachments" };
  const waiting = c.mail.attachments.some(isReadable) && !c.read;
  return [...readingStep(c), ...(waiting ? [attachments] : []), checkStep(c, busyWith)];
}

function stepNode({ state, text, note, title }) {
  const sign = el("span", { className: "sign", textContent: SIGNS[state] });
  const words = el("span", {}, el("strong", { textContent: text }), note ? context(note) : null);
  const node = el("li", { className: state }, sign, words);
  if (title) {
    node.title = title;
  }
  return node;
}

function colour(c, busyWith) {
  if (busyWith) {
    return "busy";
  }
  if (c.mail.checkError) {
    return "failed";
  }
  return c.mail.check && c.read ? "done" : "idle";
}

/** A moving bar and the seconds. No percentage, because the AI does not report how far it is. */
function progress(c) {
  const time = el("span", { className: "time", "aria-hidden": "true" });
  const bar = el("div", { className: "loading", role: "progressbar", "aria-label": "Busy" }, el("div"));
  const tick = () => {
    time.textContent = `${Math.round((Date.now() - c.since) / 1000)} s`;
  };
  const clock = setInterval(() => (bar.isConnected ? tick() : clearInterval(clock)), 1000);
  tick();
  return { time, bar };
}

/** Asks for the address of the flow, once. */
function connectForm(onConnected) {
  const field = el("input", {
    type: "password",
    autocomplete: "off",
    placeholder: "https://\u2026api.powerplatform.com/\u2026",
    "aria-label": "Address of your flow",
  });
  const problem = small("");
  const connect = button("Connect", () => {
    const address = flowAddress(field.value);
    if (address) {
      onConnected(rememberFlow(address));
    } else {
      problem.textContent = "This is not an address of a Power Automate flow.";
    }
  });
  const explanation =
    "Paste the address of your flow once. It is remembered on this computer only, until you remove it under Other, Technical options.";
  return { field, nodes: [small(explanation), field, el("div", { className: "bar" }, connect), problem] };
}

/** Returns { box, start, clearMessage }. onConnected runs when the address was filled in. */
export function statusBox(c, onConnected) {
  const { mail } = c;
  const list = el("ul", { className: "steps" });
  const busy = el("div");
  const message = el("div");
  const start = button("Check with AI", check, {
    className: "primary",
    title: "Sends the text of this email and its attachments to your flow",
  });
  const stop = button("\u00d7", () => stopCheck(c), { className: "stop", title: "Stop the AI check", "aria-label": "Stop the AI check" });
  const box = el("div", { className: "claude", role: "status" }, list, start, stop, busy, message);
  let running = null;

  function draw(busyWith) {
    // Once checked, checking again is not needed. That button is under Technical options.
    start.hidden = !!c.asked || (!!mail.check && c.read && !mail.checkError);
    stop.hidden = !c.asked;
    box.className = ["claude", start.hidden ? "" : "action", c.asked ? "asked" : "", colour(c, busyWith)].filter(Boolean).join(" ");
    list.replaceChildren(...steps(c, busyWith).map(stepNode));
  }
  c.showStatus = (busyWith) => {
    draw(busyWith);
    if (!running) {
      running = progress(c);
      busy.replaceChildren(running.bar);
    }
    const step = list.querySelector("li.busy strong");
    if (step) {
      step.after(running.time);
    }
  };

  function check() {
    if (currentFlow()) {
      message.replaceChildren();
      startCheck(c);
      return;
    }
    const form = connectForm((kept) => {
      const text = kept ? "Connected. You can check this email now." : "Connected. Outlook does not let the panel remember the address.";
      message.replaceChildren(small(text));
      onConnected();
    });
    message.replaceChildren(...form.nodes);
    form.field.focus();
  }

  if (c.status) {
    c.showStatus(c.status);
  } else {
    draw("");
  }
  if (mail.checkError && !c.asked) {
    message.append(el("div", { className: "bar" }, reportButton()));
  }
  return { box, start: check, clearMessage: () => message.replaceChildren() };
}
