/* Opens the place where a value was found, in the separate window or in the panel. */
import { scanBoxes } from "./ocr.js";
import { person } from "./text.js";
import { viewPdf, viewText } from "./viewer.js";
import { showInWindow } from "./window.js";

export function showText(title, text, at = 0, length = 0) {
  const view = { kind: "text", title, text, at, length };
  showInWindow(view, () => viewText(view));
}
export function showPdf(view) {
  showInWindow({ kind: "pdf", ...view }, () => viewPdf(view));
}

/** at and length are places in the whole text of the file, where a form feed ends each page. */
export function showFile(file, at = 0, length = 0) {
  const text = file.text || "";
  if (!/\.pdf$/i.test(file.name)) {
    showText(file.name, text, at, length);
    return;
  }
  const before = text.slice(0, at);
  const page = before.split("\f").length;
  const lastBreak = before.lastIndexOf("\f");
  const from = lastBreak < 0 ? at : before.length - lastBreak - 2; // A page starts after the form feed and a line break.
  showPdf({ title: file.name, bytes: file.bytes, page, from, length, boxes: file.scan && scanBoxes(file.scan[page], from, length) });
}

/** source is { text, file }, without a file for the email itself. */
export function openText({ file, text }, at, length) {
  return () => (file ? showFile(file, at, length) : showText("Email", text, at, length));
}

export const emailHead = (mail) => `Subject: ${mail.subject || ""}\nFrom: ${person(mail.from || {})}\n\n`;

/** Returns what to do on a click, or null when there is nothing to open. */
export function sourceOf(found, mail, a) {
  const source = found && found.src;
  if (!source || !found.raw) {
    return null;
  }
  const { length } = found.raw;
  if (source.from) {
    return () => showFile(source.from, found.at, length);
  }
  const head = emailHead(mail);
  if (source.where === "subject") {
    return () => showText("Email", head + a.body, "Subject: ".length + found.at, length);
  }
  return typeof source.base === "number" ? () => showText("Email", head + a.body, head.length + source.base + found.at, length) : null;
}
