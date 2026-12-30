/* "Copy report": versions, sizes, times and errors. Never a text, name, reference or address from an email. */
import { VERSION } from "./config.js";
import { extension } from "./files.js";
import { LOG, clean } from "./log.js";
import { supports } from "./outlook.js";
import { currentFlow, writeSetting } from "./storage.js";
import { size } from "./text.js";
import { currentLook } from "./theme.js";
import { canUseWindow, wantsWindow } from "./window.js";

function canStore() {
  const name = "epc-mail-info-try";
  const kept = writeSetting(name, "1");
  writeSetting(name, "");
  return kept;
}

/** How reading a file went, without its name. */
export function outcome(file) {
  const kind = extension(file.name);
  if (!file.error) {
    return [`${kind} ${file.text.length} characters`, file.scan ? file.note : "", file.language].filter(Boolean).join(", ");
  }
  if (/skipped$/.test(file.error)) {
    return `${kind} skipped`;
  }
  return `${kind} ${/^also inside|more file/.test(file.error) ? "other files inside" : file.error}`;
}

function attachmentText(file) {
  return `${extension(file.name)} ${size(file.size)}${file.inline ? " inline" : ""}${file.type === "file" ? "" : ` ${clean(file.type)}`}`;
}

function checkText(check) {
  if (!check) {
    return "none";
  }
  const { answer, time, at } = check;
  const date = at ? new Date(at).toISOString() : "";
  return `${time} s, ${date}, ${answer.items.length} items, role ${answer.role ? "given" : "missing"}, language ${answer.language || "missing"}`;
}

function emailLines(c) {
  const { mail } = c;
  const reading = c.read ? mail.read.map(outcome).map(clean).join(", ") || "nothing to read" : c.status || "not finished";
  return [
    ["Email text", mail.bodyError ? `not received: ${clean(mail.bodyError)}` : `${mail.body.length} characters`],
    ["Attachments", mail.attachments.map(attachmentText).join(", ") || "none"],
    ["Reading", reading],
    ["AI check", checkText(mail.check)],
    ...(mail.checkError ? [["Last error", clean(mail.checkError)]] : []),
  ];
}

export function report(c) {
  const outlook = (window.Office && Office.context && Office.context.diagnostics) || {};
  const flow = currentFlow();
  const lines = [
    ["EP&C Mail Info", `${VERSION}, ${new Date().toISOString()}`],
    ["Outlook", [outlook.host, outlook.platform, outlook.version].filter(Boolean).join(", ") || "unknown"],
    ["Mailbox versions", ["1.1", "1.3", "1.5", "1.8", "1.10", "1.13", "1.15"].filter(supports).join(", ") || "none"],
    ["Browser", clean(navigator.userAgent)],
    ["Processors", navigator.hardwareConcurrency || "unknown"],
    ["Panel width", window.innerWidth],
    ["Look", `${currentLook() || "outlook"}, ${document.documentElement.hasAttribute("data-dark") ? "dark" : "light"}`],
    ["Can remember", canStore() ? "yes" : "no"],
    ["Flow", flow ? `connected, ${new URL(flow).hostname.split(".").slice(-3).join(".")}` : "not connected"],
    ["Source window", !canUseWindow() ? "not available" : wantsWindow() ? "on" : "off"],
    ...(c ? emailLines(c) : []),
  ];
  return [...lines.map(([name, value]) => `${name}: ${value}`), "", "Steps:", ...(LOG.length ? LOG : ["none"])].join("\n");
}
