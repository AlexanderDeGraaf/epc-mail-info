/*
 * EP&C Mail Info. Shows what can be read from the selected email with fixed rules, and checks it with AI when the user asks for that.
 *
 *  - Read-only: calls no Outlook function that changes, moves, sends or deletes anything.
 *  - Everything runs on this computer. The PDF reader (pdf.js) and the scan reader (Tesseract) come from this same website.
 *  - One exception, only after a click on "Check with AI": the text of the email and its attachments, and what was found, go to the
 *    Power Automate flow that the user connected, and from there to the AI. Files themselves are not sent.
 *  - The address of that flow, the answers of the AI and the text of scans are kept in the browser storage of this computer. The answers
 *    and scans for 7 days. The address is never part of this code, because this website is public.
 *  - Register links open only after a click. The register then receives the patent number and nothing else.
 *  - What the rules find are candidates, not conclusions. Deadlines are never calculated.
 *
 * Where to find what: README.md.
 */
import { openSelected, whenCaseChanges } from "./cases.js";
import { startSourceWindow } from "./child.js";
import { START_LIMIT, VERSION } from "./config.js";
import { app, el } from "./dom.js";
import { notice } from "./notice.js";
import { showCase, showWaiting } from "./panel.js";
import { startTheme } from "./theme.js";
import { isSourceWindow, whenViewerCloses } from "./viewer.js";

let started = false;

async function begin({ host } = {}) {
  if (started) {
    return;
  }
  if (host !== "Outlook" || !(Office.context.mailbox || isSourceWindow)) {
    notice("Open this from Outlook", "This page only works as an add-in inside Outlook.");
    return;
  }
  started = true;
  startTheme();
  if (isSourceWindow) {
    startSourceWindow();
    return;
  }
  whenCaseChanges(showCase);
  whenViewerCloses(showWaiting);
  try {
    Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, openSelected, () => {});
  } catch {
    // Without this event the panel still works for the email it was opened on.
  }
  openSelected();
}

function start() {
  app.before(el("div", { className: "version", textContent: VERSION, title: "Version of EP&C Mail Info" })); // Always in view, also when something goes wrong.
  if (!window.Office || typeof Office.onReady !== "function") {
    const help = "The Microsoft file that this panel needs could not be loaded. Check the internet connection and open the panel again.";
    notice("Outlook connection not loaded", help, true);
    return;
  }
  app.replaceChildren(el("p", { className: "muted", role: "status", textContent: "Connecting to Outlook" }));
  setTimeout(() => {
    if (!started && !app.querySelector(".notice")) {
      const help =
        "This is a known problem with some shared mailboxes in the installed Outlook. Open the same email in Outlook on the web and use the panel there.";
      notice("Outlook does not supply this email", help, true);
    }
  }, START_LIMIT);
  Office.onReady().then(begin);
}
start();
