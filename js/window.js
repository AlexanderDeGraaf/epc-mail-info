/* A second Outlook window that shows the source next to the panel. Outlook decides where it opens, the user can move it.
   The text goes there through Outlook itself, not over the internet. */
import { toBase64 } from "./bytes.js";
import { readSetting, writeSetting } from "./storage.js";
import { isSourceWindow } from "./viewer.js";

const SETTING = "epc-mail-info-window";
const START_TIME = 12000;
const PART_SIZE = 240000; // Outlook limits the size of one message, so a file goes in parts.

let win = null; // { view, showHere, dialog, ready, files, timer }

export function canUseWindow() {
  try {
    return (
      !isSourceWindow &&
      typeof Office.context.ui.displayDialogAsync === "function" &&
      Office.context.requirements.isSetSupported("DialogApi", "1.2")
    );
  } catch {
    return false;
  }
}
export const wantsWindow = () => canUseWindow() && readSetting(SETTING) !== "no";
export function chooseWindow(on) {
  writeSetting(SETTING, on ? "" : "no");
  if (!on) {
    closeWindow();
  }
}

function closeWindow() {
  if (!win) {
    return;
  }
  const { timer, dialog } = win;
  win = null;
  clearTimeout(timer);
  try {
    if (dialog) {
      dialog.close();
    }
  } catch {
    // Already closed.
  }
}

/** The window does not work: show the source in the panel after all. */
function giveUp(failed) {
  if (win === failed) {
    closeWindow();
    failed.showHere();
  }
}

/** Sends a file once. Returns its number. */
function sendFile(target, bytes) {
  const known = target.files.indexOf(bytes);
  if (known >= 0) {
    return known;
  }
  const id = target.files.push(bytes) - 1;
  const count = Math.ceil(bytes.length / PART_SIZE) || 1;
  for (let i = 0; i < count; i++) {
    const data = toBase64(bytes.subarray(i * PART_SIZE, (i + 1) * PART_SIZE));
    target.dialog.messageChild(JSON.stringify({ kind: "part", id, i, n: count, data }));
  }
  return id;
}

function sendView(target) {
  try {
    const { bytes, ...view } = target.view;
    if (bytes) {
      view.file = sendFile(target, bytes);
    }
    target.dialog.messageChild(JSON.stringify(view));
  } catch {
    giveUp(target);
  }
}

function onMessage(opened, message) {
  if (win !== opened) {
    return;
  }
  if (message === "ready") {
    clearTimeout(opened.timer);
    opened.ready = true;
    opened.files = [];
    sendView(opened);
  } else if (message === "close") {
    closeWindow();
  }
}

function openWindow(opened) {
  const dark = document.documentElement.hasAttribute("data-dark") ? "&dark=1" : "";
  const address = new URL(`mailinfo.html?source=1${dark}`, document.baseURI).href;
  Office.context.ui.displayDialogAsync(address, { height: 80, width: 45, displayInIframe: false }, (result) => {
    if (result.status !== "succeeded") {
      giveUp(opened);
      return;
    }
    if (win !== opened) {
      result.value.close();
      return;
    }
    opened.dialog = result.value;
    opened.dialog.addEventHandler("dialogMessageReceived", (event) => onMessage(opened, event.message));
    opened.dialog.addEventHandler("dialogEventReceived", () => {
      if (win === opened) {
        clearTimeout(opened.timer);
        win = null;
      }
    });
  });
}

/** Shows a view in the second window, and opens that window when needed. Without a window the view comes in the panel. */
export function showInWindow(view, showHere) {
  if (!wantsWindow()) {
    showHere();
    return;
  }
  if (win) {
    Object.assign(win, { view, showHere });
    if (win.ready) {
      sendView(win);
    }
    return;
  }
  const opened = { view, showHere, dialog: null, ready: false, files: [], timer: 0 };
  win = opened;
  opened.timer = setTimeout(() => giveUp(opened), START_TIME);
  try {
    openWindow(opened);
  } catch {
    giveUp(opened);
  }
}

/** Another email: nothing of the previous one stays in the second window. */
export function clearWindow() {
  if (!win) {
    return;
  }
  Object.assign(win, { view: { kind: "clear" }, showHere() {} });
  if (win.ready) {
    sendView(win);
  }
  if (win) {
    win.files = [];
  }
}
