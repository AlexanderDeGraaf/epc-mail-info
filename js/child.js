/* What runs inside the separate source window: it waits for a view from the panel and shows it. */
import { fromBinary } from "./bytes.js";
import { notice } from "./notice.js";
import { viewPdf, viewText } from "./viewer.js";

let files = [];
let waiting = null;

function showEmpty() {
  files = [];
  waiting = null;
  notice("No source selected", "Click a value or an AI mark in the panel to see its source here.");
}

function receivePart({ id, i, n, data }) {
  if (!files[id] || files[id].parts.length !== n) {
    files[id] = { parts: new Array(n), got: 0 };
  }
  if (files[id].parts[i] === undefined) {
    files[id].got += 1;
  }
  files[id].parts[i] = data;
}

function show() {
  if (!waiting) {
    return;
  }
  if (waiting.kind === "text") {
    viewText(waiting);
    return;
  }
  const file = files[waiting.file];
  if (file && file.got === file.parts.length) {
    const view = waiting;
    waiting = null;
    viewPdf({ ...view, bytes: fromBinary(file.parts.map(atob).join("")) });
  }
}

function receive(event) {
  let message;
  try {
    message = JSON.parse(event.message);
  } catch {
    return;
  }
  if (message.kind === "clear") {
    showEmpty();
  } else if (message.kind === "part") {
    receivePart(message);
    show();
  } else if (message.kind === "text" || message.kind === "pdf") {
    waiting = message;
    show();
  }
}

export function startSourceWindow() {
  Office.context.ui.addHandlerAsync(Office.EventType.DialogParentMessageReceived, receive, () => Office.context.ui.messageParent("ready"));
}
