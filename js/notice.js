/* A message in place of the email, for example when nothing is selected. */
import { app, copy, el } from "./dom.js";
import { log } from "./log.js";
import { report } from "./report.js";
import { session } from "./state.js";
import { clearReference } from "./topbar.js";
import { closeViewer } from "./viewer.js";

export function reportButton() {
  const button = el("button", { type: "button", textContent: "Copy report" });
  button.onclick = () => copy(report(session.current), button);
  return button;
}

export function notice(title, text, withReport) {
  closeViewer();
  clearReference();
  const box = el("div", { className: "notice", role: "status" }, el("strong", { textContent: title }), el("div", { textContent: text }));
  if (withReport) {
    log(`shown: ${title}. ${text}`);
    box.append(el("div", { className: "bar" }, reportButton()));
  }
  app.replaceChildren(box);
}
