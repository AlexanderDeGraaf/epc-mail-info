/* Technical options: settings that are hardly ever needed. */
import { forgetResults } from "./cases.js";
import { KEEP_DAYS } from "./config.js";
import { button, context, el, small } from "./dom.js";
import { reportButton } from "./notice.js";
import { COPILOT_LIMITS, chooseCopilotLimit, copilotLimit, currentFlow, rememberFlow } from "./storage.js";
import { chooseLook, currentLook } from "./theme.js";
import { canUseWindow, chooseWindow, wantsWindow } from "./window.js";

/** Asks first, in the place of the button. A pop-up of the browser does not work in every Outlook. */
function buttonWithQuestion(text, consequence, action) {
  const node = button(text, () => {
    const close = () => question.replaceWith(node);
    const yes = button("Yes", () => {
      close();
      action();
    });
    const no = button("No", () => {
      close();
      node.focus();
    });
    const question = el(
      "div",
      { className: "sure", role: "group", "aria-label": `Are you sure? ${consequence}` },
      el("strong", { textContent: "Are you sure?" }),
      context(consequence),
      el("div", { className: "bar" }, yes, no),
    );
    node.replaceWith(question);
    no.focus();
  });
  return node;
}

function lookChoice() {
  const select = el(
    "select",
    {},
    el("option", { value: "", textContent: "Outlook" }),
    el("option", { value: "epc", textContent: "EP&C colours" }),
  );
  select.value = currentLook();
  select.onchange = () => chooseLook(select.value);
  return el("label", {}, "Look ", select);
}

function limitChoice() {
  const select = el(
    "select",
    {},
    ...COPILOT_LIMITS.map((x) => el("option", { value: String(x), textContent: `${x.toLocaleString("en")} characters` })),
  );
  select.value = String(copilotLimit());
  select.onchange = () => chooseCopilotLimit(select.value);
  return el("label", { title: "Longer texts are copied in parts. Choose more when Copilot accepts it" }, "Copilot takes ", select);
}

function windowChoice() {
  const box = el("input", { type: "checkbox", checked: wantsWindow() });
  box.onchange = () => chooseWindow(box.checked);
  return el("label", { className: "muted", hidden: !canUseWindow() }, box, " Show sources in a separate window");
}

/** status is the block with "Check with AI". */
export function technicalOptions(c, status) {
  const connection = small("");
  const forgetFlow = buttonWithQuestion("Forget flow address", "You need the address again to use Check with AI.", () => {
    rememberFlow("");
    showConnection();
    status.clearMessage();
  });
  function showConnection() {
    const flow = currentFlow();
    connection.textContent = flow ? "Connected to your flow. The address is kept on this computer only." : "Not connected to a flow.";
    forgetFlow.hidden = !flow;
  }
  showConnection();
  const deleteResults = buttonWithQuestion(
    "Delete saved results",
    "This removes the AI results and read scans of all emails from this computer.",
    forgetResults,
  );
  const again = button("Check with AI again", () => {
    again.hidden = true;
    status.start();
  });
  const node = el(
    "details",
    { className: "more tech wide", id: "tech", ontoggle: showConnection },
    el("summary", { textContent: "Technical options" }),
    lookChoice(),
    limitChoice(),
    el("div", { className: "bar", hidden: !c.mail.check || !!c.asked }, again),
    small(
      "Something wrong? Copy a report and send it to the administrator. It holds versions, times, sizes and errors, and no names, numbers or text from the email.",
    ),
    reportButton(),
    connection,
    forgetFlow,
    small(`Results of checks and scans are kept on this computer for ${KEEP_DAYS} days.`),
    deleteResults,
    el("div", {}, windowChoice()),
    small("Read-only: this panel cannot change, move or send email."),
  );
  return node;
}
