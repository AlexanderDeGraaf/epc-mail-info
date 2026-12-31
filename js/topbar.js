/* The bar that stays in view: the EP&C reference that opens the case in Patricia, and the version. */
import { VERSION } from "./config.js";
import { button, copyBadge, el } from "./dom.js";

const reference = el("div", { className: "reference" });
export const topBar = el(
  "header",
  { className: "topbar" },
  reference,
  el("span", { className: "version", textContent: VERSION, title: "Version of EP&C Mail Info" }),
);

/** Never leaves the reference of another email in view. */
export const clearReference = () => reference.replaceChildren();

/** others is the number of other references in this email. next shows the next one. */
export function showReference(value, others, next) {
  if (!value) {
    reference.replaceChildren(el("span", { className: "muted", textContent: "EP&C ref. not found" }));
    return;
  }
  const more = others
    ? button(`+${others}`, next, { className: "tag", title: `${others} more in this email. Click for the next one` })
    : null;
  reference.replaceChildren(...[el("strong", { textContent: value }), copyBadge(value), more].filter(Boolean));
}
