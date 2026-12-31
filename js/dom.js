/* Small building blocks for the screen. Text always goes in as text, never as HTML. */
export const app = document.getElementById("app");

export function el(tag, props = {}, ...children) {
  const node = document.createElement(tag);
  Object.entries(props).forEach(([name, value]) => {
    if (name in node) {
      node[name] = value;
    } else {
      node.setAttribute(name, value);
    }
  });
  node.append(...children.filter(Boolean));
  return node;
}

/** action gets the button itself. */
export function button(text, action, props = {}) {
  const node = el("button", { type: "button", textContent: text, ...props });
  node.onclick = () => action(node);
  return node;
}

function copyOldWay(text) {
  const field = el("textarea", { value: text });
  field.style.cssText = "position:fixed;opacity:0";
  document.body.append(field);
  field.select();
  const ok = document.execCommand("copy");
  field.remove();
  return ok;
}

/** Copies the text and says so on the button. */
export async function copy(text, node) {
  const label = node.textContent;
  let ok;
  try {
    await navigator.clipboard.writeText(text);
    ok = true;
  } catch {
    ok = copyOldWay(text);
    node.focus();
  }
  node.textContent = ok ? "Copied" : "Not copied";
  node.classList.toggle("done", ok);
  setTimeout(() => {
    node.textContent = label;
    node.classList.remove("done");
  }, 1300);
}

export const copyBadge = (value) =>
  button("P", (node) => copy(value, node), { className: "badge", title: `Copy ${value}`, "aria-label": `Copy ${value}` });
export const tag = (text, kind = "") => el("span", { className: `tag ${kind}`, textContent: text });
export const small = (text) => el("p", { className: "muted", textContent: text });
export const context = (text) => el("span", { className: "context", textContent: text });

/** A value. With "open" a click shows where it was found. */
export function valueNode(text, open, className = "value") {
  if (!open) {
    return el("span", { className, textContent: text });
  }
  return el("button", {
    type: "button",
    className: `${className} open`,
    textContent: text,
    title: "Show where this was found",
    onclick: open,
  });
}

/** A mark behind a value: { text, kind, title, open }. One with "more" makes place for those marks. */
export function markNode({ text, kind = "", title, open, more }) {
  const showMore = () => {
    const nodes = more.map(markNode);
    node.replaceWith(...nodes);
    nodes[0].focus();
  };
  const action = more ? showMore : open;
  const node = action ? el("button", { type: "button", className: `tag ${kind}`, textContent: text, onclick: action }) : tag(text, kind);
  if (title) {
    node.title = title;
  }
  return node;
}

export function registerLinks(value, links) {
  const title = `Open ${value} in the browser. Only finds published cases.`;
  return links && links.length
    ? el("span", { className: "links" }, ...links.map((link) => outsideLink(link.name, link.url, { title })))
    : null;
}
export const outsideLink = (text, href, props = {}) =>
  el("a", { href, target: "_blank", rel: "noreferrer noopener", textContent: text, ...props });

/** A title with a list below it, or nothing when the list is empty. */
export function section(title, items) {
  return items.length ? el("section", {}, el("h2", { textContent: title }), el("ul", {}, ...items)) : null;
}
