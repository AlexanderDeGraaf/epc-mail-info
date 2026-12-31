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

/** A mark for more places: "AI +2", and after a click "AI 1/3". */
function placesNode({ text, kind, places }) {
  let shown = -1;
  const node = button(places.length > 1 ? `${text} +${places.length - 1}` : text, () => {
    shown = (shown + 1) % places.length;
    const { title, open } = places[shown];
    if (places.length > 1) {
      node.textContent = `${text} ${shown + 1}/${places.length}`;
      node.title = `Shown: ${title}. Click for the next source`;
    }
    open();
  });
  node.className = `tag ${kind}`;
  node.title =
    places.length > 1 ? `${places.length} sources. Click to see them one by one. First: ${places[0].title}` : `Source: ${places[0].title}`;
  return node;
}

/** A mark behind a value: { text, kind, title, open }, or with "places" for its sources. */
export function markNode(mark) {
  if (mark.places) {
    return placesNode(mark);
  }
  const { text, kind = "", title, open } = mark;
  const node = open ? button(text, open, { className: `tag ${kind}` }) : tag(text, kind);
  if (title) {
    node.title = title;
  }
  return node;
}

/** Lets the user change a value with a double click or F2. Enter keeps it, Escape does not. done runs when nothing was changed. */
export function makeEditable(node, value, save, done) {
  const open = node.onclick;
  let timer = 0;
  if (open) {
    // A single click waits a moment, because it can be the first half of a double click. With the keyboard there is no doubt.
    node.onclick = (event) => {
      clearTimeout(timer);
      if (!event.detail) {
        open(event);
      } else if (event.detail === 1) {
        timer = setTimeout(open, 250);
      }
    };
  }
  function edit() {
    clearTimeout(timer);
    const field = el("textarea", {
      className: "edit",
      value,
      rows: Math.min(6, Math.ceil((value.length + 1) / 26)),
      "aria-label": "Change this value",
    });
    let finished = false;
    const finish = (keep) => {
      if (finished) {
        return;
      }
      finished = true;
      const text = field.value.replace(/\s+/g, " ").trim();
      field.replaceWith(node);
      if (keep && text !== value) {
        save(text);
      } else {
        done();
      }
    };
    field.onblur = () => finish(true);
    field.onkeydown = (event) => {
      if (event.key === "Enter" || event.key === "Escape") {
        event.preventDefault();
        finish(event.key === "Enter");
      }
    };
    node.replaceWith(field);
    field.focus();
    field.select();
  }
  node.ondblclick = edit;
  node.onkeydown = (event) => {
    if (event.key === "F2") {
      edit();
    }
  };
  node.title = `${open ? "Click to see the source. " : ""}Double-click to change`;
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
