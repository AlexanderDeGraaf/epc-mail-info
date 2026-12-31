/* Shows the text of an email or a page of a file, with the value marked. Used in the panel and in the separate source window. */
import { el } from "./dom.js";
import { openPdf, pageItems } from "./pdf.js";

export const isSourceWindow = /[?&]source=1(?:&|$)/.test(location.search);

let viewer = null;
let afterClosing = () => {};

export const isViewerOpen = () => viewer !== null;
export function whenViewerCloses(action) {
  afterClosing = action;
}

export function closeViewer() {
  if (!viewer) {
    return;
  }
  const closing = viewer;
  viewer = null;
  document.removeEventListener("keydown", closing.onKey);
  if (closing.pdf) {
    closing.pdf.close();
  }
  closing.box.remove();
  if (closing.returnTo && closing.returnTo.isConnected) {
    closing.returnTo.focus();
  }
}

function leave() {
  if (isSourceWindow) {
    Office.context.ui.messageParent("close");
    return;
  }
  closeViewer();
  afterClosing();
}

function openViewer(title) {
  closeViewer();
  const back = el("button", { type: "button", textContent: isSourceWindow ? "Close" : "Back", onclick: leave });
  const bar = el("div", { className: "vbar" });
  const body = el("div", { className: "vbody", tabIndex: 0 });
  const head = el("div", { className: "vhead" }, back, el("strong", { textContent: title, title }));
  const onKey = (event) => {
    if (event.key === "Escape") {
      leave();
    }
  };
  viewer = {
    returnTo: document.activeElement,
    bar,
    body,
    pdf: null,
    onKey,
    box: el("div", { className: "viewer", role: "dialog", "aria-label": title }, head, bar, body),
  };
  document.addEventListener("keydown", onKey);
  document.body.append(viewer.box);
  back.focus();
  return viewer;
}

export function viewText({ title, text, at, length }) {
  const view = openViewer(title);
  const mark = length ? el("mark", { textContent: text.slice(at, at + length) }) : null;
  view.bar.remove();
  view.body.append(el("div", { className: "vtext" }, text.slice(0, at), mark, text.slice(at + length)));
  if (mark) {
    mark.scrollIntoView({ block: "center" });
  }
}

/** A PDF holds a sentence in many small pieces. Pieces next to each other on one line become one box. */
function joinLines(boxes) {
  const lines = [];
  boxes.forEach((box) => {
    const height = box.bottom - box.top;
    const line = lines.find((x) => {
      const shared = Math.min(x.bottom, box.bottom) - Math.max(x.top, box.top);
      const gap = Math.max(x.left, box.left) - Math.min(x.right, box.right);
      return shared > 0.6 * Math.min(height, x.bottom - x.top) && gap < height;
    });
    if (!line) {
      lines.push({ ...box });
      return;
    }
    Object.assign(line, {
      left: Math.min(line.left, box.left),
      top: Math.min(line.top, box.top),
      right: Math.max(line.right, box.right),
      bottom: Math.max(line.bottom, box.bottom),
    });
  });
  return lines;
}

/** One layer with all boxes, so that boxes that touch do not become darker. */
function highlight(boxes) {
  const nodes = joinLines(boxes).map(({ left, top, right, bottom }) => {
    const node = el("div", { className: "hit" });
    Object.assign(node.style, { left: `${left}px`, top: `${top}px`, width: `${right - left}px`, height: `${bottom - top}px` });
    return node;
  });
  return el("div", { className: "hits" }, ...nodes);
}

/** A scan has the place of every word, as parts of the page. */
function hitsInScan(boxes, view) {
  return boxes.map(([x0, y0, x1, y1]) => ({
    left: x0 * view.width - 1,
    top: y0 * view.height - 1,
    right: x1 * view.width + 1,
    bottom: y1 * view.height + 1,
  }));
}

// Letters differ in width. A general font gives the proportions, which is close enough to mark a word.
const pen = document.createElement("canvas").getContext("2d");
pen.font = "40px Arial, sans-serif";
function partOfWidth(text, count, length) {
  const whole = pen.measureText(text.slice(0, length)).width;
  return whole ? pen.measureText(text.slice(0, count)).width / whole : count / length;
}

/** A piece of text from character "start" to "end", as a box on the screen. Works for turned pages too. */
function hitOnItem(item, start, end, view) {
  const [a, b, c, d, originX, originY] = item.t;
  const size = Math.hypot(a, b) || 1;
  const along = [a / size, b / size];
  const height = item.h || Math.hypot(c, d);
  const m = view.transform;
  const corners = [start, end].flatMap((count) =>
    [-0.25, 1].map((line) => {
      const distance = partOfWidth(item.text, count, item.len) * item.w;
      const x = originX + along[0] * distance - along[1] * line * height;
      const y = originY + along[1] * distance + along[0] * line * height;
      return [m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]];
    }),
  );
  const xs = corners.map((corner) => corner[0]);
  const ys = corners.map((corner) => corner[1]);
  return { left: Math.min(...xs) - 1, top: Math.min(...ys), right: Math.max(...xs) + 1, bottom: Math.max(...ys) };
}

function hitsInText(items, from, length, view) {
  const hits = [];
  let position = 0;
  items.forEach((item) => {
    const start = Math.max(from, position) - position;
    const end = Math.min(from + length, position + item.len) - position;
    position += item.text.length;
    if (end > start && item.w) {
      hits.push(hitOnItem(item, start, end, view));
    }
  });
  return hits;
}

/** from and length are places in the text of the page. boxes are the marked words of a scan. */
export async function viewPdf({ title, bytes, page = 1, from = 0, length = 0, boxes = null }) {
  const view = openViewer(title);
  const label = el("span", { className: "muted" });
  const sheet = el("div", { className: "sheet" });
  let shownPage = page;
  let scale = 0;
  let turn = 0;

  function toolButton(text, name, action) {
    const change = () => {
      action();
      draw();
    };
    return el("button", { type: "button", textContent: text, "aria-label": name, title: name, onclick: change });
  }
  const previous = toolButton("\u2039", "Previous page", () => (shownPage -= 1));
  const next = toolButton("\u203a", "Next page", () => (shownPage += 1));
  const smaller = toolButton("\u2212", "Smaller", () => (scale = Math.max(0.4, scale / 1.25)));
  const larger = toolButton("+", "Larger", () => (scale = Math.min(4, scale * 1.25)));
  view.bar.append(previous, next, label, smaller, larger);
  const say = (text) => view.body.replaceChildren(el("p", { className: "muted", textContent: text }));
  say("Opening");

  async function draw() {
    turn += 1;
    const mine = turn;
    const outdated = () => viewer !== view || mine !== turn;
    const { doc } = view.pdf;
    previous.disabled = shownPage <= 1;
    next.disabled = shownPage >= doc.numPages;
    label.textContent = `p. ${shownPage} of ${doc.numPages}`;
    try {
      const pdfPage = await doc.getPage(shownPage);
      if (!scale) {
        // Fit to the panel, but never so small that the text cannot be read.
        const fit = (view.body.clientWidth - 16) / pdfPage.getViewport({ scale: 1 }).width;
        scale = Math.min(2, Math.max(fit, 1.1));
      }
      const sharpness = Math.min(2, window.devicePixelRatio || 1);
      const onScreen = pdfPage.getViewport({ scale });
      const viewport = pdfPage.getViewport({ scale: scale * sharpness });
      const canvas = el("canvas", { width: Math.floor(viewport.width), height: Math.floor(viewport.height) });
      canvas.style.width = `${onScreen.width}px`;
      canvas.style.height = `${onScreen.height}px`;
      await pdfPage.render({ canvas, viewport }).promise;
      if (outdated()) {
        return;
      }
      sheet.replaceChildren(canvas);
      sheet.style.width = `${onScreen.width}px`;
      view.body.replaceChildren(sheet);
      if (shownPage !== page || !length) {
        return;
      }
      const hits = boxes && boxes.length ? hitsInScan(boxes, onScreen) : hitsInText(await pageItems(doc, page), from, length, onScreen);
      if (outdated() || !hits.length) {
        return;
      }
      const layer = highlight(hits);
      sheet.append(layer);
      layer.firstChild.scrollIntoView({ block: "center", inline: "center" });
    } catch {
      if (!outdated()) {
        say("This page could not be shown. Open the file in Outlook.");
      }
    }
  }

  try {
    const pdf = await openPdf(bytes);
    if (viewer !== view) {
      pdf.close();
      return;
    }
    view.pdf = pdf;
    await draw();
  } catch (error) {
    if (viewer === view) {
      say(`This file could not be shown: ${error.message}.`);
    }
  }
}
