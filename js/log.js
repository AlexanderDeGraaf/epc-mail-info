/* What happened, for "Copy report". Only kinds, sizes, times and errors. Never a text, name, reference or address from an email. */
export const LOG = [];

/** Takes out what could come from an email, for example in an error message. */
export function clean(text) {
  return String(text)
    .replace(/https?:\/\/\S+/gi, "[address]")
    .replace(/[^\s@]+@[^\s@]+/g, "[email]")
    .replace(/\b[A-Z]{0,3}\d{5,}\w*/g, "[number]")
    .replace(/\s+/g, " ")
    .slice(0, 300);
}

export function log(text) {
  LOG.push(`${new Date().toTimeString().slice(0, 8)} ${clean(text)}`);
  if (LOG.length > 80) {
    LOG.shift();
  }
}

/** File and line of an error, such as panel.js:120. */
export function placeInCode(error) {
  const place = /([\w.-]+)(?:\?[^:\s)]*)?:(\d+):\d+/.exec((error && error.stack) || "");
  return place ? `${place[1]}:${place[2]}` : "";
}

window.addEventListener("error", (event) => log(`ERROR ${event.message || "unknown"} ${placeInCode(event.error)}`));
window.addEventListener("unhandledrejection", (event) => {
  const reason = event.reason || {};
  log(`ERROR ${reason.message || reason} ${placeInCode(reason)}`);
});
