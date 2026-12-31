import { findDates } from "./dates.js";
import { OUTGOING, PTO, findTopics, officialDocument } from "./documents.js";
import { findEntries } from "./entries.js";
import { collect, findLabelled, findNumbers, findOtherRefs, findOwnRefs, findPeriods, findPublications, findTabled } from "./find.js";
import { findLiterature } from "./literature.js";
import { asksReceipt, findAsks, findPostItem, findSpeaker, message, overview } from "./overview.js";
import { escapeRegExp, isDutch, splitQuoted, tidyBody } from "./text.js";

export function analyse(mail) {
  const body = tidyBody(mail.body || "");
  const parts = splitQuoted(body);
  const sp = findSpeaker(mail, parts);
  const post = sp.forwarded ? null : findPostItem(mail.subject || "", parts.own);
  const spoken = [
    { where: "subject", text: (mail.subject || "").replace(/_/g, " ") },
    { where: "message", text: parts.own, base: 0 },
  ].concat(sp.forwarded ? [{ where: "forwarded email", text: sp.text, base: Math.max(0, body.indexOf(sp.text, parts.own.length)) }] : []);
  const src = spoken.concat([
    {
      where: "attachment name",
      text: mail.attachments
        .map((a) => a.name)
        .join("\n")
        .replace(/_/g, " "),
    },
  ]);
  const files = (mail.texts || []).map((t) => ({ where: `in ${t.name}`, text: t.text, file: true, from: t }));
  const last = [{ where: "earlier email", text: parts.earlier, base: parts.own.length, earlier: true }];
  const everything = src.concat(files, last);
  const dates = collect(spoken.concat(files, last), findDates).filter((d) => !d.file || d.near); // Files are full of bibliographic dates. Only the ones next to a deadline word are useful.
  dates.sort((a, b) => (b.near ? 1 : 0) - (a.near ? 1 : 0));
  const asks = findAsks(post ? post.before : sp.text);
  const ownRefs = collect(everything, findOwnRefs);
  const otherRefs = collect(everything, findOtherRefs);
  const voice = spoken[spoken.length - 1];
  // Whole sentences and label values: find them back in the text, where line breaks may differ.
  function locate(text) {
    const w = text
      .split(/[\s;]+/)
      .filter(Boolean)
      .map(escapeRegExp)
      .join("[\\s;]+");
    const m = w && w.length < 5000 ? new RegExp(w).exec(voice.text) : null;
    return m ? { src: voice, at: m.index, raw: m[0] } : null;
  }
  asks.forEach((x) => {
    Object.assign(x, locate(x.value));
  });
  if (post) {
    post.fields.forEach((f) => {
      f.hit = locate(f.value);
    });
  }
  // A file about another case than the email is worth a look.
  const view = overview(mail, sp, asks, post, dates);
  if (/^No\b/.test(view.reply) && view.category !== PTO && (mail.texts || []).some((t) => findAsks(t.text).some((x) => !x.info))) {
    view.reply = "Not in the email, but an attachment contains a request";
  }
  let receipt = null;
  if (view.kind !== OUTGOING) {
    [voice].concat(files.filter((f) => !officialDocument(f.text))).some((x) => {
      const h = asksReceipt(x.file ? x.text : message(x.text));
      if (h) {
        receipt = { src: x, at: h.at, raw: h.raw, value: h.raw };
      }
      return !!h;
    });
  }
  const named = ownRefs.some((r) => !r.file && !r.earlier);
  ownRefs.forEach((r) => {
    r.warn = named && r.file ? "not named in the email" : "";
  });
  return {
    ownRefs,
    otherRefs,
    numbers: collect(everything, findNumbers).filter((n) => !n.file || /^(?:PCT|EP|US|National) application$/.test(n.label)),
    dates,
    topics: collect(src, findTopics),
    asks,
    forwarded: sp.forwarded,
    post,
    facts: collect(spoken.concat(files), findLabelled)
      .concat(collect(files, findTabled))
      .filter((x, i, l) => !x.table || !l.some((y) => !y.table && y.label === x.label)),
    periods: collect(spoken.concat(files), findPeriods).slice(0, 12),
    publications: collect(files, findPublications).slice(0, 60),
    literature: findLiterature(files),
    entries:
      view.kind === OUTGOING || post
        ? []
        : findEntries(
            [voice].concat(files),
            otherRefs.filter((x) => !x.earlier && !x.file),
          ),
    receipt,
    dutch: isDutch(sp.text.length > 40 ? sp.text : body),
    overview: view,
    body,
    locate,
    missing: !!mail.bodyError,
  };
}

/** True when nothing ties the email to a case. A hint only, because a sender can forget the reference. */
export function noCase(a) {
  return (
    !a.missing &&
    !a.post &&
    !a.overview.deadline &&
    !a.ownRefs.length &&
    !a.otherRefs.length &&
    !a.numbers.some((n) => /application/.test(n.label))
  );
}
