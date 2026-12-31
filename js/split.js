/* Numbers that are written short, such as "100051 t/m 55". The text stays as it is. On request it is split into the separate numbers. */
import { button, copy, copyBadge, el, tag } from "./dom.js";
import { session } from "./state.js";
import { all } from "./text.js";

const STEP = 10; // Numbers in view. Whoever has more should look at the source first.
const MOST = 100; // A longer range is a typing mistake, or two amounts.
const RANGE = "t\\/m|t\\.e\\.m\\.|tot en met|up to and including|to and including|through|thru|bis|to";
const LIST = "and|en|und|&|,\\s*(?:and|en|und)|,|\\/|;";
const JOIN = new RegExp(`\\s*(?:(${RANGE})|(tot|[-\\u2013\\u2014])|(${LIST}))\\s*(\\d{1,12})(?![\\d.]*\\d)`, "iy");
// A few words may stand in front, but no currency.
const START = /^(?:(?!eur\b|usd\b|gbp\b|chf\b)\p{L}[\p{L}.]*:?\s+){0,3}(P-?)?(\d{5,12})(?![\d.]*\d)/iu;

/** The end of "100051 t/m 55" is 100055. Null when that is not higher than the start, because then it is a guess. */
function complete(short, previous) {
  if (short.length > previous.length) {
    return null;
  }
  const full = previous.slice(0, previous.length - short.length) + short;
  return short.length === previous.length || full > previous ? full : null;
}

/** Returns { numbers, written, check }, or null when this is one number or not certain enough. written: the numbers that stand there in full. */
export function splitNumbers(value) {
  const text = value.trim().replace(/[.;,]$/, "");
  const start = START.exec(text);
  if (!start) {
    return null;
  }
  const [, prefix = "", first] = start;
  const numbers = [first];
  const written = new Set([prefix + first]);
  const separators = [];
  let check = prefix ? "These cases may not all exist" : "";
  JOIN.lastIndex = start[0].length;
  while (JOIN.lastIndex < text.length) {
    const match = JOIN.exec(text);
    const last = numbers.at(-1);
    const next = match && complete(match[4], last);
    if (!next) {
      return null;
    }
    const isRange = !!(match[1] || match[2]);
    if (isRange) {
      const count = Number(next) - Number(last);
      if (count < 1 || numbers.length + count > MOST) {
        return null;
      }
      for (let i = 1; i <= count; i++) {
        numbers.push(String(Number(last) + i).padStart(last.length, "0"));
      }
    } else {
      numbers.push(next);
    }
    if (match[2]) {
      check = /tot/i.test(match[2]) ? `Is ${next} included?` : "Is this a range?";
    }
    if (match[4].length === last.length) {
      written.add(prefix + next);
    }
    separators.push(match[0]);
  }
  // "12345,50" is an amount and "104523/24" is often one reference. With more parts it is a list.
  const tight = separators.filter((x) => /^[,/]\d/.test(x));
  if (!separators.length || numbers.length > MOST || (tight.length === 1 && separators.length === 1 && written.size === 1)) {
    return null;
  }
  return { numbers: [...new Set(numbers)].map((x) => prefix + x), written, check };
}

/** Ranges in a text, such as the name numbers of inventors. Only with words that leave no doubt. */
export function findRanges(text) {
  const pattern = new RegExp(
    `(?<![\\w.,/-])\\d{5,10}\\s*(?:${RANGE})\\s*\\d{1,10}(?:\\s*(?:${RANGE}|${LIST})\\s*\\d{1,10})*(?![\\d.,/-]*\\d)`,
    "gi",
  );
  return all(pattern, text, (match) => (splitNumbers(match[0]) ? { value: match[0].replace(/\s+/g, " ") } : null));
}

/** What the user has split in this email: value => { shown, copied }. */
function opened() {
  session.current.splits = session.current.splits || new Map();
  return session.current.splits;
}

function numberItem(number, isWritten, state) {
  const item = el(
    "li",
    { className: state.copied.has(number) ? "copied" : "" },
    el("span", {
      className: isWritten ? "value" : "",
      textContent: number,
      title: isWritten ? "Stands in the text" : "Calculated, does not literally stand in the text",
    }),
    copyBadge(number),
  );
  // They are entered one by one, so show which ones were done.
  item.querySelector(".badge").addEventListener("click", () => {
    state.copied.add(number);
    item.className = "copied";
  });
  return item;
}

/** The mark "split" with the list below it. Null for an ordinary value. */
export function splitNode(value) {
  const split = splitNumbers(value);
  if (!split) {
    return null;
  }
  const { numbers, written, check } = split;
  const list = el("div", { className: "split" });
  const toggle = button(
    "split",
    () => {
      const states = opened();
      if (!states.delete(value)) {
        states.set(value, { shown: STEP, copied: new Set() });
      }
      draw();
    },
    { className: "tag" },
  );
  function draw() {
    const state = opened().get(value);
    toggle.textContent = state ? "join" : "split";
    toggle.title = state ? "Show only the text again" : `Show the ${numbers.length} separate numbers`;
    if (!state) {
      list.replaceChildren();
      return;
    }
    const shown = numbers.slice(0, state.shown);
    const left = numbers.length - shown.length;
    const showMore = () => {
      state.shown += STEP;
      draw();
    };
    const remark = [check, numbers.length > STEP ? `${numbers.length} numbers, check the source` : ""].filter(Boolean).join(". ");
    list.replaceChildren(
      ...[
        remark ? tag(remark, "warn") : null,
        el("ul", {}, ...shown.map((x) => numberItem(x, written.has(x), state))),
        left ? button(`+${left}`, showMore, { className: "tag", title: `Show the next ${Math.min(left, STEP)}` }) : null,
        button(left ? `Copy these ${shown.length}` : `Copy all ${shown.length}`, (node) => copy(shown.join("\n"), node)),
        shown.some((x) => !written.has(x))
          ? el("span", { className: "context", textContent: "Not bold: calculated, not literally in the text." })
          : null,
      ].filter(Boolean),
    );
  }
  draw();
  return { toggle, list };
}

/** For "Copy result": the text, with the separate numbers when the user has split it. */
export function withSplit(value) {
  const state = opened().get(value);
  const split = state && splitNumbers(value);
  if (!split) {
    return value;
  }
  const shown = split.numbers.slice(0, state.shown);
  const part = shown.length < split.numbers.length ? `eerste ${shown.length} van ${split.numbers.length}: ` : "";
  return `${value} (${part}${shown.join(", ")})`;
}
