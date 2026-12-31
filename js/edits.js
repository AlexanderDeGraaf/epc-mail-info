/* Values that the user changed. An edit is { part, label, was, value }: "was" is what the program or the AI had found. */
import { describeDate } from "./deadline.js";
import { findPatentNumbers } from "./numbers.js";

const NOT_FOUND = "not found";
/** Everything with a value, and what was not found. Kind is a judgement, and the texts of the AI are no data. */
const canChange = (row) => row.part !== "more" && row.label !== "Kind" && (!!row.value || row.note === NOT_FOUND);
const valuesOf = (x) => [x.value, x.old, ...(x.olds || [])];
const belongsTo = (edit, part, label, x) => edit.part === part && edit.label === label && valuesOf(x).includes(edit.was);

function noteFor(row, value, mail) {
  if (row.label !== "Deadline") {
    return { note: row.note === NOT_FOUND ? "" : row.note };
  }
  const date = /^\d\d-\d\d-\d{4}$/.test(value) ? describeDate(mail, value) : null;
  return { note: date ? `${date.level}, ${date.text}` : "", style: date && date.level !== "Normal" ? "hot" : "" };
}

/** What stood behind the old value, such as the check of the AI, says nothing about the new one. */
function changedRow(row, edit, mail) {
  return {
    ...row,
    ...noteFor(row, edit.value, mail),
    value: edit.value,
    old: "",
    copy: true,
    marks: [],
    number: /^(?:Number|Cited literature)$/.test(row.label) ? findPatentNumbers(edit.value)[0] : null,
    doubtful: false,
    edit: { was: edit.was, changed: true },
  };
}

/** The rows with the changes of the user. A change stays when the AI later comes with something else. */
export function applyEdits(rows, mail) {
  const left = new Set(mail.edits);
  const result = rows.map((row) => {
    if (!canChange(row)) {
      return row;
    }
    const edit = mail.edits.find((x) => belongsTo(x, row.part, row.label, row));
    if (!edit) {
      return { ...row, edit: { was: row.value, changed: false } };
    }
    left.delete(edit);
    return changedRow(row, edit, mail);
  });
  left.forEach((edit) => {
    const known = result.findIndex((row) => row.part === edit.part && row.label === edit.label && row.value === edit.value);
    if (known >= 0) {
      return; // The AI came to the same value.
    }
    const place = result.findLastIndex((row) => row.part === edit.part && row.label === edit.label);
    const base = { part: edit.part, label: edit.label, note: "", style: "", points: [] };
    result.splice(place < 0 ? result.length : place + 1, 0, changedRow(base, edit, mail));
  });
  return result;
}

/** Returns the new list. An empty value puts the original back. */
export function changeValue(edits, { part, label, edit }, value) {
  const others = edits.filter((x) => !(x.part === part && x.label === label && x.was === edit.was));
  return value && value !== edit.was ? [...others, { part, label, was: edit.was, value }] : others;
}

/** The same changes for "Copy result", which works with the items of the check. partOf tells where a field stands. */
export function editItems(items, edits, partOf) {
  const left = new Set(edits);
  const result = items.map((item) => {
    const edit = edits.find((x) => belongsTo(x, partOf(item.field), item.field, item));
    left.delete(edit);
    return edit ? { ...item, value: edit.value, warn: "", proof: null, changed: true } : item;
  });
  const parts = new Set(items.map((item) => partOf(item.field)).concat(partOf("")));
  const added = [...left].filter((x) => parts.has(x.part) && !result.some((item) => item.field === x.label && item.value === x.value));
  return [
    ...result,
    ...added.map((x) => ({ field: x.label, value: x.value, reason: "", why: "", warn: "", proof: null, verdict: "added", changed: true })),
  ];
}
