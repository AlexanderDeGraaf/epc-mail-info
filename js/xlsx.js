/* The text of an Excel file: one line for every row, with tabs between the cells. */
import { MAX_TEXT } from "./config.js";
import { showDate } from "./text.js";
import { listZip, unzip } from "./zip.js";

const DAY = 864e5;
const FIRST_DAY = Date.UTC(1899, 11, 30); // Excel counts the days from here.
const tags = (node, name) => [...node.getElementsByTagNameNS("*", name)];

async function readPart(bytes, files, name) {
  const file = files.find((x) => x.name === name);
  return file ? new DOMParser().parseFromString(new TextDecoder().decode(await unzip(bytes, file)), "application/xml") : null;
}

/** Excel keeps a date as a number. Only the style of the cell tells that it is one. Returns a function that knows the date styles. */
function dateStyles(styles) {
  if (!styles) {
    return () => false;
  }
  const own = new Map(tags(styles, "numFmt").map((x) => [x.getAttribute("numFmtId"), x.getAttribute("formatCode") || ""]));
  const isDate = (id) => {
    const code = (own.get(id) || "").replace(/"[^"]*"|\[[^\]]*\]|\\./g, "");
    return own.has(id) ? /[dy]/i.test(code) : (id >= 14 && id <= 17) || id === "22";
  };
  const [cells] = tags(styles, "cellXfs");
  const known = cells ? tags(cells, "xf").map((x) => isDate(x.getAttribute("numFmtId") || "0")) : [];
  return (style) => known[Number(style || 0)] === true;
}

function cellText(cell, strings, isDate) {
  const type = cell.getAttribute("t");
  if (type === "inlineStr") {
    return joined(cell);
  }
  const [node] = tags(cell, "v");
  const value = node ? node.textContent : "";
  if (type === "s") {
    return strings[Number(value)] || "";
  }
  if ((!type || type === "n") && value && isDate(cell.getAttribute("s"))) {
    const date = new Date(FIRST_DAY + Math.floor(Number(value)) * DAY);
    return showDate(date.getUTCDate(), date.getUTCMonth() + 1, date.getUTCFullYear());
  }
  return value;
}
/** A text can be in pieces with their own font. The reading aid of Japanese text (rPh) is left out. */
function joined(node) {
  return tags(node, "t")
    .filter((x) => x.parentNode.localName !== "rPh")
    .map((x) => x.textContent)
    .join("");
}

/** Returns { text, sheets, partial }. partial: a long file is not read to the end. */
export async function readSheets(bytes) {
  const files = listZip(bytes);
  const number = (file) => Number(/(\d+)\.xml$/.exec(file.name)[1]);
  const sheets = files.filter((file) => /^xl\/worksheets\/sheet\d+\.xml$/.test(file.name)).sort((x, y) => number(x) - number(y));
  if (!sheets.length) {
    throw new Error("not a readable Excel file");
  }
  const shared = await readPart(bytes, files, "xl/sharedStrings.xml");
  const strings = shared ? tags(shared, "si").map(joined) : [];
  const isDate = dateStyles(await readPart(bytes, files, "xl/styles.xml"));
  let text = "";
  let count = 0;
  for (const sheet of sheets) {
    const xml = await readPart(bytes, files, sheet.name);
    const lines = tags(xml, "row").map((row) =>
      tags(row, "c")
        .map((cell) => cellText(cell, strings, isDate).replace(/\s+/g, " ").trim())
        .filter(Boolean)
        .join("\t"),
    );
    text += `${lines.filter(Boolean).join("\n")}\n\n`;
    count += 1;
    if (text.length > MAX_TEXT) {
      break;
    }
  }
  return { text, sheets: sheets.length, partial: count < sheets.length || text.length > MAX_TEXT };
}
