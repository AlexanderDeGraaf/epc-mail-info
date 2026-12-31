/* The text of attachments: PDF, scan, Word, Excel, and the same inside a ZIP. Everything stays on this computer. */
import { MAX_PAGES, MAX_SCAN, MAX_TEXT } from "./config.js";
import { whyNotRead } from "./documents.js";
import { scanPages } from "./ocr.js";
import { openPdf, pageItems } from "./pdf.js";
import { foreignLanguage } from "./text.js";
import { readSheets } from "./xlsx.js";
import { listZip, unzip } from "./zip.js";

export const extension = (name) => (/\.([a-z0-9]{1,5})$/i.exec(name) || ["", "file"])[1].toLowerCase();
export const isReadable = (file) => !file.inline && file.type === "file" && /\.(pdf|docx|xls[xm]|zip)$/i.test(file.name);
const baseName = (path) => path.split("/").pop();
const withoutSpace = (text) => text.replace(/\s/g, "");
const joinText = (parts) => parts.map((part) => part.text).join("");

/** The reader for scans knows English letters. Other scripts give nonsense with low scores. */
function isNonsense(scan) {
  const scores = Object.values(scan)
    .flat()
    .map((word) => word.sure ?? 90)
    .sort((a, b) => a - b);
  return scores.length > 0 && scores[Math.floor(scores.length / 2)] < 60;
}

function pdfNote(scan, count, total) {
  if (scan) {
    return `scan, ${Object.keys(scan).length} of ${total} pages read with OCR`;
  }
  return total > count ? `first ${count} of ${total} pages` : `${total} ${total === 1 ? "page" : "pages"}`;
}

async function readPdf(name, bytes, job) {
  const pdf = await openPdf(bytes);
  const total = pdf.doc.numPages;
  const count = Math.min(total, MAX_PAGES);
  const pages = [];
  let scan = null;
  let scanFailed = false;
  try {
    for (let number = 1; number <= count; number++) {
      pages.push(joinText(await pageItems(pdf.doc, number)));
    }
    const empty = pages.flatMap((text, i) => (withoutSpace(text).length < 25 ? [i + 1] : []));
    // One empty page in a letter is no scan. Half of the pages is.
    if (empty.length * 2 >= count) {
      try {
        scan = await scanPages(pdf.doc, empty.slice(0, MAX_SCAN), job, `${name}|${bytes.length}`);
      } catch {
        scanFailed = true;
      }
    }
  } finally {
    pdf.close();
  }
  Object.entries(scan || {}).forEach(([number, words]) => {
    pages[number - 1] = joinText(words);
  });
  const text = pages.map((page) => `${page}\f\n`).join("");
  const problem = !scan
    ? `no readable text, probably a scan${scanFailed ? ", OCR did not start" : ""}`
    : isNonsense(scan)
      ? "scan, not readable with OCR, perhaps another language"
      : "scan, no text found with OCR";
  return { text: scan && isNonsense(scan) ? "" : text, scan, problem, note: pdfNote(scan, count, total), partial: total > count };
}

async function readWord(bytes) {
  const part = listZip(bytes).find((file) => file.name === "word/document.xml");
  if (!part) {
    throw new Error("not a readable Word file");
  }
  const xml = new DOMParser().parseFromString(new TextDecoder().decode(await unzip(bytes, part)), "application/xml");
  const texts = [...xml.getElementsByTagName("*")].map((node) => ({ p: "\n", tab: " ", t: node.textContent })[node.localName] || "");
  return { text: texts.join(""), scan: null, problem: "no readable text, probably a scan", note: "Word" };
}

async function readExcel(bytes) {
  const { text, sheets, partial } = await readSheets(bytes);
  return {
    text,
    scan: null,
    problem: "no text in this Excel file",
    note: `Excel, ${sheets} ${sheets === 1 ? "sheet" : "sheets"}`,
    short: true,
    partial,
  };
}

function readOne(name, bytes, job) {
  if (/\.pdf$/i.test(name)) {
    return readPdf(name, bytes, job);
  }
  return /\.docx$/i.test(name) ? readWord(bytes) : readExcel(bytes);
}

async function readZip(name, bytes, room, job) {
  const files = listZip(bytes);
  const readable = files.filter((file) => /\.(pdf|docx|xls[xm])$/i.test(file.name));
  const others = files.filter((file) => !readable.includes(file));
  const read = [];
  for (const [i, file] of readable.entries()) {
    if (read.length >= room) {
      read.push({ name, error: `${readable.length - i} more file(s), limit reached` });
      break;
    }
    const reason = whyNotRead(file.name);
    try {
      if (reason) {
        throw new Error(reason);
      }
      read.push(...(await readFile(file.name, await unzip(bytes, file), 1, job)));
    } catch (error) {
      read.push({ name: file.name, error: error.message });
    }
  }
  if (others.length) {
    const names = others.slice(0, 20).map((file) => file.name);
    const more = others.length > 20 ? ` and ${others.length - 20} more` : "";
    read.push({ name, error: `also inside, other file types: ${names.join(", ")}${more}` });
  }
  return read.length ? read : [{ name, error: "empty ZIP" }];
}

/** job: { tell, urgent, stopped, scans }. Returns a list, because a ZIP holds more files: { name, text, note, ... } or { name, error }. */
export async function readFile(name, bytes, room, job) {
  if (/\.zip$/i.test(name)) {
    return readZip(name, bytes, room, job);
  }
  const file = await readOne(name, bytes, job);
  const partial = !!file.partial || file.text.length > MAX_TEXT;
  const text = file.text.replace(/[\r\u00a0]/g, " ").slice(0, MAX_TEXT); // Same length, so that a place in the text stays a place in the file.
  if (withoutSpace(text).length < (file.short ? 1 : 40)) {
    return [{ name: baseName(name), error: file.problem, bytes }];
  }
  return [{ name: baseName(name), text, note: file.note, partial, bytes, scan: file.scan, language: foreignLanguage(text) }];
}
