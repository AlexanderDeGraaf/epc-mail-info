/* Pages without text are scans. They are read on this computer with Tesseract, so the page image goes nowhere. */
import { el } from "./dom.js";

// Two readers that stay ready, or one on a computer with few processors. They take one page at a time.
const readers = Array.from({ length: (navigator.hardwareConcurrency || 2) >= 4 ? 2 : 1 }, () => ({ worker: null, busy: false }));
const waiting = [];

function startWorker(reader) {
  if (!reader.worker) {
    const folder = new URL("ocr/", document.baseURI).href;
    reader.worker = import(`${folder}tesseract.esm.min.js`).then((lib) =>
      (lib.default || lib).createWorker("eng", 1, {
        workerPath: `${folder}worker.min.js`,
        corePath: `${folder}tesseract-core-simd-lstm.wasm.js`,
        langPath: folder.replace(/\/$/, ""),
        workerBlobURL: false,
        gzip: true,
        cacheMethod: "none",
        errorHandler() {},
      }),
    );
    reader.worker.catch(() => {
      reader.worker = null;
    });
  }
  return reader.worker;
}

function takeTurn(urgent, work) {
  return new Promise((resolve, reject) => {
    waiting.push({ urgent, work, resolve, reject });
    nextTurn();
  });
}

/** The email in view goes first. */
async function nextTurn() {
  const reader = readers.find((x) => !x.busy);
  if (!reader || !waiting.length) {
    return;
  }
  reader.busy = true;
  const urgent = waiting.findIndex((turn) => turn.urgent());
  const [turn] = waiting.splice(Math.max(urgent, 0), 1);
  try {
    turn.resolve(await turn.work(reader));
  } catch (error) {
    turn.reject(error);
  }
  reader.busy = false;
  nextTurn();
}

/** An EP&C reference has a fixed form, so a letter O that OCR saw between its digits is a zero. Nothing else is repaired. */
function repairReference(word) {
  const digits = (text) => text.replace(/[Oo]/g, "0").replace(/[Il]/g, "1");
  return word.replace(/^(\W*P)([\dOoIl]{5})([A-Z]{2})([\dOoIl]{2})(?![A-Za-z\d])/, (whole, start, number, country, serial) =>
    /\d{2}/.test(number) ? start + digits(number) + country + digits(serial) : whole,
  );
}

function wordsOfLine(line, canvas) {
  const words = line.words.filter((word) => word.confidence > 20 && word.text.trim());
  return words.map(({ text, confidence, bbox }, i) => ({
    text: repairReference(text) + (i < words.length - 1 ? " " : "\n"),
    len: text.length,
    sure: Math.round(confidence),
    box: [bbox.x0 / canvas.width, bbox.y0 / canvas.height, bbox.x1 / canvas.width, bbox.y1 / canvas.height],
  }));
}

async function scanPage(doc, number, reader) {
  const worker = await startWorker(reader);
  const page = await doc.getPage(number);
  const { width, height } = page.getViewport({ scale: 1 });
  const viewport = page.getViewport({ scale: Math.min(4, 2200 / Math.max(width, height)) * 1.15 });
  const canvas = el("canvas", { width: Math.floor(viewport.width), height: Math.floor(viewport.height) });
  await page.render({ canvas, viewport }).promise;
  const { data } = await worker.recognize(canvas, {}, { blocks: true, text: false });
  const words = [];
  (data.blocks || []).forEach((block) => {
    block.paragraphs.forEach((paragraph) => {
      words.push(...paragraph.lines.flatMap((line) => wordsOfLine(line, canvas)));
      if (words.length) {
        words[words.length - 1].text += "\n";
      }
    });
  });
  canvas.width = canvas.height = 0; // Frees the memory at once.
  return words;
}

/** Reads the given pages. What was read before comes from job.scans. Returns the words by page number. */
export async function scanPages(doc, pages, job, id) {
  const scan = (job.scans[id] ??= {});
  const todo = pages.filter((number) => !scan[number]);
  let ready = pages.length - todo.length;
  const tell = () => ready < pages.length && job.tell(`Reading scan, page ${ready + 1} of ${pages.length}`);
  tell();
  const read = todo.map((number) =>
    takeTurn(job.urgent, async (reader) => {
      if (job.stopped()) {
        return;
      }
      scan[number] = await scanPage(doc, number, reader);
      ready += 1;
      tell();
    }),
  );
  await Promise.all(read);
  return scan;
}

/** Where the marked words of a scan stand, as parts of the page. */
export function scanBoxes(words = [], from, length) {
  const boxes = [];
  let position = 0;
  words.forEach((word) => {
    if (length && position + word.len > from && position < from + length) {
      boxes.push(word.box);
    }
    position += word.text.length;
  });
  return boxes.slice(0, 400);
}
