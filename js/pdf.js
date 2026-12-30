/* Reading PDF files with pdf.js, which comes from this same website and runs on this computer. */
import { fromBase64 } from "./bytes.js";

const folder = new URL("pdf/", document.baseURI).href;
let library = null;
let characterTables = null;

/** Loads something once. After a failure the next call tries again. */
function loadLibrary() {
  if (!library) {
    library = import(`${folder}pdf.min.mjs`).then((lib) => {
      lib.GlobalWorkerOptions.workerSrc = `${folder}pdf.worker.min.mjs`;
      return lib;
    });
    library.catch(() => {
      library = null;
    });
  }
  return library;
}

async function download(name) {
  const answer = await fetch(folder + name);
  if (!answer.ok) {
    throw new Error(name);
  }
  return answer;
}

// Chinese, Japanese and Korean files can need tables that say which character a code stands for. All tables are in one file.
async function characterTable(name) {
  if (!characterTables) {
    characterTables = download("cmaps.json").then((answer) => answer.json());
    characterTables.catch(() => {
      characterTables = null;
    });
  }
  const table = (await characterTables)[name.replace(/(?:\.bcmap)?$/, ".bcmap")];
  if (!table) {
    throw new Error(name);
  }
  return fromBase64(table);
}

class ExtraFiles {
  async fetch({ kind, filename }) {
    return kind === "cMapUrl" ? characterTable(filename) : new Uint8Array(await (await download(filename)).arrayBuffer());
  }
}

/** A copy of the bytes goes to the reader, because the reader keeps what it gets. */
export async function openPdf(bytes) {
  const lib = await loadLibrary().catch(() => {
    throw new Error("the PDF reader could not be loaded");
  });
  const task = lib.getDocument({ data: bytes.slice(), wasmUrl: folder, cMapUrl: folder, cMapPacked: true, BinaryDataFactory: ExtraFiles });
  try {
    return { doc: await task.promise, close: () => task.destroy() };
  } catch (error) {
    task.destroy();
    throw new Error(error && error.name === "PasswordException" ? "password protected" : "not a readable PDF");
  }
}

/** The pieces of text of a page with their place: t is the transform, w and h the width and height. */
export async function pageItems(doc, number) {
  const page = await doc.getPage(number);
  const { items } = await page.getTextContent();
  return items.map(({ str = "", hasEOL, transform, width, height }) => ({
    text: str + (hasEOL ? "\n" : ""),
    len: str.length,
    t: transform,
    w: width,
    h: height,
  }));
}
