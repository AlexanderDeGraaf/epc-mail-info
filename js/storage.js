/* What this computer remembers. Without storage the panel works as usual, but forgets. */
import { KEEP_DAYS } from "./config.js";

const FLOW = "epc-mail-info-flow";

export function readSetting(name) {
  try {
    return localStorage.getItem(name) || "";
  } catch {
    return "";
  }
}
/** An empty value removes the setting. Returns whether it was kept. */
export function writeSetting(name, value) {
  try {
    if (value) {
      localStorage.setItem(name, value);
    } else {
      localStorage.removeItem(name);
    }
    return true;
  } catch {
    return false;
  }
}

/** Only an address of Power Automate is accepted, so that an email can never go to another website by mistake. */
export function flowAddress(text) {
  try {
    const url = new URL(String(text).trim());
    const allowed = url.protocol === "https:" && !url.username && /\.(?:api\.powerplatform\.com|logic\.azure\.com)$/.test(url.hostname);
    return allowed ? url.href : "";
  } catch {
    return "";
  }
}

// Kept on this computer only, until the user removes it. Never in the code: this website is public.
let flow = flowAddress(readSetting(FLOW));
export const currentFlow = () => flow;
export function rememberFlow(address) {
  flow = address;
  return writeSetting(FLOW, address);
}

const LIMIT = "epc-mail-info-copilot";
export const COPILOT_LIMITS = [8000, 16000, 100000]; // Characters that Copilot takes at once. It depends on the licence.
export const copilotLimit = () => COPILOT_LIMITS.find((x) => String(x) === readSetting(LIMIT)) || COPILOT_LIMITS[0];
export const chooseCopilotLimit = (value) => writeSetting(LIMIT, value);

/* Answers of checks and the text of scans. */
const STORE = "checks";
const oldestKept = () => Date.now() - KEEP_DAYS * 864e5;
let database = null;

function openDatabase() {
  database ??= new Promise((resolve, reject) => {
    const request = indexedDB.open("epc-mail-info", 1);
    request.onupgradeneeded = () => request.result.createObjectStore(STORE, { keyPath: "key" });
    request.onerror = request.onblocked = () => reject(request.error || new Error("blocked"));
    request.onsuccess = () => {
      removeOld(request.result);
      resolve(request.result);
    };
  });
  return database;
}

function removeOld(db) {
  const request = db.transaction(STORE, "readwrite").objectStore(STORE).openCursor();
  request.onsuccess = () => {
    const cursor = request.result;
    if (!cursor) {
      return;
    }
    if (!(cursor.value.at > oldestKept())) {
      cursor.delete();
    }
    cursor.continue();
  };
}

async function inStore(mode, work) {
  try {
    const db = await openDatabase();
    return await new Promise((resolve, reject) => {
      const transaction = db.transaction(STORE, mode);
      const request = work(transaction.objectStore(STORE));
      transaction.oncomplete = () => resolve(request.result);
      transaction.onerror = transaction.onabort = () => reject(transaction.error);
    });
  } catch {
    return null;
  }
}

export async function readCheck(key) {
  const kept = key ? await inStore("readonly", (store) => store.get(key)) : null;
  return kept && kept.at > oldestKept() ? kept : null;
}
export const keepCheck = (check) => (check.key ? inStore("readwrite", (store) => store.put(check)) : null);
export const deleteChecks = () => inStore("readwrite", (store) => store.clear());
