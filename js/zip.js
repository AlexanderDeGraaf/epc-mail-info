import { MAX_ZIP } from "./config.js";

export function listZip(b) {
  const v = new DataView(b.buffer, b.byteOffset, b.byteLength);
  let e = -1;
  let i;
  for (i = b.length - 22; i >= Math.max(0, b.length - 65557); i--) {
    if (v.getUint32(i, true) === 0x06054b50) {
      e = i;
      break;
    }
  }
  if (e < 0) {
    throw new Error("This is not a readable ZIP file.");
  }
  const n = v.getUint16(e + 10, true);
  let p = v.getUint32(e + 16, true);
  const out = [];
  if (p === 0xffffffff) {
    throw new Error("This ZIP format is too large to list.");
  }
  for (i = 0; i < n && p + 46 <= b.length; i++) {
    if (v.getUint32(p, true) !== 0x02014b50) {
      break;
    }
    const flags = v.getUint16(p + 8, true);
    const len = v.getUint16(p + 28, true);
    const name = new TextDecoder(flags & 0x800 ? "utf-8" : "windows-1252").decode(b.subarray(p + 46, p + 46 + len));
    if (!/\/$/.test(name)) {
      out.push({
        name,
        size: v.getUint32(p + 24, true),
        locked: (flags & 1) === 1,
        method: v.getUint16(p + 10, true),
        packed: v.getUint32(p + 20, true),
        at: v.getUint32(p + 42, true),
      });
    }
    p += 46 + len + v.getUint16(p + 30, true) + v.getUint16(p + 32, true);
  }
  return out;
}

/** Unpacks one file from a ZIP in memory. Stops when it grows larger than the limit. */
export async function unzip(b, f) {
  const v = new DataView(b.buffer, b.byteOffset, b.byteLength);
  if (f.locked) {
    throw new Error("password protected");
  }
  if (f.at + 30 > b.length || v.getUint32(f.at, true) !== 0x04034b50) {
    throw new Error("damaged ZIP");
  }
  const from = f.at + 30 + v.getUint16(f.at + 26, true) + v.getUint16(f.at + 28, true);
  const data = b.subarray(from, from + f.packed);
  if (f.method === 0) {
    return data.slice();
  }
  if (f.method !== 8 || typeof DecompressionStream !== "function") {
    throw new Error("this ZIP format cannot be unpacked here");
  }
  const reader = new Blob([data]).stream().pipeThrough(new DecompressionStream("deflate-raw")).getReader();
  const chunks = [];
  let total = 0;
  for (;;) {
    const r = await reader.read();
    if (r.done) {
      break;
    }
    total += r.value.length;
    if (total > MAX_ZIP) {
      reader.cancel();
      throw new Error("larger than 25 MB");
    }
    chunks.push(r.value);
  }
  const out = new Uint8Array(total);
  let p = 0;
  chunks.forEach((c) => {
    out.set(c, p);
    p += c.length;
  });
  return out;
}
