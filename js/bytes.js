/* Bytes and base64, the form in which Outlook passes files. */
export function fromBinary(text) {
  return Uint8Array.from(text, (character) => character.charCodeAt(0));
}
export const fromBase64 = (text) => fromBinary(atob(text));

export function toBase64(bytes) {
  let text = "";
  for (let i = 0; i < bytes.length; i += 8192) {
    text += String.fromCharCode(...bytes.subarray(i, i + 8192)); // In pieces, because a call takes a limited number of values.
  }
  return btoa(text);
}
