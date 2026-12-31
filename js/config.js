/* The version and the limits. The version also stands in mailinfo.html and manifest.xml: tools/pack.sh checks that they are the same. */
export const VERSION = "1.18.1";
export const START_LIMIT = 15000; // Milliseconds that Outlook gets to start.
export const WAIT = 125000; // Milliseconds for an answer of the AI.
export const KEEP_DAYS = 7; // For answers of the AI and the text of scans.
export const MAX_CASES = 8; // Emails that stay in memory.

export const MAX_ZIP = 25 * 1024 * 1024; // Bytes of one file, also after unpacking.
export const MAX_FILES = 20;
export const MAX_PAGES = 30; // Per PDF.
export const MAX_SCAN = 15; // Pages per scan.
export const MAX_TEXT = 300000; // Characters per file.
export const MAX_SEND = 60000; // The AI accepts 65,536 characters, including the callback address that the flow adds.
