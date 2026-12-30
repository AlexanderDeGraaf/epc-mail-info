/* Reading from Outlook. Nothing here changes, moves, sends or deletes anything. */
import { fromBase64 } from "./bytes.js";
import { htmlToText } from "./text.js";

export const pause = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

export function supports(version) {
  try {
    return Office.context.requirements.isSetSupported("Mailbox", version);
  } catch {
    return false;
  }
}

/** start gets the function that Outlook calls with its answer. */
function call(start, ms = 20000) {
  return new Promise((resolve, reject) => {
    const timer = setTimeout(() => reject(new Error("Outlook did not answer in time.")), ms);
    try {
      start((result) => {
        clearTimeout(timer);
        if (result && result.status === "succeeded") {
          resolve(result.value);
        } else {
          reject(new Error((result && result.error && result.error.message) || "Outlook returned an error."));
        }
      });
    } catch (error) {
      clearTimeout(timer);
      reject(error);
    }
  });
}

export async function attachmentBytes(item, file) {
  const answer = await call((done) => item.getAttachmentContentAsync(file.id, done), 60000);
  if (answer.format !== "base64") {
    throw new Error("Outlook does not supply this as a file");
  }
  return fromBase64(answer.content);
}

/** Formatted text first, plain text second, and the same again after a short wait. */
async function readBody(item, stillOpen) {
  let problem = "";
  for (const wait of [0, 600, 1800]) {
    if (wait) {
      await pause(wait);
    }
    if (!stillOpen()) {
      break;
    }
    try {
      const text = htmlToText((await call((done) => item.body.getAsync("html", done))) || "");
      if (text) {
        return { text };
      }
    } catch (error) {
      problem = error.message;
    }
    try {
      return { text: (await call((done) => item.body.getAsync("text", done))) || "" };
    } catch (error) {
      problem = error.message;
    }
  }
  return { error: problem || "Outlook did not supply the text." };
}

/** The date in the first Received line of the headers, or null. */
async function readReceived(item) {
  if (!supports("1.8")) {
    return null;
  }
  const headers = await call((done) => item.getAllInternetHeadersAsync(done), 8000).catch(() => "");
  const line = /^Received:([\s\S]*?)(?=\r?\n[^\s])/im.exec(`${headers || ""}\nX`);
  const date = line && new Date(line[1].replace(/\s+/g, " ").split(";").pop().trim());
  return date && !isNaN(date) ? date : null;
}

export async function readMail(item, stillOpen) {
  // One call after the other: the installed Outlook can fail with "internal error" when it is still busy with the email.
  const body = await readBody(item, stillOpen);
  const received = await readReceived(item);
  const { userProfile } = Office.context.mailbox;
  return {
    me: (userProfile && userProfile.emailAddress) || "",
    subject: item.subject,
    from: item.from || {},
    to: item.to || [],
    cc: item.cc || [],
    body: body.text || "",
    bodyError: body.error || "",
    received,
    created: item.dateTimeCreated || null,
    attachments: (item.attachments || []).map((file) => ({
      id: file.id,
      name: file.name || "(no name)",
      size: file.size,
      inline: file.isInline === true,
      type: String(file.attachmentType),
    })),
    read: [], // Every file that was opened, with its text or the reason why not.
    texts: [], // Only the files with text.
  };
}
