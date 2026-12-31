/* "Copy result": the whole result of the check as Dutch text. */
import { splitPoints } from "./check.js";
import { editItems } from "./edits.js";
import { partOf } from "./rows.js";

const FIELDS = {
  "EP&C ref.": "EP&C-ref.",
  "Their ref.": "Ref. afzender",
  Number: "Nummer",
  Title: "Titel",
  Applicant: "Aanvrager",
  Inventor: "Uitvinder",
  "Filing date": "Indieningsdatum",
  Priority: "Prioriteit",
  "Grant date": "Verleningsdatum",
  Costs: "Kosten",
};
const TYPES = {
  Instructions: "instructies",
  Request: "verzoek",
  "Filing report": "indieningsrapport",
  Confirmation: "bevestiging",
  "Office communication": "offici\u00eble mededeling",
  Correspondence: "correspondentie",
  "Information only": "ter informatie",
};
const ROLES = { Client: "Cli\u00ebnt", Colleague: "Collega" };

const withReason = (value, reason) => (reason ? `${value}, ${reason}` : value);
const list = (title, items) => (items.length ? [title, ...items.map((item) => `- ${item}`)] : []);

function remark(row) {
  if (row.changed) {
    return " [aangepast]";
  }
  if (row.warn) {
    return " [controleren]";
  }
  return row.proof && row.proof.scan ? " [uit scan]" : "";
}

/** edits are the changes of the user. */
export function resultText(answer, items, edits) {
  const rows = editItems(items, edits, partOf);
  const entries = editItems(answer.entry || [], edits, () => "entry");
  const used = rows.filter((row) => row.verdict !== "not_supported" && row.verdict !== "skipped");
  const role = ROLES[answer.role] || answer.role.replace(/^([A-Z]{2}) patent authority$/, "octrooi-instantie $1");
  const fields = Object.entries(FIELDS).flatMap(([field, name]) => {
    const values = used.filter((row) => row.field === field).map((row) => row.value + remark(row));
    return values.length ? [`${name}: ${values.join(", ")}`] : [];
  });
  return [
    answer.samenvatting && `Samenvatting: ${answer.samenvatting}`,
    role && `Afzender: ${withReason(role, TYPES[answer.type])}`,
    answer.document && `Document: ${answer.document}`,
    ...list("Gevraagd:", splitPoints(answer.gevraagd)),
    ...used.filter((row) => row.field === "Deadline").map((row) => `Termijn: ${withReason(row.value, row.reason)}${remark(row)}`),
    ...fields,
    ...answer.foreign
      .filter((x) => x.relevant)
      .map((x) => `Anderstalige bijlage ${x.source}${x.language ? ` (${x.language})` : ""}: ${x.relevant}`),
    ...list(
      "Invoer:",
      entries.map((x) => withReason(`${x.field}: ${x.value}${remark(x)}`, x.why)),
    ),
    answer.let_op && `Let op: ${answer.let_op}`,
  ]
    .filter(Boolean)
    .join("\n");
}
