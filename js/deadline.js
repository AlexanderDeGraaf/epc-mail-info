/* How far away a stated date is. Counts from the day of receipt. Nothing is calculated from a period. */
import { showDate } from "./text.js";

const DAY = 864e5;

export function urgency(days) {
  if (days < 0) {
    return "Check, already passed";
  }
  if (days <= 14) {
    return "Urgent";
  }
  return days <= 30 ? "Due soon" : "Normal";
}

/** date is dd-mm-yyyy. Returns the days from the start date, and the name of the day when it falls in a weekend. */
function distance(date, from) {
  const [day, month, year] = date.split("-").map(Number);
  const target = Date.UTC(year, month - 1, day);
  const start = Date.UTC(from.getFullYear(), from.getMonth(), from.getDate());
  return { days: Math.round((target - start) / DAY), weekend: { 6: "a Saturday", 0: "a Sunday" }[new Date(target).getUTCDay()] || "" };
}

function distanceText({ days, weekend }) {
  const count = Math.abs(days);
  return `${count} ${count === 1 ? "day" : "days"} ${days < 0 ? "before" : "after"} receipt${weekend ? `, ${weekend}` : ""}`;
}

export function receivedOn(mail) {
  const date = mail.received || mail.created;
  return date ? new Date(date) : null;
}

/** "Urgent, 12 days after receipt" for a date that the AI gave. */
export function describeDate(mail, date) {
  const from = receivedOn(mail);
  if (!from) {
    return null;
  }
  const far = distance(date, from);
  return { level: urgency(far.days), text: distanceText(far) };
}

export function describeDeadline(deadline) {
  return [
    urgency(deadline.days),
    distanceText(deadline),
    deadline.unclear,
    /^(?:message|subject)$/.test(deadline.where) ? "" : deadline.where,
    deadline.more ? `${deadline.more} more below` : "",
  ]
    .filter(Boolean)
    .join(", ");
}

/** The dates that a found date can mean: two when day and month are unclear, the next one when the year is missing. */
function readings(found, from) {
  if (/^Unclear/.test(found.note || "")) {
    return found.note.match(/\d\d-\d\d-\d{4}/g);
  }
  if (!found.key.startsWith("~")) {
    return [found.value];
  }
  const [day, month] = found.key.slice(1).split("-").map(Number);
  const passed = month < from.getMonth() + 1 || (month === from.getMonth() + 1 && day < from.getDate());
  return [showDate(day, month, from.getFullYear() + (passed ? 1 : 0))];
}

/** The first date next to a deadline word that has not passed. If all have passed, the latest one. */
export function nearestDeadline(mail, dates) {
  const from = receivedOn(mail);
  const stated = dates.filter((x) => x.near && !x.earlier);
  if (!from || !stated.length) {
    return null;
  }
  let best = null;
  stated.forEach((found) => {
    const options = readings(found, from);
    options.forEach((date) => {
      const { days, weekend } = distance(date, from);
      const better = !best || (days >= 0 && (best.days < 0 || days < best.days)) || (days < 0 && best.days < 0 && days > best.days);
      if (better) {
        const note = found.note || "";
        const unclear = /^Unclear/.test(note) ? "day and month unclear" : /^Year/.test(note) ? "year not stated, next one assumed" : "";
        best = { days, date, shown: options.length > 1 ? options.join(" or ") : date, found, unclear, weekend, where: found.where };
      }
    });
  });
  return { ...best, more: stated.length - 1 };
}
