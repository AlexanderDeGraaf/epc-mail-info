/* The look: the colours of Outlook, with or without the EP&C frame. */
import { supports } from "./outlook.js";
import { readSetting, writeSetting } from "./storage.js";
import { isSourceWindow } from "./viewer.js";

const SETTING = "epc-mail-info-look";
const root = document.documentElement;

export const currentLook = () => root.getAttribute("data-look") || "";
function showLook(name) {
  if (name === "epc") {
    root.setAttribute("data-look", name);
  } else {
    root.removeAttribute("data-look");
  }
}
export function chooseLook(name) {
  writeSetting(SETTING, name);
  showLook(name);
}

/** How light a colour such as #ffffff is, from 0 to 1. Returns -1 when it is not a colour. */
function lightness(hex) {
  const match = /^#?([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i.exec(hex || "");
  if (!match) {
    return -1;
  }
  const [r, g, b] = match.slice(1).map((part) => {
    const value = parseInt(part, 16) / 255;
    return value <= 0.04045 ? value / 12.92 : ((value + 0.055) / 1.055) ** 2.4;
  });
  return 0.2126 * r + 0.7152 * g + 0.0722 * b;
}

/** Follows the theme of Outlook. An older Outlook does not tell it, then the panel stays light. */
export function applyTheme(officeTheme) {
  const background = officeTheme && officeTheme.bodyBackgroundColor;
  const light = lightness(background);
  const dark = light >= 0 ? light < 0.3 : /[?&]dark=1/.test(location.search);
  root.toggleAttribute("data-dark", dark);
  // The background of Outlook itself, when the text stays easy to read on it.
  const contrast = dark ? 1.05 / (light + 0.05) : (light + 0.05) / (lightness("#5c5c5c") + 0.05);
  if (light >= 0 && contrast >= (dark ? 10 : 5.5)) {
    root.style.setProperty("--bg", `#${background.replace("#", "")}`);
  } else {
    root.style.removeProperty("--bg");
  }
}

export function startTheme() {
  showLook(readSetting(SETTING));
  applyTheme(Office.context.officeTheme);
  if (!isSourceWindow && supports("1.14")) {
    try {
      Office.context.mailbox.addHandlerAsync(Office.EventType.OfficeThemeChanged, (event) => applyTheme(event && event.officeTheme));
    } catch {
      // Then the colours change when the panel opens again.
    }
  }
}
