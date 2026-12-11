// Theme and text size. Loaded in <head> so the choice applies before first paint.
// It is a plain script, not deferred, so data-theme and data-text are on <html> before the first paint; style.css reads them.
// The choices stay in localStorage and are never sent to the server. No inline script or style, because of the Content Security Policy.
(() => {
  const root = document.documentElement;
  const THEMES = [["system", "Auto", "Match this device"], ["light", "Light", "Light theme"], ["dark", "Dark", "Dark theme"]];
  const SIZES = [["0", "A", "Default text size"], ["1", "A", "Large text"], ["2", "A", "Larger text"]];
  // Storage can throw (blocked, or private mode), so every access is wrapped.
  const read = (key) => {
    try { return localStorage.getItem(key); } catch { return null; }
  };
  const write = (key, value) => {
    try { value ? localStorage.setItem(key, value) : localStorage.removeItem(key); } catch { /* private mode: the choice lasts for this page only */ }
  };
  const apply = (attr, value) => (value ? root.setAttribute(attr, value) : root.removeAttribute(attr));

  // Only the saved choice is kept (keys postie-theme and postie-text). An unknown or missing value means follow the system and the default size.
  let theme = read("postie-theme");
  if (theme !== "light" && theme !== "dark") theme = "system";
  let size = read("postie-text");
  if (size !== "1" && size !== "2") size = "0";
  apply("data-theme", theme === "system" ? "" : theme);
  apply("data-text", size === "0" ? "" : size);

  // One radio group styled as a segmented control. Each option is [value, visible text, accessible label].
  function group(name, legend, options, current, pick) {
    const set = document.createElement("fieldset");
    set.className = `seg seg-${name}`;
    const title = document.createElement("legend");
    title.className = "vh";
    title.textContent = legend;
    set.append(title);
    for (const [value, text, label] of options) {
      const input = document.createElement("input");
      input.type = "radio";
      input.name = `pref-${name}`;
      input.value = value;
      input.checked = value === current;
      input.setAttribute("aria-label", label);
      input.addEventListener("change", () => pick(value));
      const face = document.createElement("span");
      face.textContent = text;
      face.setAttribute("aria-hidden", "true");
      const option = document.createElement("label");
      option.title = label;
      option.append(input, face);
      set.append(option);
    }
    return set;
  }

  // The masthead is not parsed yet while this script runs in <head>, so the controls wait for the DOM.
  document.addEventListener("DOMContentLoaded", () => {
    const masthead = document.querySelector(".masthead");
    if (!masthead) return;
    const box = document.createElement("div");
    box.className = "prefs";
    box.append(
      group("theme", "Theme", THEMES, theme, (v) => {
        write("postie-theme", v === "system" ? "" : v);
        apply("data-theme", v === "system" ? "" : v);
      }),
      group("text", "Text size", SIZES, size, (v) => {
        write("postie-text", v === "0" ? "" : v);
        apply("data-text", v === "0" ? "" : v);
      }),
    );
    masthead.querySelector(".wordmark").after(box);
  });
})();
