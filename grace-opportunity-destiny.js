/* Original study companion; separate from A.A. literature. */
(() => {
  "use strict";
  const months = ["January", "February", "March", "April", "May", "June",
    "July", "August", "September", "October", "November", "December"];
  const fields = ["grace", "opportunity", "destiny"];

  function dateKey(meta = {}) {
    const month = months.indexOf(meta.month);
    const day = Number(meta.day);
    if (month < 0 || !Number.isInteger(day) || day < 1 ||
        day > new Date(Date.UTC(2024, month + 1, 0)).getUTCDate()) return null;
    return String(month + 1).padStart(2, "0") + "-" + String(day).padStart(2, "0");
  }
  function getEntry(meta) {
    const key = dateKey(meta);
    const entry = key && globalThis.AAGodReflections?.[key];
    return entry && fields.every(field => typeof entry[field] === "string" && entry[field].trim()) ? entry : null;
  }
  if (typeof module !== "undefined" && module.exports) {
    module.exports = {dateKey, getEntry};
    return;
  }

  let modal, closeButton, body, origin;
  function element(tag, className, value) {
    const node = document.createElement(tag);
    if (className) node.className = className;
    if (value) node.textContent = value;
    return node;
  }
  function initModal() {
    if (modal) return;
    modal = element("dialog", "highlight-card god-reflection-modal");
    modal.id = "godReflectionModal";
    modal.setAttribute("aria-labelledby", "godReflectionTitle");
    modal.setAttribute("aria-describedby", "godReflectionDisclaimer");
    const header = element("header", "highlight-card-header");
    const title = element("h2", "highlight-card-heading", "Grace, Opportunity & Destiny");
    title.id = "godReflectionTitle";
    closeButton = element("button", "highlight-card-close", "Close");
    closeButton.type = "button";
    header.append(title, closeButton);
    body = element("div", "highlight-card-body god-reflection-body");
    modal.append(header, body);
    document.body.append(modal);
    closeButton.addEventListener("click", () => modal.close());
    modal.addEventListener("click", event => {
      if (event.target === modal) modal.close();
    });
    modal.addEventListener("keydown", event => {
      if (event.key === "Escape") event.stopPropagation();
    });
    modal.addEventListener("close", () => {
      if (origin?.isConnected) {
        origin.setAttribute("aria-expanded", "false");
        origin.focus({preventScroll: true});
      }
      origin = null;
      body.replaceChildren();
    });
  }

  function show(meta, entry, trigger) {
    initModal();
    if (modal.open) return;
    origin = trigger;
    const dateLine = element("p", "god-reflection-date", meta.month + " " + Number(meta.day));
    const reading = element("p", "god-reflection-reading", meta.title || "");
    body.replaceChildren(dateLine, reading);
    const labels = ["Grace", "Opportunity", "Destiny"];
    for (const [index, field] of fields.entries()) {
      const row = element("section", "god-reflection-row");
      row.dataset.aspect = field;
      const letter = element("span", "god-reflection-letter", labels[index][0]);
      letter.setAttribute("aria-hidden", "true");
      const copy = element("div", "god-reflection-copy");
      copy.append(element("h3", "", labels[index]), element("p", "", entry[field]));
      row.append(letter, copy);
      body.append(row);
    }
    const note = element("p", "god-reflection-note", "Original study companion · independent interpretation, not A.A. literature.");
    note.id = "godReflectionDisclaimer";
    body.append(note);
    modal.style.setProperty("--god-scale", typeof state !== "undefined" ? String(state.dailyFontScale || 1) : "1");
    trigger.setAttribute("aria-expanded", "true");
    modal.showModal();
    body.scrollTop = 0;
    closeButton.focus({preventScroll: true});
  }
  function appendLink(container, meta) {
    const entry = getEntry(meta);
    if (!entry) return null;
    initModal();
    const section = element("div", "god-reflection-footer");
    const button = element("button", "god-reflection-link");
    button.type = "button";
    button.setAttribute("aria-haspopup", "dialog");
    button.setAttribute("aria-controls", "godReflectionModal");
    button.setAttribute("aria-expanded", "false");
    const text = element("span", "", "Grace, Opportunity & Destiny");
    const arrow = document.createElementNS("http://www.w3.org/2000/svg", "svg");
    arrow.setAttribute("class", "god-reflection-arrow");
    arrow.setAttribute("aria-hidden", "true");
    arrow.setAttribute("viewBox", "0 0 24 24");
    const path = document.createElementNS("http://www.w3.org/2000/svg", "path");
    path.setAttribute("d", "M9 5l7 7-7 7");
    arrow.append(path);
    button.append(text, arrow);
    button.addEventListener("click", () => show(meta, entry, button));
    section.append(button);
    container.append(section);
    return button;
  }
  window.AAReflectionCompanion = {appendLink, dateKey, getEntry};
})();
