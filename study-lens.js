/* AA Study Library — optional, independent study annotations.
   Annotations are editorial study interpretations, not A.A. publication headings. */
(function () {
  "use strict";
  var lens = { data: null, chapter: "all", type: "all", query: "", enabled: true };
  var ui = {};
  var STORAGE_KEY = "aa-study-lens-enabled-v1";
  var TYPE_ALL = "all";
  function create(tag, className, textValue) {
    var node = document.createElement(tag);
    if (className) node.className = className;
    if (textValue !== undefined) node.textContent = textValue;
    return node;
  }
  function normalize(value) {
    return String(value || "").toLowerCase().normalize("NFKD")
      .replace(/[\u0300-\u036f]/g, "").replace(/[^a-z0-9]+/g, " ").trim();
  }
  function fingerprint(text) {
    let h = 2166136261;
    for (const c of text) h = Math.imul(h ^ c.charCodeAt(0), 16777619);
    return (h >>> 0).toString(36);
  }
  function matches(section, entry) {
    return entry.range.every((i, n) => section.paragraphs[i] != null &&
      fingerprint(section.paragraphs[i]) === entry.boundaries[n]);
  }
  function paragraph(book, section, index) {
    return document.getElementById(buildParagraphId(book.key, section.index, index));
  }
  function getType(type) {
    return lens.data.types.find(function (entry) { return entry.id === type; });
  }
  function goToEntry(chapter, entry) {
    const book = state.sourceById.get("bbook");
    const section = book?.sections.find(s => s.meta?.startPage === chapter.start);
    if (!section || !matches(section, entry)) {
      ui.message.textContent = "This passage is unavailable in the current text. Try reloading the library.";
      return;
    }
    ui.message.textContent = "";
    ui.tools.open = false;
    state.activeSectionBySource.set(book.id, section.id);
    setActiveSource(book.id);
    focusReadingStart(paragraph(book, section, entry.range[0]) || elements.activeTitle);
  }
  function makeFilter(type, value, label) {
    var btn = create("button", "lens-filter", label);
    btn.type = "button";
    if ((type === "type" && lens.type === value) || (type === "chapter" && lens.chapter === value)) {
      btn.classList.add("selected");
      btn.setAttribute("aria-pressed", "true");
    } else {
      btn.setAttribute("aria-pressed", "false");
    }
    if (type === "type" && value !== TYPE_ALL) {
      const typeInfo = getType(value);
      const sample = create("span", "lens-sample");
      sample.style.setProperty("--lens-color", typeInfo.color);
      sample.style.width = typeInfo.width + "px";
      btn.prepend(sample);
    }
    btn.addEventListener("click", function () {
      lens[type] = value;
      redraw();
    });
    return btn;
  }
  function redraw() {
    if (!lens.data) return;
    ui.typeFilters.replaceChildren();
    ui.typeFilters.appendChild(makeFilter("type", TYPE_ALL, "All"));
    lens.data.types.forEach(function (type) {
      ui.typeFilters.appendChild(makeFilter("type", type.id, type.label));
    });
    var chapters = lens.data.chapters.filter(function (ch) {
      return lens.chapter === TYPE_ALL || lens.chapter === ch.id;
    });
    var needle = normalize(lens.query);
    ui.list.replaceChildren();
    var count = 0;
    chapters.forEach(function (ch) {
      var entries = ch.entries.filter(function (entry) {
        return (lens.type === TYPE_ALL || entry.type === lens.type)
          && (!needle || normalize(ch.title + " " + entry.label + " " + entry.note + " " + entry.page).includes(needle));
      });
      if (!entries.length) return;
      var group = create("section", "lens-group");
      var groupTitle = create("div", "lens-group-title", ch.title + "  ·  pp. " + ch.start + "–" + ch.end);
      group.appendChild(groupTitle);
      entries.forEach(function (entry) {
        count++;
        var typ = getType(entry.type);
        var card = create("article", "lens-entry");
        card.style.setProperty("--lens-color", typ.color);
        var top = create("div", "lens-entry-top");
        var page = create("span", "lens-page", "p. " + entry.page);
        var kind = create("span", "lens-kind", typ.label);
        top.append(page, kind);
        var title = create("strong", "lens-entry-title", entry.label);
        var note = create("p", "lens-entry-note", entry.note);
        var go = create("button", "lens-go", "Open passage →");
        go.type = "button";
        go.addEventListener("click", function () { goToEntry(ch, entry); });
        card.append(top, title, note, go);
        group.appendChild(card);
      });
      ui.list.appendChild(group);
    });
    ui.total.textContent = count + " matching study markers";
    if (!count) ui.list.appendChild(create("p", "lens-empty", "No markers match these filters."));
    ui.toggle.checked = lens.enabled;
    ui.chapterSelect.value = lens.chapter;
  }
  // The overlay is a sibling of the app. Never insert controls, padding,
  // or wrappers into the book, even for passages spanning a page break.
  let cues = [];
  let frame = 0;
  function schedulePaint() {
    if (cues.length && !frame) frame = requestAnimationFrame(paint);
  }
  function paint() {
    frame = 0;
    const positions = cues.map(({first, last}) => [
      first.getBoundingClientRect().top, last.getBoundingClientRect().bottom
    ]);
    const height = ui.edge.clientHeight;
    cues.forEach(({glow}, i) => {
      const [top, bottom] = positions[i];
      glow.hidden = bottom <= 0 || top >= height || bottom <= top;
      if (glow.hidden) return;
      glow.style.transform = "translateY(" + top + "px)";
      glow.style.height = (bottom - top) + "px";
    });
  }
  function refreshReaderMarkers() {
    ui.edge.replaceChildren();
    cues = [];
    if (!lens.enabled || !lens.data || state.activeSourceId !== "bbook") return;
    const book = state.sourceById.get("bbook");
    const section = book?.sectionById.get(state.activeSectionBySource.get("bbook"));
    const chapter = lens.data.chapters.find(c => c.start === section?.meta?.startPage);
    if (!chapter) return;
    for (const entry of chapter.entries) {
      if (!matches(section, entry)) continue;
      const first = paragraph(book, section, entry.range[0]);
      const last = paragraph(book, section, entry.range[1]);
      if (!first || !last) continue;
      const type = getType(entry.type);
      const glow = create("div", "lens-glow");
      glow.style.setProperty("--lens-color", type.color);
      glow.style.width = type.width + "px";
      ui.edge.append(glow);
      cues.push({first, last, glow});
    }
    schedulePaint();
  }
  function init() {
    ui.tools = document.getElementById("libraryTools");
    ui.section = document.getElementById("toolsStudyLens");
    const panel = document.getElementById("toolsStudyLensPanel");
    if (!ui.tools || !ui.section || !panel) return;
    ui.launch = ui.section.querySelector("summary");
    try { lens.enabled = localStorage.getItem(STORAGE_KEY) !== "false"; } catch (e) {}
    var description = create("p", "lens-subhead",
      "In the Big Book (pp. 1–164), the glow along the left edge changes color as you read. Use the key below to identify each passage.");
    var controls = create("div", "lens-controls");
    var firstRow = create("div", "lens-control-row");
    ui.chapterSelect = create("select");
    ui.chapterSelect.setAttribute("aria-label", "Filter study markers by chapter");
    var allOpt = create("option", "", "All chapters");
    allOpt.value = "all";
    ui.chapterSelect.appendChild(allOpt);
    ui.chapterSelect.addEventListener("change", function () {
      lens.chapter = ui.chapterSelect.value; redraw();
    });
    ui.search = create("input");
    ui.search.type = "search";
    ui.search.placeholder = "Search markers and pages";
    ui.search.setAttribute("aria-label", "Search study markers");
    ui.search.addEventListener("input", function () { lens.query = ui.search.value; redraw(); });
    var toggleLabel = create("label");
    ui.toggle = create("input");
    ui.toggle.type = "checkbox";
    ui.toggle.addEventListener("change", function () {
      lens.enabled = ui.toggle.checked;
      try { localStorage.setItem(STORAGE_KEY, String(lens.enabled)); } catch (e) {}
      refreshReaderMarkers();
    });
    toggleLabel.append(ui.toggle, document.createTextNode(" Show left-edge glow"));
    firstRow.append(ui.chapterSelect, ui.search);
    ui.typeFilters = create("div", "lens-type-filters");
    ui.total = create("div", "lens-total");
    ui.message = create("div", "lens-message");
    ui.message.setAttribute("role", "status");
    controls.append(toggleLabel, ui.typeFilters,
      create("p", "lens-subhead", "Choose a category to filter this list. The reader still shows all seven colors."),
      firstRow, ui.total, ui.message);
    ui.list = create("div", "lens-list");
    var footnote = create("p", "lens-footnote",
      "These study notes reflect editorial interpretations. Unmarked passages have no assigned category.");
    panel.append(description, controls, ui.list, footnote);
    ui.edge = create("div", "lens-edge");
    ui.edge.setAttribute("aria-hidden", "true");
    document.body.append(ui.edge);
    const reader = document.getElementById("content");
    new MutationObserver(refreshReaderMarkers).observe(reader, {childList:true});
    if (window.ResizeObserver) {
      const sizes = new ResizeObserver(schedulePaint);
      sizes.observe(reader);
      sizes.observe(document.body);
    }
    window.addEventListener("scroll", schedulePaint, {passive:true, capture:true});
    window.addEventListener("resize", schedulePaint);
    window.visualViewport?.addEventListener("resize", schedulePaint);
    fetch("study-map.json?v=colors", {cache:"no-cache"})
      .then(function (res) { if (!res.ok) throw new Error("Study map not found"); return res.json(); })
      .then(function (data) {
        if (data.schema !== "aa-study-lens/v2" || !data.chapters || !data.types) throw new Error("Invalid study map");
        lens.data = data;
        data.chapters.forEach(function (ch) {
          var option = create("option", "", ch.title + " (pp. " + ch.start + "–" + ch.end + ")");
          option.value = ch.id;
          ui.chapterSelect.appendChild(option);
        });
        ui.launch.textContent = "Study Lens";
        redraw();
        refreshReaderMarkers();
      }).catch(function (e) {
        ui.list.textContent = "Couldn’t load the study map. Try reloading the page.";
        ui.launch.textContent = "Study Lens (unavailable)";
      });
  }
  document.addEventListener("DOMContentLoaded", init);
})();
