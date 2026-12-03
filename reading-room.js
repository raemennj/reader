/* Personal reading controls. All preferences and positions stay on this device. */
(() => {
  "use strict";

  const positionKey = "aa-reading-room-position-v1";
  const bookSizeKey = "aa-reading-room-book-size-v1";
  const get = id => document.getElementById(id);
  const today = get("readingToday");
  const resume = get("readingResume");
  const focus = get("enterReadingFocus");
  const exit = get("exitReadingFocus");
  const smaller = get("readingSmaller");
  const larger = get("readingLarger");
  const sizeValue = get("readingSizeValue");
  const toolsPanel = get("libraryTools");
  const savedNotes = get("toolsSavedNotes");
  if (![today, resume, focus, exit, smaller, larger, sizeValue].every(Boolean)) return;

  function load(key, fallback) {
    try { return JSON.parse(localStorage.getItem(key)) ?? fallback; }
    catch { return fallback; }
  }
  function save(key, value) {
    try { localStorage.setItem(key, JSON.stringify(value)); } catch {}
  }
  const isBook = source => source?.kind === "book" && source.id !== "dictionary";
  const current = () => state.sourceById.get(state.activeSourceId);
  const sectionFor = source => source?.sectionById.get(state.activeSectionBySource.get(source.id));
  const clamp = (n, min, max) => Math.min(max, Math.max(min, n));
  const storedSize = Number(load(bookSizeKey, 1));
  let bookSize = Number.isFinite(storedSize) ? clamp(storedSize, .9, 1.5) : 1;
  let bookmark = load(positionKey, null);
  let rendered = null;
  let timer;
  let restoring = false;
  let quiet = false;

  function point() {
    if (!rendered || !isBook(rendered.source)) return null;
    const {source} = rendered;
    const section = sectionFor(source);
    if (!section) return null;
    const page = readingBooks.has(source.id) ? get(section.id) : elements.content;
    if (!page) return null;
    return {source:source.id, section:section.id, offset:Math.round(Math.max(0, 18 - page.getBoundingClientRect().top)), width:window.innerWidth};
  }
  function refreshButtons() {
    const source = current();
    const daily = state.sourceById.get("daily");
    today.disabled = !daily;
    savedNotes.disabled = !daily;
    const now = !!daily && source?.id === "daily" && sectionFor(daily)?.id === getDefaultDailyId(daily);
    if (now) today.setAttribute("aria-current", "page");
    else today.removeAttribute("aria-current");
    focus.disabled = !(isBook(source) || source?.id === "daily");
    const bookmarked = state.sourceById.get(bookmark?.source);
    const section = isBook(bookmarked) ? bookmarked.sectionById.get(bookmark?.section) : null;
    resume.hidden = !section || source?.id === bookmarked.id;
    if (section) {
      get("readingResumeTitle").textContent = section.heading === bookmarked.title
        ? bookmarked.title : bookmarked.title + " · " + section.heading;
    }
    const dailySize = source?.id === "daily";
    const activeSize = dailySize ? state.dailyFontScale || 1 : bookSize;
    sizeValue.value = Math.round(activeSize * 100) + "%";
    smaller.disabled = activeSize <= (dailySize ? DAILY_FONT_SCALE_MIN : .9) + .001;
    larger.disabled = activeSize >= (dailySize ? DAILY_FONT_SCALE_MAX : 1.5) - .001;
    document.documentElement.style.setProperty("--book-scale", bookSize);
  }
  function record(position = point()) {
    if (restoring || !position) return;
    bookmark = position;
    save(positionKey, bookmark);
    refreshButtons();
  }
  function adjustSize(direction) {
    if (current()?.id === "daily") nudgeDailyFontScale(direction);
    else {
      bookSize = Number(clamp(bookSize + .1 * direction, .9, 1.5).toFixed(2));
      save(bookSizeKey, bookSize);
    }
    refreshButtons();
  }
  function closeMenus() {
    for (const id of ["literatureMenu", "libraryTools"]) get(id).open = false;
    closeDropdown();
  }
  function readingAnchor() {
    const paragraphs = [...elements.content.querySelectorAll("p.para,.daily-shell .quote,.daily-shell .reflection")];
    return paragraphs.find(p => p.getBoundingClientRect().bottom > 24) || elements.content;
  }
  function setFocus(on, restoreFocus = true) {
    if (quiet === on) return;
    const anchor = readingAnchor();
    const top = anchor.getBoundingClientRect().top;
    quiet = on;
    if (on) closeMenus();
    document.body.classList.toggle("reading-focus", on);
    focus.setAttribute("aria-pressed", String(on));
    exit.hidden = !on;
    if (window.scrollY > 12) window.scrollBy(0, anchor.getBoundingClientRect().top - top);
    if (restoreFocus) (on ? exit : focus).focus({preventScroll:true});
  }

  today.addEventListener("click", () => {
    record();
    closeMenus();
    showTodayDaily();
    window.scrollTo(0, 0);
  });
  resume.addEventListener("click", () => {
    const saved = bookmark;
    const source = state.sourceById.get(saved?.source);
    if (!isBook(source) || !source.sectionById.has(saved.section)) return;
    clearTimeout(timer);
    restoring = true;
    closeMenus();
    state.activeSectionBySource.set(source.id, saved.section);
    setActiveSource(source.id);
    requestAnimationFrame(() => {
      const sectionRoot = readingBooks.has(source.id) ? get(saved.section) : elements.content;
      const sameWidth = Math.abs(saved.width - window.innerWidth) < 24;
      const offset = sameWidth && Number.isFinite(saved.offset) ? Math.max(0, saved.offset) : 0;
      if (sectionRoot) window.scrollTo(0, Math.max(0, window.scrollY + sectionRoot.getBoundingClientRect().top + offset - 18));
      requestAnimationFrame(() => { restoring = false; record(); });
    });
  });
  focus.addEventListener("click", () => setFocus(true));
  exit.addEventListener("click", () => setFocus(false));
  document.addEventListener("keydown", event => {
    if (event.key === "Escape" && quiet && !isDailyMenuOpen() && !isDailyCalendarOpen())
      setFocus(false);
  });
  smaller.addEventListener("click", () => adjustSize(-1));
  larger.addEventListener("click", () => adjustSize(1));
  window.addEventListener("scroll", () => {
    clearTimeout(timer);
    if (!restoring && isBook(rendered?.source)) timer = setTimeout(() => record(), 180);
  }, {passive:true});
  window.addEventListener("pagehide", () => record());

  // Keep the original notes, calendar, highlighting, and search rendering.
  const baseRender = renderActiveSource;
  renderActiveSource = () => {
    const source = current();
    const section = sectionFor(source);
    const changed = rendered?.source !== source || rendered?.section !== section?.id;
    const before = changed ? point() : null;
    if (before && rendered.source !== source) record(before);
    clearTimeout(timer);
    baseRender();
    rendered = {source, section:sectionFor(source)?.id};
    document.body.dataset.readingSource = source?.id || "";
    if (quiet && !isBook(source) && source?.id !== "daily") setFocus(false, false);
    const metadata = sectionFor(source)?.meta;
    if (source?.id === "bbook" && metadata?.displayChapter) {
      elements.activeKicker.textContent = "Big Book · Chapter " + metadata.displayChapter;
      if (metadata.headingFootnote) {
        const note = document.createElement("sup");
        note.textContent = "*";
        note.setAttribute("aria-label", "footnote");
        elements.activeTitle.append(note);
      }
    }
    if (changed && isBook(source) && !restoring) {
      record({source:source.id, section:rendered.section, offset:0, width:window.innerWidth});
    }
    refreshButtons();
  };
  savedNotes.addEventListener("click", () => openDailyMenu({savedOnly:true, trigger:savedNotes}));
  get("searchForm").addEventListener("submit", () => {
    if (!state.searchTerm) return;
    toolsPanel.open = false;
    const heading = get("readerSearchResultsTitle");
    heading.focus({preventScroll:true});
    heading.scrollIntoView({block:"nearest"});
  });
  toolsPanel.addEventListener("toggle", () => {
    if (toolsPanel.open) {
      get("literatureMenu").open = false;
      return;
    }
    get("toolsStudyLens").open = false;
  });
  toolsPanel.addEventListener("keydown", event => {
    if (event.key !== "Escape") return;
    toolsPanel.open = false;
    toolsPanel.querySelector("summary").focus({preventScroll:true});
  });
  document.addEventListener("click", event => {
    const menu = get("literatureMenu");
    if (menu.open && !menu.contains(event.target)) menu.open = false;
    const lensShortcut = event.target.closest?.(".lens-strip-chip,.lens-strip-all,.lens-paragraph-badge");
    if (toolsPanel.open && !toolsPanel.contains(event.target) && !lensShortcut) toolsPanel.open = false;
  });
})();
