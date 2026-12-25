/* Study notes are original examples, kept separate from the literature. */
(() => {
  "use strict";
  const practices = {
    honesty: ["Say what happened without leaving out the part that makes you look bad.",
      "What detail am I tempted to edit out?"],
    hope: ["When you feel stuck, ask someone who has been through it what helped them get through one day.",
      "Whose experience gives me a reason to try again?"],
    faith: ["Take one action you have reason to trust, like calling your sponsor, before you feel certain it will help.",
      "What can I do without knowing how it will turn out?"],
    courage: ["Make the call you’ve been putting off. Write the first sentence if that helps you start.",
      "Which conversation am I waiting to feel ready for?"],
    integrity: ["Keep the commitment you made even if nobody would know you backed out. If you can’t keep it, say so early.",
      "What promise needs either action or an honest update?"],
    willingness: ["Try one suggestion once, even if your first reaction is to explain why it won’t work.",
      "What could I try today before deciding whether it’s for me?"],
    humility: ["Tell someone where you’re stuck and ask for help before you’ve figured out how to make it sound better.",
      "Where am I pretending I can handle more than I can?"],
    love: ["Do one useful thing the other person would actually welcome, even if you’re irritated with them.",
      "What would help them, from their point of view?"],
    service: ["Stay to help put away the chairs, or ask the person doing setup what would make their job easier.",
      "What small job can I take off someone’s hands?"],
    tolerance: ["Let someone finish sharing a view you disagree with without rehearsing your rebuttal.",
      "Can I make room for this person without agreeing with them?"],
    patience: ["Before sending another message, give the other person the time you agreed to give them.",
      "What can I leave alone for now?"],
    perseverance: ["Go back to the next meeting after you miss one. Pick a time and put it on your calendar.",
      "What is the smallest way I can begin again?"],
    forgiveness: ["When you catch yourself replaying an old wrong, put the story down for now. Keep any boundary you still need.",
      "What would letting go look like without reopening contact?"],
    compassion: ["Ask how someone is holding up before giving advice. Listen long enough to hear their answer.",
      "What might I hear if I stopped trying to fix this?"],
    kindness: ["Say hello to someone standing alone and ask if they’d like a seat beside you.",
      "Who could use a small sign that they’re welcome?"],
    gratitude: ["Tell someone one specific thing they did that made your day easier.",
      "Who helped me today without knowing how much it mattered?"],
    responsibility: ["If you miss a commitment, tell the person affected and give them one concrete next step you can keep.",
      "What part of this is mine to handle today?"],
    acceptance: ["Name one fact you’re fighting, then make a plan that accounts for it as it stands.",
      "What changes in my next move if I stop waiting for that fact to change?"],
    "open-mindedness": ["Ask one sincere question about an idea you’ve dismissed before making up your mind.",
      "What can I learn from a view I don’t share?"]
  };
  const make = (tag, className, value) => {
    const node = document.createElement(tag);
    if (className) node.className = className;
    if (value) node.textContent = value;
    return node;
  };
  const titleCase = word => word[0].toUpperCase() + word.slice(1);
  const dialog = make("dialog", "highlight-card");
  const header = make("header", "highlight-card-header");
  const title = make("h2", "highlight-card-heading");
  title.id = "highlight-card-title";
  dialog.setAttribute("aria-labelledby", title.id);
  const close = make("button", "highlight-card-close", "Close");
  close.type = "button";
  const body = make("div", "highlight-card-body");
  header.append(title, close);
  dialog.append(header, body);
  document.body.append(dialog);

  let origin;
  close.onclick = () => dialog.close();
  dialog.addEventListener("close", () => {
    if (origin?.isConnected) origin.focus({preventScroll:true});
    origin = null;
    body.replaceChildren();
  });
  dialog.addEventListener("keydown", event => {
    if (event.key === "Escape") event.stopPropagation();
  });
  dialog.addEventListener("click", event => {
    if (event.target === dialog) dialog.close();
  });

  function reflectionArticle(section) {
    const meta = section.meta;
    const article = make("article", "highlight-reflection");
    if (meta.title) article.append(make("h3", "", meta.title));
    if (meta.quote) article.append(make("blockquote", "", meta.quote));
    if (meta.source) article.append(citationLine(meta.source, "highlight-card-attribution"));
    if (meta.reflection) article.append(make("p", "highlight-card-reflection-text", meta.reflection));
    window.AAReflectionCompanion?.appendLink(article, meta);
    return article;
  }

  function showCard(mark) {
    if (dialog.open) return;
    const daily = getDailySource();
    const reflections = (mark.dataset.reflections || "").split(" ")
      .map(id => daily?.sectionById.get(id)).filter(Boolean).sort((a, b) => a.index - b.index);
    const principle = mark.dataset.principle?.replace(/\s+/g, "-");
    const practice = practices[principle];
    const entry = mark.dataset.term && getDictionaryEntry(mark.dataset.term);
    const hasDefinition = Boolean(entry?.definition || entry?.parts?.length);
    const dictionaryOnly = !reflections.length && !practice;
    if (dictionaryOnly && !hasDefinition) return false;
    hideDefinitionTooltip();
    dialog.dataset.kind = reflections.length ? "reflection" : practice ? "principle" : "dictionary";
    title.textContent = reflections.length === 1 && reflections[0].meta.date ?
      "Daily Reflection · " + reflections[0].meta.date :
      reflections.length ? "Daily Reflections" : practice ? "Principles in Action" : entry.term;
    body.replaceChildren();
    if (reflections.length === 1) {
      body.append(reflectionArticle(reflections[0]));
    } else if (reflections.length > 1) {
      for (const [index, section] of reflections.entries()) {
        const entry = make("details", "highlight-card-detail");
        entry.name = "matched-daily-reflections";
        entry.open = index === 0;
        entry.append(make("summary", "", section.meta.date || section.heading), reflectionArticle(section));
        body.append(entry);
      }
    }
    if (practice) {
      const card = make("section", "highlight-practice");
      card.append(make("p", "highlight-card-label", reflections.length ? "Principles in Action · Study note" : "Study note"),
        make("h3", "", titleCase(principle)),
        make("h4", "", "Try it today"), make("p", "", practice[0]),
        make("h4", "", "Ask yourself"), make("p", "", practice[1]));
      body.append(card);
    }
    if (hasDefinition) {
      const detail = make(dictionaryOnly ? "section" : "details", "highlight-card-detail glossary-definition-detail");
      const parts = make("div", "highlight-card-definition");
      renderDefinitionParts(parts, entry.parts?.length ? entry.parts : splitDefinitionParts(entry.definition));
      if (!dictionaryOnly) detail.append(make("summary", "", "Dictionary: " + (entry.term || mark.dataset.term)));
      const metadata = [entry.pronunciation, entry.pages].filter(Boolean).join(" · ");
      if (metadata) detail.append(make("p", "glossary-definition-meta", metadata));
      detail.append(parts);
      if (typeof window.AAStudyV2?.setGlossaryHidden === "function") {
        const hide = make("button", "glossary-hide-word", "Stop highlighting this word");
        hide.type = "button";
        hide.setAttribute("aria-label", "Stop highlighting " + entry.term + " throughout the library");
        hide.addEventListener("click", () => {
          window.AAStudyV2.setGlossaryHidden(entry.term, true, mark, () => dialog.close());
        });
        detail.append(hide);
      }
      body.append(detail);
    }
    origin = mark;
    dialog.showModal();
    body.scrollTop = 0;
    close.focus({preventScroll:true});
    return true;
  }

  function activate(event) {
    const mark = event.target.closest?.("#content mark[data-reflections], #content mark[data-principle], mark.dictionary-term[data-term]");
    if (!mark) return;
    if (event.type === "keydown" && (event.repeat || !["Enter", " "].includes(event.key))) return;
    if (event.type === "click" && window.getSelection()?.type === "Range") return;
    if (showCard(mark)) {
      event.preventDefault();
      event.stopPropagation();
    }
  }

  // Handle overlapping study and dictionary marks before the old definition listener.
  document.addEventListener("click", activate, true);
  document.addEventListener("keydown", activate, true);
})();
