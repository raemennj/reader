/* Independent editorial study aid; source text and stored highlights are untouched. */
(function () {
  "use strict";
  const concepts = [{"id":"concept-1","group":"Recovery","label":"Honesty & self-examination","root":"Steps 1, 4, 5, 10","anchors":["rigorous honesty","honest with ourselves","searching and fearless moral inventory","exact nature of our wrongs","when we were wrong promptly admitted it"]},{"id":"concept-2","group":"Recovery","label":"Hope & belief","root":"Step 2","anchors":["came to believe","restored to sanity","willing to believe","contempt prior to investigation","lack of power that was our dilemma"]},{"id":"concept-3","group":"Recovery","label":"Surrender & reliance","root":"Steps 1–3","anchors":["powerless over alcohol","lives had become unmanageable","turn our will and our lives","self will run riot","quit playing god","god was going to be our director","dependence upon a higher power"]},{"id":"concept-4","group":"Recovery","label":"Willingness & readiness","root":"Steps 3, 6, 8","anchors":["willing to go to any length","entirely ready","willing to make amends","willingness is the key","ready to have god remove"]},{"id":"concept-5","group":"Recovery","label":"Humility & ego deflation","root":"Steps 7, 12; Tradition 12","anchors":["humbly asked him","true humility","humility is the foundation","ego deflation","humility as a desirable","principles before personalities"]},{"id":"concept-6","group":"Recovery","label":"Inventory & accountability","root":"Steps 4, 10","anchors":["moral inventory","personal inventory","spot check inventory","our own mistakes","where had we been selfish","where were we to blame"]},{"id":"concept-7","group":"Recovery","label":"Amends & restitution","root":"Steps 8–9","anchors":["made a list of all persons","direct amends","make amends to them all","except when to do so","repair the damage","sweep off our side of the street"]},{"id":"concept-8","group":"Recovery","label":"Prayer & meditation","root":"Step 11","anchors":["prayer and meditation","conscious contact with god","knowledge of his will","power to carry that out","on awakening let us think","when we retire at night","thy will be done"]},{"id":"concept-9","group":"Recovery","label":"Acceptance & powerlessness","root":"Steps 1–3","anchors":["acceptance is the answer","accept the things we cannot change","admitted we were powerless","we had to quit playing god"]},{"id":"concept-10","group":"Recovery","label":"Spiritual awakening","root":"Step 12","anchors":["spiritual awakening","spiritual experience","personality change sufficient","educational variety","a new state of consciousness"]},{"id":"concept-11","group":"Recovery","label":"Carrying the message","root":"Step 12; Tradition 5","anchors":["carry this message to alcoholics","carry its message to the alcoholic","maximum service to god","intensive work with other alcoholics","help other alcoholics","alcoholic who still suffers"]},{"id":"concept-12","group":"Recovery","label":"Practicing principles in daily life","root":"Steps 10–12","anchors":["practice these principles in all our affairs","daily reprieve contingent","maintenance of our spiritual condition","love and tolerance of others is our code"]},{"id":"concept-13","group":"Traditions","label":"Unity & common welfare","root":"Tradition 1","anchors":["our common welfare should come first","personal recovery depends upon","a a unity","unity of alcoholics anonymous","common welfare comes first","a a must continue to live"]},{"id":"concept-14","group":"Traditions","label":"Group conscience & trusted service","root":"Tradition 2","anchors":["our group conscience","trusted servants","they do not govern","one ultimate authority","group conscience"]},{"id":"concept-15","group":"Traditions","label":"Membership & inclusion","root":"Tradition 3","anchors":["only requirement for a a membership","desire to stop drinking","membership ought to include all","any two or three alcoholics"]},{"id":"concept-16","group":"Traditions","label":"Autonomy & responsibility","root":"Tradition 4","anchors":["each group should be autonomous","except in matters affecting other groups","in all affairs that concern its own group","matters affecting other groups"]},{"id":"concept-17","group":"Traditions","label":"Singleness of purpose","root":"Tradition 5","anchors":["one primary purpose","singleness of purpose","alcoholic who still suffers","carrying its message to the alcoholic"]},{"id":"concept-18","group":"Traditions","label":"Non-affiliation & spiritual priorities","root":"Tradition 6","anchors":["endorse finance or lend","related facility or outside enterprise","problems of money property and prestige","divert us from our primary purpose","spiritual aim"]},{"id":"concept-19","group":"Traditions","label":"Self-support & responsibility","root":"Tradition 7","anchors":["fully self supporting","declining outside contributions","voluntary contributions","outside contributions"]},{"id":"concept-20","group":"Traditions","label":"Nonprofessional fellowship","root":"Tradition 8","anchors":["remain forever nonprofessional","service centers may employ special workers","define professionalism","professionalism as the occupation"]},{"id":"concept-21","group":"Traditions","label":"Service structure without government","root":"Tradition 9","anchors":["ought never be organized","service boards or committees","directly responsible to those they serve","least possible organization"]},{"id":"concept-22","group":"Traditions","label":"Neutrality on outside issues","root":"Tradition 10","anchors":["no opinion on outside issues","drawn into public controversy","outside controversial issues","public controversy"]},{"id":"concept-23","group":"Traditions","label":"Attraction & public anonymity","root":"Tradition 11","anchors":["attraction rather than promotion","public relations policy","personal anonymity at the level","press radio and films"]},{"id":"concept-24","group":"Traditions","label":"Anonymity & principles before personalities","root":"Tradition 12","anchors":["anonymity is the spiritual foundation","principles before personalities","spiritual substance of anonymity","anonymity is real humility"]}];
  const normalize = s => " " + String(s || "").normalize("NFKD").replace(/[\u0300-\u036f]/g,"").toLowerCase().replace(/[^a-z0-9]+/g," ").trim() + " ";
  const excluded = new Set(["source","divider","contents","subheading"]);
  const core = new Set(["bbook","steps","traditions","daily","as-bill-sees-it","came-to-believe","comes-of-age","dr-bob"]);
  let selected = null, matches = [], ids = new Set(), indexRef = null, indexed = [], frame = 0;
  let picker, resultList, status, strip, clear, previous, next, position, reference, detail, reader;
  function el(tag, text, cls) {
    const n = document.createElement(tag); if (text != null) n.textContent = text;
    if (cls) n.className = cls; return n;
  }
  function button(text, action) {
    const n = el("button",text,"tools-button"); n.type="button"; n.addEventListener("click",action); return n;
  }
  function getSection(entry) { return state.sourceById.get(entry.sourceId)?.sectionById.get(entry.sectionId); }
  function updateIndex() {
    if (typeof state === "undefined" || !Array.isArray(state.paragraphIndex)) return false;
    if (indexRef === state.paragraphIndex) return false;
    indexRef = state.paragraphIndex;
    indexed = indexRef.filter(e => {
      if (!core.has(e.sourceId)) return false;
      const s = getSection(e);
      return s && !excluded.has(s.paragraphRoles?.[e.paragraphIndex]) &&
        !/^(copyright|contents|table of contents|index|foreword|preface|title page)$/i.test(s.heading || "");
    }).map(e => ({...e, normalized:normalize(e.text)}));
    return true;
  }
  function calculate() {
    matches = []; ids = new Set();
    if (!selected) return;
    const anchors = selected.anchors.map(normalize);
    matches = indexed.filter(e => anchors.some(a => e.normalized.includes(a)));
    ids = new Set(matches.map(e => e.domId));
  }
  function location(e) {
    const s = getSection(e);
    const page = s?.pageNumbers?.[e.paragraphIndex];
    return e.heading + (page != null ? " · p. " + page : "");
  }
  function openResult(e) {
    const source = state.sourceById.get(e.sourceId);
    if (!source || !source.sectionById.has(e.sectionId)) return;
    state.activeSectionBySource.set(e.sourceId,e.sectionId);
    setActiveSource(e.sourceId);
    document.getElementById("libraryTools").open = false;
    requestAnimationFrame(() => {
      const target = document.getElementById(e.domId);
      if (target) { target.tabIndex=-1; target.focus({preventScroll:true}); target.scrollIntoView({block:"center"}); }
      else { status.textContent="Passage unavailable in the current reading view."; }
    });
  }
  function showResults() {
    resultList.replaceChildren();
    if (!selected) {
      status.textContent="Choose a concept to temporarily mark matching passages.";
      reference.textContent="";
      detail.open=false;
      return;
    }
    reference.textContent=selected.root+" · editorial study topic";
    status.textContent=matches.length+" indexed passages in the loaded library";
    const groups = new Map();
    for (const e of matches) {
      const key=e.sourceId+"|"+e.sectionId;
      if (!groups.has(key)) groups.set(key,[]);
      groups.get(key).push(e);
    }
    for (const group of groups.values()) {
      const first=group[0], row=el("div",null,"concept-result");
      const link=button(first.sourceTitle+" · "+location(first)+" ("+group.length+")",()=>openResult(first));
      row.append(link);
      if (group.length>1) {
        const more=el("details"); more.append(el("summary","All "+group.length+" passages"));
        group.forEach((e,i)=>more.append(button(location(e)+" · passage "+(i+1),()=>openResult(e))));
        row.append(more);
      }
      resultList.append(row);
    }
    if (!matches.length) resultList.append(el("p","No indexed matches in the available text."));
  }
  function apply() {
    frame=0;
    if (updateIndex() && selected) { calculate(); showResults(); }
    const nodes = reader.querySelectorAll(".para[id], .section-subtitle[id], .quote[id], .reflection[id]");
    let current=0;
    for (const p of nodes) {
      const on = ids.has(p.id); p.classList.toggle("spiritual-concept-hit",on);
      if (on) current++;
    }
    strip.hidden=!selected;
    if (selected) {
      position.textContent=selected.label+" · "+current+" in this view / "+matches.length+" indexed";
      previous.disabled=next.disabled=!matches.length;
    }
  }
  function schedule() { if (!frame) frame=requestAnimationFrame(apply); }
  function choose(id) {
    updateIndex(); selected=concepts.find(c=>c.id===id)||null; picker.value=selected?.id||"";
    calculate(); showResults(); apply();
  }
  function travel(delta) {
    if (!matches.length) return;
    const visible=matches.map((e,i)=>({e,i,node:document.getElementById(e.domId)})).filter(x=>x.node);
    const center=window.innerHeight/2;
    let target;
    if (delta>0) {
      target=visible.find(x=>x.node.getBoundingClientRect().top>center+20);
      if (!target) target={e:matches[((visible.at(-1)?.i??-1)+1)%matches.length]};
    } else {
      target=visible.filter(x=>x.node.getBoundingClientRect().bottom<center-20).at(-1);
      if (!target) target={e:matches[((visible[0]?.i??0)-1+matches.length)%matches.length]};
    }
    openResult(target.e);
  }
  function init() {
    reader=document.getElementById("content");
    const host=document.getElementById("toolsStudyTitle")?.parentElement, header=document.querySelector(".reader-header");
    if (!reader || !host || !header) return;
    const css=el("style"); css.textContent=`
      #spiritualConcepts {margin-top:.65rem}
      #spiritualConcepts select {width:100%;font:inherit;max-width:100%}
      #spiritualConcepts p {font-size:.85rem;line-height:1.4;margin:.45rem 0}
      #spiritualConcepts .concept-result {margin:.45rem 0;border-bottom:1px solid rgba(128,128,128,.25);padding-bottom:.35rem}
      #spiritualConcepts .concept-result button {display:block;text-align:left;white-space:normal;width:100%;margin:.2rem 0}
      #spiritualConcepts .concept-result details {padding-left:.5rem}
      .concept-reader-strip {display:flex;align-items:center;flex-wrap:wrap;gap:.4rem;margin:.65rem 0;font:inherit;font-size:.83rem}
      .concept-reader-strip[hidden] {display:none}
      .concept-reader-strip span {flex:1 1 12rem}
      #content .spiritual-concept-hit {background-color:rgba(221,161,45,.17)!important;outline:1px solid rgba(184,123,23,.55);outline-offset:3px;border-radius:2px;scroll-margin:5rem}
      @media print { .concept-reader-strip{display:none!important} #content .spiritual-concept-hit {background:none!important;outline:none!important} }
    `; document.head.append(css);
    const panel=el("details"); panel.id="spiritualConcepts";
    panel.append(el("summary","Spiritual Concepts"));
    const label=el("label","Choose a concept"); label.htmlFor="spiritualConceptPicker";
    picker=el("select"); picker.id="spiritualConceptPicker"; picker.add(new Option("Off — normal reading",""));
    for (const group of ["Recovery","Traditions"]) {
      const opt=el("optgroup"); opt.label=group;
      concepts.filter(c=>c.group===group).forEach(c=>opt.append(new Option(c.label,c.id)));
      picker.append(opt);
    }
    picker.addEventListener("change",()=>choose(picker.value));
    reference=el("p"); status=el("p"); status.setAttribute("role","status");
    detail=el("details"); detail.append(el("summary","Passages across the library"));
    resultList=el("div"); detail.append(resultList);
    const note=el("p","Independent study index. Only curated phrase matches are marked; context matters and not every relevant passage is indexed. These are not official AA classifications or the Twelve Concepts for World Service.");
    const official=el("p");
    for (const [i,url] of [["Official Steps","https://www.aa.org/the-twelve-steps"],["Official Traditions","https://www.aa.org/the-twelve-traditions"]]) {
      const a=el("a",i); a.href=url; a.target="_blank"; a.rel="noopener"; official.append(a,document.createTextNode("  "));
    }
    panel.append(label,picker,reference,status,button("Clear concept",()=>choose("")),detail,note,official);
    host.append(panel);
    strip=el("div",null,"concept-reader-strip"); strip.hidden=true;
    position=el("span"); position.setAttribute("aria-live","polite");
    previous=button("Previous",()=>travel(-1)); next=button("Next",()=>travel(1)); clear=button("Clear",()=>choose(""));
    strip.append(position,previous,next,clear); header.append(strip);
    const tools=document.getElementById("libraryTools");
    tools?.addEventListener("toggle",()=>{if (!tools.open) panel.open=false;});
    new MutationObserver(schedule).observe(reader,{childList:true,subtree:true});
    showResults(); schedule();
  }
  document.addEventListener("DOMContentLoaded",init);
})();
