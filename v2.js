/* Reader upgrade v2: source adapters, independent highlights, print-page jump.
   Existing reader code, personal notes, and study annotations remain unchanged. */
(() => {
  "use strict";
  const urls={
    bbook:"https://raw.githubusercontent.com/raemennj/bigb/main/big_book.json",
    twlvxtwlv:"twlvxtwlv.json",
    dictionary:"https://raw.githubusercontent.com/raemennj/12x12glossary/main/glossary.json",
    daily:"https://raw.githubusercontent.com/raemennj/daily/main/data/daily_reflections.json"
  };
  SOURCE_FILES.forEach(s=>{if(urls[s.id]) s.url=urls[s.id];});
  const previousNormalize=normalizeSource;
  normalizeSource=(id,data,label)=>{
    const readingData=typeof AAApplySourceCorrections === "function" ? AAApplySourceCorrections(id,data) : data;
    return window.AAStudyAdapters?.normalize(id,readingData,label) ||previousNormalize(id,readingData,label);
  };
  const settingKey="aa-v2-highlight-layers";
  const layers={must:true,god:true,daily:true,principle:true,pronouns:false};
  try{
    const stored=JSON.parse(localStorage.getItem(settingKey)||"{}");
    Object.keys(layers).forEach(k=>{if(typeof stored[k]==="boolean")layers[k]=stored[k];});
  }catch(e){}
  const phrases=[
    "All Powerful, Guiding, Creative Intelligence","Creative Intelligence",
    "Universal Mind","Spirit of Nature","Spirit of the Universe",
    "Supreme Being","Great Reality","Infinite Power and Love",
    "God as we understood Him","God as I understood Him","God as we understand Him",
    "God as you understand God","Power greater than ourselves",
    "Power greater than myself","Power greater than yourself",
    "Power greater than himself","Power greater than themselves",
    "Power beyond ourselves","loving and All Powerful Creator",
    "Father of Light","new-found Friend","newfound Providence",
    "God of our fathers","Him who has all knowledge and power",
    "One who has all power","Prime Cause","Divine Mind","Heavenly Father",
    "our own Creator","our Creator","my Creator","our Maker",
    "new Employer","Great Spirit","His Spirit",
    "Higher Power","Creator","Maker","Providence","God","Lord"
  ];
  const regex=new RegExp("\\b(?:"+phrases.sort((a,b)=>b.length-a.length).map(escapeRegex).join("|")+")\\b","gi");
  const contextAnchor=/\b(?:God|Higher Power|Creator|Maker|Providence|Lord|Great Reality)\b/i;
  function godMarks(text){
    const marks=[];let match;
    if(layers.god){
      regex.lastIndex=0;
      while((match=regex.exec(text))){
        marks.push({start:match.index,end:match.index+match[0].length,
          className:"god-reference",priority:6,title:"God / Higher Power reference"});
      }
    }
    if(layers.pronouns){
      const pronouns=/\b(?:He|Him|His|Himself|Thou|Thee|Thy)\b/g;
      while((match=pronouns.exec(text))){
        const before=text.slice(Math.max(0,match.index-180),match.index);
        if(!contextAnchor.test(before))continue;
        marks.push({start:match.index,end:match.index+match[0].length,
          className:"god-pronoun",priority:4,title:"Possible reference — check antecedent"});
      }
    }
    return marks;
  }
  const baseHighlight=buildHighlightMatches;
  buildHighlightMatches=(text,term,options={})=>{
    const input=String(text||"");
    const others=baseHighlight(input,term,options).filter(m=>
      (layers.daily||m.className!=="crossref") &&
      (layers.principle||m.className!=="principle"));
    const candidates=others.concat(godMarks(input), layers.daily ? options.bookQuotes || [] : []);
    if (options.bookQuotes) collectDictionaryMatches(input, candidates);
    if (layers.must) collectMatches(input, mustPattern(), "must-word", 3, candidates);
    if(!candidates.length)return [];
    const ends=[...new Set(candidates.flatMap(m=>[m.start,m.end]))].sort((a,b)=>a-b);
    const result=[];
    for(let i=1;i<ends.length;i++){
      const start=ends[i-1],end=ends[i];
      if(start===end)continue;
      const covered=candidates.filter(m=>m.start<=start&&m.end>=end);
      if(!covered.length)continue;
      covered.sort((a,b)=>(b.priority||0)-(a.priority||0));
      const cls=[...new Set(covered.flatMap(m=>m.className.split(/\s+/)))].join(" ");
      const title=[...new Set(covered.map(m=>m.title).filter(Boolean))].join(" · ");
      const dictionary=covered.find(m=>m.entry);
      const item={start,end,className:cls,title,entry:dictionary?.entry,term:dictionary?.term};
      const prev=result[result.length-1];
      if(prev&&prev.end===start&&prev.className===cls&&prev.title===title&&prev.entry===item.entry)prev.end=end;
      else result.push(item);
    }
    return result;
  };
  let pageControl;
  function indexedPage(n){return Number.isInteger(n)&&n>0;}
  function goToPrintedPage(page, direction=0){
    if(!pageControl||!indexedPage(page))return;
    const source=state.sourceById.get(state.activeSourceId);
    if(!source)return;
    const pages=[];
    const twelve = ["steps","traditions"].includes(source.id);
    const sources = twelve ? ["steps","traditions"].map(id=>state.sourceById.get(id)).filter(Boolean) : [source];
    for (const book of sources) {
      for (const section of book.sections) {
        (section.pageNumbers||[]).forEach((number,i)=>{
          if(indexedPage(number)) pages.push({number,section,book});
          for (const [,number] of section.pageBreaks?.[i] || []) pages.push({number,section,book});
        });
      }
    }
    if (twelve && direction) {
      const numbers = pages.map(entry=>entry.number).filter(number=>direction>0 ? number>=page : number<=page);
      if (!numbers.length) return;
      page = direction>0 ? Math.min(...numbers) : Math.max(...numbers);
    }
    const exact=pages.find(p=>p.number===page);
    const nearest=exact||pages.filter(p=>p.number<page).sort((a,b)=>b.number-a.number)[0];
    if(!nearest){
      pageControl.status.textContent="No indexed text at that page";
      return;
    }
    state.activeSourceId=nearest.book.id;
    state.activeSectionBySource.set(nearest.book.id,nearest.section.id);
    renderActiveSource();
    pageControl.input.value=String(page);
    pageControl.status.textContent=exact?"Print page "+page:"Closest indexed page "+nearest.number;
    window.requestAnimationFrame(()=>{
      const selector='#content .print-page-marker[data-print-page="'+nearest.number+'"]';
      document.querySelector(selector)?.scrollIntoView({behavior:"smooth",block:"start"});
    });
  }
  function pageMarker(number) {
    const marker=document.createElement("span");
    marker.className="print-page-marker";
    marker.dataset.printPage=String(number);
    marker.setAttribute("role","separator");
    marker.setAttribute("aria-label","Print page "+number);
    const label=document.createElement("span");
    label.dataset.label="PRINT PAGE "+number;
    marker.append(label);
    return marker;
  }
  function emphasizeReadingPhrase(paragraph, phrase) {
    const start = paragraph.textContent.indexOf(phrase);
    if (start < 0) return;
    const end = start + phrase.length;
    const walker = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT);
    const range = document.createRange();
    let offset = 0, opened = false, textNode;
    while ((textNode = walker.nextNode())) {
      const next = offset + textNode.length;
      if (!opened && start < next) {
        range.setStart(textNode, start - offset);
        opened = true;
      }
      if (opened && end <= next) {
        range.setEnd(textNode, end - offset);
        const emphasis = document.createElement("em");
        emphasis.append(range.extractContents());
        range.insertNode(emphasis);
        return;
      }
      offset = next;
    }
  }
  function renderReadingLists(paragraphs, section) {
    for (const {start, labels, title} of section.readingLists || []) {
      const members = paragraphs.slice(start, start + labels.length);
      if (members.length !== labels.length || members.some((p, i) => !p.textContent.startsWith(labels[i] + " "))) continue;
      const list = document.createElement("ol");
      list.className = "reading-list";
      list.setAttribute("role", "list");
      list.setAttribute("aria-label", title);
      members[0].before(list);
      members.forEach((p, i) => {
        const item = document.createElement("li");
        const boundary = p.previousElementSibling;
        if (boundary?.classList.contains("print-page-marker")) item.append(boundary);
        const body = p.textContent.slice(labels[i].length + 1);
        appendHighlightedText(p, body, state.searchTerm, {includeCrossrefs:true});
        if (title === "Twelve Steps" && (i === 2 || i === 10))
          emphasizeReadingPhrase(p, "as we understood Him");
        const label = document.createElement("span");
        label.className = "reading-list-label";
        label.setAttribute("aria-hidden", "true");
        label.textContent = labels[i] + " ";
        p.prepend(label);
        item.append(p);
        list.append(item);
      });
    }
  }
  const baseBookRender=renderBookSection;
  renderBookSection=(source,section)=>{
    baseBookRender(source,section);
    if (section?.meta?.pdfPath) {
      const url = new URL(section.meta.pdfPath, "https://www.aa.org");
      if (url.origin === "https://www.aa.org" && url.pathname.startsWith("/sites/default/files/")) {
        const panel = document.createElement("div");
        panel.className = "chapter-reading";
        const link = document.createElement("a");
        link.href = url.href;
        link.target = "_blank";
        link.rel = "noopener";
        link.textContent = "Read " + section.heading + " in full on AA.org (PDF)";
        const preview = document.createElement("details");
        const toggle = document.createElement("summary");
        toggle.textContent = "Show the complete PDF here";
        preview.append(toggle);
        preview.addEventListener("toggle", () => {
          if (!preview.open || preview.querySelector("iframe")) return;
          const frame = document.createElement("iframe");
          frame.src = url.href;
          frame.title = section.heading + " — complete chapter";
          preview.append(frame);
        });
        panel.append(link, preview);
        if (section.meta.excerpt) {
          const note = document.createElement("small");
          note.textContent = "Selected text is searchable below. The PDF contains the complete reading.";
          panel.append(note);
        }
        elements.content.prepend(panel);
      }
    }
    if(!pageControl)return;
    pageControl.form.hidden=!["bbook","steps","traditions"].includes(source.id);
    if(pageControl.form.hidden||!section)return;
    const paragraphs=[...elements.content.querySelectorAll(".section-block > p")];
    const pages=section.pageNumbers||[];
    let previous=null,count=0;
    paragraphs.forEach((paragraph,i)=>{
      const p=pages[i];if(p===undefined||p===null)return;
      paragraph.dataset.printPage=String(p);
      if(previous!==p) {
        paragraph.before(pageMarker(p));
        count++;
      }
      previous=p;
      // Walk the original text nodes so a page boundary can fall inside a highlight.
      const breaks=section.pageBreaks?.[i] || [];
      if (!breaks.length) return;
      const walker=document.createTreeWalker(paragraph,NodeFilter.SHOW_TEXT);
      let node=walker.nextNode(), start=0;
      for (const [offset,number] of breaks) {
        while (node && start+node.length<=offset) {
          start+=node.length;
          node=walker.nextNode();
        }
        if (!node) break;
        node=node.splitText(offset-start);
        node.before(pageMarker(number));
        walker.currentNode=node;
        start=offset;
        previous=number;
        count++;
      }
    });
    renderReadingLists(paragraphs, section);
    const first=pages.find(p=>p!==null&&p!==undefined);
    if(first!==undefined)pageControl.input.value=String(first);
    pageControl.status.textContent=count+" indexed pages in this chapter";
  };
  const baseActiveRender=renderActiveSource;
  renderActiveSource=()=>{
    baseActiveRender();
    if(pageControl&&!["bbook","steps","traditions"].includes(state.activeSourceId))
      pageControl.form.hidden=true;
  };
  function setupPages(){
    const header=document.querySelector(".reader-header");
    if(!header)return;
    const form=document.createElement("form");
    form.className="print-page-form";
    form.hidden=true;
    const label=document.createElement("label");label.htmlFor="print-page-input";label.textContent="Printed page";
    const prev=document.createElement("button");prev.type="button";prev.textContent="‹";prev.setAttribute("aria-label","Previous printed page");
    const input=document.createElement("input");input.id="print-page-input";input.type="number";input.inputMode="numeric";input.min="1";input.placeholder="62";
    const next=document.createElement("button");next.type="button";next.textContent="›";next.setAttribute("aria-label","Next printed page");
    const submit=document.createElement("button");submit.type="submit";submit.textContent="Go";
    const status=document.createElement("small");status.className="print-page-status";status.setAttribute("role","status");
    form.append(label,prev,input,next,submit,status);header.appendChild(form);
    pageControl={form,input,status};
    form.addEventListener("submit",e=>{e.preventDefault();goToPrintedPage(Number(input.value));});
    prev.addEventListener("click",()=>goToPrintedPage(Number(input.value||1)-1,-1));
    next.addEventListener("click",()=>goToPrintedPage(Number(input.value||1)+1,1));
  }
  function setupHighlightControls(){
    const target=document.querySelector(".toolbar-right");if(!target)return;
    const group=document.createElement("fieldset");group.className="highlight-layers";
    const legend=document.createElement("legend");legend.textContent="Highlight layers";
    group.appendChild(legend);
    [
      ["must","Must","gold"],
      ["god","God / Higher Power","coral"],
      ["daily","Daily Reflections excerpts","green"],
      ["principle","Spiritual principles","violet"],
      ["pronouns","Contextual pronouns (review)","coral"]
    ].forEach(([key,label,color])=>{
      const wrapper=document.createElement("label");wrapper.className="highlight-layer";
      wrapper.dataset.color=color;
      const checkbox=document.createElement("input");checkbox.type="checkbox";checkbox.checked=layers[key];
      const caption=document.createElement("span");caption.textContent=label;
      checkbox.addEventListener("change",()=>{
        layers[key]=checkbox.checked;
        try{localStorage.setItem(settingKey,JSON.stringify(layers));}catch(e){}
        if (state.searchTerm) runSearch(state.searchTerm);
        else renderActiveSource();
      });
      wrapper.append(checkbox,caption);group.appendChild(wrapper);
    });
    target.appendChild(group);
  }
  window.AAStudyV2 = { goToPrintedPage, layers };
  function installReflectionTooltips(){
    const tip=document.createElement("div");
    tip.className="daily-date-tooltip";
    tip.hidden=true;
    tip.setAttribute("role","tooltip");
    document.body.appendChild(tip);
    let active=null;
    function close(){
      tip.hidden=true;
      active=null;
    }
    document.addEventListener("click",(e)=>{
      const mark=e.target?.closest?.("#content mark.crossref");
      if(!mark){ if(!tip.contains(e.target))close(); return; }
      if(active===mark&&!tip.hidden){ close();return; }
      active=mark;
      tip.textContent=mark.title||"Daily Reflections excerpt";
      tip.hidden=false;
      const rect=mark.getBoundingClientRect();
      const width=Math.min(320,window.innerWidth-24);
      tip.style.width=width+"px";
      const left=Math.max(12,Math.min(rect.left,window.innerWidth-width-12));
      tip.style.left=left+"px";
      const below=window.innerHeight-rect.bottom>90;
      tip.style.top=(below?rect.bottom+8:Math.max(12,rect.top-60))+"px";
    });
    document.addEventListener("keydown",(e)=>{if(e.key==="Escape")close();});
    window.addEventListener("scroll",close,{passive:true});
    const content=document.getElementById("content");
    if(content){
      let frame=null;
      const enhance=()=>{
        frame=null;
        content.querySelectorAll("mark.crossref:not([tabindex])").forEach(m=>{
          m.tabIndex=0;
          m.setAttribute("role","button");
          m.setAttribute("aria-label",m.title||"Daily Reflections date");
        });
      };
      content.addEventListener("keydown",(e)=>{
        if((e.key==="Enter"||e.key===" ")&&e.target.matches("mark.crossref")){
          e.preventDefault();e.target.click();
        }
      });
      new MutationObserver(()=>{
        if(frame!==null)return;
        frame=requestAnimationFrame(enhance);
      }).observe(content,{childList:true,subtree:true});
      enhance();
    }
  }
  document.addEventListener("DOMContentLoaded",()=>{setupPages();setupHighlightControls();installReflectionTooltips();});
})();

