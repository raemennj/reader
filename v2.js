/* Reader upgrade v2: source adapters, independent highlights, print-page jump.
   Existing reader code, personal notes, and study annotations remain unchanged. */
(() => {
  "use strict";
  const urls={
    bbook:"https://raw.githubusercontent.com/raemennj/bigb/main/big_book.json",
    twlvxtwlv:"twlvxtwlv.json",
    dictionary:"curated-glossary.json",
    daily:"https://raw.githubusercontent.com/raemennj/daily/main/data/daily_reflections.json"
  };
  SOURCE_FILES.forEach(s=>{if(urls[s.id]) s.url=urls[s.id];});
  const previousNormalize=normalizeSource;
  normalizeSource=(id,data,label)=>{
    const readingData=typeof AAApplySourceCorrections === "function" ? AAApplySourceCorrections(id,data) : data;
    const normalized=window.AAStudyAdapters?.normalize(id,readingData,label) ||previousNormalize(id,readingData,label);
    if(id==="dictionary"&&normalized?.sections&&readingData?.entries){
      const entries=new Map(Object.entries(readingData.entries).map(([key,entry])=>[String(entry.word||entry.name||key).toLowerCase(),entry]));
      for(const section of normalized.sections){
        const entry=entries.get(section.heading.toLowerCase());
        if(!entry)continue;
        section.meta=section.meta||{};
        if(Array.isArray(entry.definitionParts)&&entry.definitionParts.length)section.meta.definitionParts=entry.definitionParts;
        section.meta.aliases=Array.isArray(entry.aliases)?entry.aliases:[];
        section.meta.highlight=entry.highlight!==false;
        section.meta.category=entry.category||"";
      }
    }
    return normalized;
  };
  const settingKey="aa-v2-highlight-layers";
  const layers={must:true,god:true,daily:true,principle:true,pronouns:false,glossary:true,higherPowerPassages:true,prayers:true};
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
  // Glossary context rules: keep ambiguous entries searchable, but only mark relevant senses.
  function willContext(text, match){
    const before=text.slice(Math.max(0,match.start-100),match.start);
    const after=text.slice(match.end,match.end+100);
    const key=match.term.toLowerCase().replace(/’/g,"'");
    const prefix=before+(key==="will"?"":match.term.slice(0,-4));
    // A legal will is a different sense, even after a possessive.
    if(/^\s+(?:was|is|had been|has been|will be)\s+(?:read|probated|executed|signed|contested|filed)\b/i.test(after)||
       /^\s+(?:and testament|left (?:money|property|an estate))\b/i.test(after)||
       /\b(?:last|legal)\s+$/i.test(prefix))return null;
    if(key==="god's will")return match;
    if(key==="his will"){
      // Lower-case "his" normally refers to a person's own will.
      const entry=match.term.startsWith("his")?state.dictionaryIndex.get("will"):null;
      return entry?{...match,entry,term:entry.term}:match;
    }
    const hyphen=/^[-\u2010\u2011]power\b/i.exec(after);
    const spaced=/^\s+power\b/i.exec(after);
    const possessive=/\b(?:my|our|your|his|her|its|their|thy|own|human|personal|free|unaided|divine|God['’]s|one['’]s)\s+$/i.test(before);
    // "I will power the device" is an auxiliary, not the noun willpower.
    const power=hyphen||(spaced&&(possessive||/\b(?:by|through|with|using|of|on|sheer|mere|enough|more|less|some|no|the)\s+$/i.test(before)||
      /^\s+power\s+(?:alone|cannot|can't|could not|is|was|does|did|would|can|may|must|will)\b/i.test(after))?spaced:null);
    if(power){
      const entry=state.dictionaryIndex.get("willpower");
      if(entry)return {...match,end:match.end+power[0].length,entry,term:entry.term};
      return match;
    }
    if(/\bGod['’]s\s+$/i.test(before)){
      const entry=state.dictionaryIndex.get("god's will");
      return entry?{...match,entry,term:entry.term}:match;
    }
    const self=/\bself[-\u2010\u2011 ]$/i.exec(before);
    if(self)return {...match,start:match.start-self[0].length};
    if(possessive||
       (/\b(?:the|all)\s+$/i.test(before)&&/^\s+to\s+(?!be\b)/i.test(after))||
       /\b(?:exertion|exercise|freedom|strength|power|act)\s+of\s+(?:the\s+)?$/i.test(before)||
       (/\bthe\s+$/i.test(before)&&/^\s+of\s+(?:God\b|(?:our\s+own\s+)?Creator\b|(?:a|our|my|your|his|her|their)\s+Higher Power\b)/i.test(after))||
       (/\bwish\s+or\s+$/i.test(before)&&/^\s+(?:it|them)\s+away\b/i.test(after)))return match;
    return null;
  }
  // Contextual glossary rules: avoid ordinary senses of common AA vocabulary.
  function glossaryContext(text,match,key){
    const before=text.slice(Math.max(0,match.start-120),match.start);
    const after=text.slice(match.end,match.end+120);
    const nearby=before+" "+after;
    const aa=/\b(?:A\.?\s*A\.?|Alcoholics Anonymous|Twelve Steps|Twelve Traditions|alcoholic[s]?|sobriety|recovery|fellowship|anonymity|group conscience)\b/i;
    const cardinal="(?:one|two|three|four|five|six|seven|eight|nine|ten|eleven|twelve|1[0-2]|[1-9])";
    const ordinal=/\b(?:first|second|third|fourth|fifth|sixth|seventh|eighth|ninth|tenth|eleventh|twelfth|1st|2nd|3rd|[4-9]th|1[012]th)\s+$/i;
    const numbered=new RegExp("^\\s+"+cardinal+"\\b","i");
    switch(key){
      case "power":
        // The will rule handles hyphenated/spaced willpower without a second definition.
        if(/\bwill[-\u2010\u2011 ]$/i.test(before))return null;
        if(/\b(?:earning|purchasing|buying|electrical|electric|engine|battery|solar|nuclear|horse)\s+$/i.test(before)||
           /^\s+(?:flows|outage|supply|cord|plant|and light)\b/i.test(after))return null;
        return (/\b(?:higher|spiritual|divine|greater|supreme|personal|entrenched|absolute|sure|political)\s+$/i.test(before)||
          /^\s+greater than\b/i.test(after)||
          /^\s+to\s+(?:carry|direct|govern|remove|help|restore|change|overcome|choose)\b/i.test(after)||
          /^\s+of\s+(?:our instincts|instincts|prayer|God|love|choice|the mind|the group|a Higher Power)\b/i.test(after)||
          /^(?:[-\u2010\u2011]|\s+)(?:mad|driver)\b/i.test(after)||
          /\b(?:pomp|sex|prestige|wealth|personal importance|ambition|authority|control|displays|lust|desire|thirst|struggle|hunger|quest)\b/i.test(nearby)&&
          /\b(?:pomp|sex|prestige|wealth|personal importance|ambition|authority|control|displays|lust|desire|thirst|struggle|hunger|quest)\b/i.test(before.slice(-65)+" "+after.slice(0,45))||
          /\b(?:God|Creator|Higher Power|powerless|powerlessness|prayer|meditation)\b/i.test(nearby)&&
          !/^\s+(?:of attorney|button|tool|line|station|level|rating)\b/i.test(after))?match:null;
      case "spirit":
        if(/^\s+(?:level|animal|squad|wear|week|brand)\b/i.test(after)||
           /\b(?:team|school|competitive|holiday|Christmas|sports|fighting|mineral)\s+$/i.test(before))return null;
        return (/\b(?:human|sacrificial|holy|divine|A\.?\s*A\.?|Alcoholics Anonymous)\s+$/i.test(before)||
          /\b(?:realm|independence|freedom)\s+of\s+(?:the\s+)?$/i.test(before)||
          /^\s+of\s+(?:Step|Tradition|forgiveness|love|tolerance|service|anonymity|fellowship|humility|cooperation|unity|willingness|generosity|God|the universe|nature|vested authority|sacrifice|goodwill|recovery|acceptance|honesty|faith)\b/i.test(after)||
          /\b(?:its|the|this|same|our)\s+$/i.test(before)&&/\b(?:anonymity|spiritual|fellowship|principle|service|God|prayer)\b/i.test(nearby))?match:null;
      case "character":
        if(/\b(?:kind|type|sort)\s+of\s+$/i.test(before)||
           /\b(?:fictional|main|lead|minor|cartoon|Chinese|alphabetic|special|printable)\s+$/i.test(before)||
           /^\s+(?:in the (?:story|novel|film|movie|play)|assassination|encoding|limit|count|actor|string)\b/i.test(after))return null;
        return (/^[-\u2010\u2011 ](?:defects?|flaws?|assets?|growth|building|development|traits?)\b/i.test(after)||
          /\b(?:defects?|flaws?|building|development|growth|strength|weakness|quality)\s+of\s+(?:our\s+|his\s+|her\s+|their\s+|my\s+)?$/i.test(before)||
          /\b(?:good|bad|moral|own|personal|spiritual|strong|weak|sound|culture and)\s+$/i.test(before)||
          /^\s+and\s+(?:comfort|spiritual values|integrity)\b/i.test(after)||
          /\b(?:defective|virtue|morality|integrity|personality|defects|flaws)\b/i.test(nearby))?match:null;
      case "step":
        // Numbered or capitalized references are the AA practice; ordinary steps are not.
        if(/^\s+(?:back|forward|aside|into|out|up|down|over|inside|outside|away|onto|across)\b/i.test(after))return null;
        if(numbered.test(after))return match;
        if(ordinal.test(before)&&match.term==="Step")return match;
        if(/^Step$|^STEP$/.test(match.term)&&!/^\s+(?:by step|stool|ladder|counter|count)\b/i.test(after))return match;
        if(/\b(?:two|2)[-\u2010\u2011]$/i.test(before)&&/^\s*[”"’']?\s*illusion\b/i.test(after))return match;
        return null;
      case "tradition":
        if(numbered.test(after)||ordinal.test(before)&&/^Tradition$|^TRADITION$/.test(match.term))return match;
        if(/^Tradition$|^TRADITION$/.test(match.term))return match;
        if(/\b(?:A\.?\s*A\.?|Alcoholics Anonymous)(?:['’]s)?\s+$/i.test(before))return match;
        return /\b(?:our|its|universal|this)\s+$/i.test(before)&&aa.test(text)?match:null;
      default:return match;
    }
  }

  // Common vocabulary stays in the dictionary but is not marked by default.
  const defaultHiddenGlossary=new Set(["actors","advantage","aid","appearance","articles","assistance","attention","backing","beginning","benefit","bookshelf","breakable","breakups","businesswomen","careers","caution","caves","cheerfully","child","classes","clubs","complications","conclusions","core","cost","degree","development","direction","disappointingly","discolored","doctor","effort","emergency","employ","event","expression","facts","families","films","firecrackers","firms","focus","folk","food","forgetfulness","future","gain","gasp","hamburgers","health","help","hint","homes","hospital","image","importance","impossibly","improvement","information","interest","introduction","journals","leaped","lessened","level","lifted","list","longtime","meaning","newspapers","occupations","offices","papers","partnership","picture","president","priority","protection","proved","quieting","radio","rediscovered","requirement","resources","reward","safety","schools","science","secrets","shelter","shivered","slits","source","specialty","success","support","survey","talk","telephones","television","termites","thump","timing","townspeople","trouble","troubleshooting","twisted","underline","unharmed","usefully","value","vanished","windstorm","worth"]);
  const glossaryPreferenceKey="aa-glossary-word-preferences-v1";
  const glossaryOverrides=new Map();
  const normalizeGlossaryTerm=term=>String(term||"").trim().toLowerCase().replace(/’/g,"'");
  try{
    const saved=JSON.parse(localStorage.getItem(glossaryPreferenceKey)||"[]");
    if(Array.isArray(saved))for(const pair of saved){
      if(Array.isArray(pair)&&typeof pair[0]==="string"&&typeof pair[1]==="boolean"){
        const key=normalizeGlossaryTerm(pair[0]);
        if(key)glossaryOverrides.set(key,pair[1]);
      }
    }
  }catch(e){}
  function isGlossaryHidden(term){
    const key=normalizeGlossaryTerm(term);
    return glossaryOverrides.has(key)?glossaryOverrides.get(key):defaultHiddenGlossary.has(key);
  }
  function hiddenGlossaryTerms(){
    const active=new Set([...state.dictionaryIndex.values()].map(entry=>normalizeGlossaryTerm(entry.term)));
    return [...new Set([...defaultHiddenGlossary,...glossaryOverrides.keys()])].filter(term=>active.has(term)&&isGlossaryHidden(term)).sort((a,b)=>a.localeCompare(b));
  }
  // Use one dictionary entry for all witnessed forms. Keep the canonical title
  // for popups and the saved per-word preference.
  const baseDictionaryIndex=buildDictionaryIndex;
  buildDictionaryIndex=()=>{
    baseDictionaryIndex();
    const source=state.sourceById.get("dictionary");
    if(!source){renderGlossaryExclusions();return;}
    for(const section of source.sections){
      const canonical=String(section.heading||section.title||"").toLowerCase();
      const entry=state.dictionaryIndex.get(canonical);
      if(!entry)continue;
      if(section.meta?.highlight===false)defaultHiddenGlossary.add(normalizeGlossaryTerm(entry.term));
      entry.category=section.meta?.category||"";
      for(const alias of section.meta?.aliases||[]){
        const key=String(alias).trim().toLowerCase();
        if(key&&!state.dictionaryIndex.has(key))state.dictionaryIndex.set(key,entry);
      }
    }
    const terms=[...state.dictionaryIndex.keys()].sort((a,b)=>b.length-a.length);
    state.dictionaryRegex=terms.length?new RegExp("(?<![A-Za-z0-9])(?:"+terms.map(escapeRegex).join("|")+")(?![A-Za-z0-9])","gi"):null;
    renderGlossaryExclusions();
  };
  let exclusionsSummary,exclusionsList,exclusionsReset;
  function renderGlossaryExclusions(){
    if(!exclusionsList)return;
    const terms=hiddenGlossaryTerms();
    exclusionsSummary.textContent="Hidden glossary words ("+terms.length+")";
    exclusionsList.replaceChildren();
    if(!terms.length){const empty=document.createElement("p");empty.textContent="No words hidden.";exclusionsList.append(empty);}
    for(const term of terms){
      const row=document.createElement("div");row.className="glossary-exclusion-row";
      const label=document.createElement("span");label.textContent=term;
      const restore=document.createElement("button");restore.type="button";restore.className="tools-button";restore.textContent="Restore";
      restore.setAttribute("aria-label","Restore highlighting for "+term);
      restore.addEventListener("click",()=>setGlossaryHidden(term,false));
      row.append(label,restore);exclusionsList.append(row);
    }
    exclusionsReset.disabled=!glossaryOverrides.size;
  }
  function refreshGlossaryHighlights(origin){
    const anchor=origin?.closest("#content [id], #resultsList [id]");
    const id=anchor?.id;
    const top=anchor?.getBoundingClientRect().top;
    hideDefinitionTooltip();
    if(state.searchTerm)runSearch(state.searchTerm);else renderActiveSource();
    if(id&&Number.isFinite(top)){
      const next=document.getElementById(id);
      if(next){
        window.scrollBy(0,next.getBoundingClientRect().top-top);
        next.tabIndex=-1;
        next.focus({preventScroll:true});
      }
    }
  }
  function saveGlossaryOverrides(next){
    try{localStorage.setItem(glossaryPreferenceKey,JSON.stringify([...next]));}
    catch(e){window.alert("Your browser could not save this preference. No changes were made.");return false;}
    glossaryOverrides.clear();
    for(const [key,value] of next)glossaryOverrides.set(key,value);
    renderGlossaryExclusions();
    return true;
  }
  function setGlossaryHidden(term,hidden,origin,beforeRefresh){
    const key=normalizeGlossaryTerm(term);
    if(!key)return false;
    const next=new Map(glossaryOverrides);
    if(hidden===defaultHiddenGlossary.has(key))next.delete(key);else next.set(key,hidden);
    if(!saveGlossaryOverrides(next))return false;
    if(beforeRefresh)beforeRefresh();
    refreshGlossaryHighlights(origin);
    return true;
  }
  function setupGlossaryExclusions(target){
    const details=document.createElement("details");details.className="glossary-exclusions";
    exclusionsSummary=document.createElement("summary");
    const note=document.createElement("p");note.className="glossary-exclusion-note";
    note.textContent="Hidden throughout the library on this device. Other highlight layers and the dictionary are unchanged.";
    exclusionsList=document.createElement("div");exclusionsList.className="glossary-exclusion-list";
    exclusionsReset=document.createElement("button");exclusionsReset.type="button";exclusionsReset.className="tools-button";
    exclusionsReset.textContent="Reset personal changes";
    exclusionsReset.addEventListener("click",()=>{
      if(saveGlossaryOverrides(new Map()))refreshGlossaryHighlights();
    });
    details.append(exclusionsSummary,note,exclusionsList,exclusionsReset);
    target.append(details);
    renderGlossaryExclusions();
  }
  // Skip glossary matches at the source so overlapping highlight layers remain independent.
  const baseDictionaryMatches=collectDictionaryMatches;
  collectDictionaryMatches=(text,output)=>{
    if(!layers.glossary)return;
    const matches=[];
    baseDictionaryMatches(text,matches);
    for(const match of matches){
      const key=normalizeGlossaryTerm(match.term);
      let selected;
      if(key==="will power"){
        // Unlike the compound noun, this spelling can also be a future-tense verb.
        selected=willContext(text,{...match,term:match.term.slice(0,4),end:match.start+4});
      }else if(["will","his will","god's will"].includes(key)){
        selected=willContext(text,match);
      }else{
        selected=glossaryContext(text,match,key);
      }
      if(selected&&!isGlossaryHidden(selected.entry?.term||selected.term))output.push(selected);
    }
  };
  const baseHighlight=buildHighlightMatches;
  buildHighlightMatches=(text,term,options={})=>{
    const input=String(text||"");
    const others=baseHighlight(input,term,{...options,collectLayers:options.studyCards!==false}).filter(m=>
      (layers.daily||m.className!=="crossref") &&
      (layers.principle||m.className!=="principle"));
    const candidates=others.concat(godMarks(input), layers.daily ? options.bookQuotes || [] : [],
      window.AAHigherPowerPassages?.marks(input, options, layers.higherPowerPassages) || [],
      window.AAHigherPowerPassages?.prayerMarks(input, options, layers.prayers) || []);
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
      const principle=covered.find(m=>m.className==="principle");
      const reflectionIds=[...new Set(covered.map(m=>m.reflectionId).filter(Boolean))];
      const item={start,end,className:cls,title,entry:dictionary?.entry,term:dictionary?.term,reflectionIds,
        principle:principle ? input.slice(principle.start,principle.end).toLowerCase() : null};
      const prev=result[result.length-1];
      if(prev&&prev.end===start&&prev.className===cls&&prev.title===title&&prev.entry===item.entry
        &&prev.principle===item.principle&&prev.reflectionIds.join(" ")===reflectionIds.join(" "))prev.end=end;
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
    document.getElementById("libraryTools").open=false;
    window.requestAnimationFrame(()=>{
      const selector='#content .print-page-marker[data-print-page="'+nearest.number+'"]';
      const marker=document.querySelector(selector);
      const target=marker || elements.activeTitle;
      target.tabIndex=-1;
      target.focus({preventScroll:true});
      target.scrollIntoView({block:"start"});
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
  function renderReadingLists(paragraphs, section, sourceId) {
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
        const fullText = p.textContent;
        const offset = labels[i].length + 1;
        const body = fullText.slice(offset);
        appendHighlightedText(p, body, state.searchTerm, {includeCrossrefs:true, sourceId,
          printedPage:section.pageNumbers?.[start + i], higherPowerText:fullText, higherPowerOffset:offset});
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
    renderReadingLists(paragraphs, section, source.id);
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
    const header=document.getElementById("toolsPageJump");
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
    const target=document.getElementById("toolsHighlights");if(!target)return;
    const group=document.createElement("fieldset");group.className="highlight-layers";
    const legend=document.createElement("legend");legend.textContent="Highlight layers";
    group.appendChild(legend);
    [
      ["must","Must","gold"],
      ["god","God / Higher Power","coral"],
      ["higherPowerPassages","Finding a Higher Power (Big Book)","cyan"],
      ["prayers","Prayer instructions & prayers (Big Book)","rose"],
      ["daily","Daily Reflections excerpts","green"],
      ["principle","Spiritual principles","violet"],
      ["glossary","Glossary words","green"],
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
    setupGlossaryExclusions(target);
  }
  window.AAStudyV2 = { goToPrintedPage, layers, isGlossaryHidden, setGlossaryHidden };
  document.addEventListener("DOMContentLoaded",()=>{setupPages();setupHighlightControls();});
})();

