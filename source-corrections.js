/* Use exact-source guards so refreshed or manually imported editions are not
   overwritten. Offsets are UTF-16 code units, matching JavaScript slices. */
const AAApplySourceCorrections = (() => {
  const monthNames = "January February March April May June July August September October November December".split(" ");
  const front = ["ii", "xi", "xii", "xiii", "xv", "xvi", "xvii", "xviii", "xix", "xx", "xxii", "xxiii", "xxiv", "xxv", "xxvi", "xxvii", "xxviii", "xxix", "xxx", "xxxi", "xxxii"];

  function hash(text) {
    let out = 2166136261;
    for (let i = 0; i < text.length; i++) out = Math.imul(out ^ text.charCodeAt(i), 16777619);
    return out >>> 0;
  }
  function updateText(text, delta) {
    if (typeof text !== "string" || !delta || hash(text) !== delta[0]) return text;
    for (const [start, n, add] of delta[1].slice().reverse())
      text = text.slice(0, start) + add + text.slice(start + n);
    return text;
  }
  function blockText(block) {
    if (block.text) return String(block.text);
    return (block.lines || []).map(line => (line.spans || []).map(s => s.text || "").join("").normalize("NFKC"))
      .filter(Boolean).join(" ").replace(/\s+/g, " ").trim();
  }
  function daily(rows) {
    return rows.map(entry => {
      const mm = monthNames.indexOf(entry.month) + 1;
      const key = [mm, entry.day].map(v => String(v).padStart(2, "0")).join("-");
      const correction = AA_SOURCE_CORRECTIONS.daily[key];
      if (!correction) return entry;
      return {...entry, ...Object.fromEntries(Object.entries(correction)
        .map(([field, delta]) => [field, updateText(entry[field], delta)]))};
    });
  }
  function bigBook(data) {
    const look = data.pages[21]?.printed_page === "1" && data.pages[0]?.printed_page === "I"
      && data.pages[20]?.printed_page === "XXI" && data.metadata?.source_filename === "AA-BigBook-4th-Edition.pdf";
    return {...data, pages: data.pages.map((page, ix) => {
      const correction = Object.hasOwn(AA_SOURCE_CORRECTIONS.bigBook, page.printed_page)
        ? AA_SOURCE_CORRECTIONS.bigBook[page.printed_page] : null;
      let blocks = correction ? (page.blocks || []).flatMap((block, i) => {
        if (!Object.hasOwn(correction, i)) return [block];
        const old = blockText(block);
        const next = updateText(old, correction[i]);
        if (next === old) return [block];
        return next ? [{...block, text: next}] : [];
      }) : page.blocks;
      // In this extraction these footnotes are absent, not misclassified.
      if (look && page.printed_page === "25" && blocks?.length === 7 &&
          !blocks.some(b => b.type === "footnote"))
        blocks = [...blocks, {type: "footnote", text: "*Fully explained—Appendix II."}];
      if (look && page.printed_page === "27" && blocks?.length === 9 &&
          !blocks.some(b => b.type === "footnote"))
        blocks = [...blocks, {type: "footnote", text: "*For amplification—see Appendix II."}];
      return {...page, blocks, printed_page: look && ix < front.length ? front[ix] : page.printed_page};
    })};
  }
  function twelve(data) {
    const sections = data.sections;
    const start = sections.findIndex(b => b.type === "heading" && b.text === "Traditions—Long Form");
    if (start < 0) return data;
    const fixes = new Map([["Tradition One", ["One", 131]], ["Tradition Three", ["Three", 145]]]);
    const updated = [];
    let heading = "";
    let last = null;
    function addLongForm() {
      const fix = fixes.get(heading);
      if (!fix || !last || (last.pageBreaks?.at(-1)?.[1] ?? last.pageNumber) !== fix[1]) return;
      const donor = sections.slice(start + 1).find(b => b.type === "paragraph" && b.text?.startsWith(fix[0] + "—"));
      if (donor && !updated.slice(updated.findLastIndex(b => b.type === "heading")).some(b => /long form/i.test(b.text || "") && b.type !== "heading"))
        updated.push({type:"paragraph", pageNumber:fix[1], text:heading + " — long form\n" + donor.text.slice(fix[0].length + 1)});
    }
    for (const block of sections) {
      if (block.type === "heading") {
        addLongForm();
        heading = block.text;
      }
      updated.push(block);
      last = block;
    }
    addLongForm();
    return {...data, sections: updated};
  }
  function books(id, data) {
    const index = data.sections.findIndex(p => p.id === (id === "came-to-believe" ? "came-to-believe-127" : "comes-of-age-50"));
    if (index === -1) return data;
    const page = data.sections[index];
    const paragraphs = page.paragraphs?.slice();
    if (!paragraphs) return data;
    const paragraphRoles = page.paragraphRoles?.slice() || paragraphs.map(() => "body");
    if (id === "came-to-believe" && paragraphs.at(-1) === "The Twelve Steps" && /^1\. /.test(paragraphs[0])) {
      paragraphs.unshift(paragraphs.pop());
      paragraphRoles.pop();
      paragraphRoles.unshift("subheading");
    } else if (id === "comes-of-age" && paragraphs[5] === "Dateline: The White House; Sender:" && paragraphs[6] === "The President of the United States") {
      paragraphs[5] = "Dateline: The White House";
      paragraphs[6] = "Sender: " + paragraphs[6];
    } else return data;
    const sections = data.sections.slice();
    sections[index] = {...page, paragraphs, paragraphRoles};
    return {...data, sections};
  }
  return (id, data) => {
    if (id === "daily" && Array.isArray(data)) return daily(data);
    if (id === "bbook" && Array.isArray(data?.pages)) return bigBook(data);
    if (id === "twlvxtwlv" && Array.isArray(data?.sections)) return twelve(data);
    if (["came-to-believe", "comes-of-age"].includes(id) && Array.isArray(data?.sections)) return books(id, data);
    return data;
  };
})();
