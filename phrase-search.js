/* Local phrase search. Offsets always point into the original reading text. */
(() => {
  "use strict";
  const stop = new Set("a an and are as at be by for from he her his i in is it of on or our she that the their them they this to was we were what when which who will with you your".split(" "));
  const important = word => word.length > 2 && !stop.has(word);

  function tokenize(input) {
    const text = String(input ?? "");
    return Array.from(text.matchAll(/\b[A-Za-z](?:\.[A-Za-z])+\.?(?![\p{L}\p{N}])|[\p{L}\p{N}]+(?:(?:['’‘ʼ]|\u00AD\s*)[\p{L}\p{N}]+)*/gu), match => ({
      word: match[0].normalize("NFKD").replace(/\u00AD\s*/g, "").replace(/[\p{M}.'’‘ʼ]/gu, "").toLowerCase(),
      start: match.index,
      end: match.index + match[0].length
    }));
  }

  function prepare(input) {
    const text = String(input ?? "").trim().slice(0, 240);
    const quoted = /^["“”].*["“”]$/su.test(text);
    const literal = quoted ? text.slice(1, -1).trim() : text;
    const words = tokenize(literal).map(token => token.word);
    const close = !quoted && words.length >= 3 && words.length <= 16 && new Set(words.filter(important)).size >= 2;
    const oneMissing = words.length >= 4 && new Set(words.filter(important)).size >= 3;
    // One altered or omitted remembered word is allowed in a longer, distinctive phrase.
    const variants = close ? [{ words, penalty: 0 }] : [];
    if (close && oneMissing) {
      words.forEach((_, index) => {
        const subset = words.filter((_, position) => index !== position);
        if (new Set(subset.filter(important)).size >= 2) variants.push({ words: subset, penalty: 4 });
      });
    }
    return { text, literal, words, quoted, close, variants };
  }

  function exact(tokens, query) {
    const { words } = query;
    if (!words.length) return [];
    const ranges = [];
    for (let i = 0; i <= tokens.length - words.length; i++) {
      if (words.every((word, j) => word === tokens[i + j].word)) {
        ranges.push({ start: tokens[i].start, end: tokens[i + words.length - 1].end });
        i += words.length - 1;
      }
    }
    return ranges;
  }

  function nearby(tokens, query) {
    if (!query.close) return null;
    let best = null;
    for (const variant of query.variants) {
      const { words, penalty } = variant;
      for (let start = 0; start <= tokens.length - words.length; start++) {
        if (tokens[start].word !== words[0]) continue;
        let index = start;
        let gaps = 0;
        for (let i = 1; i < words.length; i++) {
          let next = index + 1;
          const limit = Math.min(tokens.length - 1, index + 3, index + 1 + (3 - gaps));
          while (next <= limit && tokens[next].word !== words[i]) next++;
          if (next > limit) { index = -1; break; }
          gaps += next - index - 1;
          index = next;
        }
        if (index < 0 || (!penalty && !gaps)) continue;
        const cost = penalty + gaps;
        if (!best || cost < best.cost) best = { start: tokens[start].start, end: tokens[index].end, cost };
      }
    }
    return best;
  }

  globalThis.LibraryPhraseSearch = { tokenize, prepare, exact, nearby };
})();
