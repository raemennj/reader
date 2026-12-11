const test = require("node:test");
const assert = require("node:assert/strict");
require("../phrase-search.js");
const { tokenize, prepare, exact, nearby } = globalThis.LibraryPhraseSearch;
const found = (text, query) => exact(tokenize(text), prepare(query)).map(({ start, end }) => text.slice(start, end));
const close = (text, query) => nearby(tokenize(text), prepare(query));

test("matches punctuation, casing, apostrophes, and whitespace without rewriting the source", () => {
  assert.deepEqual(found("They said, “We don’t take ourselves—\n too seriously.”", '"we don\'t take ourselves too seriously"'), ["We don’t take ourselves—\n too seriously"]);
  assert.deepEqual(found("A.A. has a solution.", "AA has a solution"), ["A.A. has a solution"]);
  assert.deepEqual(found("the illness", '"ill"'), []);
});
test("locates repeated phrases and preserves offsets", () => {
  assert.deepEqual(found("Half measures, half measures", "half measures"), ["Half measures", "half measures"]);
});
test("finds a remembered phrase with an omission or one wrong word", () => {
  assert.ok(close("We have emphasized willingness as being indispensable.", "emphasized willingness as indispensable"));
  assert.ok(close("Our real purpose is to fit ourselves to be of maximum service.", "real purpose is to prepare ourselves to be of maximum service"));
});
test("quotes disable close wording, and short or scattered fragments do not match", () => {
  assert.equal(close("We have emphasized willingness as being indispensable.", '"emphasized willingness as indispensable"'), null);
  assert.equal(close("Our real purpose is to fit ourselves to be of maximum service.", "real service"), null);
  assert.equal(close("purpose one two three four willingness five six seven service", "purpose willingness service"), null);
  assert.equal(close("fits a phrase", "the a and i"), null);
});

test("rejoins PDF soft-hyphen wraps without losing original offsets", () => {
  const text = "We emphasized willingness as being in\u00ad dispensable.";
  assert.deepEqual(found(text, "being indispensable"), ["being in\u00ad dispensable"]);
  const match = close(text, "emphasized willingness as indispensable");
  assert.equal(text.slice(match.start, match.end), "emphasized willingness as being in\u00ad dispensable");
  assert.equal(match.cost, 1);
});
