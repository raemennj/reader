const test = require("node:test");
const assert = require("node:assert/strict");
const { ranges, marks } = require("../higher-power-passages.js");
const paragraph = "My friend suggested what then seemed a novel idea. He said, “Why don’t you choose your own conception of God?’’";
const step = "2. Came to believe that a Power greater than ourselves could restore us to sanity.";
test("selects only the question, not its introductory narrative", () => {
  const selected = ranges("bbook", 12, paragraph);
  assert.equal(selected.length, 1);
  assert.equal(paragraph.slice(selected[0].start, selected[0].end), "Why don’t you choose your own conception of God?’’");
  assert.deepEqual(ranges("bbook", 12, paragraph+" "), []);
  assert.deepEqual(ranges("bbook", 13, paragraph), []);
  assert.deepEqual(ranges("steps", 12, paragraph), []);
  assert.deepEqual(ranges("bbook", 165, paragraph), []);
  assert.deepEqual(ranges("bbook", 56, "“Who are you to say there is no God?’’"), []);
});
test("numbered steps still highlight only the instruction after list formatting", () => {
  const body = step.slice(3);
  const rendered = marks(body, {sourceId:"bbook", printedPage:59, higherPowerText:step, higherPowerOffset:3});
  assert.equal(rendered.length, 1);
  assert.equal(rendered[0].start, 0);
  assert.equal(rendered[0].end, body.length);
  assert.equal(rendered[0].className, "higher-power-passage");
  assert.deepEqual(marks(body, {sourceId:"bbook", printedPage:59, higherPowerText:step, higherPowerOffset:3}, false), []);
  assert.deepEqual(marks(body+" extra", {sourceId:"bbook", printedPage:59, higherPowerText:step, higherPowerOffset:3}), []);
});
