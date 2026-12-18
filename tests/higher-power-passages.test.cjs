const test = require("node:test");
const assert = require("node:assert/strict");
const { matches, apply } = require("../higher-power-passages.js");
const passage = "“Who are you to say there is no God?’’";
test("recognizes a specific selected paragraph on the correct Big Book page", () => {
  assert.equal(matches("bbook", 56, passage), true);
  assert.equal(matches("bbook", 56, "  "+passage+"  "), true);
  assert.equal(matches("bbook", 55, passage), false);
  assert.equal(matches("steps", 56, passage), false);
  assert.equal(matches("bbook", 165, passage), false);
  assert.equal(matches("bbook", 56, passage+" altered"), false);
});
test("toggle changes only the passage class and leaves other classes alone", () => {
  const classes = new Set(["para","lens-passage"]);
  const fake = {dataset:{printPage:"56"}, textContent:passage, classList:{toggle(name, enabled){if(enabled) classes.add(name);else classes.delete(name);}}};
  apply("bbook", [fake], true);
  assert.deepEqual([...classes], ["para","lens-passage","higher-power-passage"]);
  apply("bbook", [fake], false);
  assert.deepEqual([...classes], ["para","lens-passage"]);
  apply("daily", [fake], true);
  assert.deepEqual([...classes], ["para","lens-passage"]);
});
