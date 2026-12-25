const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const vm = require("node:vm");
const path = require("node:path");
const {dateKey, getEntry} = require("../grace-opportunity-destiny.js");

test("calendar dates include leap day without shifting subsequent days", () => {
  assert.equal(dateKey({month:"February",day:29}), "02-29");
  assert.equal(dateKey({month:"March",day:1}), "03-01");
  assert.equal(dateKey({month:"December",day:"25"}), "12-25");
  for (const meta of [{month:"February",day:30}, {month:"April",day:31}, {month:"January",day:0}, {month:"bad",day:1}, {}])
    assert.equal(dateKey(meta), null);
});
test("every calendar date has three distinct original companion fields", () => {
  const code = fs.readFileSync(path.join(__dirname, "../god-reflections-data.js"), "utf8");
  const ctx = vm.createContext({});
  vm.runInContext(code, ctx);
  const dataset = ctx.AAGodReflections;
  assert.equal(Object.keys(dataset).length, 366);
  globalThis.AAGodReflections = dataset;
  const all = new Set();
  try {
    for (let date = new Date(Date.UTC(2024,0,1)); date.getUTCFullYear() === 2024; date.setUTCDate(date.getUTCDate()+1)) {
      const month = date.toLocaleString("en-US",{month:"long",timeZone:"UTC"});
      const day = date.getUTCDate();
      const entry = getEntry({month,day});
      assert.ok(entry, month+" "+day);
      for (const field of ["grace","opportunity","destiny"]) {
        assert.ok(entry[field].trim().length >= 20, month+" "+day+" "+field);
        assert.ok(!all.has(entry[field]), "Repeated companion line: "+entry[field]);
        all.add(entry[field]);
      }
    }
    assert.equal(all.size,1098);
  } finally { delete globalThis.AAGodReflections; }
});
test("companion assets are included in offline shell and page", () => {
  const sw = fs.readFileSync(path.join(__dirname,"../sw.js"),"utf8");
  const html = fs.readFileSync(path.join(__dirname,"../index.html"),"utf8");
  for (const filename of ["god-reflections-data.js?v=1","grace-opportunity-destiny.js?v=1","grace-opportunity-destiny.css?v=1"]) {
    assert.ok(sw.includes(filename), filename);
    assert.ok(html.includes(filename), filename);
  }
});
