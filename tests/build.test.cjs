const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const { build } = require("../scripts/build-live.cjs");

test("live.js is up to date with src/live/ (run npm run build after editing those files)", () => {
  assert.equal(fs.readFileSync("live.js", "utf8"), build());
});

test("every data-live button has an action, and every action has a button", () => {
  const source = fs.readdirSync("src/live").map(name => fs.readFileSync("src/live/" + name, "utf8")).join("\n");
  const used = new Set([...source.matchAll(/data-live="([a-z-]+)"|button\("([a-z-]+)"|"(push-(?:on|off))"/g)].map(m => m[1] || m[2] || m[3]));
  used.delete("name");
  const actions = new Set([...source.matchAll(/^ {4}"([a-z-]+)": async target =>/gm)].map(m => m[1]));
  assert.deepEqual([...used].filter(name => !actions.has(name)), [], "buttons without an action");
  assert.deepEqual([...actions].filter(name => !used.has(name)), [], "actions without a button");
});
