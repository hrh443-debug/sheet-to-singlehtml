// Run the built dashboard's plain-data fallback with just the DOM hooks it uses.
const assert = require("node:assert/strict");
const html = require("node:fs").readFileSync(process.argv[2], "utf8");
const elements = new Map();
function element(id) {
  if (!elements.has(id)) elements.set(id, {
    addEventListener(name, listener) { this[name] = listener; },
    classList: { toggle() {} }, style: { setProperty() {} },
  });
  return elements.get(id);
}
element("seg").children = ["lookup", "outbound", "inbound"].map(tab => ({
  ...element(tab), getAttribute() { return tab; },
  setAttribute() {}, removeAttribute() {},
}));
const document = { body: element("body"), querySelector: element, getElementById: element };
require("node:vm").runInNewContext(html.match(/<script>([\s\S]*?)<\/script>/)[1], {
  document, TextDecoder, atob: s => Buffer.from(s, "base64").toString("latin1"),
});

// Both embedded data sets finish decoding before the next event loop turn.
setImmediate(() => {
  element("snInput").value = "A B C D E F UNKNOWN";
  const results = () => element("#resultTable tbody").innerHTML;
  element("seg").children[1].click();
  element("runBtn").click();
  assert.equal(element("resultTitle").textContent, "Outbound Check - 2 OK, 5 blocked");
  assert.equal(element("kStock").textContent, "2");
  assert.match(results(), /Blocked: Out of Stock/);
  assert.match(results(), /Blocked: Not in Stock/);
  assert.match(results(), /Blocked: Awaiting restock/);
  assert.match(results(), /Unknown serial/);
  for (const tab of [0, 2]) {
    element("seg").children[tab].click();
    element("runBtn").click();
    assert.deepEqual([...results().matchAll(/class="tag ok">([^<]+)/g)].map(m => m[1]),
      ["In Stock", "in  STOCK"]);
  }
});
