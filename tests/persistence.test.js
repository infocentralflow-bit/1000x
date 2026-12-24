// node --test tests/persistence.test.js
const test = require("node:test");
const assert = require("node:assert/strict");
const vm = require("node:vm");
const fs = require("node:fs");
const html = fs.readFileSync(require("node:path").join(__dirname, "../dashboard.html"), "utf8");
const script = html.split("<script>")[1].split("</script>")[0];
new vm.Script(script);
function block(start, end) {
  const i = script.indexOf(start), j = script.indexOf(end, i);
  assert.ok(i >= 0 && j > i, start);
  return script.slice(i, j);
}
function setup() {
  const data = new Map(), ui = {};
  const ctx = vm.createContext({
    AbortController, setTimeout, clearTimeout, data, ui,
    PROJECTS_KEY: "projects", PORTFOLIO_KEY: "portfolio", PORTFOLIO_UPDATED_KEY: "timestamp",
    document: {getElementById: id => ui[id] ||= {addEventListener() {}}},
    localStorage: {getItem: k => data.get(k) ?? null, setItem: (k,v) => data.set(k,v)},
    flashToast() {}, BRIDGE: "", bridgeUp: true, portfolioPositions: [],
    currentProjectId: "p1", company: {}, locked: false, nw: {}, nwLog: [],
    notionState: {}, notionNotesText: "", cloneAssumptions: () => ({}), cloneZones: () => ({}),
    markClean: () => ctx.clean = true,
  });
  vm.runInContext([
    block("let projectsUnreadable", "function genId"),
    block("const pendingWrites", "async function syncFromBridge"),
    block("function saveOverActive", "function loadProjectById"),
    block("let portfolioUpdatedAt", "/* ── Portfolio display currency"),
    "Object.assign(globalThis, {pendingWrites})",
  ].join("\n"), ctx);
  return ctx;
}
const response = body => ({ok: true, json: async () => body});

test("failed local save leaves edits dirty and skips sync", () => {
  const c = setup();
  c.data.set("projects", '{"p1":{"id":"p1"}}');
  c.localStorage.setItem = () => {throw Error("quota")};
  assert.equal(c.saveOverActive(), false);
  assert.ok(!c.clean);
  assert.equal(c.pendingWrites.size, 0);
});
test("corrupt collection cannot be replaced with an empty map", () => {
  const c = setup();
  c.data.set("projects", "{");
  assert.equal(c.saveProjectsMap(c.loadProjects()), false);
  assert.equal(c.data.get("projects"), "{");
});
test("HTTP, network and application failures stay pending until confirmed", async () => {
  const c = setup();
  for (const result of [{ok:false}, response({ok:false}), null]) {
    c.fetch = async () => { if (!result) throw Error("offline"); return result; };
    await c.syncProjectToBridge({id:"p1"});
    assert.equal(c.ui.retrySave.hidden, false);
    c.fetch = async () => response({ok:true});
    c.retryWrites();
    await c.pendingWrites.get("p1").done;
    assert.equal(c.ui.saveStatus.hidden, true);
  }
});
test("old acknowledgement cannot clear a newer change", async () => {
  const c = setup();
  let finish;
  c.fetch = () => new Promise(resolve => {finish = resolve});
  const first = c.syncProjectToBridge({id:"p1"});
  await new Promise(setImmediate);
  c.fetch = async () => response({ok:false});
  const next = c.syncDeleteToBridge("p1");
  finish(response({ok:true}));
  await Promise.all([first, next]);
  assert.equal(c.pendingWrites.get("p1").failed, true);
});
test("remote portfolio never echoes, failed edits restore prior rows", () => {
  const c = setup();
  c.data.set("portfolio", '[{"kind":"live","ticker":"AMD"}]');
  c.loadPortfolio();
  assert.equal(c.portfolioPositions[0].ticker, "AMD");
  assert.ok(c.savePortfolio({positions:[{ticker:"ABC"}],updatedAt:42}));
  assert.equal(JSON.parse(c.data.get("portfolio")).updatedAt, 42);
  c.portfolioPositions[0].ticker = "XYZ";
  c.localStorage.setItem = () => {throw Error("quota")};
  assert.equal(c.savePortfolio(), false);
  assert.equal(c.portfolioPositions[0].ticker, "ABC");
  assert.equal(c.pendingWrites.size, 0);
});
test("a partial server portfolio is not a successful save", async () => {
  const c = setup();
  c.fetch = async () => response({positions:[],updatedAt:42});
  await c.queueWrite("portfolio", "/api/portfolio", {positions:[{ticker:"ABC"}]});
  assert.equal(c.pendingWrites.get("portfolio").failed, true);
});
