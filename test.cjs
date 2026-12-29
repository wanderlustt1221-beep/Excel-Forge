const assert = require("node:assert/strict");
const { createElement } = require("react");
const { renderToStaticMarkup } = require("react-dom/server");
const {
  items,
  byId,
  tabs,
  mods,
  levels,
  match,
  seek,
} = require("./.checks/app/catalog");
const { Detail } = require("./.checks/app/detail");
const { Listing, Home } = require("./.checks/app/views");
const lib = { s: { saved: [], done: [], notes: {}, recent: [], last: "" } };
let links = 0,
  filters = 0;
function verify(C, props) {
  const html = renderToStaticMarkup(createElement(C, { lib, ...props }));
  assert(html.includes("<h1>"));
  for (const [, target] of html.matchAll(/href="#([^"]+)"/g)) {
    assert(Object.hasOwn(tabs, target) || byId.has(target), target);
    links++;
  }
  return html;
}
assert.equal(byId.size, items.length);
for (const tab of Object.keys(tabs)) {
  if (tab === "home") verify(Home, {});
  else verify(Listing, { tab, query: "" });
}
const times = [
  358, 2621, 4390, 5435, 6685, 8009, 9520, 10362, 11666, 12972, 13784, 14637,
  16898, 22846, 35204, 42398, 46706, 50859, 52801,
];
for (const x of items) {
  const output = verify(Detail, { x });
  assert(match(x.title, "search").includes(x), x.title);
  if (x.m === "lessons") {
    assert.equal(seek(x.d[0]), times[x.i]);
    assert(output.includes("?start=" + times[x.i] + "&amp;"));
  }
  if (x.m === "vba") {
    const code = x.d[6];
    assert.equal(x.d.length, 12);
    assert(code.startsWith("Option Explicit"));
    assert(
      code.includes(
        "Public Sub Forge" + String(x.i + 1).padStart(2, "0") + "()",
      ),
    );
    for (const key of [
      "Application.EnableEvents = oldEvents",
      "Application.ScreenUpdating = oldScreen",
      "Application.Calculation = oldCalc",
      "Resume Finish",
    ])
      assert(code.includes(key));
    assert.equal(
      (code.match(/^(Public|Private) (Sub|Function)/gm) || []).length,
      (code.match(/^End (Sub|Function)/gm) || []).length,
    );
  }
  if (x.m === "projects" || x.m === "practice")
    assert(output.includes("data:text/csv"));
}
for (const tab of [...mods, "search"]) {
  const all = items.filter((x) => tab === "search" || tab === x.m);
  for (const cat of new Set(["", ...all.map((x) => x.cat)])) {
    for (const level of ["", ...levels]) {
      assert.deepEqual(
        match("", tab, cat, level),
        all.filter(
          (x) => (!cat || x.cat === cat) && (!level || x.level === level),
        ),
      );
      filters++;
    }
  }
}
console.log(
  items.length,
  "details",
  Object.keys(tabs).length,
  "sections",
  links,
  "links",
  filters,
  "filter combinations",
);
