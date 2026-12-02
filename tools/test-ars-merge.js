// test-ars-merge.js — kiểm tra thật (jsdom) cho bản gộp ARS vào toolkit.
//
//   cd tools && npm i jsdom && node test-ars-merge.js
//   # hoặc: NODE_PATH=/path/to/node_modules node tools/test-ars-merge.js
//
// A. UI: main.js mount split button, mũi tên ▼ mở menu có item "Xuất ARS", item gọi GX_ARS.run.
// B. Pipeline: gx-ars.js thật + Graph giả → đếm ARS/Deprovision đúng, viewer nhận payload đúng.
// C. Bundle: userscript standalone (1 file) boot được và có cả 2 feature.
const fs = require("fs");
const path = require("path");
const { JSDOM, VirtualConsole } = require("jsdom");

const ROOT = path.resolve(__dirname, "..");
const SRC = path.join(ROOT, "extension", "src");
const BUNDLE = path.join(ROOT, "userscript", "gx-toolkit-standalone.user.js");
const read = (f) => fs.readFileSync(path.join(SRC, f), "utf8");

let failures = 0;
function check(name, cond, extra) {
  if (cond) console.log("  ✓ " + name);
  else { failures++; console.log("  ✗ " + name + (extra ? "  → " + extra : "")); }
}

function makeDom() {
  const vc = new VirtualConsole();
  vc.on("jsdomError", (e) => console.log("    [jsdom]", e.message));
  vc.on("error", (...a) => console.log("    [console.error]", ...a));
  return new JSDOM("<!doctype html><html><body><button>Access token</button></body></html>", {
    url: "https://developer.microsoft.com/en-us/graph/graph-explorer",
    runScripts: "dangerously",
    pretendToBeVisual: true,
    virtualConsole: vc,
  });
}

function evalIn(win, code) {
  const s = win.document.createElement("script");
  s.textContent = code;
  win.document.documentElement.appendChild(s);
  s.remove();
}

const tick = (ms = 150) => new Promise((r) => setTimeout(r, ms));

async function testUi() {
  console.log("A. Split button + dropdown (main.js)");
  const dom = makeDom();
  const win = dom.window;
  win.GX_STYLES = ":root{}";
  win.GX_TEMPLATE_B64 = "";
  evalIn(win, read("gx-html.js"));
  evalIn(win, read("gx-ars.js"));
  evalIn(win, read("main.js"));
  win.document.body.appendChild(win.document.createElement("div")); // trigger MutationObserver
  await tick();

  const toggle = win.document.querySelector(".gx-btn-dropdown-toggle");
  const mainBtn = win.document.querySelector(".gx-btn-main");
  const menu = win.document.querySelector(".gx-dropdown-menu");
  check("main button mounted", !!mainBtn);
  check("chevron toggle mounted", !!toggle);
  check("toggle renders a chevron svg", !!toggle && /<svg/.test(toggle.innerHTML));
  check("toggle does NOT clone Graph Explorer button classes",
    !!toggle && toggle.className === "gx-btn-dropdown-toggle", toggle && toggle.className);
  check("main half does NOT clone Graph Explorer button classes",
    !!mainBtn && mainBtn.className === "gx-btn-main", mainBtn && mainBtn.className);
  check("aria-haspopup=menu", !!toggle && toggle.getAttribute("aria-haspopup") === "menu");
  check("menu has exactly 1 item", !!menu && menu.querySelectorAll(".gx-dropdown-item").length === 1);
  const title = menu && menu.querySelector(".gx-dd-title");
  check("item titled 'Xuất ARS'", !!title && title.textContent.trim() === "Xuất ARS", title && title.textContent);
  check("item has a description", !!menu.querySelector(".gx-dd-desc"));

  toggle.dispatchEvent(new win.MouseEvent("click", { bubbles: true }));
  check("menu opens on toggle click", menu.classList.contains("show"));
  check("aria-expanded=true", toggle.getAttribute("aria-expanded") === "true");
  win.document.body.dispatchEvent(new win.MouseEvent("click", { bubbles: true }));
  check("menu closes on outside click", !menu.classList.contains("show"));

  let ran = 0, opened = 0;
  const fakeWin = { document: { open() {}, write() {}, close() {}, body: { innerHTML: "" } } };
  win.open = () => { opened++; return fakeWin; };
  win.GX_ARS.run = async (setText) => { ran++; setText("⏳ test"); return { arsCount: 3, deproCount: 2 }; };

  toggle.dispatchEvent(new win.MouseEvent("click", { bubbles: true }));
  menu.querySelector(".gx-dropdown-item").dispatchEvent(new win.MouseEvent("click", { bubbles: true }));
  check("item click closes the menu", !menu.classList.contains("show"));
  check("item opens a viewer tab", opened === 1, "opened=" + opened);
  await tick(30);
  check("item calls GX_ARS.run", ran === 1, "ran=" + ran);
  check("toggle re-enabled after run", toggle.disabled === false);

  mainBtn.dispatchEvent(new win.MouseEvent("click", { bubbles: true }));
  const panel = win.document.querySelector(".gx-panel");
  check("main half still opens the panel", !!panel && panel.style.display === "flex");
  dom.window.close();
}

async function testArsPipeline() {
  console.log("B. ARS extraction → viewer payload (gx-ars.js, stubbed Graph)");
  const dom = makeDom();
  const win = dom.window;
  const DEPT = "extension_cfc1948e5ec34b9c91caada0b4132301_businessCategory";
  win.sessionStorage.setItem("accesstoken-graph.microsoft.com-x", JSON.stringify({ secret: "fake-token" }));

  const users = [
    { displayName: "Nguyen A", userPrincipalName: "a@x", mail: "a@x", jobTitle: "IT", [DEPT]: "IT",
      imAddresses: ["a@x"], createdDateTime: "2024-01-01T00:00:00Z",
      onPremisesExtensionAttributes: { extensionAttribute6: "E1HTLNomination" },
      onPremisesDistinguishedName: "CN=A,OU=Users" },
    { displayName: "Tran B", userPrincipalName: "b@x", mail: "b@x", jobTitle: "HR", [DEPT]: "HR",
      imAddresses: ["b@x"], createdDateTime: "2023-05-05T00:00:00Z",
      onPremisesExtensionAttributes: { extensionAttribute6: "E3HTLNomination" },
      onPremisesDistinguishedName: "CN=B,OU=_DeprovisionedAccounts",
      signInSessionsValidFromDateTime: "2024-02-02T00:00:00Z" },
    { displayName: "Le C", userPrincipalName: "c@x", mail: "c@x", jobTitle: "Ops", [DEPT]: "OPS",
      imAddresses: [], createdDateTime: "2022-03-03T00:00:00Z",
      onPremisesExtensionAttributes: { extensionAttribute6: "" },
      onPremisesDistinguishedName: "CN=C,OU=Users" },
  ];

  const pages = { ars: 0, deprovision: 0 };
  win.fetch = async (url) => {
    const dec = decodeURIComponent(String(url)).replace(/\+/g, " ");
    if (dec.includes("/me")) return { ok: true, json: async () => ({ id: "me" }) };
    const kindParam = /[?&]kind=(\w+)/.exec(dec);
    const kind = kindParam ? kindParam[1] : (dec.includes("accountEnabled eq false") ? "deprovision" : "ars");
    pages[kind]++;
    const body = pages[kind] === 1
      ? { value: users.slice(0, 2), "@odata.nextLink": "https://graph.microsoft.com/v1.0/users?page=2&kind=" + kind }
      : { value: users.slice(2) };
    return { ok: true, json: async () => body };
  };

  evalIn(win, read("gx-ars.js"));
  check("window.GX_ARS.run exported", !!win.GX_ARS && typeof win.GX_ARS.run === "function");

  const chunks = [];
  const fakeWin = { document: { open() {}, write(h) { chunks.push(h); }, close() {}, body: { innerHTML: "" } } };
  const statuses = [];
  const res = await win.GX_ARS.run((t) => statuses.push(t), fakeWin);

  check("ARS query paged via @odata.nextLink", pages.ars === 2, "pages=" + pages.ars);
  check("Deprovision query paged via @odata.nextLink", pages.deprovision === 2, "pages=" + pages.deprovision);
  check("ARS count = 1", res.arsCount === 1, "got " + res.arsCount);
  check("Deprovision count = 1", res.deproCount === 1, "got " + res.deproCount);
  check("progress callbacks fired", statuses.length >= 4, "n=" + statuses.length);

  const html = chunks.join("\n");
  check("viewer written once", chunks.length === 1, "writes=" + chunks.length);
  check("viewer has 'Active User' tab", html.includes("Active User"));
  check("old 'All User ARS' label gone", !html.includes("All User ARS"));
  check("'Xoá bộ lọc' button removed", !html.includes('id=\"filters-reset\"'));
  check("'Ghi chú' sidebar block removed", !html.includes("Ghi chú"));
  check("vitepress footer removed", !html.includes("Giao diện lấy cảm hứng"));
  check("viewer has Deprovision tab", html.includes("Deprovision User"));
  check("payload carries ARS row", html.includes("Nguyen A"));
  check("payload carries Deprovision row", html.includes("Tran B"));
  check("user without imAddresses dropped", !html.includes("Le C"));
  check("viewer CSS inlined", html.includes("--vp-c-brand-1"));
  check("no stray end-tag escape in viewer html", !html.includes("<\\/script>"));
  // B: layout ngang + nút đổi layout
  check("layout toggle button present", html.includes('id="btn-layout"'));
  check("sidebar has horizontal default CSS", html.includes(".VPLayout{flex-direction:column"));
  check("vertical layout overrides present", html.includes("html.layout-side .VPLayout"));
  // C: popover cột
  check("column button + menu present", html.includes('id="btn-columns"') && html.includes('id="cols-menu"'));
  check("column-hide CSS present", html.includes(".is-col-hidden{display:none!important}"));
  check("Excel export untouched by column hiding", html.includes("tabState.headers.slice()") && !/buildDataAoa[\s\S]{0,400}hiddenCols/.test(html));
  dom.window.close();
  return html;
}

async function testViewer(html) {
  console.log("D. Viewer: layout ngang/dọc + ẩn/hiện cột");
  const vc = new VirtualConsole();
  vc.on("jsdomError", (e) => console.log("    [jsdom]", e.message));
  const dom = new JSDOM(html, {
    url: "https://p.8biz.net/viewer",
    runScripts: "dangerously",
    pretendToBeVisual: true,
    virtualConsole: vc,
  });
  const win = dom.window;
  const d = win.document;
  await tick(250);

  check("table rendered", d.querySelectorAll("#tbody tr").length > 0);
  check("default layout = horizontal", !d.documentElement.classList.contains("layout-side"));

  const layoutBtn = d.getElementById("btn-layout");
  check("layout toggle present", !!layoutBtn);
  layoutBtn.dispatchEvent(new win.MouseEvent("click", { bubbles: true }));
  check("toggle switches to vertical", d.documentElement.classList.contains("layout-side"));
  check("layout persisted", win.localStorage.getItem("ars-viewer-layout") === "side");
  layoutBtn.dispatchEvent(new win.MouseEvent("click", { bubbles: true }));
  check("toggle switches back to horizontal", !d.documentElement.classList.contains("layout-side"));

  const colsBtn = d.getElementById("btn-columns");
  const menu = d.getElementById("cols-menu");
  colsBtn.dispatchEvent(new win.MouseEvent("click", { bubbles: true }));
  check("columns menu opens", menu.classList.contains("show"));
  const items = menu.querySelectorAll(".VPColsItem");
  const headers = d.querySelectorAll("#thead th");
  check("menu lists every header", items.length === headers.length, items.length + "/" + headers.length);

  const idx = 3;
  items[idx].querySelector("input").click();
  check("hidden header marked", d.querySelectorAll("#thead th")[idx].classList.contains("is-col-hidden"));
  check("matching cells marked", d.querySelector("#tbody tr").children[idx].classList.contains("is-col-hidden"));
  check("hidden columns persisted",
    JSON.parse(win.localStorage.getItem("ars-viewer-hidden-cols")).ars.length === 1);
  check("button shows hidden count", /1 ẩn/.test(colsBtn.textContent), colsBtn.textContent);

  // sort vẫn chạy sau khi ẩn cột
  d.querySelectorAll("#thead th")[0].dispatchEvent(new win.MouseEvent("click", { bubbles: true }));
  check("sort still works with a hidden column", !!d.querySelector('#thead th[aria-sort]'));

  // không cho ẩn hết cột
  for (let i = 0; i < items.length; i++) {
    if (i !== idx) items[i].querySelector("input").click();
  }
  const stored = JSON.parse(win.localStorage.getItem("ars-viewer-hidden-cols")).ars;
  check("cannot hide the last visible column", stored.length === items.length - 1, "hidden=" + stored.length);

  const clearBtn = [...menu.querySelectorAll(".VPColsAction")].find((b) => /Hiện tất cả/.test(b.textContent));
  clearBtn.click();
  check("'Hiện tất cả' clears every hidden column", !d.querySelector("#thead th.is-col-hidden"));
  check("hidden count reset", JSON.parse(win.localStorage.getItem("ars-viewer-hidden-cols")).ars.length === 0);

  dom.window.close();
}

async function testBundle() {
  console.log("C. Standalone userscript bundle");
  check("bundle exists (run tools/build-userscript.py)", fs.existsSync(BUNDLE));
  if (!fs.existsSync(BUNDLE)) return;
  const dom = makeDom();
  const win = dom.window;
  evalIn(win, fs.readFileSync(BUNDLE, "utf8"));
  win.document.body.appendChild(win.document.createElement("div"));
  await tick();

  check("GX_STYLES inlined", typeof win.GX_STYLES === "string" && win.GX_STYLES.length > 1000);
  check("GX_HTML inlined", !!win.GX_HTML && typeof win.GX_HTML.renderBody === "function");
  check("GX_ARS inlined", !!win.GX_ARS && typeof win.GX_ARS.run === "function");
  check("toolbar split button mounted", !!win.document.querySelector(".gx-btn-dropdown-toggle"));
  check("dropdown item present", !!win.document.querySelector(".gx-dropdown-item"));
  dom.window.close();
}

(async () => {
  await testUi();
  const viewerHtml = await testArsPipeline();
  await testViewer(viewerHtml);
  await testBundle();
  console.log(failures === 0 ? "\nALL PASS" : `\n${failures} FAILURE(S)`);
  process.exit(failures === 0 ? 0 : 1);
})();
