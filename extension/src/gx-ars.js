// gx-ars.js — ARS & Deprovision Exporter (port nguyên văn từ userscript v5.1 của Marshal)
// Nguồn: userscript/ars-export-v5.1.user.js
// Sinh tự động bằng tools/port-ars-module.py — đừng sửa tay, sửa bản gốc (hoặc UI_PATCHES) rồi chạy lại.
// Định nghĩa: window.GX_ARS = { run(setText, win), writeLoadingPage(win), emptyDataset(), escapeHtml() }
// Nạp TRƯỚC main.js. main.js mở tab viewer rồi gọi GX_ARS.run() từ item "Xuất ARS"
// trong dropdown của nút quét SharePoint. Bản gốc tự tạo nút nổi ở góc phải — bỏ, UI do toolkit lo.

(function () {
    'use strict';

    const DEPT_EXT = "extension_cfc1948e5ec34b9c91caada0b4132301_businessCategory";

    /*************************************************
     * 1. Token Extractor
     *************************************************/
    let capturedToken = null;

    function getTokenFromMsalStorage() {
        const storages = [sessionStorage, localStorage];
        for (const storage of storages) {
            for (let i = 0; i < storage.length; i++) {
                const key = storage.key(i);
                if (key && (key.includes("accesstoken") || key.includes("token")) && key.includes("graph.microsoft.com")) {
                    try {
                        const item = JSON.parse(storage.getItem(key));
                        if (item && item.secret) return item.secret;
                    } catch (e) {}
                }
            }
        }
        return null;
    }

    const patchFetchScript = document.createElement("script");
    patchFetchScript.textContent = `
        (function() {
            const origFetch = window.fetch;
            window.fetch = async function(...args) {
                const [url, options = {}] = args;
                const headers = options.headers;
                let auth = null;
                if (headers instanceof Headers) auth = headers.get("authorization");
                else if (headers && typeof headers === "object") auth = headers.authorization || headers.Authorization;
                if (auth) {
                    const urlStr = typeof url === "string" ? url : (url && url.url) || "";
                    if (urlStr.includes("graph.microsoft.com")) {
                        window.postMessage({ type: "GE_CAPTURED_TOKEN", token: auth.replace(/^Bearer\\s+/i, "") }, "*");
                    }
                }
                return origFetch.apply(this, args);
            };
        })();
    `;
    (document.head || document.documentElement).appendChild(patchFetchScript);
    patchFetchScript.remove();

    window.addEventListener("message", (event) => {
        if (event.data && event.data.type === "GE_CAPTURED_TOKEN") {
            capturedToken = event.data.token;
        }
    });

    async function triggerSilentMeQuery() {
        const cached = getTokenFromMsalStorage();
        if (cached) { capturedToken = cached; return cached; }

        const runBtn = document.querySelector('button[aria-label="Run query"], button[title="Run query"]')
            || Array.from(document.querySelectorAll("button")).find(b => b.innerText && b.innerText.trim().toLowerCase() === "run query");
        if (runBtn) {
            runBtn.click();
            for (let i = 0; i < 20; i++) {
                await new Promise(r => setTimeout(r, 200));
                const t = capturedToken || getTokenFromMsalStorage();
                if (t) { capturedToken = t; return t; }
            }
        }
        return capturedToken || getTokenFromMsalStorage();
    }

    async function ensureToken() {
        // Ưu tiên token toolkit (main.js) đã bắt được — khỏi bắn thêm query /me
        if (window.GX_HOST && typeof window.GX_HOST.ensureToken === "function") {
            try {
                const hostToken = await window.GX_HOST.ensureToken();
                if (hostToken) { capturedToken = hostToken; return hostToken; }
            } catch (e) { /* rơi xuống cách tự bắt token */ }
        }
        const token = await triggerSilentMeQuery();
        if (token) { capturedToken = token; return token; }
        return null;
    }

    /*************************************************
     * 2. Helpers
     *************************************************/
    function formatVietnamDateTime(utc) {
        if (!utc) return "";
        const d = new Date(utc);
        if (isNaN(d.getTime())) return "";
        return new Intl.DateTimeFormat("en-GB", {
            timeZone: "Asia/Ho_Chi_Minh", year: "numeric", month: "2-digit", day: "2-digit",
            hour: "2-digit", minute: "2-digit", second: "2-digit", hour12: false
        }).format(d).replace(/,/g, "");
    }

    function checkLicenses(user) {
        const ext6 = user.onPremisesExtensionAttributes?.extensionAttribute6 || "";
        const tags = ext6.split(",").map(x => x.trim().toLowerCase());
        const hasStandard = tags.includes("e1htlnominative") || tags.includes("e1htlgeneric");
        const hasAdvance = tags.includes("e3htlnominative");
        return {
            hasAnyO365: (hasStandard || hasAdvance) ? "x" : "",
            isStandard: hasStandard ? "x" : "",
            isAdvance: hasAdvance ? "x" : ""
        };
    }

    function isDeprovisionedAccount(user) {
        const dn = (user.onPremisesDistinguishedName || "").toLowerCase();
        return dn.includes("deprovisioned by ars") || dn.includes("ou=_deprovisionedaccounts");
    }

    function hasValidImAddresses(user) {
        return Array.isArray(user.imAddresses) && user.imAddresses.length > 0;
    }

    function getDepartment(user) {
        const raw = user[DEPT_EXT];
        if (Array.isArray(raw)) {
            const joined = raw.filter(Boolean).map(x => String(x).trim()).filter(Boolean).join(", ");
            return joined || "(Chưa có bộ phận)";
        }
        const s = (raw || "").toString().trim();
        return s || "(Chưa có bộ phận)";
    }

    function calculateStatistics(users) {
        let countMail = 0, countStandard = 0, countAdvance = 0, countAnyO365 = 0;
        for (const u of users) {
            const hasMail = (u.mail || "").trim() && !(u.mail || "").toLowerCase().includes("accor.onmicrosoft.com");
            const lic = checkLicenses(u);
            if (hasMail) countMail++;
            if (lic.isStandard === "x") countStandard++;
            if (lic.isAdvance === "x") countAdvance++;
            if (lic.hasAnyO365 === "x") countAnyO365++;
        }
        return { total: users.length, hasMail: countMail, noMail: users.length - countMail,
                 isStandard: countStandard, isAdvance: countAdvance, hasAnyO365: countAnyO365 };
    }

    async function fetchAllPages(initialUrl, token, onProgress) {
        let all = [], url = initialUrl;
        while (url) {
            const response = await fetch(url, {
                headers: { "Authorization": `Bearer ${token}`, "ConsistencyLevel": "eventual" }
            });
            const data = await response.json();
            if (!response.ok || data.error) throw new Error(data.error ? data.error.message : "Graph API request failed");
            if (Array.isArray(data.value)) all.push(...data.value);
            if (onProgress) onProgress(all.length);
            url = data["@odata.nextLink"] || null;
        }
        return all;
    }

    /*************************************************
     * 3. Extraction pipeline
     *************************************************/
    async function extractUsers(exportType, onProgress) {
        const token = await ensureToken();
        if (!token) throw new Error("Chưa đăng nhập! Hãy đăng nhập tài khoản trên Graph Explorer trước.");

        const filter = exportType === "ars"
            ? `onPremisesExtensionAttributes/extensionAttribute3 eq 'HB4V5' and accountEnabled eq true`
            : `onPremisesExtensionAttributes/extensionAttribute3 eq 'HB4V5' and accountEnabled eq false`;

        const select = exportType === "deprovision"
            ? `displayName,userPrincipalName,mail,jobTitle,${DEPT_EXT},imAddresses,createdDateTime,signInSessionsValidFromDateTime,onPremisesExtensionAttributes,onPremisesDistinguishedName`
            : `displayName,userPrincipalName,mail,jobTitle,${DEPT_EXT},imAddresses,createdDateTime,onPremisesExtensionAttributes,onPremisesDistinguishedName`;

        const url = `https://graph.microsoft.com/v1.0/users?$filter=${encodeURIComponent(filter)}&$count=true&$select=${encodeURIComponent(select)}`;

        let all = await fetchAllPages(url, token, onProgress);

        if (exportType === "ars") {
            all = all.filter(u => hasValidImAddresses(u) && !isDeprovisionedAccount(u));
            all.sort((a, b) => {
                const da = a.createdDateTime ? new Date(a.createdDateTime).getTime() : Infinity;
                const db = b.createdDateTime ? new Date(b.createdDateTime).getTime() : Infinity;
                return da - db;
            });
        } else {
            all = all.filter(u => isDeprovisionedAccount(u));
            all.sort((a, b) => {
                const ta = a.signInSessionsValidFromDateTime ? new Date(a.signInSessionsValidFromDateTime).getTime() : Infinity;
                const tb = b.signInSessionsValidFromDateTime ? new Date(b.signInSessionsValidFromDateTime).getTime() : Infinity;
                if (ta === tb) {
                    const ca = a.createdDateTime ? new Date(a.createdDateTime).getTime() : Infinity;
                    const cb = b.createdDateTime ? new Date(b.createdDateTime).getTime() : Infinity;
                    return ca - cb;
                }
                return ta - tb;
            });
        }
        return all;
    }

    function emptyDataset() {
        return { headers: [], rows: [], stats: { total: 0, hasMail: 0, noMail: 0, isStandard: 0, isAdvance: 0, hasAnyO365: 0 } };
    }

    function buildDataset(users, exportType) {
        const headers = [
            "Display Name", "User Principal Name", "Mail",
            "Job Title", "Bộ phận (Business Category)",
            "Created DateTime (VN)",
            "Có License o365", "O365 Standard", "O365 Advance"
        ];
        if (exportType === "deprovision") headers.push("Ngày Deprovision (VN)");

        const rows = users.map(u => {
            const { hasAnyO365, isStandard, isAdvance } = checkLicenses(u);
            const row = {
                "Display Name": u.displayName || "",
                "User Principal Name": u.userPrincipalName || "",
                "Mail": u.mail || "",
                "Job Title": u.jobTitle || "",
                "Bộ phận (Business Category)": getDepartment(u),
                "Created DateTime (VN)": formatVietnamDateTime(u.createdDateTime),
                "Có License o365": hasAnyO365,
                "O365 Standard": isStandard,
                "O365 Advance": isAdvance
            };
            if (exportType === "deprovision") {
                row["Ngày Deprovision (VN)"] = formatVietnamDateTime(u.signInSessionsValidFromDateTime);
            }
            return row;
        });

        return { headers, rows, stats: calculateStatistics(users) };
    }

    /*************************************************
     * 4. Viewer window opener
     *************************************************/
    function writeLoadingPage(win) {
        try {
            win.document.open();
            win.document.write('<!DOCTYPE html><html><head><meta charset="utf-8"><title>Đang tải…</title></head><body style="margin:0;background:#1b1b1f;color:rgba(235,235,245,.6);font-family:Inter,-apple-system,BlinkMacSystemFont,\'Segoe UI\',Roboto,sans-serif;display:flex;align-items:center;justify-content:center;height:100vh;font-size:14px;letter-spacing:.01em;">Đang tải dữ liệu từ Graph Explorer…</body></html>');
            win.document.close();
        } catch (e) { console.error(e); }
    }

    function writeViewerToWindow(win, payload) {
        const html = buildViewerHtml(payload);
        win.document.open();
        win.document.write(html);
        win.document.close();
    }

    function escapeHtml(s) {
        return String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
    }

    /*************************************************
     * 5. Viewer HTML
     *************************************************/
    function buildViewerHtml(payload) {
        const json = JSON.stringify(payload).replace(/</g, "\\u003c");
        return [
            "<!DOCTYPE html>",
            "<html lang=\"vi\">",
            "<head>",
            "<meta charset=\"utf-8\">",
            "<meta name=\"viewport\" content=\"width=device-width, initial-scale=1\">",
            "<title>ARS &amp; Deprovision — Data Viewer</title>",
            '<script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js" async onerror="window.__XLSX_FAILED=true"><\/script>',
            "<style>",
            VIEWER_CSS,
            "</style>",
            '<script>try{if(localStorage.getItem("ars-viewer-theme")!=="light")document.documentElement.classList.add("dark")}catch(e){document.documentElement.classList.add("dark")}<\/script>',
            "</head>",
            "<body>",
            "<header class=\"VPNav\">",
            "  <div class=\"VPNavBar\">",
            "    <a class=\"VPNavBar-title\" href=\"#top\">",
            "      <span class=\"VPLogo\" aria-hidden=\"true\"><svg viewBox=\"0 0 24 24\" fill=\"none\" stroke=\"currentColor\" stroke-width=\"2.2\" stroke-linecap=\"round\" stroke-linejoin=\"round\"><path d=\"M4 4.5l8 15 8-15\"/></svg></span>",
            "      <span class=\"VPNavBar-title-text\">ARS <span class=\"VPNavBar-amp\">&amp;</span> Deprovision</span>",
            "      <span class=\"VPBadge\">viewer</span>",
            "    </a>",
            "    <nav class=\"VPNavBar-links\" aria-label=\"Điều hướng\">",
            "      <a class=\"VPNavBar-link\" href=\"#overview\">Tổng quan</a>",
            "      <a class=\"VPNavBar-link active\" href=\"#data\">Dữ liệu</a>",
            "    </nav>",
            "    <div class=\"VPNavBar-actions\">",
            "      <button id=\"btn-layout\" class=\"VPNavIconBtn\" type=\"button\" aria-pressed=\"false\"",
            "        title=\"Thanh bên: ngang / dọc (Ctrl+B)\" aria-label=\"Đổi bố cục thanh bên\">",
            "        <svg class=\"ico-top\" viewBox=\"0 0 24 24\" fill=\"none\" stroke=\"currentColor\" stroke-width=\"2\"",
            "          stroke-linecap=\"round\" stroke-linejoin=\"round\" aria-hidden=\"true\"><rect x=\"3\" y=\"4\" width=\"18\" height=\"16\" rx=\"2\"/><path d=\"M3 9h18\"/></svg>",
            "        <svg class=\"ico-side\" viewBox=\"0 0 24 24\" fill=\"none\" stroke=\"currentColor\" stroke-width=\"2\"",
            "          stroke-linecap=\"round\" stroke-linejoin=\"round\" aria-hidden=\"true\"><rect x=\"3\" y=\"4\" width=\"18\" height=\"16\" rx=\"2\"/><path d=\"M9 4v16\"/></svg>",
            "      </button>",
            "      <button id=\"theme-toggle\" class=\"VPSwitch\" type=\"button\" role=\"switch\" aria-checked=\"false\" aria-label=\"Chuyển giao diện sáng / tối\">",
            "        <span class=\"VPSwitch-check\">",
            "          <span class=\"VPSwitch-icon VPSwitch-icon--sun\"><svg viewBox=\"0 0 24 24\" fill=\"none\" stroke=\"currentColor\" stroke-width=\"2\" stroke-linecap=\"round\"><circle cx=\"12\" cy=\"12\" r=\"4\"/><path d=\"M12 2v2M12 20v2M2 12h2M20 12h2M4.9 4.9l1.4 1.4M17.7 17.7l1.4 1.4M19.1 4.9l-1.4 1.4M6.3 17.7l-1.4 1.4\"/></svg></span>",
            "          <span class=\"VPSwitch-icon VPSwitch-icon--moon\"><svg viewBox=\"0 0 24 24\" fill=\"none\" stroke=\"currentColor\" stroke-width=\"2\" stroke-linejoin=\"round\"><path d=\"M21 12.8A9 9 0 1111.2 3a7 7 0 009.8 9.8z\"/></svg></span>",
            "        </span>",
            "      </button>",
            "      <button id=\"btn-export\" class=\"VPButton VPButton-brand\" type=\"button\">Xuất Excel</button>",
            "    </div>",
            "  </div>",
            "</header>",
            "<div class=\"VPLayout\" id=\"top\">",
            "  <aside class=\"VPSidebar\">",
            "    <nav class=\"VPSidebar-nav\" aria-label=\"Bộ dữ liệu và bộ lọc\">",
            "      <div class=\"VPSidebar-group\">",
            "        <p class=\"VPSidebar-group-title\">Bộ dữ liệu</p>",
            "        <div class=\"VPSidebar-items\" id=\"tabs\" role=\"tablist\" aria-label=\"Datasets\"></div>",
            "      </div>",
            "      <div class=\"VPSidebar-group\">",
            "        <div class=\"VPFilters\" id=\"filters\"></div>",
            "      </div>",
            "    </nav>",
            "  </aside>",
            "  <main class=\"VPContent\">",
            "    <div class=\"VPPage\">",
            "      <section id=\"overview\">",
            "        <h1 class=\"VPPage-title\">Danh sách tài khoản</h1>",
            "        <p class=\"VPPage-lead\">Dữ liệu Active User &amp; Deprovision User lấy trực tiếp từ Microsoft Graph Explorer, kèm tìm kiếm, bộ lọc, sắp xếp và xuất Excel 3 sheet.</p>",
            "        <div class=\"VPStats\" id=\"stats\">",
            "          <div class=\"VPStat\"><span class=\"VPStat-label\">Tổng tài khoản</span><span class=\"VPStat-value\" id=\"stat-total\">0</span></div>",
            "          <div class=\"VPStat\"><span class=\"VPStat-label\">Đang hiển thị</span><span class=\"VPStat-value\" id=\"stat-matching\">0</span></div>",
            "          <div class=\"VPStat\"><span class=\"VPStat-label\">Có Mail</span><span class=\"VPStat-value\" id=\"stat-mail\">0</span></div>",
            "          <div class=\"VPStat\"><span class=\"VPStat-label\">Standard / Advance</span><span class=\"VPStat-value\" id=\"stat-lic\">0 / 0</span></div>",
            "          <div class=\"VPStat\"><span class=\"VPStat-label\">Ngày xuất</span><span class=\"VPStat-value VPStat-value--sm\" id=\"stat-time\">—</span></div>",
            "        </div>",
            "      </section>",
            "      <section id=\"data\">",
            "        <h2 class=\"VPPage-h2\">Tra cứu</h2>",
            "        <div class=\"VPSearch\">",
            "          <span class=\"VPSearch-icon\" aria-hidden=\"true\"><svg viewBox=\"0 0 24 24\" fill=\"none\" stroke=\"currentColor\" stroke-width=\"2\" stroke-linecap=\"round\"><circle cx=\"11\" cy=\"11\" r=\"7\"/><path d=\"M20 20l-3.6-3.6\"/></svg></span>",
            "          <label for=\"search\" class=\"sr-only\">Tìm kiếm tất cả các cột</label>",
            "          <input id=\"search\" type=\"search\" placeholder=\"Tìm kiếm tên, UPN, mail, bộ phận…\" autocomplete=\"off\" spellcheck=\"false\">",
            "          <kbd class=\"VPSearch-kbd\">Ctrl K</kbd>",
            "        </div>",
            "        <section id=\"empty-state\" class=\"VPEmpty\" hidden>",
            "          <div class=\"VPCustomBlock VPCustomBlock--warning\">",
            "            <p class=\"VPCustomBlock-title\">Chưa có dữ liệu nhân viên</p>",
            "            <p class=\"VPCustomBlock-body\">Bấm mũi tên ▼ cạnh nút quét SharePoint rồi chọn Xuất ARS.</p>",
            "          </div>",
            "        </section>",
            "        <section id=\"table-section\" class=\"VPTableCard\" hidden>",
            "          <div class=\"VPTableBar\">",
            "            <button id=\"btn-columns\" class=\"VPButton VPButton-alt\" type=\"button\"",
            "              aria-haspopup=\"true\" aria-expanded=\"false\" title=\"Ẩn / hiện cột của bảng\">Cột</button>",
            "          </div>",
            "          <div class=\"VPTableScroll\">",
            "            <table id=\"data-table\"><thead id=\"thead\"></thead><tbody id=\"tbody\"></tbody></table>",
            "          </div>",
            "        </section>",
            "      </section>",
            "    </div>",
            "  </main>",
            "</div>",
            "            <div id=\"cols-menu\" class=\"VPColsMenu\" role=\"menu\" aria-label=\"Ẩn/hiện cột\"></div>",
            "<div id=\"toast\" class=\"VPToast\" role=\"status\" aria-live=\"polite\" hidden></div>",
            '<script id="payload" type="application/json">' + json + '<\/script>',
            "<script>",
            VIEWER_JS,
            '<\/script>',
            "</body>",
            "</html>",
        ].join('\n');
    }

    /*************************************************
     * 6. Combined export handler
     *************************************************/
    async function handleExportAll(setText, win) {
        setText("⏳ Đang kiểm tra token…");
        const token = await ensureToken();
        if (!token) throw new Error("Chưa đăng nhập! Hãy đăng nhập tài khoản trên Graph Explorer trước.");

        const errors = [];
        let arsDs = null, deproDs = null;

        try {
            setText("⏳ Đang tải Active User…");
            const ars = await extractUsers("ars", n => setText(`⏳ ARS: ${n} users…`));
            arsDs = buildDataset(ars, "ars");
        } catch (e) {
            console.error("ARS export failed:", e);
            errors.push({ type: "ars", message: e.message || String(e) });
        }

        try {
            setText("⏳ Đang tải Deprovision User…");
            const depro = await extractUsers("deprovision", n => setText(`⏳ Deprovision: ${n} users…`));
            deproDs = buildDataset(depro, "deprovision");
        } catch (e) {
            console.error("Deprovision export failed:", e);
            errors.push({ type: "deprovision", message: e.message || String(e) });
        }

        if (!arsDs && !deproDs) {
            throw new Error(errors.map(e => e.message).join(" | ") || "Không tải được dữ liệu.");
        }

        setText("⏳ Đang mở viewer…");
        const payload = {
            exportType: "combined",
            datasets: {
                ars: arsDs || emptyDataset(),
                deprovision: deproDs || emptyDataset()
            },
            errors,
            extractedAt: Date.now()
        };
        writeViewerToWindow(win, payload);
        return {
            arsCount: arsDs ? arsDs.rows.length : 0,
            deproCount: deproDs ? deproDs.rows.length : 0
        };
    }


    /*************************************************
     * 7. Viewer CSS (dark mode mặc định)
     *************************************************/
    const VIEWER_CSS = [
        ":root{",
        "  --vp-font-family-base:\"Inter var\",\"Inter\",-apple-system,BlinkMacSystemFont,\"Segoe UI\",Roboto,\"Helvetica Neue\",Arial,\"Noto Sans\",sans-serif;",
        "  --vp-font-family-mono:ui-monospace,SFMono-Regular,Menlo,Monaco,Consolas,\"Liberation Mono\",\"Courier New\",monospace;",
        "  --vp-nav-height:64px;",
        "  --vp-sidebar-width:272px;",
        "  --vp-layout-max-width:1440px;",
        "  --vp-c-white:#ffffff;",
        "  --vp-c-bg:#ffffff;",
        "  --vp-c-bg-alt:#f6f6f7;",
        "  --vp-c-bg-soft:#f6f6f7;",
        "  --vp-c-bg-elv:#ffffff;",
        "  --vp-c-text-1:#213547;",
        "  --vp-c-text-2:rgba(60,60,67,.78);",
        "  --vp-c-text-3:rgba(60,60,67,.56);",
        "  --vp-c-divider:#e2e2e3;",
        "  --vp-c-border:#c2c2c4;",
        "  --vp-c-gutter:#e2e2e3;",
        "  --vp-c-brand-1:#3451b2;",
        "  --vp-c-brand-2:#3a5ccc;",
        "  --vp-c-brand-3:#5672cd;",
        "  --vp-c-brand-soft:rgba(100,126,234,.14);",
        "  --vp-c-danger-1:#d5393e;",
        "  --vp-c-danger-soft:rgba(244,63,94,.14);",
        "  --vp-c-warning-1:#a15c00;",
        "  --vp-c-warning-soft:rgba(234,179,8,.14);",
        "  --vp-button-brand-bg:#3451b2;",
        "  --vp-button-brand-hover-bg:#3a5ccc;",
        "  --vp-button-brand-text:#ffffff;",
        "  --vp-shadow-1:0 1px 2px rgba(0,0,0,.04),0 1px 2px rgba(0,0,0,.06);",
        "  --vp-shadow-2:0 3px 12px rgba(0,0,0,.07),0 1px 4px rgba(0,0,0,.07);",
        "  --vp-shadow-3:0 12px 32px rgba(0,0,0,.1),0 2px 6px rgba(0,0,0,.08);",
        "  --vp-nav-bg:rgba(255,255,255,.82);",
        "}",
        "html.dark{",
        "  --vp-c-bg:#1b1b1f;",
        "  --vp-c-bg-alt:#161618;",
        "  --vp-c-bg-soft:#202127;",
        "  --vp-c-bg-elv:#202127;",
        "  --vp-c-text-1:rgba(255,255,245,.86);",
        "  --vp-c-text-2:rgba(235,235,245,.6);",
        "  --vp-c-text-3:rgba(235,235,245,.52);",
        "  --vp-c-divider:#2e2e32;",
        "  --vp-c-border:#3c3f44;",
        "  --vp-c-gutter:#000000;",
        "  --vp-c-brand-1:#a8b1ff;",
        "  --vp-c-brand-2:#5c73e7;",
        "  --vp-c-brand-3:#3e63dd;",
        "  --vp-c-brand-soft:rgba(100,126,234,.16);",
        "  --vp-c-danger-1:#f66f7e;",
        "  --vp-c-danger-soft:rgba(244,63,94,.16);",
        "  --vp-c-warning-1:#e2b340;",
        "  --vp-c-warning-soft:rgba(234,179,8,.16);",
        "  --vp-button-brand-bg:#3e63dd;",
        "  --vp-button-brand-hover-bg:#5c73e7;",
        "  --vp-button-brand-text:#ffffff;",
        "  --vp-shadow-2:0 3px 12px rgba(0,0,0,.4),0 1px 4px rgba(0,0,0,.3);",
        "  --vp-shadow-3:0 12px 32px rgba(0,0,0,.5),0 2px 6px rgba(0,0,0,.4);",
        "  --vp-nav-bg:rgba(27,27,31,.82);",
        "  color-scheme:dark;",
        "}",
        "*{box-sizing:border-box}",
        "html,body{margin:0;padding:0}",
        "html{scroll-behavior:smooth;scroll-padding-top:calc(var(--vp-nav-height) + 16px)}",
        "body{font-family:var(--vp-font-family-base);font-size:15px;line-height:1.6;color:var(--vp-c-text-1);background:var(--vp-c-bg);-webkit-font-smoothing:antialiased;-moz-osx-font-smoothing:grayscale}",
        "a{color:var(--vp-c-brand-1);text-decoration:none}",
        "a:hover{color:var(--vp-c-brand-2)}",
        ".sr-only{position:absolute;width:1px;height:1px;padding:0;margin:-1px;overflow:hidden;clip:rect(0 0 0 0);white-space:nowrap;border:0}",
        "",
        "/* ---------- nav bar ---------- */",
        ".VPNav{position:sticky;top:0;z-index:30;height:var(--vp-nav-height);background:var(--vp-nav-bg);backdrop-filter:saturate(180%) blur(12px);-webkit-backdrop-filter:saturate(180%) blur(12px);border-bottom:1px solid var(--vp-c-divider)}",
        ".VPNavBar{max-width:var(--vp-layout-max-width);height:100%;margin:0 auto;padding:0 32px;display:flex;align-items:center;gap:16px}",
        ".VPNavBar-title{display:flex;align-items:center;gap:10px;font-size:15px;font-weight:600;color:var(--vp-c-text-1);letter-spacing:-.01em}",
        ".VPNavBar-title:hover{color:var(--vp-c-text-1)}",
        ".VPLogo{display:inline-flex;align-items:center;justify-content:center;width:26px;height:26px;border-radius:7px;background:var(--vp-c-brand-soft);color:var(--vp-c-brand-1)}",
        ".VPLogo svg{width:16px;height:16px;display:block}",
        ".VPNavBar-amp{color:var(--vp-c-brand-1);font-weight:500;padding:0 1px}",
        ".VPBadge{display:inline-flex;align-items:center;height:20px;padding:0 8px;border-radius:10px;font-size:11px;font-weight:600;letter-spacing:.02em;background:var(--vp-c-brand-soft);color:var(--vp-c-brand-1)}",
        ".VPNavBar-links{display:flex;align-items:center;gap:4px;margin-left:12px}",
        ".VPNavBar-link{padding:6px 10px;border-radius:8px;font-size:14px;font-weight:500;color:var(--vp-c-text-2);transition:color .2s,background-color .2s}",
        ".VPNavBar-link:hover{color:var(--vp-c-text-1);background:var(--vp-c-bg-soft)}",
        ".VPNavBar-link.active{color:var(--vp-c-text-1)}",
        ".VPNavBar-actions{margin-left:auto;display:flex;align-items:center;gap:12px}",
        "",
        "/* ---------- buttons ---------- */",
        ".VPButton{display:inline-flex;align-items:center;justify-content:center;height:38px;padding:0 20px;border-radius:20px;border:1px solid transparent;font-family:inherit;font-size:14px;font-weight:600;line-height:1;cursor:pointer;white-space:nowrap;transition:background-color .2s,border-color .2s,color .2s,opacity .2s}",
        ".VPButton:disabled{opacity:.55;cursor:default}",
        ".VPButton-brand{background:var(--vp-button-brand-bg);border-color:var(--vp-button-brand-bg);color:var(--vp-button-brand-text);box-shadow:var(--vp-shadow-1)}",
        ".VPButton-brand:hover:not(:disabled){background:var(--vp-button-brand-hover-bg);border-color:var(--vp-button-brand-hover-bg)}",
        ".VPButton-alt{background:var(--vp-c-bg-alt);border-color:var(--vp-c-divider);color:var(--vp-c-text-1)}",
        ".VPButton-alt:hover:not(:disabled){border-color:var(--vp-c-border);background:var(--vp-c-bg-soft)}",
        "",
        "/* ---------- appearance switch ---------- */",
        ".VPSwitch{position:relative;width:40px;height:22px;padding:0;border:1px solid var(--vp-c-divider);border-radius:11px;background:var(--vp-c-bg-alt);cursor:pointer;transition:border-color .25s,background-color .25s}",
        ".VPSwitch:hover{border-color:var(--vp-c-border)}",
        ".VPSwitch-check{position:absolute;top:1px;left:1px;width:18px;height:18px;border-radius:50%;background:#ffffff;box-shadow:0 1px 3px rgba(0,0,0,.25);display:flex;align-items:center;justify-content:center;transition:transform .25s cubic-bezier(.4,0,.2,1)}",
        "html.dark .VPSwitch-check{transform:translateX(18px)}",
        ".VPSwitch-icon{position:absolute;display:flex;align-items:center;justify-content:center;color:#4b4b52;transition:opacity .2s}",
        ".VPSwitch-icon svg{width:12px;height:12px;display:block}",
        ".VPSwitch-icon--moon{opacity:0}",
        "html.dark .VPSwitch-icon--sun{opacity:0}",
        "html.dark .VPSwitch-icon--moon{opacity:1}",
        "",
        "/* ---------- layout ---------- */",
        ".VPLayout{max-width:var(--vp-layout-max-width);margin:0 auto;display:flex;align-items:flex-start}",
        ".VPSidebar{position:sticky;top:var(--vp-nav-height);width:var(--vp-sidebar-width);flex:0 0 var(--vp-sidebar-width);height:calc(100vh - var(--vp-nav-height));overflow-y:auto;padding:32px 24px 48px 32px;border-right:1px solid var(--vp-c-divider)}",
        ".VPSidebar-nav{display:flex;flex-direction:column;gap:28px}",
        ".VPSidebar-group-head{display:flex;align-items:center;justify-content:space-between;gap:8px}",
        ".VPSidebar-group-title{margin:0 0 8px;padding:0 12px;font-size:12px;font-weight:700;letter-spacing:.02em;text-transform:uppercase;color:var(--vp-c-text-2)}",
        ".VPSidebar-group-head .VPSidebar-group-title{margin-bottom:0}",
        ".VPSidebar-reset{border:none;background:none;padding:0 12px 0 0;font-family:inherit;font-size:12px;font-weight:600;color:var(--vp-c-brand-1);cursor:pointer}",
        ".VPSidebar-reset:hover{color:var(--vp-c-brand-2);text-decoration:underline}",
        ".VPSidebar-items{display:flex;flex-direction:column;gap:2px;margin-top:8px}",
        ".VPSidebar-item{display:flex;align-items:center;justify-content:space-between;gap:8px;width:100%;padding:7px 12px;border:none;border-radius:8px;background:none;font-family:inherit;font-size:14px;font-weight:500;line-height:1.5;color:var(--vp-c-text-2);text-align:left;cursor:pointer;transition:color .2s,background-color .2s}",
        ".VPSidebar-item:hover{color:var(--vp-c-text-1);background:var(--vp-c-bg-soft)}",
        ".VPSidebar-item.active{color:var(--vp-c-brand-1);background:var(--vp-c-brand-soft);font-weight:600}",
        ".VPSidebar-item.errored{color:var(--vp-c-danger-1)}",
        ".VPSidebar-badge{flex:0 0 auto;min-width:22px;padding:1px 7px;border-radius:10px;background:var(--vp-c-bg-soft);color:var(--vp-c-text-3);font-size:11px;font-weight:600;font-variant-numeric:tabular-nums;text-align:center}",
        ".VPSidebar-item:hover .VPSidebar-badge{background:var(--vp-c-bg-alt);color:var(--vp-c-text-2)}",
        ".VPSidebar-item.active .VPSidebar-badge{background:var(--vp-c-bg-elv);color:var(--vp-c-brand-1)}",
        ".VPSidebar-item.errored .VPSidebar-badge{background:var(--vp-c-danger-soft);color:var(--vp-c-danger-1)}",
        ".VPSidebar-note{margin:8px 0 0;padding:0 12px;font-size:12.5px;line-height:1.6;color:var(--vp-c-text-2)}",
        ".VPFilters{display:flex;flex-direction:column;gap:14px;margin-top:10px;padding:0 4px}",
        ".VPFilter{display:flex;flex-direction:column;gap:5px}",
        ".VPFilter-label{padding:0 8px;font-size:12px;font-weight:500;color:var(--vp-c-text-2)}",
        ".VPFilter-control{width:100%;height:34px;padding:0 10px;font-family:inherit;font-size:13px;color:var(--vp-c-text-1);background:var(--vp-c-bg-alt);border:1px solid var(--vp-c-divider);border-radius:8px;outline:none;transition:border-color .2s,box-shadow .2s;appearance:none}",
        "select.VPFilter-control{background-image:linear-gradient(45deg,transparent 50%,var(--vp-c-text-3) 50%),linear-gradient(135deg,var(--vp-c-text-3) 50%,transparent 50%);background-position:calc(100% - 15px) 15px,calc(100% - 10px) 15px;background-size:5px 5px,5px 5px;background-repeat:no-repeat;padding-right:26px}",
        ".VPFilter-control:focus{border-color:var(--vp-c-brand-1);box-shadow:0 0 0 3px var(--vp-c-brand-soft)}",
        "",
        "/* ---------- content ---------- */",
        ".VPContent{flex:1 1 auto;min-width:0}",
        ".VPPage{max-width:none;padding:40px 48px 96px}",
        ".VPPage-title{margin:0 0 10px;font-size:32px;line-height:1.25;font-weight:600;letter-spacing:-.02em;color:var(--vp-c-text-1)}",
        ".VPPage-lead{margin:0 0 28px;max-width:44em;font-size:16px;line-height:1.7;color:var(--vp-c-text-2)}",
        ".VPPage-h2{margin:40px 0 16px;padding-top:24px;border-top:1px solid var(--vp-c-divider);font-size:20px;line-height:1.4;font-weight:600;letter-spacing:-.01em;color:var(--vp-c-text-1)}",
        ".VPStats{display:grid;grid-template-columns:repeat(auto-fit,minmax(168px,1fr));gap:12px}",
        ".VPStat{display:flex;flex-direction:column;justify-content:space-between;gap:10px;min-height:96px;padding:18px 20px;border-radius:12px;border:1px solid var(--vp-c-bg-soft);background:var(--vp-c-bg-soft)}",
        ".VPStat-label{font-size:12px;font-weight:600;letter-spacing:.02em;text-transform:uppercase;color:var(--vp-c-text-2)}",
        ".VPStat-value{font-size:26px;line-height:1.2;font-weight:600;font-variant-numeric:tabular-nums;letter-spacing:-.01em;color:var(--vp-c-text-1)}",
        ".VPStat-value--sm{font-size:14px;line-height:1.4;font-weight:500;color:var(--vp-c-text-2)}",
        "",
        "/* ---------- search ---------- */",
        ".VPSearch{position:relative;display:flex;align-items:center;margin:0 0 20px}",
        ".VPSearch-icon{position:absolute;left:14px;display:flex;color:var(--vp-c-text-3);pointer-events:none}",
        ".VPSearch-icon svg{width:15px;height:15px;display:block}",
        ".VPSearch input{width:100%;height:44px;padding:0 72px 0 40px;font-family:inherit;font-size:14px;color:var(--vp-c-text-1);background:var(--vp-c-bg-alt);border:1px solid var(--vp-c-divider);border-radius:10px;outline:none;transition:border-color .2s,box-shadow .2s}",
        ".VPSearch input::placeholder{color:var(--vp-c-text-3)}",
        ".VPSearch input:focus{border-color:var(--vp-c-brand-1);box-shadow:0 0 0 3px var(--vp-c-brand-soft)}",
        ".VPSearch-kbd{position:absolute;right:12px;display:inline-flex;align-items:center;height:22px;padding:0 7px;border:1px solid var(--vp-c-divider);border-radius:6px;background:var(--vp-c-bg-elv);font-family:var(--vp-font-family-mono);font-size:11px;color:var(--vp-c-text-3);pointer-events:none}",
        "",
        "/* ---------- table ---------- */",
        ".VPTableCard{border:1px solid var(--vp-c-divider);border-radius:12px;background:var(--vp-c-bg);overflow:hidden;box-shadow:var(--vp-shadow-1)}",
        ".VPTableScroll{overflow:auto;max-height:calc(100vh - 300px);min-height:240px}",
        "table{width:100%;border-collapse:collapse;font-size:14px}",
        "thead th{position:sticky;top:0;z-index:2;padding:10px 14px;background:var(--vp-c-bg-soft);border-bottom:1px solid var(--vp-c-divider);text-align:left;font-size:12px;font-weight:600;letter-spacing:.01em;color:var(--vp-c-text-2);white-space:normal;min-width:112px;max-width:220px;line-height:1.4;cursor:pointer;user-select:none;transition:color .2s,background-color .2s}",
        "thead th:hover{color:var(--vp-c-text-1);background:var(--vp-c-bg-alt)}",
        "thead th[aria-sort]{color:var(--vp-c-brand-1)}",
        "thead th .sort-indicator{margin-left:6px;font-size:9px;color:var(--vp-c-brand-1)}",
        "thead th .sort-hint{margin-left:6px;font-size:10px;color:var(--vp-c-text-3);opacity:.6;transition:opacity .2s}",
        "thead th:hover .sort-hint{opacity:1;color:var(--vp-c-text-2)}",
        "tbody td{padding:10px 14px;border-bottom:1px solid var(--vp-c-divider);white-space:nowrap;vertical-align:top;color:var(--vp-c-text-1)}",
        "tbody tr{transition:background-color .15s}",
        "tbody tr:hover{background:var(--vp-c-bg-soft)}",
        "tbody tr:last-child td{border-bottom:none}",
        "td.is-empty{color:var(--vp-c-text-3)}",
        ".no-matches{padding:48px 20px;text-align:center;font-size:14px;color:var(--vp-c-text-2)}",
        "",
        "/* ---------- custom blocks ---------- */",
        ".VPEmpty{margin-top:4px}",
        ".VPCustomBlock{padding:16px 20px;border-radius:8px;border:1px solid transparent;background:var(--vp-c-bg-soft)}",
        ".VPCustomBlock--warning{border-color:var(--vp-c-warning-1);background:var(--vp-c-warning-soft)}",
        ".VPCustomBlock-title{margin:0 0 4px;font-size:15px;font-weight:600;color:var(--vp-c-text-1)}",
        ".VPCustomBlock-body{margin:0;font-size:14px;line-height:1.6;color:var(--vp-c-text-2)}",
        ".VPFooter{margin-top:56px;padding-top:24px;border-top:1px solid var(--vp-c-divider)}",
        ".VPFooter-line{margin:0;font-size:13px;color:var(--vp-c-text-2)}",
        ".VPFooter-muted{margin-top:4px;color:var(--vp-c-text-3)}",
        "",
        "/* ---------- scrollbars ---------- */",
        ".VPTableScroll,.VPSidebar{scrollbar-width:thin;scrollbar-color:var(--vp-c-border) transparent}",
        ".VPTableScroll::-webkit-scrollbar,.VPSidebar::-webkit-scrollbar{width:8px;height:8px}",
        ".VPTableScroll::-webkit-scrollbar-track,.VPSidebar::-webkit-scrollbar-track{background:transparent}",
        ".VPTableScroll::-webkit-scrollbar-thumb,.VPSidebar::-webkit-scrollbar-thumb{background:var(--vp-c-divider);border-radius:8px}",
        ".VPTableScroll::-webkit-scrollbar-thumb:hover,.VPSidebar::-webkit-scrollbar-thumb:hover{background:var(--vp-c-border)}",
        "",
        "/* ---------- toast ---------- */",
        ".VPToast{position:fixed;left:50%;bottom:24px;transform:translateX(-50%);z-index:60;padding:10px 18px;border-radius:10px;border:1px solid var(--vp-c-divider);background:var(--vp-c-bg-elv);color:var(--vp-c-text-1);font-size:13px;font-weight:500;box-shadow:var(--vp-shadow-3)}",
        "",
        "        /* ---------- layout: sidebar ngang trên (mặc định) / dọc ---------- */",
        "        .VPLayout{flex-direction:column;align-items:stretch}",
        "        .VPSidebar{position:static;width:auto;flex:0 0 auto;height:auto;border-right:none;border-bottom:1px solid var(--vp-c-divider);padding:14px 32px;overflow:visible}",
        "        .VPSidebar-nav{flex-direction:row;flex-wrap:wrap;align-items:flex-start;gap:28px}",
        "        .VPSidebar-items{flex-direction:row;flex-wrap:wrap;margin-top:0}",
        "        .VPSidebar-item{width:auto}",
        "        .VPFilters{flex-direction:row;flex-wrap:wrap;gap:14px;margin-top:0}",
        "        .VPFilter{flex:0 1 200px;min-width:160px}",
        "        .VPPage{padding-top:24px}",
        "        .VPTableScroll{max-height:calc(100vh - 250px)}",
        "        html.layout-side .VPLayout{flex-direction:row;align-items:flex-start}",
        "        html.layout-side .VPSidebar{position:sticky;top:var(--vp-nav-height);width:var(--vp-sidebar-width);flex:0 0 var(--vp-sidebar-width);height:calc(100vh - var(--vp-nav-height));overflow-y:auto;padding:32px 24px 48px 32px;border-right:1px solid var(--vp-c-divider);border-bottom:none}",
        "        html.layout-side .VPSidebar-nav{flex-direction:column;align-items:stretch;gap:28px}",
        "        html.layout-side .VPSidebar-items{flex-direction:column;margin-top:8px}",
        "        html.layout-side .VPSidebar-item{width:100%}",
        "        html.layout-side .VPFilters{flex-direction:column;gap:14px}",
        "        html.layout-side .VPFilter{flex:1 1 auto}",
        "        html.layout-side .VPPage{padding-top:40px}",
        "        html.layout-side .VPTableScroll{max-height:calc(100vh - 300px)}",
        "        /* ---------- nút đổi layout + popover cột ---------- */",
        "        .VPNavIconBtn{width:32px;height:32px;display:inline-flex;align-items:center;justify-content:center;border:1px solid var(--vp-c-divider);border-radius:8px;background:transparent;color:var(--vp-c-text-2);cursor:pointer;transition:color .2s,border-color .2s,background-color .2s}",
        "        .VPNavIconBtn:hover{color:var(--vp-c-text-1);border-color:var(--vp-c-border);background:var(--vp-c-bg-alt)}",
        "        .VPNavIconBtn svg{width:16px;height:16px}",
        "        .VPNavIconBtn .ico-side{display:none}",
        "        html.layout-side .VPNavIconBtn .ico-top{display:none}",
        "        html.layout-side .VPNavIconBtn .ico-side{display:block}",
        "        .VPTableBar{display:flex;justify-content:flex-end;align-items:center;gap:8px;padding:8px 12px;border-bottom:1px solid var(--vp-c-divider)}",
        "        .VPTableBar .VPButton{height:30px;padding:0 12px;border-radius:8px;font-size:13px}",
        "        .VPColsMenu{position:fixed;z-index:60;min-width:250px;max-height:60vh;overflow:auto;padding:6px;border:1px solid var(--vp-c-divider);border-radius:10px;background:var(--vp-c-bg-elv);box-shadow:var(--vp-shadow-3);display:none}",
        "        .VPColsMenu.show{display:block}",
        "        .VPColsItem{display:flex;align-items:center;gap:8px;padding:6px 8px;border-radius:6px;font-size:13px;color:var(--vp-c-text-1);cursor:pointer}",
        "        .VPColsItem:hover{background:var(--vp-c-bg-soft)}",
        "        .VPColsItem input{accent-color:var(--vp-c-brand-1);margin:0}",
        "        .VPColsFoot{display:flex;gap:6px;margin-top:4px;padding-top:6px;border-top:1px solid var(--vp-c-divider)}",
        "        .VPColsAction{flex:1;padding:6px 8px;border:none;border-radius:6px;background:none;font-family:inherit;font-size:12px;font-weight:600;color:var(--vp-c-brand-1);cursor:pointer}",
        "        .VPColsAction:hover{background:var(--vp-c-brand-soft)}",
        "        .is-col-hidden{display:none!important}",
        "        table.is-fit{table-layout:fixed;width:100%}",
        "        table.is-fit th,table.is-fit td{max-width:none;overflow:hidden;text-overflow:ellipsis}",
        "        @media(max-width:960px){",
        "          html.layout-side .VPLayout{flex-direction:column;align-items:stretch}",
        "          html.layout-side .VPSidebar{position:static;width:auto;flex:0 0 auto;height:auto;border-right:none;border-bottom:1px solid var(--vp-c-divider);padding:20px 20px 16px;overflow:visible}",
        "          html.layout-side .VPSidebar-nav{flex-direction:row;flex-wrap:wrap;gap:18px}",
        "          html.layout-side .VPSidebar-items{flex-direction:row;margin-top:0}",
        "          html.layout-side .VPSidebar-item{width:auto}",
        "          html.layout-side .VPFilters{flex-direction:row}",
        "          .VPNavIconBtn{display:none}",
        "        }",
        "@media(max-width:960px){",
        "  .VPNavBar{padding:0 20px}",
        "  .VPNavBar-links{display:none}",
        "  .VPSidebar{position:static;width:auto;flex:1 1 auto;height:auto;border-right:none;border-bottom:1px solid var(--vp-c-divider);padding:20px 20px 16px;overflow:visible}",
        "  .VPSidebar-nav{gap:18px}",
        "  .VPSidebar-items{flex-direction:row;flex-wrap:wrap}",
        "  .VPSidebar-item{width:auto}",
        "  .VPSidebar-group--note{display:none}",
        "  .VPFilters{flex-direction:row;flex-wrap:wrap;padding:0}",
        "  .VPFilter{flex:1 1 160px}",
        "  .VPLayout{flex-direction:column;align-items:stretch}",
        "  .VPPage{max-width:none;padding:28px 20px 72px}",
        "  .VPPage-title{font-size:26px}",
        "  .VPTableScroll{max-height:calc(100vh - 380px)}",
        "}",
        "@media(max-width:640px){",
        "  .VPNavBar-title-text{font-size:14px}",
        "  .VPBadge{display:none}",
        "  .VPStats{grid-template-columns:repeat(auto-fit,minmax(140px,1fr))}",
        "  .VPStat{padding:14px 16px}",
        "  .VPStat-value{font-size:22px}",
        "  .VPSearch-kbd{display:none}",
        "  .VPSearch input{padding-right:16px}",
        "}"
    ].join('\n');

    /*************************************************
     * 9. Viewer JS (per-tab, Excel 2 sheet, no pagination, no banner)
     *************************************************/
    const VIEWER_JS = [
        "(function () {",
        "  \"use strict\";",
        "  var PAYLOAD = JSON.parse(document.getElementById(\"payload\").textContent);",
        "  var MAX_SELECT = 60;",
        "  var THEME_KEY = \"ars-viewer-theme\";",
        "  var tabStates = {};",
        "  var activeTab = \"ars\";",
        "  var state = null;",
        "  var view = [];",
        "  var els = {};",
        "  var searchTimer = null;",
        "",
        "  document.addEventListener(\"DOMContentLoaded\", init);",
        "",
        "  function createTabState(key, dataset, error) {",
        "    dataset = dataset || {};",
        "    return {",
        "      key: key,",
        "      headers: dataset.headers || [],",
        "      rows: dataset.rows || [],",
        "      stats: dataset.stats || { total: 0, hasMail: 0, noMail: 0, isStandard: 0, isAdvance: 0, hasAnyO365: 0 },",
        "      search: \"\",",
        "      filters: {},",
        "      filterDefs: [],",
        "      sortHeader: null,",
        "      sortDir: 1,",
        "      error: error || null",
        "    };",
        "  }",
        "",
        "  /* ---------- layout thanh bên: ngang (mặc định) / dọc ---------- */",
        "  var LAYOUT_KEY = \"ars-viewer-layout\";",
        "  ",
        "  function initLayout() {",
        "    var mode = \"top\";",
        "    try { if (localStorage.getItem(LAYOUT_KEY) === \"side\") mode = \"side\"; } catch (e) {}",
        "    applyLayout(mode);",
        "    if (els.layoutBtn) {",
        "      els.layoutBtn.addEventListener(\"click\", function () {",
        "        applyLayout(document.documentElement.classList.contains(\"layout-side\") ? \"top\" : \"side\");",
        "      });",
        "    }",
        "    document.addEventListener(\"keydown\", function (ev) {",
        "      if (!(ev.ctrlKey || ev.metaKey) || ev.altKey) return;",
        "      if (ev.key !== \"b\" && ev.key !== \"B\") return;",
        "      ev.preventDefault();",
        "      applyLayout(document.documentElement.classList.contains(\"layout-side\") ? \"top\" : \"side\");",
        "    });",
        "  }",
        "  ",
        "  function applyLayout(mode) {",
        "    var side = mode === \"side\";",
        "    document.documentElement.classList.toggle(\"layout-side\", side);",
        "    if (els.layoutBtn) {",
        "      els.layoutBtn.setAttribute(\"aria-pressed\", side ? \"true\" : \"false\");",
        "      els.layoutBtn.title = side",
        "        ? \"Thanh bên: dọc — bấm để chuyển ngang (Ctrl+B)\"",
        "        : \"Thanh bên: ngang — bấm để chuyển dọc (Ctrl+B)\";",
        "    }",
        "    try { localStorage.setItem(LAYOUT_KEY, side ? \"side\" : \"top\"); } catch (e) {}",
        "  }",
        "  ",
        "  /* ---------- ẩn / hiện cột của bảng ---------- */",
        "  var COLS_KEY = \"ars-viewer-hidden-cols\";",
        "  var hiddenCols = loadHiddenCols();",
        "  ",
        "  function loadHiddenCols() {",
        "    try {",
        "      var raw = localStorage.getItem(COLS_KEY);",
        "      var obj = raw ? JSON.parse(raw) : {};",
        "      return {",
        "        ars: Array.isArray(obj.ars) ? obj.ars : [],",
        "        deprovision: Array.isArray(obj.deprovision) ? obj.deprovision : []",
        "      };",
        "    } catch (e) {",
        "      return { ars: [], deprovision: [] };",
        "    }",
        "  }",
        "  ",
        "  function saveHiddenCols() {",
        "    try { localStorage.setItem(COLS_KEY, JSON.stringify(hiddenCols)); } catch (e) {}",
        "  }",
        "  ",
        "  function hiddenForCurrent() {",
        "    var key = (state && state.key) || \"ars\";",
        "    if (!hiddenCols[key]) hiddenCols[key] = [];",
        "    return hiddenCols[key];",
        "  }",
        "  ",
        "  function applyColumnVisibility() {",
        "    if (!state || !els.thead || !els.tbody) return;",
        "    var hidden = hiddenForCurrent();",
        "    var ths = els.thead.querySelectorAll(\"th\");",
        "    for (var i = 0; i < ths.length; i++) {",
        "      ths[i].classList.toggle(\"is-col-hidden\", hidden.indexOf(state.headers[i]) !== -1);",
        "    }",
        "    var trs = els.tbody.querySelectorAll(\"tr\");",
        "    for (var r = 0; r < trs.length; r++) {",
        "      var cells = trs[r].children;",
        "      for (var c = 0; c < cells.length; c++) {",
        "        cells[c].classList.toggle(\"is-col-hidden\", hidden.indexOf(state.headers[c]) !== -1);",
        "      }",
        "    }",
        "  }",
        "  ",
        "  function initColumns() {",
        "    if (els.colsBtn) {",
        "      els.colsBtn.addEventListener(\"click\", function (ev) {",
        "        ev.stopPropagation();",
        "        var open = !els.colsMenu.classList.contains(\"show\");",
        "        els.colsMenu.classList.toggle(\"show\", open);",
        "        els.colsBtn.setAttribute(\"aria-expanded\", open ? \"true\" : \"false\");",
        "        if (open) positionColsMenu();",
        "      });",
        "    }",
        "    if (els.colsMenu) {",
        "      els.colsMenu.addEventListener(\"click\", function (ev) { ev.stopPropagation(); });",
        "    }",
        "    document.addEventListener(\"click\", function () { closeColsMenu(); });",
        "    document.addEventListener(\"keydown\", function (ev) { if (ev.key === \"Escape\") closeColsMenu(); });",
        "    window.addEventListener(\"resize\", function () { closeColsMenu(); });",
        "    try { if (localStorage.getItem(\"ars-viewer-fit\") === \"1\" && els.table) els.table.classList.add(\"is-fit\"); } catch (e) {}",
        "  }",
        "  ",
        "  function positionColsMenu() {",
        "    if (!els.colsBtn || !els.colsMenu) return;",
        "    var r = els.colsBtn.getBoundingClientRect();",
        "    els.colsMenu.style.top = \"0px\";",
        "    var h = els.colsMenu.offsetHeight || 0;",
        "    var top = r.bottom + 6;",
        "    if (top + h > window.innerHeight - 12) top = Math.max(12, r.top - h - 6);",
        "    els.colsMenu.style.top = Math.round(top) + \"px\";",
        "    els.colsMenu.style.right = Math.max(12, Math.round(window.innerWidth - r.right)) + \"px\";",
        "    els.colsMenu.style.maxHeight = Math.max(160, Math.round(window.innerHeight - 24)) + \"px\";",
        "  }",
        "  ",
        "  function closeColsMenu() {",
        "    if (els.colsMenu) els.colsMenu.classList.remove(\"show\");",
        "    if (els.colsBtn) els.colsBtn.setAttribute(\"aria-expanded\", \"false\");",
        "  }",
        "  ",
        "  function renderColsMenu() {",
        "    if (!els.colsMenu || !state) return;",
        "    var menu = els.colsMenu;",
        "    menu.textContent = \"\";",
        "    var headers = state.headers || [];",
        "    var hidden = hiddenForCurrent();",
        "  ",
        "    headers.forEach(function (header) {",
        "      var item = document.createElement(\"label\");",
        "      item.className = \"VPColsItem\";",
        "      var cb = document.createElement(\"input\");",
        "      cb.type = \"checkbox\";",
        "      cb.checked = hidden.indexOf(header) === -1;",
        "      cb.addEventListener(\"change\", function () {",
        "        var cur = hiddenForCurrent().slice();",
        "        var at = cur.indexOf(header);",
        "        if (cb.checked) {",
        "          if (at !== -1) cur.splice(at, 1);",
        "        } else {",
        "          if (cur.length >= headers.length - 1) {",
        "            cb.checked = true;",
        "            showToast(\"Phải giữ ít nhất 1 cột.\");",
        "            return;",
        "          }",
        "          if (at === -1) cur.push(header);",
        "        }",
        "        hiddenCols[state.key] = cur;",
        "        saveHiddenCols();",
        "        applyColumnVisibility();",
        "        syncColsMenuState();",
        "      });",
        "      var text = document.createElement(\"span\");",
        "      text.textContent = header;",
        "      item.appendChild(cb);",
        "      item.appendChild(text);",
        "      menu.appendChild(item);",
        "    });",
        "  ",
        "    var foot = document.createElement(\"div\");",
        "    foot.className = \"VPColsFoot\";",
        "    var all = document.createElement(\"button\");",
        "    all.type = \"button\";",
        "    all.className = \"VPColsAction\";",
        "    all.textContent = \"Hiện tất cả\";",
        "    all.addEventListener(\"click\", function () {",
        "      hiddenCols[state.key] = [];",
        "      saveHiddenCols();",
        "      applyColumnVisibility();",
        "      syncColsMenuState();",
        "    });",
        "    var fit = document.createElement(\"button\");",
        "    fit.type = \"button\";",
        "    fit.className = \"VPColsAction\";",
        "    fit.textContent = \"Vừa màn hình\";",
        "    fit.addEventListener(\"click\", function () {",
        "      var on = !els.table.classList.contains(\"is-fit\");",
        "      els.table.classList.toggle(\"is-fit\", on);",
        "      try { localStorage.setItem(\"ars-viewer-fit\", on ? \"1\" : \"0\"); } catch (e) {}",
        "      showToast(on ? \"Bảng thu theo khung.\" : \"Bảng trả về chiều rộng cột mặc định.\");",
        "    });",
        "    foot.appendChild(all);",
        "    foot.appendChild(fit);",
        "    menu.appendChild(foot);",
        "  ",
        "    syncColsMenuState();",
        "  }",
        "  ",
        "  function syncColsMenuState() {",
        "    if (!els.colsBtn || !state) return;",
        "    var hiddenCount = hiddenForCurrent().length;",
        "    els.colsBtn.textContent = hiddenCount ? \"Cột (\" + hiddenCount + \" ẩn)\" : \"Cột\";",
        "  }",
        "  ",
        "  function init() {",
        "    els = {",
        "      statTotal: document.getElementById(\"stat-total\"),",
        "      statMatching: document.getElementById(\"stat-matching\"),",
        "      statMail: document.getElementById(\"stat-mail\"),",
        "      statLic: document.getElementById(\"stat-lic\"),",
        "      statTime: document.getElementById(\"stat-time\"),",
        "      search: document.getElementById(\"search\"),",
        "      filters: document.getElementById(\"filters\"),",
        "      filtersReset: document.getElementById(\"filters-reset\"),",
        "      tabs: document.getElementById(\"tabs\"),",
        "      emptyState: document.getElementById(\"empty-state\"),",
        "      tableSection: document.getElementById(\"table-section\"),",
        "      thead: document.getElementById(\"thead\"),",
        "      tbody: document.getElementById(\"tbody\"),",
        "      exportBtn: document.getElementById(\"btn-export\"),",
        "      themeToggle: document.getElementById(\"theme-toggle\"),",
        "      layoutBtn: document.getElementById(\"btn-layout\"),",
        "      colsBtn: document.getElementById(\"btn-columns\"),",
        "      colsMenu: document.getElementById(\"cols-menu\"),",
        "      table: document.getElementById(\"data-table\"),",
        "      toast: document.getElementById(\"toast\")",
        "    };",
        "",
        "    initTheme();",
        "    initLayout();",
        "    initColumns();",
        "    bindShortcuts();",
        "",
        "    var navLinks = document.querySelectorAll(\".VPNavBar-link\");",
        "    for (var n = 0; n < navLinks.length; n++) {",
        "      navLinks[n].addEventListener(\"click\", function () {",
        "        for (var m = 0; m < navLinks.length; m++) navLinks[m].classList.remove(\"active\");",
        "        this.classList.add(\"active\");",
        "      });",
        "    }",
        "",
        "    var errorsByType = {};",
        "    (PAYLOAD.errors || []).forEach(function (e) { errorsByType[e.type] = e.message; });",
        "    tabStates.ars = createTabState(\"ars\", PAYLOAD.datasets && PAYLOAD.datasets.ars, errorsByType.ars);",
        "    tabStates.deprovision = createTabState(\"deprovision\", PAYLOAD.datasets && PAYLOAD.datasets.deprovision, errorsByType.deprovision);",
        "",
        "    if (tabStates.ars.error && !tabStates.deprovision.error) activeTab = \"deprovision\";",
        "    else activeTab = \"ars\";",
        "",
        "    els.search.addEventListener(\"input\", function () {",
        "      state.search = els.search.value;",
        "      scheduleRecompute();",
        "    });",
        "    els.exportBtn.addEventListener(\"click\", exportExcel);",
        "    if (els.filtersReset) {",
        "      els.filtersReset.addEventListener(\"click\", function () {",
        "        state.filters = {};",
        "        state.search = \"\";",
        "        els.search.value = \"\";",
        "        renderFilters();",
        "        recompute();",
        "      });",
        "    }",
        "",
        "    renderTabs();",
        "",
        "    var hasAny = tabStates.ars.headers.length || tabStates.deprovision.headers.length;",
        "    if (!hasAny) { showEmpty(); return; }",
        "",
        "    els.emptyState.hidden = true;",
        "    els.tableSection.hidden = false;",
        "    switchTab(activeTab);",
        "  }",
        "",
        "  /* ---------- appearance ---------- */",
        "",
        "  function initTheme() {",
        "    if (els.themeToggle) {",
        "      els.themeToggle.setAttribute(\"aria-checked\", document.documentElement.classList.contains(\"dark\") ? \"true\" : \"false\");",
        "      els.themeToggle.addEventListener(\"click\", function () {",
        "        var dark = !document.documentElement.classList.contains(\"dark\");",
        "        document.documentElement.classList.toggle(\"dark\", dark);",
        "        els.themeToggle.setAttribute(\"aria-checked\", dark ? \"true\" : \"false\");",
        "        try { localStorage.setItem(THEME_KEY, dark ? \"dark\" : \"light\"); } catch (e) {}",
        "      });",
        "    }",
        "  }",
        "",
        "  function bindShortcuts() {",
        "    document.addEventListener(\"keydown\", function (ev) {",
        "      var typing = /^(input|textarea|select)$/i.test((ev.target && ev.target.tagName) || \"\");",
        "      if ((ev.ctrlKey || ev.metaKey) && (ev.key === \"k\" || ev.key === \"K\")) {",
        "        ev.preventDefault();",
        "        els.search.focus();",
        "        els.search.select();",
        "      } else if (ev.key === \"/\" && !typing && !ev.ctrlKey && !ev.metaKey && !ev.altKey) {",
        "        ev.preventDefault();",
        "        els.search.focus();",
        "      } else if (ev.key === \"Escape\" && ev.target === els.search) {",
        "        els.search.value = \"\";",
        "        state.search = \"\";",
        "        recompute();",
        "      }",
        "    });",
        "  }",
        "",
        "  function switchTab(key) {",
        "    if (!tabStates[key]) return;",
        "    activeTab = key;",
        "    state = tabStates[key];",
        "    if (!state.filterDefs.length && state.headers.length) {",
        "      state.filterDefs = buildFilterDefs();",
        "    }",
        "    els.search.value = state.search;",
        "    renderFilters();",
        "    renderTabs();",
        "    recompute();",
        "    renderColsMenu();",
        "  }",
        "",
        "  function renderTabs() {",
        "    els.tabs.textContent = \"\";",
        "    var defs = [",
        "      { key: \"ars\", label: \"Active User\" },",
        "      { key: \"deprovision\", label: \"Deprovision User\" }",
        "    ];",
        "    defs.forEach(function (t) {",
        "      var ts = tabStates[t.key];",
        "      var btn = document.createElement(\"button\");",
        "      btn.type = \"button\";",
        "      btn.className = \"VPSidebar-item\";",
        "      if (activeTab === t.key) btn.classList.add(\"active\");",
        "      if (ts && ts.error) btn.classList.add(\"errored\");",
        "      btn.setAttribute(\"role\", \"tab\");",
        "      btn.setAttribute(\"aria-selected\", activeTab === t.key ? \"true\" : \"false\");",
        "      var label = document.createElement(\"span\");",
        "      label.textContent = t.label;",
        "      btn.appendChild(label);",
        "      var badge = document.createElement(\"span\");",
        "      badge.className = \"VPSidebar-badge\";",
        "      if (ts && ts.error) badge.textContent = \"!\";",
        "      else badge.textContent = (ts ? ts.rows.length : 0).toLocaleString();",
        "      btn.appendChild(badge);",
        "      btn.addEventListener(\"click\", function () { switchTab(t.key); });",
        "      els.tabs.appendChild(btn);",
        "    });",
        "  }",
        "",
        "  function buildFilterDefs() {",
        "    var defs = [];",
        "    var hints = [",
        "      { label: \"License O365\", match: /^có license o365$/i },",
        "    ];",
        "    var used = {};",
        "    for (var h = 0; h < hints.length; h++) {",
        "      var def = null;",
        "      for (var i = 0; i < state.headers.length; i++) {",
        "        var header = state.headers[i];",
        "        if (used[header]) continue;",
        "        if (hints[h].match.test(header)) { def = makeFilterDef(header, hints[h].label); used[header] = true; break; }",
        "      }",
        "      if (def) defs.push(def);",
        "    }",
        "    if (!defs.length) {",
        "      var candidates = [];",
        "      for (var j = 0; j < state.headers.length; j++) {",
        "        var hh = state.headers[j];",
        "        var uniq = uniqueValues(hh);",
        "        if (uniq.length > 1 && uniq.length <= 40) candidates.push({ h: hh, n: uniq.length });",
        "      }",
        "      candidates.sort(function (a, b) { return a.n - b.n; });",
        "      for (var k = 0; k < Math.min(2, candidates.length); k++) defs.push(makeFilterDef(candidates[k].h, candidates[k].h));",
        "    }",
        "    return defs;",
        "  }",
        "",
        "  function makeFilterDef(header, label) {",
        "    var uniq = uniqueValues(header);",
        "    var mode = uniq.length <= MAX_SELECT ? \"select\" : \"text\";",
        "    return { header: header, label: label, mode: mode, options: mode === \"select\" ? uniq : [] };",
        "  }",
        "",
        "  function uniqueValues(header) {",
        "    var set = {};",
        "    for (var i = 0; i < state.rows.length; i++) {",
        "      var v = state.rows[i][header];",
        "      v = (v === null || v === undefined) ? \"\" : String(v).trim();",
        "      if (v) set[v] = true;",
        "    }",
        "    return Object.keys(set).sort(function (a, b) {",
        "      return a.localeCompare(b, undefined, { numeric: true, sensitivity: \"base\" });",
        "    });",
        "  }",
        "",
        "  function renderFilters() {",
        "    var st = state;",
        "    els.filters.textContent = \"\";",
        "    for (var i = 0; i < st.filterDefs.length; i++) {",
        "      var def = st.filterDefs[i];",
        "      var wrap = document.createElement(\"div\"); wrap.className = \"VPFilter\";",
        "      var id = \"filter-\" + def.header.toLowerCase().replace(/[^a-z0-9]+/g, \"-\");",
        "      var label = document.createElement(\"label\");",
        "      label.className = \"VPFilter-label\"; label.htmlFor = id; label.textContent = def.label;",
        "      var control;",
        "      if (def.mode === \"select\") {",
        "        control = document.createElement(\"select\");",
        "        control.className = \"VPFilter-control\"; control.id = id;",
        "        var optAll = document.createElement(\"option\"); optAll.value = \"\"; optAll.textContent = \"Tất cả\"; control.appendChild(optAll);",
        "        for (var j = 0; j < def.options.length; j++) {",
        "          var o = document.createElement(\"option\"); o.value = def.options[j]; o.textContent = def.options[j]; control.appendChild(o);",
        "        }",
        "        control.value = st.filters[def.header] || \"\";",
        "        (function (h, stRef) {",
        "          control.addEventListener(\"change\", function () {",
        "            stRef.filters[h] = control.value;",
        "            if (stRef === state) recompute();",
        "          });",
        "        })(def.header, st);",
        "      } else {",
        "        control = document.createElement(\"input\");",
        "        control.type = \"search\"; control.className = \"VPFilter-control\"; control.id = id;",
        "        control.placeholder = \"Chứa…\";",
        "        control.value = st.filters[def.header] || \"\";",
        "        (function (h, stRef) {",
        "          control.addEventListener(\"input\", function () {",
        "            stRef.filters[h] = control.value;",
        "            if (stRef === state) scheduleRecompute();",
        "          });",
        "        })(def.header, st);",
        "      }",
        "      wrap.appendChild(label); wrap.appendChild(control);",
        "      els.filters.appendChild(wrap);",
        "    }",
        "    syncResetVisibility();",
        "  }",
        "",
        "  function syncResetVisibility() {",
        "    if (!els.filtersReset) return;",
        "    var anyFilter = false;",
        "    for (var k in state.filters) { if (state.filters[k]) { anyFilter = true; break; } }",
        "    els.filtersReset.hidden = !(anyFilter || (state.search && state.search.trim()));",
        "  }",
        "",
        "  function scheduleRecompute() {",
        "    clearTimeout(searchTimer);",
        "    searchTimer = setTimeout(function () { recompute(); }, 160);",
        "  }",
        "",
        "  function recompute() {",
        "    var terms = foldAccents(state.search).split(/\\s+/).filter(Boolean);",
        "    view = state.rows.filter(function (row) { return matchesFilters(row) && matchesSearch(row, terms); });",
        "    if (state.sortHeader) view = sortRows(view);",
        "    syncResetVisibility();",
        "    renderStats(); renderTable(); applyColumnVisibility(); syncColsMenuState();",
        "  }",
        "",
        "  function matchesFilters(row) {",
        "    for (var i = 0; i < state.filterDefs.length; i++) {",
        "      var def = state.filterDefs[i];",
        "      var wanted = state.filters[def.header];",
        "      if (!wanted) continue;",
        "      var v = row[def.header];",
        "      var cell = (v === null || v === undefined) ? \"\" : String(v);",
        "      if (def.mode === \"select\") { if (cell.trim() !== wanted) return false; }",
        "      else { if (cell.toLowerCase().indexOf(wanted.toLowerCase()) === -1) return false; }",
        "    }",
        "    return true;",
        "  }",
        "",
        "  function foldAccents(s) {",
        "    try {",
        "      return String(s).normalize(\"NFD\").replace(/[\\u0300-\\u036f]/g, \"\").replace(/\\u0111/g, \"d\").replace(/\\u0110/g, \"D\").toLowerCase();",
        "    } catch (e) {",
        "      return String(s).toLowerCase();",
        "    }",
        "  }",
        "",
        "  function matchesSearch(row, terms) {",
        "    if (!terms.length) return true;",
        "    var hay = \"\";",
        "    for (var i = 0; i < state.headers.length; i++) {",
        "      var v = row[state.headers[i]];",
        "      hay += ((v === null || v === undefined) ? \"\" : String(v)) + \" \";",
        "    }",
        "    hay = foldAccents(hay);",
        "    for (var j = 0; j < terms.length; j++) if (hay.indexOf(terms[j]) === -1) return false;",
        "    return true;",
        "  }",
        "",
        "  function compareValues(a, b) {",
        "    var da = parseDateVN(a), db = parseDateVN(b);",
        "    if (da && db) return da - db;",
        "    var an = Number(a), bn = Number(b);",
        "    if (a !== \"\" && b !== \"\" && !isNaN(an) && !isNaN(bn)) return an - bn;",
        "    return String(a).localeCompare(String(b), undefined, { numeric: true, sensitivity: \"base\" });",
        "  }",
        "",
        "  function parseDateVN(s) {",
        "    if (!s) return null;",
        "    var m = String(s).match(/^(\\d{2})\\/(\\d{2})\\/(\\d{4})(?:,?\\s+(\\d{2}):(\\d{2}):(\\d{2}))?$/);",
        "    if (!m) return null;",
        "    return Date.UTC(parseInt(m[3], 10), parseInt(m[2], 10) - 1, parseInt(m[1], 10),",
        "      parseInt(m[4] || \"0\", 10), parseInt(m[5] || \"0\", 10), parseInt(m[6] || \"0\", 10));",
        "  }",
        "",
        "  function sortRows(rows) {",
        "    var h = state.sortHeader, dir = state.sortDir;",
        "    return rows.slice().sort(function (a, b) {",
        "      var av = a[h], bv = b[h];",
        "      av = (av === null || av === undefined) ? \"\" : String(av).trim();",
        "      bv = (bv === null || bv === undefined) ? \"\" : String(bv).trim();",
        "      if (av === \"\" && bv === \"\") return 0;",
        "      if (av === \"\") return 1;",
        "      if (bv === \"\") return -1;",
        "      return compareValues(av, bv) * dir;",
        "    });",
        "  }",
        "",
        "  function renderStats() {",
        "    els.statTotal.textContent = state.rows.length.toLocaleString();",
        "    var matchingText = view.length.toLocaleString();",
        "    if (view.length !== state.rows.length) matchingText += \" / \" + state.rows.length.toLocaleString();",
        "    els.statMatching.textContent = matchingText;",
        "    var s = state.stats || {};",
        "    els.statMail.textContent = (s.hasMail || 0).toLocaleString();",
        "    els.statLic.textContent = (s.isStandard || 0) + \" / \" + (s.isAdvance || 0);",
        "    var t = PAYLOAD.extractedAt || Date.now();",
        "    els.statTime.textContent = new Intl.DateTimeFormat(\"vi-VN\", { dateStyle: \"short\", timeStyle: \"medium\" }).format(new Date(t));",
        "  }",
        "",
        "  function renderTable() {",
        "    els.thead.textContent = \"\"; els.tbody.textContent = \"\";",
        "",
        "    if (state.error) {",
        "      var errRow = document.createElement(\"tr\");",
        "      var errTd = document.createElement(\"td\");",
        "      errTd.colSpan = Math.max(1, state.headers.length || 1);",
        "      errTd.className = \"no-matches\";",
        "      errTd.style.color = \"var(--vp-c-danger-1)\";",
        "      errTd.textContent = \"⚠ Không tải được dữ liệu: \" + state.error;",
        "      errRow.appendChild(errTd);",
        "      els.tbody.appendChild(errRow);",
        "      return;",
        "    }",
        "",
        "    var tr = document.createElement(\"tr\");",
        "    for (var i = 0; i < state.headers.length; i++) {",
        "      (function (header) {",
        "        var th = document.createElement(\"th\");",
        "        th.scope = \"col\"; th.textContent = header;",
        "        if (state.sortHeader === header) {",
        "          th.setAttribute(\"aria-sort\", state.sortDir === 1 ? \"ascending\" : \"descending\");",
        "          var ind = document.createElement(\"span\"); ind.className = \"sort-indicator\";",
        "          ind.textContent = state.sortDir === 1 ? \"▲\" : \"▼\"; th.appendChild(ind);",
        "        } else {",
        "          var hint = document.createElement(\"span\"); hint.className = \"sort-hint\";",
        "          hint.setAttribute(\"aria-hidden\", \"true\");",
        "          hint.textContent = \"\\u21c5\"; th.appendChild(hint);",
        "        }",
        "        th.addEventListener(\"click\", function () {",
        "          if (state.sortHeader === header) state.sortDir = state.sortDir === 1 ? -1 : 1;",
        "          else { state.sortHeader = header; state.sortDir = 1; }",
        "          recompute();",
        "        });",
        "        tr.appendChild(th);",
        "      })(state.headers[i]);",
        "    }",
        "    els.thead.appendChild(tr);",
        "",
        "    if (!view.length) {",
        "      var tr2 = document.createElement(\"tr\");",
        "      var td = document.createElement(\"td\");",
        "      td.colSpan = Math.max(1, state.headers.length); td.className = \"no-matches\";",
        "      td.textContent = \"Không có bản ghi nào khớp với tìm kiếm / bộ lọc hiện tại.\";",
        "      tr2.appendChild(td); els.tbody.appendChild(tr2); return;",
        "    }",
        "",
        "    var frag = document.createDocumentFragment();",
        "    for (var r = 0; r < view.length; r++) {",
        "      var row = view[r];",
        "      var trr = document.createElement(\"tr\");",
        "      for (var c = 0; c < state.headers.length; c++) {",
        "        var cell = row[state.headers[c]];",
        "        var text = (cell === null || cell === undefined) ? \"\" : String(cell);",
        "        var tdc = document.createElement(\"td\");",
        "        tdc.textContent = text === \"\" ? \"\\u2014\" : text;",
        "        if (text === \"\") tdc.className = \"is-empty\";",
        "        else if (text.length > 60) tdc.title = text;",
        "        trr.appendChild(tdc);",
        "      }",
        "      frag.appendChild(trr);",
        "    }",
        "    els.tbody.appendChild(frag);",
        "  }",
        "",
        "  /* ---------- Excel export (Summary + 2 data sheets, autofilter + freeze) ---------- */",
        "  function buildSummaryAoa() {",
        "    var ars = (tabStates.ars && tabStates.ars.stats) || {};",
        "    var depro = (tabStates.deprovision && tabStates.deprovision.stats) || {};",
        "    var aoa = [];",
        "    aoa.push([\"=== SUMMARY ===\"]);",
        "    aoa.push([]);",
        "    aoa.push([\"\", \"Active User\", \"Deprovision User\"]);",
        "    var rows = [",
        "      [\"Tổng số tài khoản\", \"total\"],",
        "      [\"Có Email\", \"hasMail\"],",
        "      [\"Không Email\", \"noMail\"],",
        "      [\"Có License O365\", \"hasAnyO365\"],",
        "      [\"O365 Standard\", \"isStandard\"],",
        "      [\"O365 Advance\", \"isAdvance\"]",
        "    ];",
        "    rows.forEach(function (pair) {",
        "      aoa.push([pair[0], ars[pair[1]] || 0, depro[pair[1]] || 0]);",
        "    });",
        "    aoa.push([]);",
        "    aoa.push([\"Ngày xuất\", new Date(PAYLOAD.extractedAt || Date.now()).toLocaleString(\"vi-VN\")]);",
        "    var errs = PAYLOAD.errors || [];",
        "    if (errs.length) {",
        "      aoa.push([]);",
        "      aoa.push([\"=== LỖI ===\"]);",
        "      errs.forEach(function (e) {",
        "        aoa.push([e.type === \"ars\" ? \"Active User\" : \"Deprovision User\", e.message]);",
        "      });",
        "    }",
        "    return aoa;",
        "  }",
        "",
        "  function buildDataAoa(tabState) {",
        "    var aoa = [];",
        "    if (tabState.error) {",
        "      aoa.push([\"Lỗi tải dữ liệu: \" + tabState.error]);",
        "      return aoa;",
        "    }",
        "    if (!tabState.headers.length) return aoa;",
        "    aoa.push(tabState.headers.slice());",
        "    for (var i = 0; i < tabState.rows.length; i++) {",
        "      var r = tabState.rows[i];",
        "      var row = [];",
        "      for (var j = 0; j < tabState.headers.length; j++) {",
        "        var v = r[tabState.headers[j]];",
        "        row.push(v === null || v === undefined ? \"\" : String(v));",
        "      }",
        "      aoa.push(row);",
        "    }",
        "    return aoa;",
        "  }",
        "",
        "  function applySheetFeatures(ws, tabState) {",
        "    if (tabState.error || !tabState.headers.length) return;",
        "    var nCols = tabState.headers.length;",
        "    var nRows = tabState.rows.length + 1;",
        "    var lastCol = XLSX.utils.encode_col(nCols - 1);",
        "    ws[\"!autofilter\"] = { ref: \"A1:\" + lastCol + nRows };",
        "    ws[\"!freeze\"] = { xSplit: 0, ySplit: 1 };",
        "    ws[\"!cols\"] = tabState.headers.map(function (h) {",
        "      return { wch: Math.max(12, Math.min(40, String(h).length + 2)) };",
        "    });",
        "  }",
        "",
        "  function escXml(s) {",
        "    return String(s).replace(/&/g, \"&amp;\").replace(/</g, \"&lt;\").replace(/>/g, \"&gt;\").replace(/\"/g, \"&quot;\");",
        "  }",
        "",
        "  function exportExcelFallback(datasets) {",
        "    var xml = \"<?xml version=\\\"1.0\\\" encoding=\\\"UTF-8\\\"?>\\n\";",
        "    xml += \"<?mso-application progid=\\\"Excel.Sheet\\\"?>\\n\";",
        "    xml += \"<Workbook xmlns=\\\"urn:schemas-microsoft-com:office:spreadsheet\\\" \";",
        "    xml += \"xmlns:o=\\\"urn:schemas-microsoft-com:office:office\\\" \";",
        "    xml += \"xmlns:x=\\\"urn:schemas-microsoft-com:office:excel\\\" \";",
        "    xml += \"xmlns:ss=\\\"urn:schemas-microsoft-com:office:spreadsheet\\\">\\n\";",
        "",
        "    var summaryAoa = buildSummaryAoa();",
        "    xml += \"<Worksheet ss:Name=\\\"Summary\\\"><Table>\\n\";",
        "    summaryAoa.forEach(function (row) {",
        "      xml += \"<Row>\";",
        "      row.forEach(function (cell) {",
        "        xml += \"<Cell><Data ss:Type=\\\"String\\\">\" + escXml(cell) + \"</Data></Cell>\";",
        "      });",
        "      xml += \"</Row>\\n\";",
        "    });",
        "    xml += \"</Table></Worksheet>\\n\";",
        "",
        "    datasets.forEach(function (ds) {",
        "      var ts = ds.data;",
        "      var aoa = buildDataAoa(ts);",
        "      xml += \"<Worksheet ss:Name=\\\"\" + escXml(ds.name) + \"\\\"><Table>\\n\";",
        "      aoa.forEach(function (row) {",
        "        xml += \"<Row>\";",
        "        row.forEach(function (cell) {",
        "          xml += \"<Cell><Data ss:Type=\\\"String\\\">\" + escXml(cell) + \"</Data></Cell>\";",
        "        });",
        "        xml += \"</Row>\\n\";",
        "      });",
        "      xml += \"</Table>\\n\";",
        "",
        "      if (!ts.error && ts.headers.length) {",
        "        var nCols = ts.headers.length;",
        "        xml += \"<WorksheetOptions xmlns=\\\"urn:schemas-microsoft-com:office:excel\\\">\";",
        "        xml += \"<FreezePanes/><FrozenNoSplit/>\";",
        "        xml += \"<SplitHorizontal>1</SplitHorizontal>\";",
        "        xml += \"<TopRowBottomPane>1</TopRowBottomPane>\";",
        "        xml += \"<ActivePane>2</ActivePane>\";",
        "        xml += \"<Panes><Pane><Number>3</Number></Pane><Pane><Number>2</Number></Pane></Panes>\";",
        "        xml += \"</WorksheetOptions>\\n\";",
        "        xml += \"<AutoFilter x:Range=\\\"R1C1:R1C\" + nCols + \"\\\" xmlns=\\\"urn:schemas-microsoft-com:office:excel\\\"/>\\n\";",
        "      }",
        "",
        "      xml += \"</Worksheet>\\n\";",
        "    });",
        "",
        "    xml += \"</Workbook>\";",
        "    var blob = new Blob([xml], { type: \"application/vnd.ms-excel\" });",
        "    var url = URL.createObjectURL(blob);",
        "    var stamp = new Date().toISOString().replace(/[:T]/g, \"-\").slice(0, 19);",
        "    var a = document.createElement(\"a\");",
        "    a.href = url; a.download = \"employees_combined_\" + stamp + \".xls\";",
        "    document.body.appendChild(a); a.click(); a.remove();",
        "    setTimeout(function () { URL.revokeObjectURL(url); }, 1500);",
        "    showToast(\"Đã xuất Excel 3 sheet (Summary + 2 data, .xls dự phòng).\");",
        "  }",
        "",
        "  async function exportBothSheets() {",
        "    var hasXLSX = !!window.XLSX && !window.__XLSX_FAILED;",
        "    if (!hasXLSX && !window.__XLSX_FAILED) {",
        "      for (var i = 0; i < 10 && !window.XLSX && !window.__XLSX_FAILED; i++) {",
        "        await new Promise(function (r) { setTimeout(r, 200); });",
        "      }",
        "      hasXLSX = !!window.XLSX && !window.__XLSX_FAILED;",
        "    }",
        "    var datasets = [",
        "      { name: \"Active User\", data: tabStates.ars },",
        "      { name: \"Deprovision User\", data: tabStates.deprovision }",
        "    ];",
        "    if (hasXLSX) {",
        "      var wb = XLSX.utils.book_new();",
        "",
        "      var summaryWs = XLSX.utils.aoa_to_sheet(buildSummaryAoa());",
        "      summaryWs[\"!cols\"] = [{ wch: 30 }, { wch: 18 }, { wch: 20 }];",
        "      XLSX.utils.book_append_sheet(wb, summaryWs, \"Summary\");",
        "",
        "      datasets.forEach(function (ds) {",
        "        var aoa = buildDataAoa(ds.data);",
        "        var ws = XLSX.utils.aoa_to_sheet(aoa);",
        "        applySheetFeatures(ws, ds.data);",
        "        XLSX.utils.book_append_sheet(wb, ws, ds.name);",
        "      });",
        "",
        "      var stamp = new Date().toISOString().replace(/[:T]/g, \"-\").slice(0, 19);",
        "      XLSX.writeFile(wb, \"employees_combined_\" + stamp + \".xlsx\");",
        "      showToast(\"Đã xuất Excel 3 sheet (.xlsx).\");",
        "    } else {",
        "      exportExcelFallback(datasets);",
        "    }",
        "  }",
        "",
        "  async function exportExcel() {",
        "    els.exportBtn.disabled = true;",
        "    els.exportBtn.textContent = \"Đang xuất…\";",
        "    try {",
        "      await exportBothSheets();",
        "    } catch (e) {",
        "      console.error(e);",
        "      showToast(\"Lỗi xuất Excel: \" + (e.message || e));",
        "    } finally {",
        "      els.exportBtn.disabled = false;",
        "      els.exportBtn.textContent = \"Xuất Excel\";",
        "    }",
        "  }",
        "",
        "  function showEmpty() {",
        "    els.emptyState.hidden = false;",
        "    els.tableSection.hidden = true;",
        "    els.statTotal.textContent = \"0\";",
        "    els.statMatching.textContent = \"0\";",
        "  }",
        "",
        "  var toastTimer = null;",
        "  function showToast(msg) {",
        "    els.toast.textContent = msg;",
        "    els.toast.hidden = false;",
        "    clearTimeout(toastTimer);",
        "    toastTimer = setTimeout(function () { els.toast.hidden = true; }, 2600);",
        "  }",
        "})();"
    ].join('\n');


    /*************************************************
     * 8. PUBLIC API — toolkit gọi khi bấm "Xuất ARS"
     *************************************************/
    window.GX_ARS = {
        run: handleExportAll,        // (setText, win) -> { arsCount, deproCount }
        writeLoadingPage,
        emptyDataset,
        escapeHtml
    };

})();
