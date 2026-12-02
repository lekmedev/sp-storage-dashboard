// ==UserScript==
// @name         Test 851 -- Final Graph Explorer Toolkit (Modular - Fluent Storage with Advanced Link & Clean UI)  json batching
// @namespace    http://tampermonkey.net/
// @version      8.6.0
// @description  Bộ công cụ mở rộng cho Microsoft Graph Explorer - JSON Batching, auto-retry 429/401, luôn quét kèm Thùng rác, so sánh mốc cũ (dán vùng A4:E24 từ file Excel cũ), xuất báo cáo Excel giữ nguyên chart/style theo mẫu và xuất All User ARS + Deprovision qua menu sổ xuống.
// @match        https://developer.microsoft.com/en-us/graph/graph-explorer*
// @match        https://developer.microsoft.com/graph/graph-explorer*
// @grant        none
// @run-at       document-start
// @require      https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js
// @require      https://p.8biz.net/raw/gx-style?v=852
// @require      https://p.8biz.net/raw/gx-template
// @require      https://p.8biz.net/raw/gx-html
// ==/UserScript==

(function () {
    'use strict';

    // =====================================================================
    // 0a. SELF-CHECK — các file gist @require có nạp được không?
    // =====================================================================
    const missing = [];
    if (!window.GX_STYLES) missing.push("GX_STYLES");
    if (!window.GX_HTML) missing.push("GX_HTML");
    if (!window.GX_TEMPLATE_B64) missing.push("GX_TEMPLATE_B64");
    if (missing.length) console.warn("[GX Toolkit] Thiếu @require:", missing);

    // =====================================================================
    // 0. CẤU HÌNH CHUNG
    // =====================================================================
    const DEFAULT_SITE_URL = "https://accor.sharepoint.com/sites/HB4V5_SPOF";

    // =====================================================================
    // 0b. DRIVE LOẠI TRỪ — không quét, không tính vào báo cáo
    //   - Khớp TÊN drive (không phân biệt hoa/thường, bỏ khoảng trắng đầu/cuối).
    //   - Hỗ trợ wildcard ở cuối: "DPT-*" bỏ mọi drive bắt đầu bằng "DPT-".
    //   - Mục đích: bỏ các library hệ thống (Site Assets, Form Templates,
    //     _catalogs, Style Library...) để số drive cần quét vừa đúng 1 batch 20.
    // =====================================================================
    const EXCLUDE_DRIVES = [
        "DPT-HOD",
        "DPT-CC",
        "DPT-CR",
        "DPT-AC",
        "DPT-Reception",
        "DPT-EL",
    ];

    // Mốc cũ được nhập trực tiếp từ vùng A4:E24 của file Excel cũ khi bấm "Xuất báo cáo Excel".

    // =====================================================================
    // 1. TOKEN MANAGER
    // =====================================================================
    const TokenManager = (() => {
        let token = null;
        const originalFetch = window.fetch.bind(window);

        window.fetch = async function (...args) {
            const [url, options = {}] = args;
            const headers = options.headers;
            let auth = null;

            if (headers instanceof Headers) {
                auth = headers.get("authorization") || headers.get("Authorization");
            } else if (headers && typeof headers === "object") {
                auth = headers.authorization || headers.Authorization;
            }

            if (auth && typeof url === "string" && url.includes("graph.microsoft.com")) {
                token = auth.replace(/^Bearer\s+/i, "");
            }

            return originalFetch.apply(this, args);
        };

        return {
            originalFetch,
            getToken: () => token,
            hasToken: () => !!token,
            invalidate() { token = null; },
            async ensureToken() {
                if (!token) {
                    try { await originalFetch("https://graph.microsoft.com/v1.0/me"); } catch (e) { /* ignore */ }
                }
                return token;
            }
        };
    })();

    // Token dùng chung: module phụ (gx-ars.js) lấy token qua đây thay vì tự bắt lần 2.
    window.GX_HOST = {
        ensureToken: () => TokenManager.ensureToken(),
        hasToken: () => TokenManager.hasToken()
    };

    // =====================================================================
    // 2. CONFIG STORE
    // =====================================================================
    const ConfigStore = {
        get(key, defaultValue) {
            const value = localStorage.getItem(key);
            return value === null || value === "" ? defaultValue : value;
        },
        set(key, value) {
            localStorage.setItem(key, value);
        }
    };

    // =====================================================================
    // 2b. MỐC DUNG LƯỢNG — CŨ (dán vùng A4:E24) + MỚI (vừa quét)
    //   - MỐC CŨ : người dùng mở file Excel báo cáo cũ, chọn A4:E24, copy rồi
    //     dán vào hộp thoại khi bấm "Xuất báo cáo Excel". Tool đọc CỘT D
    //     (Data At) làm số liệu mốc cũ; tên drive lấy ở cột B (hoặc A).
    //   - MỐC MỚI : dựng từ kết quả quét hiện tại, chỉ giữ trong RAM phiên.
    // Hợp đồng 1 mốc: { id, scannedAt, scannedDate, scannedTime,
    //   total, drives:{CODE:gb}, recycle:{count,gb} }
    // =====================================================================

    const SnapshotManager = {
        remoteSnapshot: null,   // mốc cũ (dán từ vùng A4:E24 của file Excel cũ)
        currentSnapshot: null,  // mốc mới vừa quét trong phiên này

        // "17:29 07/09" -> { date:"07/09/2026", time:"17:29" }
        parseStamp(stamp, fallbackYear) {
            const m = String(stamp || "").match(/(\d{1,2}):(\d{2})\s+(\d{1,2})\/(\d{1,2})/);
            const now = new Date();
            const yr = fallbackYear || now.getFullYear();
            const pad = (n) => String(n).padStart(2, "0");
            if (!m) {
                return {
                    date: pad(now.getDate()) + "/" + pad(now.getMonth() + 1) + "/" + yr,
                    time: pad(now.getHours()) + ":" + pad(now.getMinutes())
                };
            }
            return {
                time: pad(parseInt(m[1], 10)) + ":" + m[2],
                date: pad(parseInt(m[3], 10)) + "/" + pad(parseInt(m[4], 10)) + "/" + yr
            };
        },

        idOf(date, time) {
            const p = String(date).split("/");
            if (p.length !== 3) return String(Date.now());
            return p[2] + "-" + p[1] + "-" + p[0] + "T" + (time || "00:00");
        },

        // driveSizes: [{name, gb}]  (tên drive trên SharePoint = mã, vd "DPT-HR")
        build(driveSizes, stamp, recycleCount, recycleGb) {
            const { date, time } = this.parseStamp(stamp);
            const drives = {};
            let total = 0;
            for (const d of driveSizes) {
                drives[String(d.name).toUpperCase()] = Number(Number(d.gb).toFixed(2));
                total += Number(d.gb);
            }
            return {
                id: this.idOf(date, time),
                scannedAt: date + " " + time,
                scannedDate: date,
                scannedTime: time,
                total: Number(total.toFixed(2)),
                drives: drives,
                recycle: (recycleGb != null ? { count: recycleCount || 0, gb: Number(Number(recycleGb).toFixed(2)) } : null)
            };
        },

        // Giá trị GB của 1 mã drive trong mốc; RECYCLE đọc từ nhánh recycle
        valueOf(snap, code) {
            if (snap && snap.drives && snap.drives[code] != null) return snap.drives[code];
            if (snap && code === "RECYCLE" && snap.recycle && snap.recycle.gb != null) return snap.recycle.gb;
            return 0;
        },

        // Suy năm cho mốc chỉ có DD/MM: nếu vượt ngày hôm nay thì coi là năm trước
        inferYear(day, month) {
            const now = new Date();
            const y = now.getFullYear();
            if (month > now.getMonth() + 1 || (month === now.getMonth() + 1 && day > now.getDate())) return y - 1;
            return y;
        },

        // Chuẩn hoá số kiểu Excel: 1,234.56 | 1.234,56 | 1 234,56 | 0.67
        parseNumber(raw) {
            let s = String(raw == null ? "" : raw).replace(/\u00A0/g, " ").replace(/[^\d.,\-]/g, "").trim();
            if (!s) return NaN;
            const hasDot = s.indexOf(".") !== -1;
            const hasComma = s.indexOf(",") !== -1;
            if (hasDot && hasComma) {
                const dec = s.lastIndexOf(".") > s.lastIndexOf(",") ? "." : ",";
                const thou = dec === "." ? "," : ".";
                s = s.split(thou).join("");
                if (dec === ",") s = s.replace(",", ".");
            } else if (hasComma) {
                s = /^\d{1,3}(,\d{3})+$/.test(s) ? s.split(",").join("") : s.replace(",", ".");
            } else if (hasDot) {
                s = /^\d{1,3}(\.\d{3})+$/.test(s) ? s.split(".").join("") : s;
            }
            const v = parseFloat(s);
            return Number.isFinite(v) ? v : NaN;
        },

        // Tách bảng TSV dán từ Excel (ô nhiều dòng nằm trong ngoặc kép)
        parseTsvRows(text) {
            const rows = [];
            let row = [];
            let field = "";
            let inQuotes = false;
            const s = String(text || "");
            for (let i = 0; i < s.length; i++) {
                const ch = s[i];
                if (inQuotes) {
                    if (ch === '"') {
                        if (s[i + 1] === '"') { field += '"'; i++; }
                        else inQuotes = false;
                    } else {
                        field += ch;
                    }
                } else if (ch === '"') {
                    inQuotes = true;
                } else if (ch === "\t") {
                    row.push(field); field = "";
                } else if (ch === "\n") {
                    row.push(field); rows.push(row); row = []; field = "";
                } else if (ch !== "\r") {
                    field += ch;
                }
            }
            if (field !== "" || row.length) { row.push(field); rows.push(row); }
            return rows;
        },

        // Vùng A4:E24 copy từ file Excel cũ -> mốc cũ. Mặc định lấy CỘT D.
        fromReportRange(text) {
            const rows = this.parseTsvRows(text).filter(r => r.some(c => String(c).trim() !== ""));
            if (!rows.length) throw new Error("Không có dữ liệu trong vùng dán.");

            const norm = (v) => String(v || "").replace(/\s+/g, " ").trim().toUpperCase();
            const codeByName = {};
            for (const d of DriveLabels.list) {
                codeByName[norm(d.code)] = d.code;
                codeByName[norm(d.driveLabel)] = d.code;
            }

            let header = null;
            for (const r of rows) {
                if (r.some(c => /data\s*at/i.test(c))) { header = r; break; }
            }

            let date = "";
            let time = "";
            if (header) {
                const src = [header[3], header[2], header[4], header.join(" | ")]
                    .filter(c => String(c || "").trim() !== "").join(" | ");
                const m = src.match(/(\d{1,2})\/(\d{1,2})(?:\/(\d{2,4}))?(?:\s+(\d{1,2}):(\d{2}))?/);
                if (m) {
                    const pad = (n) => String(n).padStart(2, "0");
                    const day = parseInt(m[1], 10);
                    const mon = parseInt(m[2], 10);
                    let yr = m[3] ? parseInt(m[3], 10) : this.inferYear(day, mon);
                    if (yr < 100) yr += 2000;
                    date = pad(day) + "/" + pad(mon) + "/" + yr;
                    time = m[4] ? pad(parseInt(m[4], 10)) + ":" + m[5] : "00:00";
                }
            }
            if (!date) {
                const now = new Date();
                const pad = (n) => String(n).padStart(2, "0");
                date = pad(now.getDate()) + "/" + pad(now.getMonth() + 1) + "/" + now.getFullYear();
                time = "00:00";
            }

            const drives = {};
            let recycle = null;
            let idx = 0;
            for (const r of rows) {
                if (r === header) continue;
                if (r.length < 2) continue;

                const cols = r.map(c => String(c).trim());
                let name;
                let rawVal;
                if (cols.length >= 4) { name = cols[1] || cols[0]; rawVal = cols[3]; }
                else if (cols.length === 3) { name = cols[0]; rawVal = cols[2]; }
                else { name = cols[0]; rawVal = cols[1]; }

                const val = this.parseNumber(rawVal);
                if (!name || !Number.isFinite(val)) continue;
                if (/^(TOTAL|TỔNG)/i.test(name)) continue;

                let code = codeByName[norm(name)] || codeByName[norm(cols[0])];
                if (!code && DriveLabels.list[idx]) code = DriveLabels.list[idx].code;
                idx++;
                if (!code) continue;

                if (code === "RECYCLE") {
                    recycle = { count: 0, gb: Number(val.toFixed(2)) };
                    continue;
                }
                drives[code] = Number(val.toFixed(2));
            }

            if (!Object.keys(drives).length && !recycle) {
                throw new Error("Không tìm thấy số liệu ở cột D. Hãy chọn đúng vùng A4:E24 của file báo cáo cũ.");
            }

            let total = recycle ? recycle.gb : 0;
            for (const k in drives) total += drives[k];

            return {
                id: this.idOf(date, time),
                scannedAt: date + " " + time,
                scannedDate: date,
                scannedTime: time,
                total: Number(total.toFixed(2)),
                drives: drives,
                recycle: recycle
            };
        }
    };

    // Tra nhãn hiển thị ("PEOPLE & CULTURE") từ mã drive, dùng bảng của dashboard
    const DriveLabels = {
        list: [
            { row: 5,  code: "FORUM",     managedBy: "ALL Departments",   driveLabel: "Forum" },
            { row: 6, code: "DPT-HR",    managedBy: "PEOPLE & CULTURE",  driveLabel: "DPT-HR" },
            { row: 7, code: "DPT-FB",    managedBy: "FOOD & BEVERAGE",   driveLabel: "DPT-FB" },
            { row: 8, code: "DPT-PU",    managedBy: "PURCHASING",        driveLabel: "DPT-PU" },
            { row: 9, code: "DPT-RE",    managedBy: "RESERVATION",       driveLabel: "DPT-RE" },
            { row: 10, code: "DPT-FO",    managedBy: "FRONT OFFICE",      driveLabel: "DPT-FO" },
            { row: 11, code: "DPT-TE",    managedBy: "ENGINEERING",       driveLabel: "DPT-TE" },
            { row: 12, code: "DPT-HK",    managedBy: "HOUSEKEEPING",      driveLabel: "DPT-HK" },
            { row: 13, code: "DPT-SE",    managedBy: "SECURITY",          driveLabel: "DPT-SE" },
            { row: 14, code: "DPT-RM",    managedBy: "REVENUE",           driveLabel: "DPT-RM" },
            { row: 15, code: "DPT-GM",    managedBy: "GENERAL MANAGER",   driveLabel: "DPT-GM" },
            { row: 16, code: "DPT-SM",    managedBy: "SALES & MARKETING", driveLabel: "DPT-SM" },
            { row: 17, code: "DPT-KC",    managedBy: "KITCHEN",           driveLabel: "DPT-KC" },
            { row: 18, code: "DPT-TH",    managedBy: "RECREATION",        driveLabel: "DPT-TH" },
            { row: 19, code: "DPT-EXCOM", managedBy: "EXCOM TEAM",        driveLabel: "DPT-EXCOM" },
            { row: 20, code: "DPT-GL",    managedBy: "FINANCE",           driveLabel: "DPT-GL" },
            { row: 21, code: "DPT-DU",    managedBy: "EXECUTIVE OFFICE",  driveLabel: "DPT-DU" },
            { row: 22, code: "DPT-OP",    managedBy: "FRONT OFFICE",      driveLabel: "DPT-OP" },
            { row: 23, code: "RECYCLE",   managedBy: "Recycle Bin",       driveLabel: "Recycle Bin" }
        ]
    };

    // =====================================================================
    // 2c. EXCEL BUILDER — giữ nguyên chart/style bằng cách vá XML của mẫu
    // Chuyển từ sharepoint-dashboard, bỏ phần DOM.
    // =====================================================================
  function b64ToUint8(b64){
    const bin = atob(b64);
    const arr = new Uint8Array(bin.length);
    for(let i=0;i<bin.length;i++) arr[i] = bin.charCodeAt(i);
    return arr;
  }
  function escXml(s){
    return String(s).replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;");
  }
  function unescXml(s){
    return String(s).replace(/&lt;/g,"<").replace(/&gt;/g,">").replace(/&amp;/g,"&");
  }
  function setNumericCell(xml, ref, value){
    const re = new RegExp('(<c r="'+ref+'"[^>]*>)<v>[^<]*</v>');
    if(!re.test(xml)) throw new Error("Không tìm thấy ô " + ref + " trong file.");
    return xml.replace(re, "$1<v>"+value+"</v>");
  }
  function getNumericCell(xml, ref){
    const re = new RegExp('<c r="'+ref+'"[^>]*><v>([^<]*)</v>');
    const m = xml.match(re);
    return m ? parseFloat(m[1]) : null;
  }
  function setTextCell(xml, ref, text){
    const re = new RegExp('(<c r="'+ref+'"[^>]*><is><t[^>]*>)([^<]*)(</t></is></c>)');
    if(!re.test(xml)) throw new Error("Không tìm thấy ô " + ref + " trong file.");
    return xml.replace(re, (m,p1,p2,p3)=> p1 + escXml(text) + p3);
  }
  function getTextCell(xml, ref){
    const re = new RegExp('<c r="'+ref+'"[^>]*><is><t[^>]*>([^<]*)</t></is></c>');
    const m = xml.match(re);
    return m ? unescXml(m[1]) : null;
  }
  function getCustomProperty(xml, name){
    const re = new RegExp('<property name="'+name+'"[^>]*>\\s*<vt:lpwstr[^>]*>([\\s\\S]*?)</vt:lpwstr>');
    const m = xml.match(re);
    return m ? unescXml(m[1]) : null;
  }
  function shortDate(ddmmyyyy){
    const parts = ddmmyyyy.split("/");
    return parts[0] + "/" + parts[1];
  }

  async function findSummarySheetPath(zip){
    const wbXml = await zip.file("xl/workbook.xml").async("string");
    const sheetMatch = wbXml.match(/<sheet[^>]*name="(Summary[^"]*)"[^>]*r:id="(rId\d+)"/);
    if(!sheetMatch) throw new Error("Không tìm thấy sheet Summary trong file.");
    const rId = sheetMatch[2];
    const relsXml = await zip.file("xl/_rels/workbook.xml.rels").async("string");
    const relRe = new RegExp('<Relationship[^>]*Id="'+rId+'"[^>]*Target="([^"]*)"');
    const relMatch = relsXml.match(relRe) || relsXml.match(new RegExp('<Relationship[^>]*Target="([^"]*)"[^>]*Id="'+rId+'"'));
    if(!relMatch) throw new Error("Không tìm thấy đường dẫn sheet Summary.");
    let target = relMatch[1];
    if(target.startsWith("/")) target = target.slice(1);
    else target = "xl/" + target;
    return target;
  }

    const ExcelBuilder = {
        // from: mốc CŨ (dán từ file Excel cũ); to: mốc MỚI (vừa quét trong phiên)
        async buildBlob(from, to) {
            if (!from || !to) throw new Error("Chưa đủ mốc để so sánh (cần mốc cũ + mốc mới vừa quét).");

            if (!window.GX_TEMPLATE_B64) throw new Error("Không tải được gx-template.js");
            const zip = await JSZip.loadAsync(b64ToUint8(window.GX_TEMPLATE_B64));
            const sheetPath = await findSummarySheetPath(zip);
            let xml = await zip.file(sheetPath).async("string");

            // Ghi số 2 mốc vào cột C (mốc cũ — so sánh) và D (mốc mới — hiện tại)
            for (const d of DriveLabels.list) {
                xml = setNumericCell(xml, "C" + d.row, SnapshotManager.valueOf(from, d.code));
                xml = setNumericCell(xml, "D" + d.row, SnapshotManager.valueOf(to, d.code));
            }
            xml = setTextCell(xml, "C4", " Data At " + shortDate(from.scannedDate));
            xml = setTextCell(xml, "D4", "Data At\nat " + shortDate(to.scannedDate) + " " + to.scannedTime);
            xml = setTextCell(xml, "E4", "Data at " + shortDate(to.scannedDate) + "\n(\u0394 vs " + shortDate(from.scannedDate) + ")");
            xml = setTextCell(xml, "A2", "Updated: " + to.scannedDate + " " + to.scannedTime);

            // (9a) Template ẩn sẵn cột D -> mở ra để báo cáo thấy cả mốc cũ/mới
            xml = this.unhideColumn(xml, 4);
            // (9b) Cột E: không thay đổi chỉ hiện "–", không lặp lại số GB
            xml = this.patchDeltaFormulas(xml);

            zip.file(sheetPath, xml);

            // (9c) Đổi tên tab Summary theo ngày quét mới + đồng bộ ref trong chart
            const wbPath = "xl/workbook.xml";
            let wbXml = await zip.file(wbPath).async("string");
            const chartPath = "xl/charts/chart1.xml";
            let chartXml = await zip.file(chartPath).async("string");

            const nameMatch = wbXml.match(/<sheet\b[^>]*\bname="(Summary[^"]*)"[^>]*>/);
            if (nameMatch) {
                const oldName = nameMatch[1];
                const newName = "Summary_" + to.scannedDate.replace(/\//g, "_");
                wbXml = wbXml.split('name="' + oldName + '"').join('name="' + newName + '"');
                chartXml = chartXml.split(oldName + "!").join(newName + "!");
            }
            zip.file(wbPath, wbXml);

            // (9d) Chart: title, legend và cache số liệu theo 2 mốc
            chartXml = this.patchChart(chartXml, from, to);
            zip.file(chartPath, chartXml);

            // (9e) Chart neo F..N; khi hiện cột D chart bị đẩy phải -> thu hẹp 1 cột
            const drawPath = "xl/drawings/drawing1.xml";
            let drawXml = await zip.file(drawPath).async("string");
            drawXml = drawXml.replace(
                /<to><col>13<\/col><colOff>512280<\/colOff><row>15<\/row><rowOff>79920<\/rowOff><\/to>/,
                "<to><col>12</col><colOff>512280</colOff><row>15</row><rowOff>79920</rowOff></to>"
            );
            zip.file(drawPath, drawXml);

            const blob = await zip.generateAsync({
                type: "blob",
                mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            });
            return { blob: blob, from: from, to: to };
        },

        // Bỏ hidden="1" của 1 cột (min=max=colIndex)
        unhideColumn(xml, colIndex) {
            const re = new RegExp('<col\\b[^>]*\\bmin="' + colIndex + '"[^>]*\\bmax="' + colIndex + '"[^>]*>', "g");
            return xml.replace(re, tag => tag.replace(/\s+hidden="1"/, "").replace(/\bwidth="[^"]*"/, 'width="10"'));
        },

        // E5:E24: có thay đổi -> số GB + ▲/▼ diff; không đổi -> chỉ "–"
        patchDeltaFormulas(xml) {
            return xml.replace(/<c r="E(\d+)"([^>]*)><f>[\s\S]*?<\/f>/g, (m, row, attrs) => {
                const r = parseInt(row, 10);
                if (r < 5 || r > 24) return m;
                const f =
                    'IF(NOT(ISNUMBER(C' + r + ')),"NO-DATA",' +
                    'IF(D' + r + '-C' + r + '&gt;0,TEXT(D' + r + ',"#,##0.00")&amp;"   "&amp;"&#9650; "&amp;TEXT(D' + r + '-C' + r + ',"0.00"),' +
                    'IF(D' + r + '-C' + r + '&lt;0,TEXT(D' + r + ',"#,##0.00")&amp;"   "&amp;"&#9660; "&amp;TEXT(C' + r + '-D' + r + ',"0.00"),' +
                    '"&#8211;")))';
                return '<c r="E' + row + '"' + attrs + '><f>' + f + '</f>';
            });
        },

        // Đồng bộ title/legend/cache của chart 1 theo 2 mốc
        patchChart(xml, from, to) {
            const oldShort = shortDate(from.scannedDate);
            const newShort = shortDate(to.scannedDate);

            xml = xml.replace(/<a:t>Department Storage:[^<]*<\/a:t>/,
                "<a:t>Department Storage: " + oldShort + " vs " + newShort + " (GB)</a:t>");

            let sIdx = 0;
            xml = xml.replace(/"Data at \d{1,2}\/\d{1,2}"/g,
                () => '"Data at ' + (sIdx++ === 0 ? oldShort : newShort) + '"');
            let vIdx = 0;
            xml = xml.replace(/<v>Data at \d{1,2}\/\d{1,2}<\/v>/g,
                () => "<v>Data at " + (vIdx++ === 0 ? oldShort : newShort) + "</v>");

            const codes = DriveLabels.list.filter(d => d.row <= 22);
            const buildCache = (snap) => {
                let pts = "";
                for (let i = 0; i < codes.length; i++) {
                    pts += '<pt idx="' + i + '"><v>' + SnapshotManager.valueOf(snap, codes[i].code) + "</v></pt>";
                }
                return '<numCache><formatCode>#,##0.00</formatCode><ptCount val="' + codes.length + '"/>' + pts + "</numCache>";
            };
            let n = 0;
            xml = xml.replace(/<numCache>[\s\S]*?<\/numCache>/g, () => buildCache(n++ === 0 ? from : to));
            return xml;
        },

        // Đọc lịch sử đã nhúng trong một file .xlsx do tool xuất trước đó
        async readSnapshots(arrayBuffer) {
            const zip = await JSZip.loadAsync(arrayBuffer);
            let customXml;
            try { customXml = await zip.file("docProps/custom.xml").async("string"); }
            catch (e) { return []; }
            const raw = getCustomProperty(customXml, "DashboardSnapshots");
            if (raw) {
                try {
                    const parsed = JSON.parse(raw);
                    if (parsed && Array.isArray(parsed.snapshots)) return parsed.snapshots;
                } catch (e) { /* ignore */ }
            }
            // tương thích file cũ dùng khoá DashboardState
            const legacy = getCustomProperty(customXml, "DashboardState");
            if (legacy) {
                try {
                    const p = JSON.parse(legacy);
                    const out = [];
                    if (p && p.baselineDate) out.push({ id: SnapshotManager.idOf(p.baselineDate, "00:00"), scannedAt: p.baselineDate + " 00:00", scannedDate: p.baselineDate, scannedTime: "00:00", total: 0, drives: p.baseline || {}, recycle: null });
                    if (p && p.currentDate) out.push({ id: SnapshotManager.idOf(p.currentDate, p.currentTime || "00:00"), scannedAt: p.currentDate + " " + (p.currentTime || "00:00"), scannedDate: p.currentDate, scannedTime: p.currentTime || "00:00", total: 0, drives: p.current || {}, recycle: null });
                    return out;
                } catch (e) { /* ignore */ }
            }
            return [];
        },

        download(blob, filename) {
            const url = URL.createObjectURL(blob);
            const a = document.createElement("a");
            a.href = url; a.download = filename;
            document.body.appendChild(a); a.click(); document.body.removeChild(a);
            URL.revokeObjectURL(url);
        }
    };

    // =====================================================================
    // 3. UTILS
    // =====================================================================
    const Utils = {
        formatDateTime() {
            const now = new Date();
            const pad = (num) => String(num).padStart(2, "0");
            return `${pad(now.getHours())}:${pad(now.getMinutes())} ${pad(now.getDate())}/${pad(now.getMonth() + 1)}`;
        },
        bytesToGB(bytes) {
            return bytes / Math.pow(1024, 3);
        },
        isSystemItem(name) {
            return /^_\$.*\$_$/.test(name) || /^_\$.*/.test(name);
        },
        formatBytes(bytes) {
            const value = Number(bytes) || 0;
            if (value <= 0) return "0 B";
            const units = ["B", "KB", "MB", "GB", "TB"];
            let i = 0;
            let v = value;
            while (v >= 1024 && i < units.length - 1) {
                v /= 1024;
                i++;
            }
            return `${v.toFixed(i === 0 ? 0 : 2)} ${units[i]}`;
        },
        escapeHtml(str) {
            return String(str)
                .replace(/&/g, "&amp;")
                .replace(/</g, "&lt;")
                .replace(/>/g, "&gt;")
                .replace(/"/g, "&quot;")
                .replace(/'/g, "&#039;");
        },
        formatIsoToVN(isoString) {
            if (!isoString) return "";
            try {
                const date = new Date(isoString);
                const pad = (n) => String(n).padStart(2, '0');
                return `${pad(date.getDate())}/${pad(date.getMonth() + 1)}/${date.getFullYear()} ${pad(date.getHours())}:${pad(date.getMinutes())}`;
            } catch (e) {
                return isoString;
            }
        }
    };

    // =====================================================================
    // 4. GRAPH API (Bổ sung JSON Batching)
    // =====================================================================
    const GraphAPI = {
        MAX_RETRIES: 3,
        TOKEN_EXPIRED_MSG: 'Token đã hết hạn hoặc chưa hợp lệ (401).\n👉 Vui lòng bấm nút "Access token" trên thanh công cụ Graph Explorer (hoặc chạy thử 1 truy vấn bất kỳ) để lấy token mới, sau đó quét lại.',

        // GET kèm auto-retry khi bị throttle (429/503) và phát hiện token hết hạn (401)
        async request(url, options = {}, attempt = 0) {
            const token = TokenManager.getToken();
            const headers = Object.assign({ Authorization: `Bearer ${token}` }, options.headers || {});

            let res;
            try {
                res = await TokenManager.originalFetch(url, Object.assign({}, options, { headers }));
            } catch (err) {
                if (err && err.name === "AbortError") throw new Error("TaskAborted");
                throw err;
            }

            if (res.status === 401) {
                TokenManager.invalidate();
                throw new Error(this.TOKEN_EXPIRED_MSG);
            }

            if ((res.status === 429 || res.status === 503) && attempt < this.MAX_RETRIES) {
                const waitSec = parseInt(res.headers.get("Retry-After"), 10);
                const delayMs = (Number.isFinite(waitSec) && waitSec > 0 ? waitSec : Math.pow(2, attempt) * 2) * 1000;
                await new Promise(resolve => setTimeout(resolve, delayMs));
                return this.request(url, options, attempt + 1);
            }

            return res;
        },

        // Hàm xử lý JSON Batching nâng cao cho MS Graph (Tối đa 20 requests/batch)
        async batchRequest(requests, options = {}) {
            const token = TokenManager.getToken();
            const url = "https://graph.microsoft.com/v1.0/$batch";
            const init = Object.assign({}, options, {
                method: "POST",
                headers: {
                    "Authorization": `Bearer ${token}`,
                    "Content-Type": "application/json"
                },
                body: JSON.stringify({ requests })
            });

            let res;
            try {
                res = await TokenManager.originalFetch(url, init);
            } catch (err) {
                if (err && err.name === "AbortError") throw new Error("TaskAborted");
                throw err;
            }

            if (res.status === 401) {
                TokenManager.invalidate();
                throw new Error(this.TOKEN_EXPIRED_MSG);
            }
            return res;
        },

        async resolveSiteId(siteUrl) {
            const url = new URL(siteUrl);
            const hostname = url.hostname;
            const path = url.pathname.replace(/\/$/, "");
            const graphUrl = `https://graph.microsoft.com/v1.0/sites/${hostname}:${path}`;

            const res = await this.request(graphUrl);
            if (!res.ok) throw new Error("Không tìm thấy Site-ID.");
            return await res.json();
        },

        async getDrives(siteId) {
            const url = `https://graph.microsoft.com/v1.0/sites/${siteId}/drives?\$select=name,id,webUrl`;
            const res = await this.request(url);
            if (!res.ok) {
                throw new Error(res.status === 403
                    ? "Tài khoản không có quyền truy cập Site này (403)."
                    : `Không tải được danh sách Drive (HTTP ${res.status}).`);
            }
            const data = await res.json();
            return (data.value || []).filter(d => !/^_\$.*/.test(d.name));
        },

        // Lấy nốt các trang tiếp theo khi response của Batch trả về @odata.nextLink
        async followPaging(firstBody) {
            let items = firstBody.value || [];
            let url = firstBody["@odata.nextLink"] || null;
            while (url) {
                const res = await this.request(url);
                if (!res.ok) break;
                const data = await res.json();
                items = items.concat(data.value || []);
                url = data["@odata.nextLink"] || null;
            }
            return items;
        },

        async getFolderChildren(driveId, itemId, abortSignal = null) {
            let results = [];
            let url = `https://graph.microsoft.com/v1.0/drives/${driveId}/items/${itemId}/children?\$select=id,name,size,folder,webUrl,lastModifiedDateTime&\$top=200`;
            const options = abortSignal ? { signal: abortSignal } : {};

            while (url) {
                const res = await this.request(url, options);
                if (!res.ok) throw new Error("Không thể tải dữ liệu thư mục.");
                const data = await res.json();
                results = results.concat(data.value || []);
                url = data["@odata.nextLink"] || null;
            }
            return results;
        }
    };

    // =====================================================================
    // 5. STYLE MANAGER
    // =====================================================================
    const StyleManager = {
        // BASE_CSS đã tách sang gist gx-style.js (window.GX_STYLES)

        inject(features) {
            if (document.getElementById("gx-toolkit-styles")) return;
            const extraCss = features.map(f => (typeof f.styles === "string" ? f.styles : "")).join("\n");
            const style = document.createElement("style");
            style.id = "gx-toolkit-styles";
            style.textContent = (window.GX_STYLES || "") + "\n" + extraCss;
            document.head.appendChild(style);
        }
    };

    // =====================================================================
    // 6. PANEL HOST
    // =====================================================================
    // Mũi tên sổ xuống của nửa phải nút (xoay 180° khi menu mở — xem .styles của feature)
    const GX_CHEVRON_SVG = '<svg width="12" height="12" viewBox="0 0 24 24" fill="none" ' +
        'stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round" ' +
        'aria-hidden="true"><polyline points="6 9 12 15 18 9"></polyline></svg>';

    class PanelHost {
        constructor(feature) {
            this.feature = feature;
            this.panelEl = null;
            this.minibarEl = null;
            this.toolbarContainer = null;
        }

        mount(anchorBtn) {
            this._createToolbarButton(anchorBtn);
            this._createPanel();
            this._injectResizeHandles();
            this._createMinibar();
            this._bindCommonEvents();
            this._initResizeLogic();

            if (typeof this.feature.bindEvents === "function") {
                this.feature.bindEvents(this.panelEl, this.minibarEl, this);
            }
        }

        _createToolbarButton(anchorBtn) {
            const container = document.createElement("div");
            container.className = "gx-split-btn-container";

            const mainBtn = document.createElement("button");
            mainBtn.type = "button";
            // KHÔNG clone class của Graph Explorer (fui-Tab: display:grid, min-width:96px,
            // padding:6px) — 2 nửa sẽ lệch nhau. Style tự chứa trong .styles của feature.
            mainBtn.className = "gx-btn-main";
            mainBtn.style.margin = "0";
            mainBtn.title = this.feature.buttonLabel;
            mainBtn.innerHTML = '<span class="gx-toolbar-btn" style="margin:0;">' +
                (this.feature.icon || "") +
                "<span>" + this.feature.buttonLabel + "</span></span>";

            container.appendChild(mainBtn);

            // Nửa phải của nút: mũi tên sổ xuống (▼) + menu các hành động phụ.
            const items = Array.isArray(this.feature.dropdownItems) ? this.feature.dropdownItems : [];
            if (items.length) {
                const toggle = document.createElement("button");
                toggle.type = "button";
                toggle.className = "gx-btn-dropdown-toggle";
                toggle.style.margin = "0";
                toggle.setAttribute("aria-haspopup", "menu");
                toggle.setAttribute("aria-expanded", "false");
                toggle.setAttribute("aria-label", "Tuỳ chọn khác");
                toggle.title = "Tuỳ chọn khác";
                toggle.innerHTML = GX_CHEVRON_SVG;

                const menu = document.createElement("div");
                menu.className = "gx-dropdown-menu";
                menu.setAttribute("role", "menu");
                menu.innerHTML = items.map((it, idx) => {
                    const badge = it.icon ? `<span class="gx-dd-badge">${it.icon}</span>` : "";
                    const desc = it.desc ? `<span class="gx-dd-desc">${it.desc}</span>` : "";
                    return `<button type="button" class="gx-dropdown-item" role="menuitem" data-idx="${idx}">` +
                        badge +
                        '<span class="gx-dd-text">' +
                        `<span class="gx-dd-title">${it.title}</span>` +
                        desc +
                        "</span></button>";
                }).join("");

                container.appendChild(toggle);
                container.appendChild(menu);
                this.dropdownToggle = toggle;
                this.dropdownMenu = menu;
            }

            anchorBtn.insertAdjacentElement("afterend", container);
            this.toolbarContainer = container;
            this.mainBtn = mainBtn;
        }

        _createPanel() {
            const panel = document.createElement("div");
            panel.id = `gx-panel-${this.feature.id}`;
            panel.className = "gx-panel";
            panel.innerHTML = `
                <div class="gx-panel-header">
                    <div class="gx-panel-title">${this.feature.title}</div>
                    <div class="gx-panel-actions">
                        <span class="gx-panel-btn-min" data-action="minimize" title="Thu nhỏ">—</span>
                    </div>
                </div>
                <div class="gx-panel-body">
                    ${this.feature.renderBody()}
                </div>
            `;
            document.body.appendChild(panel);
            this.panelEl = panel;
        }

        _injectResizeHandles() {
            const hTop = document.createElement("div");
            hTop.className = "gx-resizable-handle gx-handle-top";
            const hLeft = document.createElement("div");
            hLeft.className = "gx-resizable-handle gx-handle-left";
            const hTopLeft = document.createElement("div");
            hTopLeft.className = "gx-resizable-handle gx-handle-topleft";

            this.panelEl.appendChild(hTop);
            this.panelEl.appendChild(hLeft);
            this.panelEl.appendChild(hTopLeft);
        }

        _createMinibar() {
            const minibar = document.createElement("div");
            minibar.id = `gx-minibar-${this.feature.id}`;
            minibar.className = "gx-minibar";
            minibar.style.display = "none";
            minibar.innerHTML = `
                <div class="gx-mini-dot"></div>
                <span>${this.feature.shortTitle || this.feature.title}:</span>
                <span class="gx-mini-status">${this.feature.currentStatus || ""}</span>
            `;
            document.body.appendChild(minibar);
            this.minibarEl = minibar;
        }

        _bindCommonEvents() {
            this.mainBtn.addEventListener("click", (e) => {
                e.preventDefault();
                this.show();
                if (typeof this.feature.onShow === "function") {
                    this.feature.onShow(this.panelEl, this.minibarEl, this);
                }
            });

            this.panelEl.querySelector('[data-action="minimize"]').onclick = () => this.minimize();
            this.minibarEl.onclick = () => this.show();

            // Menu sổ xuống của nút quét: mở/đóng, chọn item, đóng khi bấm ra ngoài / Esc.
            if (this.dropdownToggle && this.dropdownMenu) {
                const menu = this.dropdownMenu;
                const toggle = this.dropdownToggle;
                const setOpen = (open) => {
                    menu.classList.toggle("show", open);
                    toggle.setAttribute("aria-expanded", open ? "true" : "false");
                };
                this.setDropdownOpen = setOpen;

                toggle.addEventListener("click", (e) => {
                    e.preventDefault();
                    e.stopPropagation();
                    setOpen(!menu.classList.contains("show"));
                });

                menu.addEventListener("click", (e) => {
                    const itemEl = e.target.closest(".gx-dropdown-item");
                    if (!itemEl) return;
                    const item = (this.feature.dropdownItems || [])[Number(itemEl.dataset.idx)];
                    setOpen(false);
                    if (item && typeof item.action === "function") {
                        item.action.call(this.feature, this);
                    }
                });

                document.addEventListener("click", (e) => {
                    if (!this.toolbarContainer.contains(e.target)) setOpen(false);
                });

                document.addEventListener("keydown", (e) => {
                    if (e.key === "Escape") setOpen(false);
                });
            }
        }

        _initResizeLogic() {
            const panel = this.panelEl;
            let isResizing = false;
            let currentHandle = null;
            let startWidth, startHeight, startX, startY;

            panel.addEventListener("mousedown", (e) => {
                const handle = e.target.closest(".gx-resizable-handle");
                if (!handle) return;

                isResizing = true;
                currentHandle = handle;
                startWidth = panel.offsetWidth;
                startHeight = panel.offsetHeight;
                startX = e.clientX;
                startY = e.clientY;

                document.body.style.userSelect = "none";
                e.preventDefault();
            });

            document.addEventListener("mousemove", (e) => {
                if (!isResizing) return;
                const dx = e.clientX - startX;
                const dy = e.clientY - startY;

                if (currentHandle.classList.contains("gx-handle-left") || currentHandle.classList.contains("gx-handle-topleft")) {
                    panel.style.width = `${startWidth - dx}px`;
                }
                if (currentHandle.classList.contains("gx-handle-top") || currentHandle.classList.contains("gx-handle-topleft")) {
                    panel.style.height = `${startHeight - dy}px`;
                }
            });

            document.addEventListener("mouseup", () => {
                if (isResizing) {
                    isResizing = false;
                    currentHandle = null;
                    document.body.style.userSelect = "";
                }
            });
        }

        show() {
            this.panelEl.style.display = "flex";
            this.minibarEl.style.display = "none";
        }

        minimize() {
            this.panelEl.style.display = "none";
            this.minibarEl.style.display = "flex";
        }

        updateMiniStatus(text) {
            const el = this.minibarEl.querySelector(".gx-mini-status");
            if (el) el.textContent = text;
        }
    }

    // =====================================================================
    // 7. FEATURE: SharePoint Storage Analyzer (Tích hợp JSON Batching)
    // =====================================================================
    class StorageAnalyzerFeature {
        constructor() {
            this.id = "sp-storage-analyzer";
            this.title = "📊 Dung Lượng SharePoint";
            this.shortTitle = "Dung lượng SP";
            this.buttonLabel = "Tính Dung Lượng SP";
            this.icon = `<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M21.21 15.89A10 10 0 1 1 8 2.83"></path><path d="M22 12A10 10 0 0 0 12 2v10z"></path></svg>`;

            // Menu sổ xuống cạnh nút quét. Thêm hành động mới = thêm 1 item ở đây.
            this.dropdownItems = [
                {
                    icon: "👥",
                    title: "Xuất ARS",
                    desc: "All User ARS + Deprovision → tab viewer, xuất Excel",
                    action: (host) => this.exportArsWorkflow(host)
                }
            ];

            this.lastDriveSizes = [];
            this.lastTotalGb = 0;
            this.scanTimestamp = "";
            this.currentStatus = "Chờ quét...";

            this.currentView = "list";
            this.activeDriveId = null;
            this.activeDriveName = "";
            this.driveTrees = {};

            this.recycleBinCount = 0;
            this.recycleBinTotalBytes = 0;
            this.siteFullId = null;
            this.isRecycleBinScanned = false;
            this.excludedDrives = [];   // tên các drive bị EXCLUDE_DRIVES loại ở lần quét này

            // Trạng thái ẩn/hiện cột của Tree view (lưu localStorage)
            this.hiddenCols = this.loadColumnPrefs();

            // Trạng thái sắp xếp Tree view: "size" | "date" và "desc" | "asc"
            const sortPrefs = this.loadSortPrefs();
            this.sortKey = sortPrefs.key;
            this.sortDir = sortPrefs.dir;
        }

        // Tên drive có nằm trong EXCLUDE_DRIVES không (hỗ trợ "ABC*")
        isExcludedDrive(name) {
            const n = String(name || "").trim().toUpperCase();
            if (!n) return false;
            return EXCLUDE_DRIVES.some(raw => {
                const pat = String(raw || "").trim().toUpperCase();
                if (!pat) return false;
                return pat.endsWith("*") ? n.startsWith(pat.slice(0, -1)) : n === pat;
            });
        }

        loadColumnPrefs() {
            try {
                const raw = JSON.parse(ConfigStore.get("sp_tree_hidden_cols", "{}"));
                return {
                    date: !!raw.date,
                    size: !!raw.size,
                    bar: !!raw.bar
                };
            } catch (e) {
                return { date: false, size: false, bar: false };
            }
        }

        saveColumnPrefs() {
            ConfigStore.set("sp_tree_hidden_cols", JSON.stringify(this.hiddenCols));
        }

        loadSortPrefs() {
            try {
                const raw = JSON.parse(ConfigStore.get("sp_tree_sort", "{}"));
                return {
                    key: raw.key === "date" ? "date" : "size",
                    dir: raw.dir === "asc" ? "asc" : "desc"
                };
            } catch (e) {
                return { key: "size", dir: "desc" };
            }
        }

        saveSortPrefs() {
            ConfigStore.set("sp_tree_sort", JSON.stringify({ key: this.sortKey, dir: this.sortDir }));
        }

        // Sắp xếp node theo chế độ đang chọn; item không có ngày luôn nằm cuối
        sortNodes(nodes) {
            const mul = this.sortDir === "asc" ? 1 : -1;
            return [...nodes].sort((a, b) => {
                if (this.sortKey === "date") {
                    const ta = Date.parse(a.modifiedRaw || "");
                    const tb = Date.parse(b.modifiedRaw || "");
                    const aMissing = Number.isNaN(ta);
                    const bMissing = Number.isNaN(tb);
                    if (aMissing && bMissing) return b.size - a.size;
                    if (aMissing) return 1;
                    if (bMissing) return -1;
                    if (ta !== tb) return (ta - tb) * mul;
                }
                return (a.size - b.size) * mul;
            });
        }

        applyColumnVisibility(treeViewEl) {
            if (!treeViewEl) return;
            treeViewEl.classList.toggle("col-hidden-date", this.hiddenCols.date);
            treeViewEl.classList.toggle("col-hidden-size", this.hiddenCols.size);
            treeViewEl.classList.toggle("col-hidden-bar", this.hiddenCols.bar);
            /*
            treeViewEl.querySelectorAll(".sp-col-chip").forEach(chip => {
                chip.classList.toggle("active", !this.hiddenCols[chip.dataset.col]);
            });
            */
            treeViewEl.querySelectorAll(".sp-sort-chip").forEach(chip => {
                const isActive = this.sortKey === chip.dataset.key;
                chip.classList.toggle("active", isActive);
                const arrow = chip.querySelector(".sp-sort-dir");
                if (arrow) arrow.textContent = isActive ? (this.sortDir === "asc" ? "↑" : "↓") : "";
            });
        }

        get styles() {
            // CSS .sp-* đã tách sang gist gx-style.js (gộp trong window.GX_STYLES).
            // Chỉ bổ sung chỉnh sửa cho UI mới: nút tách + nút xuất báo cáo.
            return [
                // Split button tự chứa: 2 nửa cùng chiều cao, cùng viền, cùng bo góc ngoài.
                ".gx-split-btn-container { display: inline-flex; align-items: stretch; vertical-align: middle; margin-left: 8px; }",
                ".gx-split-btn-container > button { box-sizing: border-box; height: 32px; margin: 0 !important; padding: 0 12px !important; display: inline-flex; align-items: center; justify-content: center; gap: 6px; font-family: inherit; font-size: 14px; font-weight: 600; line-height: 1; color: #fff !important; background: var(--control-accent-color, #0f6cbd) !important; border: 1px solid var(--control-accent-color, #0f6cbd) !important; cursor: pointer; }",
                ".gx-split-btn-container > button:hover { background: var(--control-accent-color-hover, #106ebe) !important; border-color: var(--control-accent-color-hover, #106ebe) !important; }",
                ".gx-btn-main { border-radius: 4px 0 0 4px !important; border-right: 0 !important; min-width: 0 !important; }",
                ".gx-split-btn-container > .gx-btn-dropdown-toggle { width: 30px; min-width: 30px !important; padding: 0 !important; border-left: 0 !important; border-radius: 0 4px 4px 0 !important; }",
                ".gx-btn-dropdown-toggle svg { display: block; }",
                ".gx-split-btn-container .gx-dropdown-menu { left: 0; right: auto; }",
                ".gx-dropdown-item .gx-dd-desc { color: #5b6472; }",
                ".gx-btn-dropdown-toggle svg { transition: transform .15s ease; }",
                ".gx-btn-dropdown-toggle[aria-expanded=\"true\"] svg { transform: rotate(180deg); }",
                ".sp-footer-actions .sp-copy-btn { border-radius: 8px !important; }",
                ".sp-footer-actions .sp-export-btn { margin-left: 8px; background: #1e9e54 !important; }",
                ".sp-footer-actions .sp-export-btn:hover { background: #178a48 !important; }"
            ].join("\n");
        }

        renderBody() {
            if (!window.GX_HTML || typeof window.GX_HTML.renderBody !== "function") {
                return '<div class="gx-error">Không tải được gx-html.js</div>';
            }
            // `this` chính là instance feature (class này không có property .feature)
            return window.GX_HTML.renderBody(this);
        }

        renderError(title, desc, icon) {
            if (!window.GX_HTML || typeof window.GX_HTML.renderError !== "function") {
                return '<div class="gx-error">Không tải được gx-html.js</div>';
            }
            return window.GX_HTML.renderError(title, desc, icon);
        }

        renderModernList(container) {
            const visualSorted = [...this.lastDriveSizes].sort((a, b) => b.gb - a.gb);
            let html = `<div class="sp-list-container">`;

            visualSorted.forEach(item => {
                const driveUrl = item.webUrl || "#";
                html += `
                    <div class="sp-card-row" data-drive-id="${Utils.escapeHtml(item.id)}" data-drive-name="${Utils.escapeHtml(item.name)}">
                        <div class="sp-card-info">
                            <a href="${driveUrl}" target="_blank" rel="noopener noreferrer" class="sp-drive-link-anchor" title="Mở Drive trên SharePoint (Tab mới)">
                                <div class="sp-drive-icon">📁</div>
                                <div class="sp-drive-name">${Utils.escapeHtml(item.name)}</div>
                            </a>
                        </div>
                        <div class="sp-card-actions">
                            <div class="sp-badge-size">${item.gb.toFixed(2)} GB</div>
                            <button class="sp-tree-open-btn" title="Xem cấu trúc thư mục">🌳</button>
                        </div>
                    </div>
                `;
            });

            if (this.isRecycleBinScanned) {
                const binGb = Utils.bytesToGB(this.recycleBinTotalBytes);
                const binCount = this.recycleBinCount;
                const share = this.lastTotalGb > 0 ? ((binGb / this.lastTotalGb) * 100) : 0;
                const sub = binCount === 0
                    ? "Thùng rác đang trống"
                    : `${binCount} mục trong thùng rác`;
                html += `
                    <div class="sp-card-row sp-row-trash">
                        <div class="sp-card-info">
                            <div class="sp-trash-icon">🗑️</div>
                            <div>
                                <div class="sp-trash-title">Recycle Bin</div>
                                <div class="sp-trash-sub">${sub}</div>
                            </div>
                        </div>
                        <div class="sp-card-actions">
                            <div class="sp-badge-size">${binGb.toFixed(2)} GB</div>
                        </div>
                    </div>
                `;
            }

            html += `</div>`;
            container.innerHTML = html;
        }

        onShow(panelEl, minibarEl, host) {
            this.startAnalyzing(panelEl, minibarEl, host);
        }

        bindEvents(panelEl, minibarEl, host) {
            // (g) Guard null: element nào thiếu thì bỏ qua listener thay vì crash
            const bind = (el, ev, fn) => { if (el) el.addEventListener(ev, fn); };

            // HTML footer do gx-html.js cung cấp: bỏ nút ▼ + menu xuất cũ
            panelEl.querySelectorAll(".sp-copy-dropdown-toggle, .sp-copy-dropdown-menu")
                .forEach(el => el.remove());

            const copyBtn = panelEl.querySelector(".sp-copy-btn");
            const footerActions = panelEl.querySelector(".sp-footer-actions");

            // Nút xuất báo cáo: nằm trong footer nên chỉ hiện sau khi quét xong
            let exportBtn = panelEl.querySelector(".sp-export-btn");
            if (footerActions && !exportBtn) {
                exportBtn = document.createElement("button");
                exportBtn.className = "sp-copy-btn sp-export-btn";
                exportBtn.textContent = "📊 Xuất báo cáo Excel";
                footerActions.appendChild(exportBtn);
            }

            bind(copyBtn, "click", () => {
                this.copyResultsToClipboard(panelEl);
            });

            bind(exportBtn, "click", () => {
                this.exportReportWorkflow();
            });

            bind(panelEl.querySelector(".sp-result"), "click", (e) => {
                const btn = e.target.closest(".sp-tree-open-btn");
                if (!btn) return;
                const row = btn.closest(".sp-card-row");
                this.openTreeView(panelEl, row.dataset.driveId, row.dataset.driveName);
            });

            bind(panelEl.querySelector(".sp-back-btn"), "click", () => {
                this.showListView(panelEl);
            });

            bind(panelEl.querySelector(".sp-tree-container"), "click", (e) => {
                const toggle = e.target.closest(".sp-tree-toggle");
                if (toggle) {
                    e.preventDefault();
                    e.stopPropagation();

                    const nodeEl = e.target.closest(".sp-tree-node");
                    if (nodeEl && nodeEl.classList.contains("sp-tree-folder")) {
                        toggle.classList.toggle("sp-tree-toggle-expanded");

                        setTimeout(() => {
                            this.toggleNode(panelEl, nodeEl.dataset.itemId);
                        }, 180);
                    }
                    return;
                }
            });

            // Chip ẩn/hiện cột trong Tree view
            /*panelEl.querySelector(".sp-col-chips").addEventListener("click", (e) => {
                const chip = e.target.closest(".sp-col-chip");
                if (!chip) return;
                const col = chip.dataset.col;
                if (!(col in this.hiddenCols)) return;

                this.hiddenCols[col] = !this.hiddenCols[col];
                this.saveColumnPrefs();
                this.applyColumnVisibility(panelEl.querySelector(".sp-view-tree"));
            });
            */
            // Nhóm sắp xếp: bấm chip đang bật -> đảo chiều ↑/↓; bấm chip kia -> chuyển cột (mặc định giảm dần)
            bind(panelEl.querySelector(".sp-sort-group"), "click", (e) => {
                const chip = e.target.closest(".sp-sort-chip");
                if (!chip) return;

                if (this.sortKey === chip.dataset.key) {
                    this.sortDir = this.sortDir === "desc" ? "asc" : "desc";
                } else {
                    this.sortKey = chip.dataset.key;
                    this.sortDir = "desc";
                }

                this.saveSortPrefs();
                const treeViewEl = panelEl.querySelector(".sp-view-tree");
                this.applyColumnVisibility(treeViewEl);

                // Re-render ngay từ dữ liệu đã cache trong driveTrees (không gọi lại API)
                const tree = this.driveTrees[this.activeDriveId];
                if (tree && this.currentView === "tree") {
                    this.renderTree(treeViewEl.querySelector(".sp-tree-wrapper-inner"), tree.rootNodes);
                }
            });
        }

        // ===== XUẤT ARS (module gx-ars.js) =====
        // Mở tab viewer rồi lấy All User ARS + Deprovision User qua Graph, đổ vào viewer
        // (search / filter / sort / xuất Excel 3 sheet). Chỉ đọc, không đụng SharePoint.
        async exportArsWorkflow(host) {
            if (!window.GX_ARS || typeof window.GX_ARS.run !== "function") {
                alert("Thiếu module ARS (gx-ars.js). Cài lại bản toolkit mới rồi thử lại.");
                return;
            }

            let win;
            try {
                win = window.open("about:blank", "_blank");
                if (!win) throw new Error("Trình duyệt chặn popup. Cho phép popup từ trang này.");
            } catch (e) {
                alert(e.message || String(e));
                return;
            }
            window.GX_ARS.writeLoadingPage(win);

            const toggle = host && host.dropdownToggle;
            const setStatus = (text) => {
                this.currentStatus = text;
                if (host) host.updateMiniStatus(text);
                if (toggle) toggle.title = text;
            };

            if (toggle) { toggle.disabled = true; toggle.style.opacity = "0.7"; }
            try {
                setStatus("⏳ Đang xuất ARS…");
                const res = await window.GX_ARS.run(setStatus, win);
                setStatus(`✓ ARS ${res.arsCount} · Deprovision ${res.deproCount}`);
            } catch (err) {
                console.error("[GX Toolkit] Xuất ARS lỗi:", err);
                const msg = err && err.message ? err.message : String(err);
                setStatus("✗ " + msg);
                try {
                    win.document.body.innerHTML =
                        '<div style="margin:0;padding:40px;background:#1b1b1f;color:#f66f7e;' +
                        'font-family:-apple-system,sans-serif;font-size:14px;min-height:100vh;box-sizing:border-box;' +
                        'white-space:pre-wrap;">✗ Lỗi: ' + window.GX_ARS.escapeHtml(msg) + "</div>";
                } catch (_) { /* tab viewer đã bị đóng */ }
            } finally {
                if (toggle) { toggle.disabled = false; toggle.style.opacity = "1"; }
            }
        }

        // ===== XUẤT BÁO CÁO EXCEL =====
        // Quét xong -> bấm "Xuất báo cáo Excel" -> dán vùng A4:E24 của file cũ
        // -> lấy cột D làm mốc cũ -> vá vào file mẫu và tải về.
        async exportReportWorkflow() {
            if (!this.lastDriveSizes || this.lastDriveSizes.length === 0) {
                alert("Chưa có dữ liệu quét. Hãy bấm 'Tính Dung Lượng SP' trước.");
                return;
            }

            const pasted = await this.promptMultiline(
                "Nhập mốc quét CŨ",
                "Mở file Excel báo cáo cũ -> chọn vùng A4:E24 -> Ctrl+C -> dán vào đây (Ctrl+V).\n" +
                "Tool sẽ lấy số liệu ở cột D (Data At) làm mốc cũ để so sánh.",
                "",
                "Xuất báo cáo"
            );
            if (pasted === null) return;
            if (!pasted.trim()) {
                alert("Chưa dán dữ liệu vùng A4:E24.");
                return;
            }

            let from;
            try {
                from = SnapshotManager.fromReportRange(pasted);
            } catch (e) {
                alert("Không đọc được vùng A4:E24:\n" + e.message);
                return;
            }

            SnapshotManager.remoteSnapshot = from;
            this.renderSnapshotBar(document.querySelector(".gx-panel"));

            const to = SnapshotManager.currentSnapshot || SnapshotManager.build(
                this.lastDriveSizes,
                this.scanTimestamp,
                this.recycleBinCount,
                Utils.bytesToGB(this.recycleBinTotalBytes)
            );

            // Drive bị loại trừ mà vẫn có dòng trong báo cáo: giữ số liệu mốc cũ
            // để cột D không tụt về 0 (báo cáo không bị "giảm ảo")
            for (const d of DriveLabels.list) {
                if (to.drives[d.code] != null) continue;
                const excluded = this.isExcludedDrive(d.code) || this.isExcludedDrive(d.driveLabel);
                if (excluded && from.drives[d.code] != null) {
                    to.drives[d.code] = from.drives[d.code];
                }
            }

            const progress = this.showProgressModal("Đang tạo báo cáo Excel...", () => {});
            try {
                progress.update(30, "Đang vá số liệu vào file mẫu...");
                const result = await ExcelBuilder.buildBlob(from, to);
                progress.update(90, "Đang đóng gói file...");

                const fname = "SharePoint_Storage_Dashboard_" + to.scannedDate.split("/").join("") + ".xlsx";
                ExcelBuilder.download(result.blob, fname);
                progress.close();

                let delta = 0;
                for (const d of DriveLabels.list) {
                    delta += SnapshotManager.valueOf(to, d.code) - SnapshotManager.valueOf(from, d.code);
                }
                const dir = delta > 0.004
                    ? ("tăng " + delta.toFixed(2))
                    : (delta < -0.004 ? ("giảm " + (-delta).toFixed(2)) : "không đổi");
                alert("Đã xuất " + fname + "\n\nSo sánh: " + from.scannedAt + " -> " + to.scannedAt +
                    "\nTổng chênh lệch: " + dir + " GB");
            } catch (e) {
                progress.close();
                alert("Xuất báo cáo thất bại: " + e.message);
            }
        }

        // Hộp dán nội dung nhiều dòng (textarea) — prompt() của trình duyệt chỉ 1 dòng
        promptMultiline(title, hint, prefill, okLabel) {
            return new Promise((resolve) => {
                const overlay = document.createElement("div");
                overlay.className = "gx-progress-overlay";
                overlay.innerHTML =
                    '<div class="gx-prompt-box">' +
                        '<div class="gx-prompt-title">' + Utils.escapeHtml(title) + '</div>' +
                        '<div class="gx-prompt-hint">' + Utils.escapeHtml(hint || "") + '</div>' +
                        '<textarea class="gx-prompt-textarea" spellcheck="false" placeholder="Dán vùng A4:E24 vào đây... (Ctrl+V)"></textarea>' +
                        '<div class="gx-prompt-actions">' +
                            '<button class="gx-prompt-cancel">Huỷ</button>' +
                            '<button class="gx-prompt-ok">' + Utils.escapeHtml(okLabel || "OK") + '</button>' +
                        '</div>' +
                    '</div>';
                document.body.appendChild(overlay);

                const ta = overlay.querySelector(".gx-prompt-textarea");
                ta.value = prefill || "";
                ta.focus();
                if (prefill) ta.select();

                const done = (val) => { overlay.remove(); resolve(val); };
                overlay.querySelector(".gx-prompt-cancel").onclick = () => done(null);
                overlay.querySelector(".gx-prompt-ok").onclick = () => done(ta.value);
                overlay.addEventListener("mousedown", (e) => { if (e.target === overlay) done(null); });
                ta.addEventListener("keydown", (e) => {
                    if (e.key === "Escape") { e.preventDefault(); done(null); }
                    if (e.key === "Enter" && (e.ctrlKey || e.metaKey)) { e.preventDefault(); done(ta.value); }
                });
            });
        }


        // Thanh hiển thị trạng thái mốc so sánh trong panel
        renderSnapshotBar(panelEl) {
            try {
                const host = panelEl || document;
                let bar = host.querySelector(".sp-snap-bar");
                if (!bar) {
                    bar = document.createElement("div");
                    bar.className = "sp-snap-bar";
                    bar.style.cssText = "font-size:12px;color:#6c757d;padding:6px 2px 2px;";
                    const target = host.querySelector(".sp-result") || host;
                    if (target && target.parentNode) target.parentNode.insertBefore(bar, target);
                }
                const oldS = SnapshotManager.remoteSnapshot;
                const cur = SnapshotManager.currentSnapshot;
                //bar.textContent = "Mốc cũ: " + (oldS ? oldS.scannedAt : "chưa có") +
                    //" — Mốc mới: " + (cur ? cur.scannedAt : "chưa quét");
            } catch (e) { /* panel may not be ready */ }
        }

        // Quét site theo JSON Batching; LUÔN quét kèm Thùng rác
        async startAnalyzing(panelEl, minibarEl, host) {
            const includeRecycleBin = true;
            const loadingEl = panelEl.querySelector(".sp-loading");
            const loadingText = panelEl.querySelector(".sp-loading-text");
            const resultEl = panelEl.querySelector(".sp-result");
            const footerEl = panelEl.querySelector(".sp-footer");

            if (!loadingEl || !loadingText || !resultEl || !footerEl) {
                console.error("[GX Toolkit] renderBody() thiếu element");
                return;
            }

            loadingEl.style.display = "flex";
            resultEl.innerHTML = "";
            footerEl.style.display = "none";

            this.lastDriveSizes = [];
            this.scanTimestamp = "";
            // Chỉ xoá dữ liệu rác khi thực sự quét rác; nếu không, giữ lại để
            // panel không hiển thị "undefined items" khi chỉ quét drive.
            if (includeRecycleBin) {
                this.recycleBinCount = 0;
                this.recycleBinTotalBytes = 0;
            }
            this.isRecycleBinScanned = includeRecycleBin;

            const updateStatus = (text) => {
                loadingText.textContent = text;
                this.currentStatus = text;
                host.updateMiniStatus(text);
            };

            if (!TokenManager.hasToken()) {
                updateStatus("Đang kết nối Microsoft Graph...");
                await TokenManager.ensureToken();
            }

            if (!TokenManager.hasToken()) {
                loadingEl.style.display = "none";
                resultEl.innerHTML = this.renderError(
                    "Yêu cầu đăng nhập",
                    'Vui lòng bấm nút "Access token" hoặc chạy thử 1 truy vấn bất kỳ trên Graph Explorer để kích hoạt.',
                    "⚠️"
                );
                updateStatus("Lỗi: Chưa có token");
                return;
            }

            try {
                const siteUrl = ConfigStore.get("sp_site_url", DEFAULT_SITE_URL);
                updateStatus(`Đang kết nối: ${siteUrl}...`);

                const site = await GraphAPI.resolveSiteId(siteUrl);
                this.siteFullId = site.id;

                const allDrives = await GraphAPI.getDrives(this.siteFullId);
                const drives = allDrives.filter(d => !this.isExcludedDrive(d.name));
                this.excludedDrives = allDrives
                    .filter(d => this.isExcludedDrive(d.name))
                    .map(d => d.name);
                if (this.excludedDrives.length) {
                    console.info("[GX Toolkit] Bỏ qua drive theo EXCLUDE_DRIVES:", this.excludedDrives);
                }
                let driveSizes = [];
                let totalBytes = 0;

                // ÁP DỤNG JSON BATCHING: Chia nhỏ mảng thành từng cụm tối đa 20 items
                const BATCH_SIZE = 20;
                for (let i = 0; i < drives.length; i += BATCH_SIZE) {
                    const chunk = drives.slice(i, i + BATCH_SIZE);

                    const buildBatchRequests = (driveList) => driveList.map((d) => ({
                        id: d.id,
                        method: "GET",
                        url: `/drives/${d.id}/root/children?\$select=name,size&\$top=200`
                    }));

                    updateStatus(`Quét Batch ổ đĩa (${i + 1} - ${Math.min(i + BATCH_SIZE, drives.length)} / ${drives.length})`
                        + (this.excludedDrives.length ? `\nBỏ qua ${this.excludedDrives.length} drive theo EXCLUDE_DRIVES` : ""));

                    // Gửi batch, tự retry các nhánh đĩa bị throttle (429/503) bên trong batch
                    let pendingDrives = chunk;
                    let pass = 0;

                    while (pendingDrives.length > 0 && pass <= GraphAPI.MAX_RETRIES) {
                        const batchRes = await GraphAPI.batchRequest(buildBatchRequests(pendingDrives));
                        if (!batchRes.ok) throw new Error(`Gặp sự cố khi gửi dữ liệu Batch (HTTP ${batchRes.status}).`);

                        const batchData = await batchRes.json();
                        const throttled = [];

                        for (const response of batchData.responses) {
                            const driveObj = pendingDrives.find(d => d.id === response.id);
                            if (!driveObj) continue;

                            if (response.status === 200) {
                                // Hỗ trợ phân trang: response của batch có thể trả @odata.nextLink nếu >200 item gốc
                                const items = await GraphAPI.followPaging(response.body);
                                let used = 0;
                                for (const item of items) {
                                    if (Utils.isSystemItem(item.name)) continue;
                                    used += item.size || 0;
                                }
                                if (used > 0) {
                                    driveSizes.push({ id: driveObj.id, name: driveObj.name, gb: Utils.bytesToGB(used), bytes: used, webUrl: driveObj.webUrl });
                                    totalBytes += used;
                                }
                            } else if ((response.status === 429 || response.status === 503) && pass < GraphAPI.MAX_RETRIES) {
                                throttled.push(driveObj);
                            } else {
                                console.error(`Thất bại tại nhánh đĩa ${driveObj.name}. Mã trạng thái: ${response.status}`);
                            }
                        }

                        pendingDrives = throttled;
                        if (throttled.length > 0) {
                            pass++;
                            updateStatus(`⏳ ${throttled.length} drive bị giới hạn tốc độ, chờ 3s rồi thử lại...`);
                            await new Promise(resolve => setTimeout(resolve, 3000));
                        }
                    }
                }

                this.lastDriveSizes = driveSizes;
                this.scanTimestamp = Utils.formatDateTime();

                // Luôn quét Thùng rác; lỗi ở bước này không làm hỏng kết quả quét Drive
                updateStatus("Đang quét Thùng rác...");
                try {
                    // Chỉ lấy size (field duy nhất cần dùng) + $top tối đa phổ biến của Graph
                    let binUrl = "https://graph.microsoft.com/beta/sites/" + this.siteFullId +
                        "/recycleBin/items?$select=size&$top=999";

                    while (binUrl) {
                        let res = await GraphAPI.request(binUrl);
                        // Nếu tenant không nhận $top=999 thì hạ về 200 (mức an toàn phổ biến)
                        if (!res.ok && res.status === 400 && binUrl.indexOf("$top=999") !== -1) {
                            binUrl = binUrl.replace("$top=999", "$top=200");
                            res = await GraphAPI.request(binUrl);
                        }
                        if (!res.ok) {
                            console.error("Không thể lấy trang dữ liệu rác kế tiếp.");
                            break;
                        }
                        const data = await res.json();
                        const items = data.value || [];

                        this.recycleBinCount += items.length;

                        for (const item of items) {
                            this.recycleBinTotalBytes += item.size || 0;
                        }

                        updateStatus("Đang quét Thùng rác:\nĐã tìm thấy " + this.recycleBinCount +
                            " mục (~ " + Utils.formatBytes(this.recycleBinTotalBytes) + ")");
                        binUrl = data["@odata.nextLink"] || null;
                    }
                } catch (e) {
                    console.warn("[GX Toolkit] Không quét được Thùng rác:", e);
                    updateStatus("Không quét được Thùng rác — vẫn xuất báo cáo phần Drive.");
                }

                totalBytes += this.recycleBinTotalBytes;

                this.lastTotalGb = Utils.bytesToGB(totalBytes);

                loadingEl.style.display = "none";
                this.renderModernList(resultEl);
                footerEl.style.display = "flex";
                footerEl.querySelector(".sp-total-label").textContent = "Tổng cộng (đã gồm Thùng rác):";
                footerEl.querySelector(".sp-total-value").textContent = `${this.lastTotalGb.toFixed(2)} GB`;
                updateStatus("Đã quét xong (gồm Thùng rác)!"
                    + (this.excludedDrives.length ? ` · bỏ qua ${this.excludedDrives.length} drive` : ""));

                // Giữ kết quả quét thành mốc MỚI trong phiên (không chặn UI nếu lỗi)
                this.stashCurrentSnapshot(updateStatus, includeRecycleBin);

            } catch (error) {
                loadingEl.style.display = "none";
                resultEl.innerHTML = this.renderError("Xảy ra lỗi", error.message, "❌");
                updateStatus("Lỗi kết nối dữ liệu");
            }
        }

        // Dựng mốc MỚI từ kết quả quét vừa xong, chỉ giữ trong RAM phiên này
        stashCurrentSnapshot(updateStatus, includeRecycleBin) {
            try {
                const recycleGb = includeRecycleBin ? Utils.bytesToGB(this.recycleBinTotalBytes) : null;
                const snap = SnapshotManager.build(
                    this.lastDriveSizes,
                    this.scanTimestamp,
                    this.recycleBinCount,
                    recycleGb
                );
                SnapshotManager.currentSnapshot = snap;
                this.renderSnapshotBar(document.querySelector(".gx-panel"));
                /*const oldS = SnapshotManager.remoteSnapshot;
                updateStatus("Mốc mới: " + snap.scannedAt + "." + (oldS
                    ? " So với mốc cũ " + oldS.scannedAt + " — bấm 'Xuất báo cáo Excel' để xuất lại."
                    : " Bấm 'Xuất báo cáo Excel' để nhập mốc cũ và xuất báo cáo."));*/
            } catch (err) {
                console.error("stashCurrentSnapshot", err);
                updateStatus(`Quét xong nhưng dựng mốc mới thất bại: ${err.message}`);
            }
        }

        copyResultsToClipboard(panelEl) {
            if (!this.lastDriveSizes.length) return;
            const excelSorted = [...this.lastDriveSizes].sort((a, b) => a.name.localeCompare(b.name, "vi"));
            let text = `Scanned At: ${this.scanTimestamp}\n`;
            text += "Tên Drive\tDung lượng (GB)\n";
            excelSorted.forEach(item => {
                text += `${item.name}\t${item.gb.toFixed(2)}\n`;
            });

            if (this.isRecycleBinScanned) {
                text += `Recycle Bin (Thùng rác)\t${Utils.bytesToGB(this.recycleBinTotalBytes).toFixed(2)}\n`;
            }

            text += `TỔNG CỘNG\t${this.lastTotalGb.toFixed(2)}\n`;

            const btn = panelEl.querySelector(".sp-copy-btn");
            const original = btn.innerHTML;

            navigator.clipboard.writeText(text).then(() => {
                btn.innerHTML = "✅ Đã copy bảng TSV!";
                btn.classList.add("sp-copy-success");
                setTimeout(() => {
                    btn.innerHTML = original;
                    btn.classList.remove("sp-copy-success");
                }, 2500);
            }).catch(err => {
                alert("Không thể copy.");
            });
        }

        showListView(panelEl) {
            panelEl.querySelector(".sp-view-list").style.display = "flex";
            panelEl.querySelector(".sp-view-tree").style.display = "none";
            this.currentView = "list";
        }

        async openTreeView(panelEl, driveId, driveName) {
            this.currentView = "tree";
            this.activeDriveId = driveId;
            this.activeDriveName = driveName;

            const listView = panelEl.querySelector(".sp-view-list");
            const treeView = panelEl.querySelector(".sp-view-tree");
            const treeContainerInner = treeView.querySelector(".sp-tree-wrapper-inner");
            const treeLoading = treeView.querySelector(".sp-tree-loading");

            listView.style.display = "none";
            treeView.style.display = "flex";
            treeView.querySelector(".sp-tree-drive-name").textContent = driveName;
            this.applyColumnVisibility(treeView);

            if (this.driveTrees[driveId]) {
                treeLoading.style.display = "none";
                this.renderTree(treeContainerInner, this.driveTrees[driveId].rootNodes);
                return;
            }

            treeContainerInner.innerHTML = "";
            treeLoading.style.display = "flex";

            try {
                const items = await GraphAPI.getFolderChildren(driveId, "root");
                const rootNodes = this.mapItemsToNodes(items);
                this.driveTrees[driveId] = { driveName, rootNodes };
                treeLoading.style.display = "none";
                this.renderTree(treeContainerInner, rootNodes);
            } catch (error) {
                treeLoading.style.display = "none";
                treeContainerInner.innerHTML = this.renderError("Xảy ra lỗi", error.message, "❌");
            }
        }

        mapItemsToNodes(items) {
            return items
                .filter(item => !Utils.isSystemItem(item.name))
                .map(item => ({
                    id: item.id,
                    name: item.name,
                    type: item.folder ? "folder" : "file",
                    size: item.size || 0,
                    modified: Utils.formatIsoToVN(item.lastModifiedDateTime),
                    modifiedRaw: item.lastModifiedDateTime || "",
                    webUrl: item.webUrl || "#",
                    loaded: false,
                    expanded: false,
                    children: null
                }));
        }

        findNodeById(nodes, id) {
            for (const node of nodes) {
                if (node.id === id) return node;
                if (node.children) {
                    const found = this.findNodeById(node.children, id);
                    if (found) return found;
                }
            }
            return null;
        }

        async toggleNode(panelEl, itemId) {
            const tree = this.driveTrees[this.activeDriveId];
            if (!tree) return;
            const node = this.findNodeById(tree.rootNodes, itemId);
            if (!node || node.type !== "folder") return;

            const treeContainerInner = panelEl.querySelector(".sp-tree-wrapper-inner");

            if (node.expanded) {
                node.expanded = false;
                this.renderTree(treeContainerInner, tree.rootNodes);
                return;
            }

            if (node.loaded) {
                node.expanded = true;
                this.renderTree(treeContainerInner, tree.rootNodes);
                return;
            }

            node.expanded = true;
            this.renderTree(treeContainerInner, tree.rootNodes);

            try {
                const items = await GraphAPI.getFolderChildren(this.activeDriveId, node.id);
                node.children = this.mapItemsToNodes(items);
                node.loaded = true;
            } catch (error) {
                node.expanded = false;
                alert("Không thể tải thư mục: " + error.message);
            }
            this.renderTree(treeContainerInner, tree.rootNodes);
        }

        renderTree(container, rootNodes) {
            container.innerHTML = this.renderNodes(rootNodes, 0);
        }

        renderNodes(nodes, depth) {
            if (!nodes || nodes.length === 0) return "";
            const sorted = this.sortNodes(nodes);
            const maxSize = nodes.reduce((max, n) => Math.max(max, n.size || 0), 0);

            let html = "";
            sorted.forEach(node => {
                const isFolder = node.type === "folder";
                const percent = maxSize > 0 ? Math.min(100, (node.size / maxSize) * 100) : 0;
                const toggleClass = node.expanded ? "sp-tree-toggle-expanded" : "";
                const toggleIcon = isFolder ? "▶" : "";
                const escapedUrl = Utils.escapeHtml(node.webUrl);

                html += `
                    <div class="sp-tree-node ${isFolder ? "sp-tree-folder" : "sp-tree-file"}" data-item-id="${node.id}" style="--sp-depth:${depth}">
                        <div class="sp-tree-row">
                            <span class="sp-tree-toggle ${toggleClass}">${toggleIcon}</span>
                `;

                if (isFolder) {
                    html += `
                        <a href="${escapedUrl}" target="_blank" rel="noopener noreferrer" class="sp-tree-row-wrapper-link" title="Mở thư mục trên SharePoint (Tab mới)">
                            <span class="sp-tree-icon">📁</span>
                            <span class="sp-tree-name">${Utils.escapeHtml(node.name)}</span>
                        </a>
                    `;
                } else {
                    html += `
                        <a href="${escapedUrl}" target="_blank" rel="noopener noreferrer" class="sp-tree-row-wrapper-link" title="Mở file trên SharePoint (Tab mới)">
                            <span class="sp-tree-icon">📄</span>
                            <span class="sp-tree-name">${Utils.escapeHtml(node.name)}</span>
                        </a>
                    `;
                }

                html += `
                            <span class="sp-tree-size">${Utils.formatBytes(node.size)}</span>
                            <div class="sp-tree-bar-wrap"><div class="sp-tree-bar" style="width:${percent}%"></div></div>
                            <span class="sp-tree-modified" title="Sửa lần cuối: ${node.modified || "—"}">${node.modified || ""}</span>
                        </div>
                `;

                if (isFolder && node.expanded) {
                    if (node.loaded) {
                        html += this.renderNodes(node.children, depth + 1);
                    } else {
                        html += `
                            <div class="sp-tree-node-loading" style="--sp-depth:${depth}">
                                <div class="gx-spinner"></div>
                                <span>Đang tải...</span>
                            </div>
                        `;
                    }
                }
                html += `</div>`;
            });
            return html;
        }

        showProgressModal(title, cancelCallback) {
            const overlay = document.createElement("div");
            overlay.className = "gx-progress-overlay";
            overlay.innerHTML = `
                <div class="gx-progress-box">
                    <div class="gx-progress-title">${title}</div>
                    <div class="gx-progress-bar-bg"><div class="gx-progress-bar-fill"></div></div>
                    <div class="gx-progress-text" style="font-size:12px;color:#666;margin-bottom:16px;white-space:pre-line;">Khởi chạy tác vụ...</div>
                    <button class="gx-progress-btn-cancel">Hủy bỏ</button>
                </div>
            `;
            document.body.appendChild(overlay);

            overlay.querySelector(".gx-progress-btn-cancel").onclick = () => {
                cancelCallback();
                overlay.remove();
            };

            return {
                update(percent, text) {
                    overlay.querySelector(".gx-progress-bar-fill").style.width = `${percent}%`;
                    overlay.querySelector(".gx-progress-text").textContent = text;
                },
                close() { overlay.remove(); }
            };
        }

    }

    // =====================================================================
    // 8. ĐĂNG KÝ VÀ KHỞI CHẠY TOOLKIT
    // =====================================================================
    const FEATURES = [
        new StorageAnalyzerFeature()
    ];

    function findAccessTokenButton() {
        return [...document.querySelectorAll("button")].find(btn => {
            const text = (btn.textContent || btn.innerText || "").trim();
            return text.toLowerCase().includes("access token");
        });
    }

    function createCustomUI() {
        if (!window.GX_STYLES || !window.GX_HTML) {
            console.error("[GX Toolkit] Không mount: thiếu gx-style.js hoặc gx-html.js");
            return;
        }
        if (document.getElementById("gx-toolkit-mounted")) return;
        const sourceBtn = findAccessTokenButton();
        if (!sourceBtn) return;

        StyleManager.inject(FEATURES);

        FEATURES.forEach(feature => {
            const host = new PanelHost(feature);
            host.mount(sourceBtn);
        });

        const marker = document.createElement("span");
        marker.id = "gx-toolkit-mounted";
        marker.style.display = "none";
        sourceBtn.insertAdjacentElement("afterend", marker);
    }

    const observer = new MutationObserver(() => {
        // Đã mount xong thì ngừng quan sát để không đốt CPU trên SPA nặng
        if (document.getElementById("gx-toolkit-mounted")) {
            observer.disconnect();
            return;
        }
        createCustomUI();
    });
    observer.observe(document.documentElement, { childList: true, subtree: true });
})();
