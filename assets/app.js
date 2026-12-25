/* FIRMS Dashboard — read-only view of FIM_Facilities / FIM_Records (SharePoint REST, MSAL delegated) */
(function () {
  "use strict";
  const C = window.FIRMS_CONFIG;
  const DEMO = new URLSearchParams(location.search).has("demo");
  // demo previews: ?demo = AF / Admin · ?demo&na (or &viewer) = not a recorder
  const QS = new URLSearchParams(location.search);
  const DEMO_ADD = !QS.has("viewer") && !QS.has("na");
  const $app = document.getElementById("app");
  const $top = document.getElementById("topRight");
  const $drawer = document.getElementById("drawer");
  const $scrim = document.getElementById("scrim");
  const $nav = document.getElementById("nav");
  // two views in one page: home (landing) and #dashboard — one MSAL redirect URI, one sign-in
  const view = () => (location.hash === "#dashboard" ? "dashboard" : "home");

  // ---------- status (same set as FIRMS Recorder nfStatus) ----------
  const STATUS = [
    { key: "Expired",        label: "Overdue",             fg: "#8E2F2F", bg: "#F5E1E1", dot: "#A63A3A" },
    { key: "PastDue",        label: "เกิน Next Due",        fg: "#93451B", bg: "#F7E7DE", dot: "#C0612B" },
    { key: "Action Pending", label: "รอมาตรการ",           fg: "#574A7D", bg: "#ECE8F3", dot: "#6B5B95" },
    { key: "Out of Service", label: "ปิดให้บริการ",         fg: "#57524D", bg: "#EEEBE7", dot: "#7A7570" },
    { key: "Due Next Month", label: "ครบกำหนดเดือนหน้า",    fg: "#7A5713", bg: "#F6EEDC", dot: "#B7862B" },
    { key: "No Record",      label: "ยังไม่มีผล",           fg: "#6F665D", bg: "#F3EEE6", dot: "#A89C8C" },
    { key: "Valid",          label: "Valid",               fg: "#2F6446", bg: "#E8F1EC", dot: "#3F7D5A" }
  ];
  const ST = Object.fromEntries(STATUS.map((s, i) => [s.key, { ...s, sort: i }]));
  const RESULT_COLOR = { Unrestricted: "#2F6446", Restricted: "#7A5713", Unusable: "#8E2F2F" };
  const MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];

  // ---------- restriction vs previous pass (CL-15 · FIM_Records.RestrictionChange) ----------
  const LIFTED = "ยกเลิกข้อจำกัด";
  const CHG = {
    "ข้อจำกัดใหม่":  { short: "ข้อจำกัดใหม่", head: "Restricted · ข้อจำกัดใหม่", sub: "ครั้งก่อนไม่มีข้อจำกัด", hot: true },
    "ต่างจากเดิม":   { short: "ต่างจากเดิม",  head: "Restricted · ข้อจำกัดต่างจากครั้งก่อน", sub: "AF ระบุว่าข้อจำกัดเปลี่ยนไปจากครั้งก่อน", hot: true },
    "เหมือนเดิม":    { short: "เหมือนเดิม",   head: "Restricted · ข้อจำกัดเหมือนครั้งก่อน", sub: "AF ระบุว่าข้อจำกัดเหมือนครั้งก่อน", hot: false },
    [LIFTED]:        { short: "ยกเลิกข้อจำกัด", head: "ยกเลิกข้อจำกัดแล้ว", sub: "ผลล่าสุด Unrestricted · ครั้งก่อน Restricted", ok: true }
  };
  const HOT = ["ข้อจำกัดใหม่", "ต่างจากเดิม"];

  // ---------- state ----------
  // every filter is a list: values inside one filter = OR, between filters = AND, empty list = all
  const NOF = () => ({ status: [], branch: [], site: [], type: [], res: [], q: "", month: [] });
  const S = {
    account: null, canAdd: false, loadedAt: null, loading: false,
    fac: [], recs: [], types: {},
    f: NOF(),
    open: null, pop: "" // pop = filter dropdown that is open
  };

  // ---------- helpers ----------
  const esc = s => String(s ?? "").replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
  const BKK = 7 * 3600e3; // SharePoint site time zone: Bangkok (UTC+7, no DST)
  function day(iso) { // SharePoint date-only (UTC instant of local midnight) -> "YYYY-MM-DD"
    if (!iso) return "";
    const d = new Date(Date.parse(iso) + BKK);
    return isNaN(d) ? "" : d.toISOString().slice(0, 10);
  }
  const today = () => new Date(Date.now() + BKK).toISOString().slice(0, 10);
  const dmy = ymd => ymd ? ymd.slice(8, 10) + "/" + ymd.slice(5, 7) + "/" + ymd.slice(0, 4) : "–";
  function range(a, b) {
    if (!b) return "–";
    if (!a || a === b) return dmy(b);
    return a.slice(0, 4) === b.slice(0, 4) ? a.slice(8, 10) + "/" + a.slice(5, 7) + " – " + dmy(b) : dmy(a) + " – " + dmy(b);
  }
  const url = v => !v ? "" : typeof v === "string" ? v.split(",")[0].trim() : (v.Url || "");
  const pill = k => { const s = ST[k] || ST["No Record"]; return `<span class="pill" style="background:${s.bg};color:${s.fg}">${ic(ST_ICON[k] || "st-norecord")}${esc(s.label)}</span>`; };
  // restriction tag: kind = RestrictionChange value, "Restricted" (no comparison data) or ""
  function rtag(kind, prefix, title) {
    if (!kind) return "";
    const c = CHG[kind];
    const text = kind === LIFTED ? LIFTED : (prefix ? "Restricted" + (c ? " · " + c.short : "") : (c ? c.short : "Restricted"));
    const cls = kind === LIFTED ? " ok" : c && c.hot ? " hot" : "";
    return `<span class="rtag${cls}"${title ? ` title="${esc(title)}"` : ""}>${ic(CHG_ICON[kind] || "restricted", 13)}${esc(text)}</span>`;
  }
  const recorderLink = lic => C.recorderUrl + (lic ? "&facility=" + encodeURIComponent(lic) : "");
  // same folder rule as F1 TypeFolder: "/" -> "-", drop "(" ")", trim
  const folderLink = x => {
    const sitePath = new URL(C.siteUrl).pathname;
    const typeFolder = String(x.type || "").replace(/\//g, "-").replace(/[()]/g, "").trim();
    return C.siteUrl + "/" + C.libraryUrl + "/Forms/AllItems.aspx?id=" + encodeURIComponent(sitePath + "/" + C.libraryUrl + "/" + x.site + "/" + typeFolder);
  };
  const stamp = d => d ? `${String(d.getDate()).padStart(2, "0")}/${String(d.getMonth() + 1).padStart(2, "0")}/${d.getFullYear()} ${String(d.getHours()).padStart(2, "0")}:${String(d.getMinutes()).padStart(2, "0")}` : "";
  const ICON = {
    search: '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="11" cy="11" r="7"/><path d="M20 20l-4-4"/></svg>',
    refresh: '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M21 12a9 9 0 1 1-3-6.7L21 8"/><path d="M21 3v5h-5"/></svg>',
    down: '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2"><path d="M12 4v11M7 11l5 5 5-5M5 20h14"/></svg>',
    x: '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4"><path d="M6 6l12 12M18 6L6 18"/></svg>',
    plus: '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.6"><path d="M12 5v14M5 12h14"/></svg>',
    grid: '<svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8"><rect x="3" y="3" width="7" height="9" rx="1"/><rect x="14" y="3" width="7" height="5" rx="1"/><rect x="14" y="12" width="7" height="9" rx="1"/><rect x="3" y="16" width="7" height="5" rx="1"/></svg>',
    pen: '<svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8"><path d="M4 20h4L19 9l-4-4L4 16z"/><path d="M13.5 6.5l4 4"/></svg>',
    lock: '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="5" y="11" width="14" height="10" rx="2"/><path d="M8 11V8a4 4 0 0 1 8 0v3"/></svg>',
    folderSm: '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M3 6a1 1 0 0 1 1-1h5l2 2h9a1 1 0 0 1 1 1v10a1 1 0 0 1-1 1H4a1 1 0 0 1-1-1z"/></svg>',
    folder: '<svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8"><path d="M3 6a1 1 0 0 1 1-1h5l2 2h9a1 1 0 0 1 1 1v10a1 1 0 0 1-1 1H4a1 1 0 0 1-1-1z"/></svg>',
    arrow: '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M5 12h14M13 6l6 6-6 6"/></svg>',
    ext: '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M14 4h6v6M20 4l-9 9"/><path d="M18 14v5a1 1 0 0 1-1 1H5a1 1 0 0 1-1-1V7a1 1 0 0 1 1-1h5"/></svg>',
    file: '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M14 3H6a1 1 0 0 0-1 1v16a1 1 0 0 0 1 1h12a1 1 0 0 0 1-1V8z"/><path d="M14 3v5h5"/></svg>'
  };
  // FIRMS icon set (CL-20): inner shapes only · ic(name, size) builds the svg
  const FI = {
    "record": "<rect x='6' y='4.5' width='12' height='16' rx='1.8'/><path d='M9 4.5V3.8A1.3 1.3 0 0 1 10.3 2.5h3.4A1.3 1.3 0 0 1 15 3.8v.7'/><path d='M12 9v6M9 12h6'/>",
    "history": "<circle cx='12.5' cy='12.5' r='8.2'/><path d='M4.3 10.5A8.3 8.3 0 0 1 7 5.8L9 4.5'/><path d='M4.2 4.7v5.8H10'/><path d='M12.5 7.8v4.9l3.2 1.8'/>",
    "folder": "<path d='M2.8 7.2A1.7 1.7 0 0 1 4.5 5.5h5l2 2h8A1.7 1.7 0 0 1 21.2 9v8.3a1.7 1.7 0 0 1-1.7 1.7H4.5a1.7 1.7 0 0 1-1.7-1.7z'/><path d='M3 10h18'/>",
    "archive": "<path d='M3 8h18v11.5H3z'/><path d='M2.5 4.5h19v3.8h-19z'/><path d='M9 12h6'/>",
    "report": "<path d='M6 2.8h8l4 4v14.4H6z'/><path d='M14 2.8v4h4'/><path d='m8.5 15 2.2-2.1 2 1.7 2.8-3'/>",
    "letter": "<rect x='2.8' y='5.2' width='18.4' height='13.6' rx='1.8'/><path d='m3.5 6.3 8.5 6.5 8.5-6.5'/><path d='m3.5 17.7 5.8-4.6M20.5 17.7l-5.8-4.6'/>",
    "export": "<path d='M20 10V5a1 1 0 0 0-1-1H5a1 1 0 0 0-1 1v13a1 1 0 0 0 1 1h6'/><path d='M4 9h16M10 4v15'/><path d='M17 13v7.5M13.8 17.4l3.2 3.1 3.2-3.1'/>",
    "edit": "<path d='m4 16.8-.8 4 4-.8L19 8.2 15.8 5z'/><path d='m13.8 7 3.2 3.2'/><path d='M4 21h16'/>",
    "reflight": "<path d='M20.5 9A9 9 0 0 0 5 6.3L3 8.5M3 4v4.5h4.5'/><path d='M3.5 15A9 9 0 0 0 19 17.7l2-2.2M21 20v-4.5h-4.5'/><path d='M12 7.8v8M8 12.9l4-2.4 4 2.4M10.4 15.8h3.2'/>",
    "close-measure": "<rect x='4' y='3' width='16' height='18' rx='1.8'/><path d='M8 8h1.5M12 8h4M8 12h1.5M12 12h4'/><path d='m8 16 1.5 1.5 2.5-3'/>",
    "unrestricted": "<circle cx='12' cy='12' r='9'/><path d='m7.8 12.2 2.8 2.8 5.8-6'/>",
    "restricted": "<path d='M12 3 22 20.5H2z'/><path d='M12 9v5'/><circle cx='12' cy='17.2' r='.7' fill='currentColor' stroke='none'/>",
    "unusable": "<path d='M8 2.8h8l5.2 5.2v8L16 21.2H8l-5.2-5.2V8z'/><path d='m9 9 6 6m0-6-6 6'/>",
    "st-overdue": "<rect x='3.5' y='5' width='17' height='16' rx='1.5'/><path d='M7.5 2.8v4.4M16.5 2.8v4.4M3.5 9h17'/><path d='m9.5 12 5 5m0-5-5 5'/>",
    "st-pastdue": "<rect x='3.5' y='5' width='17' height='16' rx='1.5'/><path d='M7.5 2.8v4.4M16.5 2.8v4.4M3.5 9h17'/><path d='M12 12v3.2'/><circle cx='12' cy='17.5' r='.65' fill='currentColor' stroke='none'/>",
    "st-duenext": "<rect x='3.5' y='5' width='17' height='16' rx='1.5'/><path d='M7.5 2.8v4.4M16.5 2.8v4.4M3.5 9h17'/><path d='M7.5 14h8m-3-3 3 3-3 3'/>",
    "st-valid": "<rect x='3.5' y='5' width='17' height='16' rx='1.5'/><path d='M7.5 2.8v4.4M16.5 2.8v4.4M3.5 9h17'/><path d='m8.5 14 2.2 2.2 4.8-5'/>",
    "st-pending": "<path d='M7 3h10M7 21h10M8 3c0 4 1.5 6 4 9-2.5 3-4 5-4 9M16 3c0 4-1.5 6-4 9 2.5 3 4 5 4 9'/><path d='M9.5 16h5'/>",
    "st-out": "<path d='M12 3v8'/><path d='M7 5.8a8 8 0 1 0 10 0'/><path d='m4 20 16-16'/>",
    "st-norecord": "<circle cx='12' cy='12' r='9' stroke-dasharray='2.8 3.2'/>",
    "chg-same": "<circle cx='12' cy='12' r='9'/><path d='M8 10h8M8 14h8'/>",
    "chg-diff": "<circle cx='12' cy='12' r='9'/><path d='M8 10h8M8 14h8'/><path d='M14.4 7l-4.8 10'/>",
    "chg-new": "<path d='M12 3 22 20.5H2z'/><path d='M12 9v6M9 12h6'/>",
    "chg-lifted": "<path d='M6 10V7.8a6 6 0 0 1 10.8-3.6'/><path d='M17 10v-2'/><rect x='4' y='10' width='16' height='11' rx='1.8'/><path d='M12 14v3'/>"
  };
  const ic = (n, z = 14) => `<svg class="fi" width="${z}" height="${z}" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="${z < 16 ? 2 : 1.8}" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${FI[n]}</svg>`;
  const ST_ICON = { "Expired": "st-overdue", "PastDue": "st-pastdue", "Action Pending": "st-pending", "Out of Service": "st-out", "Due Next Month": "st-duenext", "No Record": "st-norecord", "Valid": "st-valid" };
  const CHG_ICON = { "ข้อจำกัดใหม่": "chg-new", "ต่างจากเดิม": "chg-diff", "เหมือนเดิม": "chg-same", [LIFTED]: "chg-lifted", "Restricted": "restricted" };
  const RES_ICON = { Unrestricted: "unrestricted", Restricted: "restricted", Unusable: "unusable" };
  function initials(name) {
    const w = String(name || "").trim().split(/\s+/).filter(Boolean);
    const pick = s => (/^[เแโใไ]/.test(s) ? s.charAt(1) : s.charAt(0));
    return (w.length > 1 ? pick(w[0]) + pick(w[w.length - 1]) : pick(w[0] || "?")).toUpperCase();
  }

  // ---------- auth + data ----------
  let pca = null;
  async function token() {
    const account = S.account;
    try { return (await pca.acquireTokenSilent({ scopes: [C.spScope], account })).accessToken; }
    catch (e) {
      if (e instanceof msal.InteractionRequiredAuthError) { await pca.acquireTokenRedirect({ scopes: [C.spScope], account }); return null; }
      throw e;
    }
  }
  async function sp(tk, path) {
    const res = await fetch(C.siteUrl + path, { headers: { Authorization: "Bearer " + tk, Accept: "application/json;odata=nometadata" } });
    if (!res.ok) {
      let msg = ""; try { const j = await res.json(); msg = j["odata.error"]?.message?.value || j.error?.message || ""; } catch (_) { }
      const err = new Error(`HTTP ${res.status}${msg ? " · " + msg : ""}`); err.status = res.status; throw err;
    }
    return res.json();
  }
  const list = n => `/_api/web/lists/getbytitle('${n}')`;

  // Columns the dashboard reads. Each entry: wanted name -> candidates (internal name or display name).
  // Real internal names can differ from the build guide (T11), so every list is read with $select=*
  // and each column is resolved through the list's field metadata instead of a fixed $select.
  const WANT = {
    facilities: { Title: ["Title"], SiteCode: ["SiteCode"], SiteName: ["SiteName"], FacilityType: ["FacilityType"], BaseType: ["BaseType"],
      LicenseHolder: ["LicenseHolder", "LicenceHolder"], LicenseStatus: ["LicenseStatus"], OperationalStatus: ["OperationalStatus"],
      DueStatus: ["DueStatus"], LastInspection: ["LastInspection"], LastRecord: ["LastRecord"], NextDueDate: ["NextDueDate"], ExtendableDueDate: ["ExtendableDueDate"],
      LicenseRemark: ["LicenseRemark"] },
    records: { Title: ["Title"], Facility: ["Facility"], FlightDateStart: ["FlightDateStart"], FlightDate: ["FlightDate"], InspectionType: ["InspectionType"],
      Result: ["Result"], Measure: ["Measure"], MeasureCompleted: ["MeasureCompleted"], NextDueDate: ["NextDueDate"], ExtendableDueDate: ["ExtendableDueDate"],
      CertifiedDate: ["CertifiedDate"], LetterNo: ["LetterNo"], LetterDate: ["LetterDate"], FileLink: ["FileLink"], LetterLink: ["LetterLink"],
      Note: ["Note"], IsBaseline: ["IsBaseline"],
      RestrictionChange: ["RestrictionChange"], RestrictionPrev: ["RestrictionPrev"], RestrictionPrevLink: ["RestrictionPrevLink"] },
    types: { Title: ["Title"], IntervalValue: ["IntervalValue"], IntervalUnit: ["IntervalUnit"] }
  };
  // columns added later (CL-15): if not created yet the dashboard simply shows no restriction info, without the "missing column" notice
  const OPTIONAL = new Set(["facilities.LicenseRemark", "records.RestrictionChange", "records.RestrictionPrev", "records.RestrictionPrevLink"]);
  S.missing = [];

  // fields: [{InternalName, Title, TypeAsString}] -> getter(item, wantedName)
  function resolver(listKey, fields) {
    const map = {};
    for (const [want, cands] of Object.entries(WANT[listKey])) {
      if (!fields) { map[want] = { key: want }; continue; }
      let f = null;
      for (const c of cands) {
        f = fields.find(x => x.InternalName === c) || fields.find(x => String(x.Title).toLowerCase() === c.toLowerCase());
        if (f) break;
      }
      if (!f) { if (!OPTIONAL.has(listKey + "." + want)) S.missing.push(C.lists[listKey] + "." + want); map[want] = { key: want }; continue; }
      const lookup = /^Lookup/.test(f.TypeAsString || "");
      map[want] = { key: lookup ? f.InternalName + "Id" : f.InternalName };
    }
    return (item, want) => item[map[want].key];
  }

  async function fetchAll() {
    if (DEMO) return window.FIRMS_DEMO();
    const tk = await token(); if (!tk) return null;
    const fields = n => sp(tk, list(n) + "/fields?$select=InternalName,Title,TypeAsString&$filter=Hidden eq false").then(d => d.value);
    const [f, r, t, ff, fr, ft, p] = await Promise.all([
      sp(tk, list(C.lists.facilities) + "/items?$top=5000&$select=*"),
      sp(tk, list(C.lists.records) + "/items?$top=5000&$orderby=ID desc&$select=*,Author/Title&$expand=Author"),
      sp(tk, list(C.lists.types) + "/items?$top=100&$select=*"),
      fields(C.lists.facilities), fields(C.lists.records), fields(C.lists.types),
      sp(tk, "/_api/web/currentuser/groups?$select=Title").then(d => d.value.map(g => g.Title)).catch(() => [])
    ]);
    return { facilities: f.value, records: r.value, types: t.value, fields: { facilities: ff, records: fr, types: ft }, groups: p };
  }

  function normalize(raw) {
    S.missing = [];
    const fld = raw.fields || {};
    const gf = resolver("facilities", fld.facilities), gr = resolver("records", fld.records), gt = resolver("types", fld.types);
    S.types = Object.fromEntries((raw.types || []).map(t => [gt(t, "Title"), { IntervalValue: gt(t, "IntervalValue"), IntervalUnit: gt(t, "IntervalUnit") }]));
    S.fac = (raw.facilities || [])
      .filter(x => gf(x, "LicenseStatus") === "ปกติ")
      .map(x => {
        const op = gf(x, "OperationalStatus") || "Service Ready";
        const key = op === "Service Ready" ? (gf(x, "DueStatus") || "No Record") : op;
        const base = gf(x, "BaseType") || "";
        const t = S.types[base] || {};
        return {
          id: x.ID, lic: String(gf(x, "Title") || "").trim(), site: gf(x, "SiteCode") || "", name: gf(x, "SiteName") || "", type: gf(x, "FacilityType") || "",
          base, holder: gf(x, "LicenseHolder") || "", remark: gf(x, "LicenseRemark") || "", key,
          branch: base ? (base === "SSR" ? "S" : base === "PAPI" ? "V" : "N") : "", // same rule as F1–F4 Branch (CL-17): PAPI = V, AF only
          interval: t.IntervalValue ? `ทุก ${t.IntervalValue} ${t.IntervalUnit === "Day" ? "วัน" : t.IntervalUnit === "Month" ? "เดือน" : "ปี"}` : "–",
          last: day(gf(x, "LastInspection")), lastRec: gf(x, "LastRecord") || "", next: day(gf(x, "NextDueDate")), ext: day(gf(x, "ExtendableDueDate"))
        };
      });
    S.recs = (raw.records || []).map(x => ({
      id: x.ID, fir: gr(x, "Title") || "FIR-" + String(x.ID).padStart(4, "0"), facId: raw.fields ? gr(x, "Facility") : x.FacilityId,
      start: day(gr(x, "FlightDateStart")), end: day(gr(x, "FlightDate")), itype: gr(x, "InspectionType") || "", result: gr(x, "Result") || "",
      measure: gr(x, "Measure") || "", done: !!gr(x, "MeasureCompleted"), next: day(gr(x, "NextDueDate")), ext: day(gr(x, "ExtendableDueDate")),
      cert: day(gr(x, "CertifiedDate")), letterNo: gr(x, "LetterNo") || "", letterDate: day(gr(x, "LetterDate")),
      file: url(gr(x, "FileLink")), letter: url(gr(x, "LetterLink")), note: gr(x, "Note") || "", baseline: !!gr(x, "IsBaseline"),
      chg: gr(x, "RestrictionChange") || "", prev: gr(x, "RestrictionPrev") || "", prevLink: url(gr(x, "RestrictionPrevLink")),
      by: x.Author?.Title || "", created: x.Created || ""
    }));
    // latest pass of each facility (the record behind LastInspection) and its restriction state
    const isPass = r => r.result === "Unrestricted" || r.result === "Restricted";
    S.fac.forEach(x => {
      const mine = S.recs.filter(r => r.facId === x.id && isPass(r));
      x.lr = (x.lastRec && mine.find(r => r.fir === x.lastRec)) || mine.find(r => x.last && r.end === x.last) || null;
      x.rk = restrKind(x);
    });
    if (S.missing.length) console.warn("FIRMS: columns not found", S.missing);
    setGroups(DEMO ? null : (raw.groups || []));
    S.loadedAt = new Date();
  }
  // "" · "Restricted" (no comparison data) · RestrictionChange value — only while the facility is in service
  function restrKind(x) {
    const r = x.lr;
    if (!r || x.key === "Action Pending" || x.key === "Out of Service") return "";
    if (r.result === "Restricted") return CHG[r.chg] && r.chg !== LIFTED ? r.chg : "Restricted";
    return r.chg === LIFTED ? LIFTED : "";
  }

  async function load(first) {
    if (S.loading) return;
    S.loading = true; renderTop();
    if (first && view() === "dashboard") $app.innerHTML = skeleton();
    try {
      const raw = await fetchAll();
      if (!raw) return;
      normalize(raw);
      if (view() !== "dashboard") return;
      render();
      if (S.open) openDrawer(S.open, true);
    } catch (e) {
      if (view() !== "dashboard") { console.warn("FIRMS:", e); return; }
      const denied = e.status === 401 || e.status === 403;
      $app.innerHTML = stateCard(denied ? "บัญชีนี้ยังไม่มีสิทธิ์อ่านข้อมูล FIRMS" : "โหลดข้อมูลไม่สำเร็จ",
        denied ? "กรุณาติดต่อ Admin กอง NA เพื่อขอสิทธิ์อ่านทะเบียน Facility และผลการบินทดสอบ" : "ลองโหลดใหม่อีกครั้ง ถ้ายังไม่ได้ ส่งข้อความด้านล่างให้ Admin",
        e.message, `<button class="btn" id="retry">${ICON.refresh} โหลดใหม่</button>`);
      document.getElementById("retry").onclick = () => load(true);
    } finally { S.loading = false; renderTop(); }
  }

  // ---------- filtering ----------
  const resOk = (x, res) => res === "r" ? !!x.rk && x.rk !== LIFTED : res === "chg" ? HOT.includes(x.rk) : x.rk === LIFTED;
  const has = (list, v) => !list.length || list.includes(v);
  const BRANCH = [["N", "สาขา N (NAV)"], ["S", "สาขา S (SUR)"], ["V", "PAPI (Visual Aids)"]];
  const RES = [["r", "Restricted ทั้งหมด"], ["chg", "ข้อจำกัดใหม่ / ต่างจากเดิม"], ["lift", "ยกเลิกข้อจำกัด"]];
  const monthLabel = k => MONTHS[+k.slice(5) - 1] + " " + k.slice(0, 4);
  const anyFilter = () => !!S.f.q.trim() || ["status", "branch", "site", "type", "res", "month"].some(k => S.f[k].length);
  function toggle(k, v) { const l = S.f[k]; S.f[k] = l.includes(v) ? l.filter(x => x !== v) : [...l, v]; if (k === "month") S.f[k].sort(); }
  function filtered(ignore) {
    const f = S.f, q = f.q.trim().toLowerCase();
    return S.fac.filter(x =>
      (ignore === "status" || has(f.status, x.key)) &&
      has(f.branch, x.branch) &&
      has(f.site, x.site) &&
      has(f.type, x.base) &&
      (!f.res.length || f.res.some(r => resOk(x, r))) &&
      (ignore === "month" || has(f.month, (x.next || "").slice(0, 7))) &&
      (!q || [x.site, x.name, x.type, x.lic, x.holder, x.remark].join(" ").toLowerCase().includes(q))
    ).sort((a, b) => (ST[a.key]?.sort ?? 9) - (ST[b.key]?.sort ?? 9) || (a.next || "9999").localeCompare(b.next || "9999") || a.site.localeCompare(b.site));
  }

  // ---------- render ----------
  function renderTop() {
    const v = view();
    const libUrl = C.siteUrl + "/" + C.libraryUrl + "/Forms/AllItems.aspx";
    $nav.innerHTML = (S.account || DEMO) && v === "dashboard"
      ? `<a href="#dashboard" aria-current="page">Dashboard</a>` +
        (S.canAdd ? `<a href="${esc(recorderLink())}" target="_blank" rel="noopener">FIRMS Recorder ${ICON.ext}</a>` : "") +
        `<a href="${esc(libUrl)}" target="_blank" rel="noopener">โฟลเดอร์รายงาน ${ICON.ext}</a>`
      : "";
    if (!S.account && !DEMO) { $top.innerHTML = ""; return; }
    const name = DEMO ? "ผู้ใช้ตัวอย่าง" : (S.account.name || S.account.username);
    const mail = DEMO ? "demo" : S.account.username;
    if (v === "home") {
      $top.innerHTML = `${DEMO ? '<span class="demo-flag">ข้อมูลตัวอย่าง</span>' : ""}<span class="home-user">${esc(name)}</span>
        ${DEMO ? "" : '<button class="text-btn" id="logout">ออกจากระบบ</button>'}`;
      const lo = document.getElementById("logout");
      if (lo) lo.onclick = () => pca.logoutRedirect({ account: S.account, postLogoutRedirectUri: C.redirectUri });
      return;
    }
    $top.innerHTML = `
      ${DEMO ? '<span class="demo-flag">ข้อมูลตัวอย่าง</span>' : ""}
      ${v === "dashboard" ? `<div class="stamp">${S.loadedAt ? "ข้อมูล ณ<br>" + stamp(S.loadedAt) : ""}</div>
      <button class="icon-btn${S.loading ? " spin" : ""}" id="reload" title="โหลดข้อมูลใหม่" aria-label="โหลดข้อมูลใหม่">${ICON.refresh}</button>` : ""}
      <div class="user"><div class="who"><b>${esc(name)}</b><span>${esc(mail)}</span></div>
      <div class="avatar" title="${esc(name)}">${esc(initials(name))}</div>
      ${DEMO ? "" : `<button class="icon-btn" id="logout" title="ออกจากระบบ" aria-label="ออกจากระบบ"><svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M15 4h4v16h-4M10 8l-4 4 4 4M6 12h10"/></svg></button>`}</div>`;
    const rl = document.getElementById("reload"); if (rl) rl.onclick = () => load(false);
    const lo = document.getElementById("logout");
    if (lo) lo.onclick = () => pca.logoutRedirect({ account: S.account, postLogoutRedirectUri: C.redirectUri });
  }

  function render() {
    const f = S.f;
    const base = filtered("status");
    const counts = Object.fromEntries(STATUS.map(s => [s.key, base.filter(x => x.key === s.key).length]));
    const rows = filtered();
    const sites = [...new Set(S.fac.map(x => x.site))].sort();
    const types = [...new Set(S.fac.map(x => x.base))].filter(Boolean).sort();
    const nSites = new Set(S.fac.map(x => x.site)).size;

    // 12-month workload from current month
    const t = today(); let y = +t.slice(0, 4), m = +t.slice(5, 7) - 1;
    const wl = filtered("month");
    const months = [];
    for (let i = 0; i < 12; i++) {
      const k = `${y}-${String(m + 1).padStart(2, "0")}`;
      months.push({ k, label: MONTHS[m] + (i === 0 || m === 0 ? `<span class="yr"> ${String(y).slice(2)}</span>` : ""), n: wl.filter(x => x.next && x.next.slice(0, 7) === k).length });
      if (++m === 12) { m = 0; y++; }
    }
    const max = Math.max(1, ...months.map(x => x.n));

    const chips = [];
    f.month.forEach(k => chips.push(["month", k, "ครบ Next Due " + monthLabel(k)]));
    STATUS.forEach(s => { if (f.status.includes(s.key)) chips.push(["status", s.key, s.label]); });
    const siteName = Object.fromEntries(S.fac.map(x => [x.site, x.name]));

    $app.style.setProperty("--act-col", "0px");
    $app.innerHTML = `
      <div class="page-head">
        <div><h1>ทะเบียนการบินทดสอบ</h1><p>Facility ในทะเบียน ${S.fac.length} รายการ · ${nSites} สถานที่</p></div>
      </div>

      ${S.missing.length ? `<div class="notice">ไม่พบคอลัมน์ใน SharePoint: ${esc(S.missing.join(", "))} · ข้อมูลส่วนนี้จะว่าง แจ้ง Admin</div>` : ""}
      <section class="kpis" aria-label="สรุปสถานะ">
        <button class="kpi" data-status="" aria-pressed="${!f.status.length}"><div class="n num">${base.length}</div><div class="l">ทั้งหมด</div></button>
        ${STATUS.map(s => `<button class="kpi${counts[s.key] ? "" : " zero"}" data-status="${esc(s.key)}" aria-pressed="${f.status.includes(s.key)}">
          <div class="n num">${counts[s.key]}</div><div class="l"><span class="ki" style="color:${s.dot}">${ic(ST_ICON[s.key], 15)}</span>${esc(s.label)}</div></button>`).join("")}
      </section>

      <section class="panel workload" aria-label="ภาระงาน 12 เดือนข้างหน้า">
        <div class="panel-h"><h2>ภาระงาน 12 เดือนข้างหน้า</h2><span>จำนวน Facility ที่ครบ Next Due ในแต่ละเดือน · คลิกแท่งเพื่อกรอง เลือกได้หลายเดือน</span></div>
        <div class="bars">${months.map(x => `<button class="bar${x.n ? "" : " zero"}" data-month="${x.k}" aria-pressed="${f.month.includes(x.k)}" title="${x.n} รายการ">
          <span class="c num">${x.n}</span><span class="b" style="height:${Math.round((x.n / max) * 72)}px"></span><span class="m">${x.label}</span></button>`).join("")}</div>
      </section>

      <div class="filters">
        <label class="search">${ICON.search}<input id="q" type="search" placeholder="ค้นหา ICAO, ชื่อสนามบิน, ประเภท, เลขที่ใบอนุญาต" value="${esc(f.q)}" aria-label="ค้นหา"></label>
        ${dropdown("branch", "ทุกสาขา", "สาขา", BRANCH)}
        ${dropdown("site", "ทุกสถานที่", "สถานที่", sites.map(v => [v, v, siteName[v]]))}
        ${dropdown("type", "ทุกประเภท", "ประเภท", types.map(v => [v, v]))}
        ${dropdown("res", "ทุกผลการบิน", "ผลการบิน", RES.map(([v, l]) => [v, `${l} (${S.fac.filter(x => resOk(x, v)).length})`, "", l]))}
        <div class="right"><span class="count">${rows.length} รายการ${anyFilter() ? ` · <button class="linkbtn" id="clearAll">ล้างตัวกรอง</button>` : ""}</span>
        <button class="btn ghost" id="export"${rows.length ? "" : " disabled"} title="ดาวน์โหลดรายการที่แสดงในตารางเป็นไฟล์ Excel">${ic("export", 17)} Export Excel</button></div>
        ${chips.length ? `<div class="chips">${chips.map(([k, v, l]) => `<span class="chip">${esc(l)}<button data-clear="${k}" data-v="${esc(v)}" aria-label="ล้าง ${esc(l)}">${ICON.x}</button></span>`).join("")}</div>` : ""}
      </div>

      <section class="panel table" aria-label="รายการ Facility">
        <div class="tr th"><span class="c-site">Site</span><span class="c-fac">Facility</span><span class="c-holder">ผู้ให้บริการ</span><span class="c-lic">ใบอนุญาต</span><span class="c-status">สถานะ · ข้อจำกัด</span><span class="c-last">ผ่านล่าสุด</span><span class="c-next">Next Due</span><span class="c-ext">Extendable</span></div>
        ${rows.length ? rows.map(rowHtml).join("") : `<div class="empty">ไม่พบ Facility ตามเงื่อนไข</div>`}
      </section>`;
    bind();
  }

  // multi-select dropdown · opts: [value, label, small text, short label for the button]
  function dropdown(k, all, name, opts) {
    const sel = S.f[k], open = S.pop === k;
    const picked = opts.filter(o => sel.includes(o[0]));
    const text = !picked.length ? all : picked.length === 1 ? (picked[0][3] || picked[0][1]) : `${name} · ${picked.length}`;
    return `<div class="dd${open ? " open" : ""}" data-dd="${k}">
      <button type="button" class="dd-btn${picked.length ? " on" : ""}" aria-haspopup="true" aria-expanded="${open}" aria-label="${esc(name)}"${picked.length > 1 ? ` title="${esc(picked.map(o => o[3] || o[1]).join(", "))}"` : ""}>${esc(text)}</button>
      ${open ? `<div class="dd-pop" role="group" aria-label="${esc(name)}"><div class="dd-list">${opts.map(o => `<label><input type="checkbox" value="${esc(o[0])}"${sel.includes(o[0]) ? " checked" : ""}><span>${esc(o[1])}${o[2] ? `<small>${esc(o[2])}</small>` : ""}</span></label>`).join("")}</div>
      <button type="button" class="linkbtn dd-clear"${sel.length ? "" : " disabled"}>${esc(all)}</button></div>` : ""}</div>`;
  }

  function rowHtml(x) {
    const s = ST[x.key] || ST["No Record"];
    const flag = x.key === "Expired" || x.key === "PastDue";
    const tip = x.rk ? (CHG[x.rk] ? CHG[x.rk].head : "Restricted · ไม่มีข้อมูลเทียบกับครั้งก่อน") + (x.lr?.prev ? " (เทียบกับ " + x.lr.prev + ")" : "") : "";
    return `<div class="tr row${flag ? " flag" : ""}" style="${flag ? "--flag:" + s.dot : ""}" data-id="${x.id}" tabindex="0" role="button" aria-label="${esc(x.site + " " + x.type)}">
      <span class="c-site site">${esc(x.site)}</span>
      <span class="c-fac fac"><b data-site="${esc(x.site)}">${esc(x.type)}</b><span title="${esc(x.name)}">${esc(x.name)}</span></span>
      <span class="c-holder dim">${esc(x.holder || "–")}</span>
      <span class="c-lic dim num">${x.remark ? `<span class="ltag" title="${esc(x.lic)}">${esc(x.remark)}</span>` : esc(x.lic)}</span>
      <span class="c-status">${pill(x.key)}${rtag(x.rk, true, tip)}</span>
      <span class="c-last dim num">${dmy(x.last)}</span>
      <span class="c-next num"><span class="lbl-m">Next Due </span>${dmy(x.next)}<span class="lbl-m"> · Ext. ${dmy(x.ext)}</span></span>
      <span class="c-ext dim num">${dmy(x.ext)}</span>
    </div>`;
  }

  function bind() {
    $app.querySelectorAll(".kpi").forEach(b => b.onclick = () => { if (b.dataset.status) toggle("status", b.dataset.status); else S.f.status = []; render(); });
    $app.querySelectorAll(".bar").forEach(b => b.onclick = () => { toggle("month", b.dataset.month); render(); });
    $app.querySelectorAll("[data-clear]").forEach(b => b.onclick = () => { toggle(b.dataset.clear, b.dataset.v); render(); });
    document.getElementById("export").onclick = exportXlsx;
    const ca = document.getElementById("clearAll");
    if (ca) ca.onclick = () => { S.f = NOF(); render(); };
    const q = document.getElementById("q");
    let tm; q.oninput = () => { clearTimeout(tm); tm = setTimeout(() => { S.f.q = q.value; const pos = q.selectionStart; render(); const n = document.getElementById("q"); n.focus(); n.setSelectionRange(pos, pos); }, 200); };
    $app.querySelectorAll(".dd").forEach(d => {
      const k = d.dataset.dd, btn = sel => $app.querySelector(`[data-dd="${k}"] ${sel}`);
      d.querySelector(".dd-btn").onclick = () => { S.pop = S.pop === k ? "" : k; render(); btn(".dd-btn").focus(); };
      d.querySelectorAll("input").forEach((c, i) => c.onchange = () => { // re-render, keep the list open where it was
        const top = d.querySelector(".dd-list").scrollTop;
        toggle(k, c.value); render();
        const l = btn(".dd-list"); l.scrollTop = top; l.querySelectorAll("input")[i].focus({ preventScroll: true });
      });
      const cl = d.querySelector(".dd-clear"); if (cl) cl.onclick = () => { S.f[k] = []; S.pop = ""; render(); btn(".dd-btn").focus(); };
    });
    $app.querySelectorAll(".row").forEach(r => {
      r.onclick = e => { if (e.target.closest("[data-stop]")) return; openDrawer(+r.dataset.id); };
      r.onkeydown = e => { if (e.key === "Enter" || e.key === " ") { e.preventDefault(); openDrawer(+r.dataset.id); } };
    });
  }

  document.addEventListener("pointerdown", e => { // click outside closes the dropdown without swallowing the click
    if (!S.pop || e.target.closest(".dd")) return;
    S.pop = ""; $app.querySelectorAll(".dd.open").forEach(d => { d.classList.remove("open"); d.querySelector(".dd-pop").remove(); d.querySelector(".dd-btn").setAttribute("aria-expanded", "false"); });
  });
  document.addEventListener("keydown", e => {
    if (e.key !== "Escape" || !S.pop) return;
    const k = S.pop; S.pop = ""; render(); $app.querySelector(`[data-dd="${k}"] .dd-btn`).focus();
  });

  // ---------- export (rows on screen -> .xlsx, built here, nothing leaves the browser) ----------
  function filterText() {
    const f = S.f, out = [], names = (l, k) => l.filter(o => f[k].includes(o[0])).map(o => o[1]).join(", ");
    if (f.month.length) out.push("ครบ Next Due: " + f.month.map(monthLabel).join(", "));
    if (f.status.length) out.push("สถานะ: " + STATUS.filter(s => f.status.includes(s.key)).map(s => s.label).join(", "));
    if (f.branch.length) out.push("สาขา: " + names(BRANCH, "branch"));
    if (f.site.length) out.push("สถานที่: " + [...f.site].sort().join(", "));
    if (f.type.length) out.push("ประเภท: " + [...f.type].sort().join(", "));
    if (f.res.length) out.push("ผลการบิน: " + names(RES, "res"));
    if (f.q.trim()) out.push("ค้นหา: " + f.q.trim());
    return out.length ? out.join(" · ") : "ไม่ได้กรอง (ทั้งหมด)";
  }
  function exportXlsx() {
    const rows = filtered(); if (!rows.length) return;
    const cols = [ // [header, width, value, isDate]
      ["ลำดับ", 7, (x, i) => i + 1], ["Site", 8, x => x.site], ["สถานที่", 44, x => x.name], ["Facility", 17, x => x.type],
      ["สาขา", 8, x => x.branch === "V" ? "PAPI" : x.branch], ["ผู้ให้บริการ", 17, x => x.holder], ["ใบอนุญาต / รหัส", 17, x => x.lic], ["หมายเหตุใบอนุญาต", 18, x => x.remark],
      ["สถานะ", 20, x => (ST[x.key] || ST["No Record"]).label],
      ["ข้อจำกัด", 25, x => !x.rk ? "" : x.rk === LIFTED ? LIFTED : "Restricted" + (CHG[x.rk] ? " · " + CHG[x.rk].short : "")],
      ["ผ่านล่าสุด", 12, x => x.last, true], ["เลขที่ผลล่าสุด", 19, x => x.lastRec], ["Next Due", 12, x => x.next, true], ["Extendable", 12, x => x.ext, true], ["รอบการบิน", 12, x => x.interval]
    ];
    const blob = xlsx("Facility", cols, rows, ["ทะเบียนการบินทดสอบ (FIRMS)", `ข้อมูล ณ ${stamp(S.loadedAt)} · ${rows.length} รายการ`, "ตัวกรอง — " + filterText()]);
    const n = new Date(), p = v => String(v).padStart(2, "0");
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = `FIRMS_Facility_${n.getFullYear()}${p(n.getMonth() + 1)}${p(n.getDate())}_${p(n.getHours())}${p(n.getMinutes())}.xlsx`;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 10000);
  }
  function xlsx(sheet, cols, rows, head) {
    const X = v => esc(String(v ?? "").replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, ""));
    const L = i => String.fromCharCode(65 + i); // up to 26 columns
    const txt = (ref, v, st) => `<c r="${ref}" s="${st}" t="inlineStr"><is><t xml:space="preserve">${X(v)}</t></is></c>`;
    const serial = ymd => (Date.parse(ymd + "T00:00:00Z") - Date.UTC(1899, 11, 30)) / 864e5;
    const hr = head.length + 2, last = L(cols.length - 1) + (hr + rows.length);
    let data = head.map((h, i) => `<row r="${i + 1}"${i ? "" : ' ht="22" customHeight="1"'}>${txt("A" + (i + 1), h, i ? 2 : 1)}</row>`).join("");
    data += `<row r="${hr}" ht="22" customHeight="1">${cols.map((c, i) => txt(L(i) + hr, c[0], 3)).join("")}</row>`;
    data += rows.map((x, ri) => { const r = hr + 1 + ri; return `<row r="${r}">${cols.map((c, i) => {
      const v = c[2](x, ri), ref = L(i) + r;
      if (typeof v === "number") return `<c r="${ref}" s="6"><v>${v}</v></c>`;
      if (c[3]) return v ? `<c r="${ref}" s="5"><v>${serial(v)}</v></c>` : `<c r="${ref}" s="5"/>`;
      return txt(ref, v, 4);
    }).join("")}</row>`; }).join("");
    const H = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n', M = "http://schemas.openxmlformats.org/spreadsheetml/2006/main", R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships", PR = "http://schemas.openxmlformats.org/package/2006/relationships", CT = "application/vnd.openxmlformats-officedocument.spreadsheetml.";
    const bd = '<border><left/><right/><top/><bottom/><diagonal/></border><border><left/><right/><top/><bottom style="thin"><color rgb="FFE6DED2"/></bottom><diagonal/></border>';
    const xf = (font, fill, border, num, al) => `<xf numFmtId="${num}" fontId="${font}" fillId="${fill}" borderId="${border}" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"${al || ""}/></xf>`;
    return zip([
      ["[Content_Types].xml", H + `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${CT}sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="${CT}worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="${CT}styles+xml"/></Types>`],
      ["_rels/.rels", H + `<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
      ["xl/workbook.xml", H + `<workbook xmlns="${M}" xmlns:r="${R}"><sheets><sheet name="${sheet}" sheetId="1" r:id="rId1"/></sheets><definedNames><definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">${sheet}!$A$${hr}:$${last.replace(/(\D+)/, "$1$")}</definedName><definedName name="_xlnm.Print_Titles" localSheetId="0">${sheet}!$${hr}:$${hr}</definedName></definedNames></workbook>`],
      ["xl/_rels/workbook.xml.rels", H + `<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${R}/styles" Target="styles.xml"/></Relationships>`],
      ["xl/styles.xml", H + `<styleSheet xmlns="${M}"><numFmts count="1"><numFmt numFmtId="164" formatCode="dd/mm/yyyy"/></numFmts><fonts count="4"><font><sz val="10"/><color rgb="FF2E2A26"/><name val="Tahoma"/></font><font><b/><sz val="14"/><color rgb="FF1F2A36"/><name val="Tahoma"/></font><font><sz val="10"/><color rgb="FF6F665D"/><name val="Tahoma"/></font><font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Tahoma"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF1F2A36"/></patternFill></fill></fills><borders count="2">${bd}</borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="7">${xf(0, 0, 0, 0)}${xf(1, 0, 0, 0)}${xf(2, 0, 0, 0)}${xf(3, 2, 0, 0)}${xf(0, 0, 1, 0)}${xf(0, 0, 1, 164, ' horizontal="center"')}${xf(0, 0, 1, 0, ' horizontal="center"')}</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`],
      ["xl/worksheets/sheet1.xml", H + `<worksheet xmlns="${M}"><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><dimension ref="A1:${last}"/><sheetViews><sheetView showGridLines="0" tabSelected="1" workbookViewId="0"><pane ySplit="${hr}" topLeftCell="A${hr + 1}" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A${hr + 1}" sqref="A${hr + 1}"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="18" customHeight="1"/><cols>${cols.map((c, i) => `<col min="${i + 1}" max="${i + 1}" width="${c[1]}" customWidth="1"/>`).join("")}</cols><sheetData>${data}</sheetData><autoFilter ref="A${hr}:${last}"/><pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="0"/></worksheet>`]
    ]);
  }
  function zip(files) { // stored (no compression): enough for a few hundred rows
    const T = Array.from({ length: 256 }, (_, n) => { for (let k = 0; k < 8; k++) n = n & 1 ? 0xEDB88320 ^ (n >>> 1) : n >>> 1; return n >>> 0; });
    const crc = b => { let c = ~0; for (const v of b) c = T[(c ^ v) & 255] ^ (c >>> 8); return ~c >>> 0; };
    const rec = l => { const u = new Uint8Array(l.reduce((s, x) => s + x[1], 0)), d = new DataView(u.buffer); let o = 0; l.forEach(([v, n]) => { n === 4 ? d.setUint32(o, v, true) : d.setUint16(o, v, true); o += n; }); return u; };
    const enc = new TextEncoder(), body = [], dir = []; let off = 0, dl = 0;
    files.forEach(([name, text]) => {
      const n = enc.encode(name), b = enc.encode(text), c = crc(b);
      const common = [[20, 2], [0x0800, 2], [0, 2], [0, 2], [0x21, 2], [c, 4], [b.length, 4], [b.length, 4], [n.length, 2], [0, 2]];
      body.push(rec([[0x04034b50, 4], ...common]), n, b);
      const h = rec([[0x02014b50, 4], [20, 2], ...common, [0, 2], [0, 2], [0, 2], [0, 4], [off, 4]]);
      dir.push(h, n); off += 30 + n.length + b.length; dl += h.length + n.length;
    });
    return new Blob([...body, ...dir, rec([[0x06054b50, 4], [0, 2], [0, 2], [files.length, 2], [files.length, 2], [dl, 4], [off, 4], [0, 2]])], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
  }

  // ---------- drawer ----------
  function openDrawer(id, silent) {
    const x = S.fac.find(f => f.id === id); if (!x) return closeDrawer();
    S.open = id;
    const hist = S.recs.filter(r => r.facId === id).sort((a, b) => (b.end || "").localeCompare(a.end || "") || b.id - a.id);
    $drawer.innerHTML = `
      <div class="d-head">
        <button class="icon-btn close" id="dClose" aria-label="ปิด">${ICON.x}</button>
        <div class="tag">FACILITY</div>
        <h2 id="dTitle">${esc(x.site)}</h2>
        <h3>${esc(x.type)}</h3>
        <p>${esc(x.name)}<br>${x.remark ? `<span class="ltag">${esc(x.remark)}</span> ${esc(x.lic)}` : "ใบอนุญาต " + esc(x.lic)}${x.holder ? " · " + esc(x.holder) : ""}</p>
        <div class="row2">${pill(x.key)}<a class="btn ghost sm" href="${esc(folderLink(x))}" target="_blank" rel="noopener">${ic("folder", 15)} โฟลเดอร์ไฟล์</a>${C.oldReportsUrl ? `<a class="btn ghost sm" href="${esc(C.oldReportsUrl)}" target="_blank" rel="noopener" title="รายงานผลการบินทดสอบก่อนใช้ FIRMS (โฟลเดอร์ OneDrive ของกอง AF)">${ic("archive", 15)} รายงานเก่า</a>` : ""}${S.canAdd ? `<a class="btn sm" href="${esc(recorderLink(x.lic))}" target="_blank" rel="noopener">${ic("record", 15)} บันทึกผลของ Facility นี้</a>` : ""}</div>
      </div>
      <div class="d-body">
        <dl class="facts">
          <div><dt>Next Due</dt><dd class="num">${dmy(x.next)}</dd></div>
          <div><dt>Extendable Due</dt><dd class="num">${dmy(x.ext)}</dd></div>
          <div><dt>ผลผ่านล่าสุด</dt><dd class="num">${dmy(x.last)}${x.lastRec ? " · " + esc(x.lastRec) : ""}</dd></div>
          <div><dt>รอบการบิน · สาขา</dt><dd>${esc(x.interval)}${x.branch ? " · " + esc(x.branch) : ""}</dd></div>
        </dl>
        ${restrCard(x)}
        <div class="h-sec"><h4>${ic("history", 17)}ประวัติผลการบินทดสอบ</h4><span>${hist.length} ครั้ง</span></div>
        ${hist.length ? hist.map(recHtml).join("") : `<div class="rec dim">ยังไม่มีผลการบินทดสอบในระบบ</div>`}
      </div>`;
    if (!silent || $drawer.hidden) {
      $drawer.hidden = false; $scrim.hidden = false; document.body.style.overflow = "hidden";
      document.getElementById("dClose").focus();
    }
    document.getElementById("dClose").onclick = closeDrawer;
  }
  // restriction state of the latest pass, shown above the history
  function restrCard(x) {
    const r = x.lr; if (!x.rk || !r) return "";
    const c = CHG[x.rk];
    const lifted = x.rk === LIFTED;
    const head = c ? c.head : "Restricted · ใช้งานแบบมีข้อจำกัด";
    const sub = c ? c.sub : "ไม่มีข้อมูลเทียบกับครั้งก่อน (บันทึกก่อนเริ่มใช้การเทียบข้อจำกัด) ดูรายละเอียดในรายงาน";
    const prevA = r.prev ? (r.prevLink ? `<a href="${esc(r.prevLink)}" target="_blank" rel="noopener">${esc(r.prev)}</a>` : esc(r.prev)) : "";
    return `<section class="rcard${lifted ? " ok" : c && c.hot ? " hot" : ""}" aria-label="ข้อจำกัดของผลผ่านล่าสุด">
      <div class="rc-h">${ic(CHG_ICON[x.rk] || "restricted", 18)}${esc(head)}</div>
      <div class="rc-s">${esc(sub)}</div>
      <div class="rc-s">ผลผ่านล่าสุด ${esc(r.fir)} · บินวันที่ ${range(r.start, r.end)}${prevA ? " · เทียบกับ " + prevA : ""}</div>
      ${r.note && !lifted ? `<div class="rc-n"><b>${c && c.hot ? "สรุปข้อจำกัด (จาก AF)" : "หมายเหตุ"}</b>${esc(r.note)}</div>` : ""}
      ${r.file || r.prevLink ? `<div class="links">${r.file ? `<a class="btn ghost sm" href="${esc(r.file)}" target="_blank" rel="noopener">${ic("report", 15)} รายงานครั้งนี้</a>` : ""}${r.prevLink ? `<a class="btn ghost sm" href="${esc(r.prevLink)}" target="_blank" rel="noopener">${ic("report", 15)} รายงานครั้งก่อน${r.prev ? " (" + esc(r.prev) + ")" : ""}</a>` : ""}</div>` : ""}
    </section>`;
  }
  function recHtml(r) {
    const col = RESULT_COLOR[r.result] || "var(--text)";
    const meas = r.result === "Unusable" && r.measure ? ` · มาตรการ ${esc(r.measure)}${r.measure === "Other" ? (r.done ? " (เสร็จแล้ว)" : " (ยังไม่เสร็จ)") : ""}` : "";
    const letter = r.letterNo || r.letterDate ? `${esc(r.letterNo || "–")}${r.letterDate ? " ลงวันที่ " + dmy(r.letterDate) : ""}` : "–";
    const c = CHG[r.chg];
    const prevA = r.prev ? (r.prevLink ? `<a href="${esc(r.prevLink)}" target="_blank" rel="noopener">${esc(r.prev)}</a>` : esc(r.prev)) : "";
    return `<article class="rec">
      <div class="rec-top"><span class="fir">${esc(r.fir)}</span><span class="when num">${range(r.start, r.end)}${r.itype ? " · " + esc(r.itype) : ""}</span>${r.baseline ? '<span class="badge">ข้อมูลย้อนหลัง</span>' : ""}</div>
      <div class="rec-res" style="color:${col}">${RES_ICON[r.result] ? ic(RES_ICON[r.result], 17) : ""}${esc(r.result || "–")}<span style="font-weight:400;color:var(--muted)">${meas}</span></div>
      <dl>
        ${c ? `<dt>เทียบครั้งก่อน</dt><dd>${rtag(r.chg, false)}${prevA ? ` <span class="dim">กับ</span> ${prevA}` : ""}</dd>` : ""}
        ${r.result !== "Unusable" ? `<dt>Next / Ext.</dt><dd class="num">${dmy(r.next)} · ${dmy(r.ext)}</dd>` : ""}
        <dt>วันที่รับรอง</dt><dd class="num">${dmy(r.cert)}</dd>
        <dt>หนังสือแจ้งผล</dt><dd>${letter}</dd>
      </dl>
      ${r.file || r.letter ? `<div class="links">${r.file ? `<a class="btn ghost sm" href="${esc(r.file)}" target="_blank" rel="noopener">${ic("report", 15)} รายงานผลการบิน</a>` : ""}${r.letter ? `<a class="btn ghost sm" href="${esc(r.letter)}" target="_blank" rel="noopener">${ic("letter", 15)} หนังสือแจ้งผล</a>` : ""}</div>` : ""}
      ${r.note ? `<div class="note">${c && c.hot ? "<b>สรุปข้อจำกัด</b>" : ""}${esc(r.note)}</div>` : ""}
      ${r.by ? `<div class="by">บันทึกโดย ${esc(r.by)}</div>` : ""}
    </article>`;
  }
  function closeDrawer() {
    S.open = null; $drawer.hidden = true; $scrim.hidden = true; document.body.style.overflow = "";
  }
  $scrim.onclick = closeDrawer;
  document.addEventListener("keydown", e => { if (e.key === "Escape" && !$drawer.hidden) closeDrawer(); });

  // ---------- home (landing) ----------
  function setGroups(g) { // g = SharePoint group titles of the current user; null in demo
    S.canAdd = g ? g.some(x => C.recorderGroups.includes(x)) : DEMO_ADD;
    S.groupsChecked = true;
  }
  async function checkGroups() {
    if (DEMO) return setGroups(null);
    if (S.groupsChecked) return;
    try {
      const tk = await token(); if (!tk) return;
      setGroups(await sp(tk, "/_api/web/currentuser/groups?$select=Title").then(d => d.value.map(x => x.Title)));
    } catch (e) { console.warn("FIRMS: group check failed", e); }
  }
  function tile(n, en, title, desc, act, href, ext) {
    return `<a class="tile" href="${esc(href)}"${ext ? ' target="_blank" rel="noopener"' : ""}>
      <span class="tile-top"><span class="num">${n}</span><span class="en">${esc(en)}</span></span>
      <span class="t">${esc(title)}</span><span class="d">${esc(desc)}</span>
      <span class="tile-go"><span class="act">${esc(act)}</span><span class="circ">${ext ? ICON.ext : ICON.arrow}</span></span></a>`;
  }
  function lockedTile(n, en, title, why) {
    return `<div class="tile off" aria-disabled="true">
      <span class="tile-top"><span class="num">${n}</span><span class="en">${esc(en)}</span></span>
      <span class="t">${esc(title)}</span><span class="d">${esc(why)}</span>
      <span class="tile-go"><span class="act">ไม่มีสิทธิ์ใช้งาน</span><span class="circ">${ICON.lock}</span></span></div>`;
  }
  function renderHome() {
    const libUrl = C.siteUrl + "/" + C.libraryUrl + "/Forms/AllItems.aspx";
    const rec = S.canAdd
      ? tile("02", "FIRMS Recorder", "บันทึกผลการบินทดสอบ", "บันทึกผลบินครั้งใหม่ พร้อมแนบรายงานและหนังสือแจ้งผล", "บันทึกผล", recorderLink(), true)
      : lockedTile("02", "FIRMS Recorder", "บันทึกผลการบินทดสอบ", "เฉพาะเจ้าหน้าที่กอง AF ที่ได้รับสิทธิ์บันทึกผล");
    // folder: open to everyone signed in; SharePoint itself decides who can read it
    // (the NA Members group holds the Microsoft 365 group, which /currentuser/groups does not expand)
    const lib = tile("03", "Document", "โฟลเดอร์รายงานผล", "ไฟล์รายงานและหนังสือแจ้งผล แยกตามสถานที่และประเภทเครื่อง", "เปิดโฟลเดอร์", libUrl, true);
    $app.innerHTML = `
      <section class="home">
        <p class="home-kicker">ฐานข้อมูลรายงานผลการบินทดสอบ</p>
        <h1 class="home-title">Flight Inspection Report<br>Management System</h1>
        <nav class="tiles" aria-label="เมนูหลัก">
          ${tile("01", "Dashboard", "ภาพรวมการบินทดสอบ", "สถานะทุก Facility, Next Due และประวัติผลการบินทดสอบ", "เปิด Dashboard", "#dashboard", false)}
          ${rec}
          ${lib}
        </nav>
        ${versionNote()}
      </section>`;
    const vb = document.getElementById("verBtn"); if (vb) vb.onclick = openChangelog;
  }

  // ---------- version note + changelog pop-up (assets/changelog.js · first block = current version) ----------
  const LOG = Array.isArray(window.FIRMS_CHANGELOG) ? window.FIRMS_CHANGELOG : [];
  function versionNote() {
    const v = LOG[0]; if (!v) return "";
    return `<p class="ver">FIRMS เวอร์ชัน ${esc(v.version)}${v.stage ? ` (${esc(v.stage)})` : ""} · ${esc(v.date)}<button type="button" id="verBtn" aria-haspopup="dialog">ดูสิ่งที่เปลี่ยนแปลง</button></p>`;
  }
  function openChangelog() {
    const items = v => { // group by part of the system, keep first-seen order
      const g = new Map(); v.items.forEach(([a, t]) => g.set(a, [...(g.get(a) || []), t]));
      return [...g].map(([a, l]) => `<h4>${esc(a)}</h4><ul>${l.map(t => `<li>${esc(t)}</li>`).join("")}</ul>`).join("");
    };
    const [cur, ...old] = LOG;
    const d = document.createElement("dialog");
    d.className = "log"; d.setAttribute("aria-labelledby", "logT");
    d.innerHTML = `<div class="log-h"><div><h2 id="logT">สิ่งที่เปลี่ยนในเวอร์ชัน ${esc(cur.version)}</h2><p>${esc(cur.date)}${old[0] ? ` · เทียบกับเวอร์ชัน ${esc(old[0].version)}` : ""}</p></div>
        <button type="button" class="icon-btn" aria-label="ปิด">${ICON.x}</button></div>
      <div class="log-b">${items(cur)}
        ${old.length ? `<h3>เวอร์ชันก่อนหน้า</h3>${old.map(v => `<details><summary>เวอร์ชัน ${esc(v.version)}<span>${esc(v.date)}</span></summary>${items(v)}</details>`).join("")}` : ""}</div>`;
    d.querySelector(".icon-btn").onclick = () => d.close();
    d.onclick = e => { if (e.target === d) d.close(); }; // click on the backdrop
    d.onclose = () => { d.remove(); document.body.style.overflow = ""; document.getElementById("verBtn")?.focus(); };
    document.body.appendChild(d); document.body.style.overflow = "hidden"; d.showModal();
  }
  async function route() {
    const v = view();
    document.title = v === "dashboard" ? "FIRMS · Dashboard" : "FIRMS";
    if (v !== "dashboard" && !$drawer.hidden) closeDrawer();
    document.body.classList.toggle("is-home", v === "home");
    renderTop();
    window.scrollTo(0, 0);
    if (v === "home") {
      if (!S.groupsChecked && !DEMO) $app.innerHTML = `<section class="home"><div class="skeleton" style="height:16px;width:240px"></div><div class="skeleton" style="height:48px;width:min(560px,100%);margin-top:16px"></div><div class="tiles"><div class="tile skel"></div><div class="tile skel"></div><div class="tile skel"></div></div></section>`;
      await checkGroups();
      if (view() === "home") renderHome();
      return;
    }
    if (S.loadedAt) render(); else await load(true);
  }
  window.addEventListener("hashchange", () => { if (S.account || DEMO) route(); });

  // ---------- states ----------
  function stateCard(title, text, err, action) {
    return `<div class="state"><img src="assets/firms-icon.png" alt="" width="64" height="64"><h1>${esc(title)}</h1><p>${esc(text)}</p>${err ? `<div class="err">${esc(err)}</div>` : ""}${action || ""}</div>`;
  }
  function skeleton() {
    return `<div class="page-head"><div style="width:320px"><div class="skeleton" style="height:26px;width:60%"></div><div class="skeleton" style="margin-top:10px;width:80%"></div></div></div>
      <div class="panel" style="padding:20px">${Array.from({ length: 8 }, () => '<div class="skeleton" style="margin:14px 0"></div>').join("")}</div>`;
  }

  // ---------- refresh when returning to the tab ----------
  document.addEventListener("visibilitychange", () => {
    if (document.visibilityState === "visible" && view() === "dashboard" && S.loadedAt && (Date.now() - S.loadedAt) / 60000 > C.staleMinutes) load(false);
  });

  // ---------- boot ----------
  (async () => {
    if (DEMO) return route();
    try {
      pca = new msal.PublicClientApplication({
        auth: { clientId: C.clientId, authority: "https://login.microsoftonline.com/" + C.tenantId, redirectUri: C.redirectUri },
        cache: { cacheLocation: "sessionStorage" }
      });
      await pca.initialize();
      const resp = await pca.handleRedirectPromise();
      const account = resp?.account || pca.getAllAccounts()[0];
      if (!account) {
        $app.innerHTML = stateCard("FIRMS", "ฐานข้อมูลรายงานผลการบินทดสอบ · เข้าสู่ระบบด้วยบัญชี CAAT", "",
          `<button class="btn" id="login">เข้าสู่ระบบด้วยบัญชี CAAT</button>`);
        document.getElementById("login").onclick = () => pca.loginRedirect({ scopes: [C.spScope] });
        return;
      }
      pca.setActiveAccount(account); S.account = account;
      await route();
    } catch (e) {
      $app.innerHTML = stateCard("เข้าสู่ระบบไม่สำเร็จ", "ลองใหม่อีกครั้ง ถ้ายังไม่ได้ ส่งข้อความด้านล่างให้ Admin",
        e.errorCode ? e.errorCode + ": " + e.errorMessage : e.message, `<button class="btn" id="login">ลองใหม่</button>`);
      const b = document.getElementById("login"); if (b) b.onclick = () => location.reload();
    }
  })();
})();
