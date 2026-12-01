/* Orders Placed — the calculation. No DOM in here: the page and the Node checks
 * load this same file, so what is verified is what runs.
 *
 * Every function takes sheets as [{ name, rows }] where rows is an array of
 * arrays — SheetJS `sheet_to_json(ws, { header: 1, raw: true })`. Dates arrive
 * as Excel serial numbers and are converted here in UTC: SheetJS's own Date
 * objects are built in local time and can move midnight on the 1st into the
 * previous month, which would put a day's orders in the wrong column.
 */
(function (root, factory) {
  const api = factory();
  if (typeof module === "object" && module.exports) module.exports = api;
  else root.OrdersCalc = api;
})(typeof self !== "undefined" ? self : this, function () {
  "use strict";

  const PVS = "Proj vs SO";
  const FR = "Fill Rate";
  // The row that carries whatever no Group claims. Named here because the
  // output, the history matching and the Coverage table all refer to it.
  const RESIDUAL = "Others (not in any Group)";
  const MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];

  const PVS_COLS = ["Month", "Year", "Item Group", "item_parent", "SO Qty"];
  const FR_COLS = ["Sales Order Date", "Stock Qty in KGS", "Item Group", "NEW MIS ITEM GROUP", "Parent Item", "Item Name"];
  // Read when present, in either file. Both carry the same Item Code
  // ("Dry Fruit Mix_15-30191"), which is what joins an item across the two.
  const ITEM_COLS = ["Item Code", "Item Name"];

  // Fill-rate filter columns: master field → row field → header in the report.
  const FR_FILTERS = [
    { field: "itemGroup", label: "Item Group" },
    { field: "newMis", label: "NEW MIS ITEM GROUP" },
    { field: "parentItem", label: "Parent Item" },
  ];

  const GROUP_HEADERS = ["Group", "Source", "Item Group", "NEW MIS ITEM GROUP", "Parent Item", "Item Name contains"];
  const MAP_HEADERS = ["Match column", "Value", "Group"];

  /* ── text and numbers ───────────────────────────────────────────── */

  // Labels arrive with stray spaces, tabs and mixed case: "Trail mix" vs
  // "Trail Mix", "Satva Mix " with a trailing space.
  const clean = v => (v == null ? "" : String(v)).replace(/\s+/g, " ").trim();
  const norm = v => clean(v).toLowerCase();
  const normHeader = v => norm(v).replace(/[_.]+/g, " ").replace(/\s+/g, " ").trim();

  function toNum(v) {
    if (typeof v === "number") return Number.isFinite(v) ? v : 0;
    if (v == null) return 0;
    const n = parseFloat(String(v).replace(/,/g, ""));
    return Number.isFinite(n) ? n : 0;
  }

  // A cached cell value that really is a number — "#N/A", blanks and text are not.
  function numOrNull(v) {
    if (typeof v === "number") return Number.isFinite(v) ? v : null;
    if (typeof v === "string" && /^-?[\d,]*\.?\d+$/.test(v.trim())) return parseFloat(v.replace(/,/g, ""));
    return null;
  }

  // Sums of kg carry float noise (249.6000000000001); keep them to the gram.
  const toGram = n => Math.round(n * 1000) / 1000;

  // "a, b; c" → ["a", "b", "c"], normalised. Used for every multi-value master cell.
  const splitList = v => String(v == null ? "" : v).split(/[,;\n]/).map(norm).filter(Boolean);
  const showList = v => String(v == null ? "" : v).split(/[,;\n]/).map(clean).filter(Boolean).join(", ");

  /* ── months ─────────────────────────────────────────────────────── */

  const monthKey = (y, m) => `${y}-${String(m).padStart(2, "0")}`;
  const keyParts = k => k.split("-").map(Number);
  const monthLabel = k => { const [y, m] = keyParts(k); return `${MONTHS[m - 1]} ${y}`; };

  const validYM = (y, m) => (y >= 1990 && y <= 2100 && m >= 1 && m <= 12 ? { y, m } : null);
  const fullYear = s => { const n = parseInt(s, 10); return n < 100 ? 2000 + n : n; };
  const monthFromName = s => MONTHS.findIndex(n => n.toLowerCase() === norm(s).slice(0, 3)) + 1;

  function serialYM(n) {
    const d = new Date(Math.round((n - 25569) * 86400) * 1000);
    return validYM(d.getUTCFullYear(), d.getUTCMonth() + 1);
  }

  // Year and month of a date cell: an Excel serial, a Date, "2026-09-30",
  // "30-09-2026" / "30/09/2026" (day first, as these exports write it),
  // "30-Sep-2026", "Sep-26", "September 2026".
  function parseYM(v) {
    if (v == null || v === "") return null;
    if (v instanceof Date) return isNaN(v) ? null : validYM(v.getFullYear(), v.getMonth() + 1);
    if (typeof v === "number") return v >= 20000 && v < 80000 ? serialYM(v) : null;
    const s = String(v).trim();
    let r;
    if ((r = s.match(/^(\d{4})[-/.](\d{1,2})(?:[-/.]\d{1,2})?(?:[ T].*)?$/))) return validYM(+r[1], +r[2]);
    if ((r = s.match(/^\d{1,2}[-/.](\d{1,2})[-/.](\d{4}|\d{2})(?:[ T].*)?$/))) return validYM(fullYear(r[2]), +r[1]);
    if ((r = s.match(/^(?:\d{1,2}[-/ ])?([A-Za-z]{3,9})\.?[-/ ,']+(\d{4}|\d{2})(?:[ T].*)?$/))) {
      const m = monthFromName(r[1]);
      return m ? validYM(fullYear(r[2]), m) : null;
    }
    if (/^\d+(\.\d+)?$/.test(s)) return parseYM(Number(s));
    return null;
  }

  // Proj vs SO carries the month as a name ("September") beside a Year column.
  function pvsMonth(monthCell, yearCell) {
    let y = typeof yearCell === "number" ? Math.trunc(yearCell) : parseInt(clean(yearCell), 10);
    let m = 0;
    const s = typeof monthCell === "string" ? monthCell.trim() : null;
    if (typeof monthCell === "number" && monthCell >= 1 && monthCell <= 12) m = Math.trunc(monthCell);
    else if (s && /^\d{1,2}$/.test(s)) m = +s;
    else if (s && /^[A-Za-z]{3,9}\.?$/.test(s)) m = monthFromName(s);
    else {
      const p = parseYM(monthCell);
      if (p) { m = p.m; if (!y) y = p.y; }
    }
    const ok = validYM(y, m);
    return ok ? monthKey(ok.y, ok.m) : null;
  }

  /* ── reading the inputs ─────────────────────────────────────────── */

  // The header row may sit below a title; look through the first 15 rows.
  // `optional` columns are taken when the file has them and skipped when not —
  // Item Code and Item Name are read that way, so an older export without them
  // still works, just without the item-level breakup.
  function findHeader(rows, required, optional = []) {
    const want = required.map(normHeader);
    for (let r = 0; r < Math.min(rows.length, 15); r++) {
      const idx = new Map();
      (rows[r] || []).forEach((h, c) => { const k = normHeader(h); if (k && !idx.has(k)) idx.set(k, c); });
      if (want.every(w => idx.has(w))) {
        const col = {};
        required.forEach((name, i) => { col[name] = idx.get(want[i]); });
        for (const name of optional) {
          const k = normHeader(name);
          if (idx.has(k)) col[name] = idx.get(k);
        }
        return { row: r, col };
      }
    }
    return null;
  }

  // Distinct labels per column, normalised → as first written. Feeds the
  // "value not found" checks and the master editor's suggestions.
  function labelCollector(names) {
    const maps = {};
    names.forEach(n => { maps[n] = new Map(); });
    return {
      add(name, raw) { const k = norm(raw); if (k && !maps[name].has(k)) maps[name].set(k, clean(raw)); },
      maps,
    };
  }

  function readProjVsSo(sheet) {
    const h = findHeader(sheet.rows, PVS_COLS, ITEM_COLS);
    if (!h) return null;
    const c = h.col;
    const labels = labelCollector(["Item Group", "item_parent", "Item Code", "Item Name"]);
    const rows = [];
    const months = new Map();
    let undated = 0, undatedQty = 0;
    for (let r = h.row + 1; r < sheet.rows.length; r++) {
      const row = sheet.rows[r];
      if (!row) continue;
      const qty = toNum(row[c["SO Qty"]]);
      const month = pvsMonth(row[c.Month], row[c.Year]);
      if (!month) {
        if (qty) { undated++; undatedQty += qty; }
        continue;
      }
      labels.add("Item Group", row[c["Item Group"]]);
      labels.add("item_parent", row[c.item_parent]);
      labels.add("Item Code", row[c["Item Code"]]);
      labels.add("Item Name", row[c["Item Name"]]);
      rows.push({
        month, itemGroup: norm(row[c["Item Group"]]), itemParent: norm(row[c.item_parent]),
        itemCode: norm(row[c["Item Code"]]), itemName: norm(row[c["Item Name"]]), qty,
      });
      const mm = months.get(month) || { rows: 0, qty: 0 };
      mm.rows++; mm.qty += qty;
      months.set(month, mm);
    }
    return { kind: "pvs", sheet: sheet.name, headerRow: h.row + 1, rows, months, undated, undatedQty, labels: labels.maps };
  }

  function readFillRate(sheet) {
    const h = findHeader(sheet.rows, FR_COLS, ITEM_COLS);
    if (!h) return null;
    const c = h.col;
    const labels = labelCollector(["Item Group", "NEW MIS ITEM GROUP", "Parent Item", "Item Code", "Item Name"]);
    const rows = [];
    const months = new Map();
    let undated = 0, undatedQty = 0;
    for (let r = h.row + 1; r < sheet.rows.length; r++) {
      const row = sheet.rows[r];
      if (!row) continue;
      const qty = toNum(row[c["Stock Qty in KGS"]]);
      const ym = parseYM(row[c["Sales Order Date"]]);
      // A row with no order date cannot be put in a month. Footers ("Total")
      // carry no kg and are dropped quietly; anything with kg is reported.
      if (!ym) {
        if (qty) { undated++; undatedQty += qty; }
        continue;
      }
      const month = monthKey(ym.y, ym.m);
      labels.add("Item Group", row[c["Item Group"]]);
      labels.add("NEW MIS ITEM GROUP", row[c["NEW MIS ITEM GROUP"]]);
      labels.add("Parent Item", row[c["Parent Item"]]);
      labels.add("Item Code", row[c["Item Code"]]);
      labels.add("Item Name", row[c["Item Name"]]);
      rows.push({
        month,
        itemGroup: norm(row[c["Item Group"]]),
        newMis: norm(row[c["NEW MIS ITEM GROUP"]]),
        parentItem: norm(row[c["Parent Item"]]),
        itemName: norm(row[c["Item Name"]]),
        itemCode: norm(row[c["Item Code"]]),
        qty,
      });
      const mm = months.get(month) || { rows: 0, qty: 0 };
      mm.rows++; mm.qty += qty;
      months.set(month, mm);
    }
    return { kind: "fr", sheet: sheet.name, headerRow: h.row + 1, rows, months, undated, undatedQty, labels: labels.maps };
  }

  // A previous output: "Group" in column A of a header row whose other cells
  // are months. Grand Total rows are skipped — they are recomputed.
  function readPrevious(sheet) {
    const rows = sheet.rows;
    for (let r = 0; r < Math.min(rows.length, 15); r++) {
      const hdr = rows[r] || [];
      if (norm(hdr[0]) !== "group") continue;
      const cols = [];
      for (let c = 1; c < hdr.length; c++) {
        const p = parseYM(hdr[c]);
        if (p) cols.push({ c, month: monthKey(p.y, p.m) });
      }
      if (!cols.length) continue;
      const groups = [];
      const totals = { kg: {}, tons: {} };
      for (let i = r + 1; i < rows.length; i++) {
        const row = rows[i] || [];
        const name = clean(row[0]);
        if (!name) continue;
        const values = {};
        for (const { c, month } of cols) {
          const v = numOrNull(row[c]);
          if (v != null) values[month] = v;
        }
        if (/^grand total/i.test(name)) {
          if (/ton/i.test(name)) Object.assign(totals.tons, values);
          else Object.assign(totals.kg, values);
          continue;
        }
        groups.push({ group: name, values });
      }
      const months = [...new Set(cols.map(x => x.month))].sort();
      return { kind: "prev", sheet: sheet.name, headerRow: r + 1, months, groups, totals };
    }
    return null;
  }

  const READERS = { pvs: readProjVsSo, fr: readFillRate, prev: readPrevious };

  // Every sheet in a workbook that reads as the given kind, in workbook order.
  function detect(kind, sheets) {
    const out = [];
    for (const s of sheets) {
      const res = READERS[kind](s);
      if (res) out.push(res);
    }
    return out;
  }

  // Parses a workbook and finds every input it holds, so one file carrying
  // both tabs can fill both slots. XLSX (SheetJS) is passed in so the page,
  // its worker and Node all run this. `raw` keeps CSV text as written — a
  // day-first "05/09/2026" must not be re-read as 9 May.
  function readWorkbook(XLSX, data) {
    const bytes = data instanceof ArrayBuffer ? new Uint8Array(data) : data;
    const wb = XLSX.read(bytes, { type: "array", dense: true, raw: true, cellDates: false, cellText: false, cellNF: false, cellStyles: false, cellHTML: false });
    const sheets = wb.SheetNames.map(name => ({
      name,
      rows: XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, raw: true, defval: null, blankrows: true }),
    }));
    let master = null;
    try { master = readMaster(sheets); } catch (e) { master = null; }
    return { sheetNames: wb.SheetNames, pvs: detect("pvs", sheets), fr: detect("fr", sheets), prev: detect("prev", sheets), master };
  }

  /* ── pivots ─────────────────────────────────────────────────────── */

  // A pivot of one input file for one month: each level's label with its own
  // total, flattened depth-first so a sheet can print it with indents. Levels
  // are given as [{ field, labelMap }], outermost first, and every level is
  // sorted by its own total so the big numbers are at the top.
  function buildPivot(rows, month, levels) {
    const node = () => ({ qty: 0, rows: 0, kids: new Map() });
    const root = node();
    for (const r of rows) {
      if (r.month !== month) continue;
      let at = root;
      at.qty += r.qty; at.rows++;
      for (const lv of levels) {
        const k = r[lv.field] || "";
        if (!at.kids.has(k)) at.kids.set(k, node());
        at = at.kids.get(k);
        at.qty += r.qty; at.rows++;
      }
    }
    const list = [];
    const walk = (parent, depth) => {
      for (const [k, kid] of [...parent.kids.entries()].sort((a, b) => b[1].qty - a[1].qty)) {
        list.push({ depth, key: k, label: levels[depth].labelMap.get(k) || k || "(blank)", qty: toGram(kid.qty), rows: kid.rows });
        walk(kid, depth + 1);
      }
    };
    walk(root, 0);
    return { list, total: { qty: toGram(root.qty), rows: root.rows } };
  }

  /* ── master ─────────────────────────────────────────────────────── */

  function normSource(v) {
    const s = norm(v);
    if (s.startsWith("proj") || s.includes("vs so") || s === "pvs") return PVS;
    if (s.startsWith("fill") || s === "fr") return FR;
    return null;
  }

  function normMapColumn(v) {
    const s = normHeader(v);
    if (s === "item group") return "itemGroup";
    if (s === "item parent" || s === "parent item" || s === "parent") return "itemParent";
    return null;
  }

  // "16" or "16 g" means a pack size: 16 followed by g / gm / gms / gram(s),
  // and not part of a bigger number — "160 g" and "1.16 g" are not 16 g.
  // Anything else is a plain case-insensitive "contains".
  const UNIT = "(?:g|gm|gms|gram|grams)";
  function nameTest(token) {
    const m = token.match(new RegExp(`^(\\d+(?:\\.\\d+)?)\\s*${UNIT}?$`));
    if (m) {
      const re = new RegExp(`(?:^|[^\\d.])${m[1].replace(".", "\\.")}\\s*${UNIT}(?![a-z])`);
      return s => re.test(s);
    }
    return s => s.includes(token);
  }

  function compileFillRate(g) {
    const tests = [];
    const parts = [];
    const lists = [];
    for (const { field, label } of FR_FILTERS) {
      const list = splitList(g[field]);
      if (!list.length) continue;
      const set = new Set(list);
      tests.push(row => set.has(row[field]));
      parts.push(`${label} ${list.length > 1 ? "in" : "="} ${showList(g[field])}`);
      lists.push({ label, list, shown: showList(g[field]).split(", ") });
    }
    const names = splitList(g.itemName);
    if (names.length) {
      const fns = names.map(nameTest);
      tests.push(row => fns.some(f => f(row.itemName)));
      parts.push(`Item Name has ${showList(g.itemName)}`);
    }
    return { tests, lists, text: parts.length ? parts.join(" AND ") : "no rule — 0" };
  }

  /* ── the calculation ────────────────────────────────────────────── */

  function compute(master, pvs, fr, prev) {
    const notes = [];
    const warn = text => notes.push({ level: "warn", text });
    const info = text => notes.push({ level: "info", text });

    const months = fr ? [...fr.months.keys()].sort() : [];

    // Groups, in output order. A blank name is an unfinished row; a repeat is
    // ignored so a Group is never counted twice in the total.
    const groups = [];
    const byName = new Map();
    for (const raw of master.groups || []) {
      const name = clean(raw.group);
      if (!name) continue;
      if (byName.has(norm(name))) { warn(`"${name}" is listed twice in the master; only the first row is used.`); continue; }
      let source = normSource(raw.source);
      if (!source) { warn(`"${name}" has no valid Source; treated as Fill Rate.`); source = FR; }
      const g = { group: name, source, raw };
      groups.push(g);
      byName.set(norm(name), g);
    }

    // Proj vs SO mapping. A Group matched through several rows counts each
    // Proj vs SO row once — Berry Mix is listed under both Item Group and
    // item_parent and must not double.
    const pvsRules = new Map();
    for (const r of master.pvsMap || []) {
      const gName = clean(r.group), value = norm(r.value);
      if (!gName && !value) continue;
      const field = normMapColumn(r.column);
      if (!field) { warn(`Proj vs SO mapping "${clean(r.value)}" has match column "${clean(r.column)}"; use Item Group or item_parent.`); continue; }
      if (!value) continue;
      const g = byName.get(norm(gName));
      if (!g) { warn(`Proj vs SO mapping "${clean(r.value)}" points to Group "${gName}", which is not in the Groups list.`); continue; }
      // A mapping on a Group whose Source is Fill Rate is still read: it is that
      // Group's fallback for a month the fill rate cannot answer.
      const colLabel = field === "itemGroup" ? "Item Group" : "item_parent";
      if (!pvsRules.has(g.group)) pvsRules.set(g.group, []);
      pvsRules.get(g.group).push({ field, value, label: `${colLabel} = ${clean(r.value)}`, colLabel, raw: clean(r.value) });
      if (pvs && !pvs.labels[colLabel].has(value)) {
        warn(`${g.group}: ${colLabel} "${clean(r.value)}" does not appear anywhere in the Proj vs SO file.`);
      }
    }

    // Mapping values by column. Proj vs SO's Item Group holds the fill rate's
    // NEW MIS ITEM GROUP vocabulary and its item_parent holds Parent Item, so
    // the same two sets answer "does any Group claim this line?" on both sides.
    const mapIG = new Set(), mapIP = new Set();
    for (const conds of pvsRules.values()) {
      for (const c of conds) (c.field === "itemGroup" ? mapIG : mapIP).add(c.value);
    }

    const missingPvsMonths = pvs ? months.filter(m => !pvs.months.has(m)) : months.slice();
    const noRule = [];
    const rows = [];
    const frRules = [];

    // Both sides are computed for every Group and `Source` is the preference,
    // not an either/or: a Group set to Proj vs SO takes SO Qty and drops to its
    // fill-rate rule only for a month Proj vs SO cannot answer (no mapping, no
    // rows, month absent), and the other way round. Which side a figure came
    // from is kept per month so the output can say so.
    for (const g of groups) {
      const side = {
        [PVS]: { has: false, text: null, val: {}, rows: {} },
        [FR]: { has: false, text: null, val: {}, rows: {} },
      };
      for (const k of [PVS, FR]) months.forEach(m => { side[k].val[m] = 0; side[k].rows[m] = 0; });

      // Fill-rate side.
      const fr1 = compileFillRate(g.raw);
      if (fr) {
        for (const { label, list, shown } of fr1.lists) {
          list.forEach((v, i) => {
            if (!fr.labels[label].has(v)) warn(`${g.group}: ${label} "${shown[i]}" does not appear anywhere in the fill rate.`);
          });
        }
      }
      if (fr1.tests.length) {
        side[FR].has = true;
        side[FR].text = fr1.text;
        frRules.push(fr1.tests);
        if (fr) {
          for (const row of fr.rows) {
            if (!(row.month in side[FR].val)) continue;
            if (fr1.tests.every(t => t(row))) { side[FR].val[row.month] += row.qty; side[FR].rows[row.month]++; }
          }
        }
      }

      // Proj vs SO side.
      const conds = pvsRules.get(g.group) || [];
      if (conds.length) {
        side[PVS].has = true;
        side[PVS].text = `SO Qty where ${conds.map(c => c.label).join(" OR ")}`;
        if (pvs) {
          for (const row of pvs.rows) {
            if (!(row.month in side[PVS].val)) continue;
            if (conds.some(c => row[c.field] === c.value)) { side[PVS].val[row.month] += row.qty; side[PVS].rows[row.month]++; }
          }
        }
      }

      const order = g.source === PVS ? [PVS, FR] : [FR, PVS];
      if (!side[PVS].has && !side[FR].has) noRule.push(g.group);
      else if (g.source === PVS && !side[PVS].has) {
        warn(`${g.group} is a Proj vs SO Group with no mapping row, so ${side[FR].has ? "its fill-rate rule is used instead" : "it shows 0"}.`);
      }

      const values = {}, exact = {}, matched = {}, used = {}, pvsVal = {}, frVal = {};
      for (const m of months) {
        pvsVal[m] = side[PVS].has ? toGram(side[PVS].val[m]) : null;
        frVal[m] = side[FR].has ? toGram(side[FR].val[m]) : null;
        // The preferred side wins when it actually matched something this
        // month; a side that matched nothing hands over rather than reporting 0.
        const pick = order.find(k => side[k].has && side[k].rows[m] > 0) || order.find(k => side[k].has) || null;
        used[m] = pick;
        if (!pick) { values[m] = 0; exact[m] = 0; matched[m] = 0; continue; }
        const blank = pick === PVS && missingPvsMonths.includes(m);
        values[m] = blank ? null : toGram(side[pick].val[m]);
        exact[m] = side[pick].val[m];
        matched[m] = side[pick].rows[m];
      }

      const texts = order.map(k => side[k].text).filter(Boolean);
      const rule = texts.length
        ? texts[0] + (texts[1] ? ` — else ${texts[1]}` : "")
        : "no rule — 0";
      rows.push({ group: g.group, source: g.source, rule, values, exact, matched, used, pvsVal, frVal, history: false });
    }

    if (noRule.length) info(`No rule, so 0: ${noRule.join(", ")}.`);
    if (pvs && missingPvsMonths.length) {
      warn(`Proj vs SO has no rows for ${missingPvsMonths.map(monthLabel).join(", ")} — its Groups are blank for ${missingPvsMonths.length > 1 ? "those months" : "that month"}.`);
    }
    if (pvs) {
      const unused = [...pvs.months.keys()].filter(m => !months.includes(m)).sort();
      if (unused.length) info(`Proj vs SO also has ${unused.map(monthLabel).join(", ")}; only the fill-rate ${months.length > 1 ? "months are" : "month is"} used.`);
      if (pvs.undated) warn(`${pvs.undated} Proj vs SO rows (${fmt(pvs.undatedQty)} SO Qty) have no readable Month/Year and were left out.`);
    }
    if (fr && fr.undated) warn(`${fr.undated} fill-rate rows (${fmt(fr.undatedQty)} kg) have no readable Sales Order Date and were left out.`);

    // ── coverage ──────────────────────────────────────────────────
    // A fill-rate line that no Fill Rate Group matches is simply absent from
    // the output: a mapping gone stale (a Parent Item renamed upstream) looks
    // exactly like a month with no sales. Totalling what is left over is the
    // only thing that tells the two apart, so the leftover kg and the labels
    // they sit under are reported for every month computed.
    const coverage = {};
    if (fr) {
      const shown = (col, v) => fr.labels[col].get(v) || v || "(blank)";
      // A Group answered from Proj vs SO brings SO Qty, so its fill-rate lines
      // are matched by no fill-rate rule. They are not missing from the output
      // though: a line under one of its mapping labels is counted as that
      // side's. The two columns are kept apart on purpose — NEW MIS "Roasted
      // Almonds" sits inside Item Group "Almonds" in the fill rate but is its
      // own Item Group in Proj vs SO, so a loose match would hide it.
      for (const m of months) {
        const buckets = new Map(), items = new Map();
        let total = 0, claimed = 0, claimedRows = 0, pvsSide = 0, pvsSideRows = 0, leftKg = 0, leftRows = 0;
        for (const row of fr.rows) {
          if (row.month !== m) continue;
          total += row.qty;
          if (frRules.some(tests => tests.every(t => t(row)))) { claimed += row.qty; claimedRows++; continue; }
          if (mapIG.has(row.newMis) || mapIP.has(row.parentItem)) {
            pvsSide += row.qty; pvsSideRows++; continue;
          }
          leftKg += row.qty; leftRows++;
          const key = `${row.itemGroup}|${row.newMis}|${row.parentItem}`;
          const b = buckets.get(key) || {
            itemGroup: shown("Item Group", row.itemGroup),
            newMis: shown("NEW MIS ITEM GROUP", row.newMis),
            parentItem: shown("Parent Item", row.parentItem),
            rows: 0, qty: 0,
          };
          b.rows++; b.qty = toGram(b.qty + row.qty); buckets.set(key, b);
          const ik = row.itemCode || row.itemName;
          if (ik) {
            const ib = items.get(ik) || {
              itemCode: shown("Item Code", row.itemCode),
              itemName: shown("Item Name", row.itemName),
              parentItem: shown("Parent Item", row.parentItem),
              rows: 0, qty: 0,
            };
            ib.rows++; ib.qty = toGram(ib.qty + row.qty); items.set(ik, ib);
          }
        }
        const list = [...buckets.values()].sort((a, b) => b.qty - a.qty);
        coverage[m] = {
          total: toGram(total), claimed: toGram(claimed), claimedRows,
          pvsSide: toGram(pvsSide), pvsSideRows,
          leftKg: toGram(leftKg), leftRows, buckets: list,
          items: [...items.entries()].map(([key, b]) => ({ key, ...b })).sort((a, b) => b.qty - a.qty),
        };
      }
    }

    // ── the residual row ──────────────────────────────────────────
    // Whatever no Group claims is reported rather than dropped: a row added
    // last, counted in the Grand Total, so the sheet covers the whole file even
    // when a label nobody has written a rule for turns up. It follows the same
    // preference as the Groups — Proj vs SO unless the month is only in the
    // fill rate — and the Coverage table below says what is inside it.
    const resid = { pvs: {}, fr: {}, merged: {} };
    if (pvs) {
      for (const m of months) {
        const buckets = new Map(), items = new Map();
        let qty = 0, rows2 = 0;
        for (const row of pvs.rows) {
          if (row.month !== m) continue;
          if (mapIG.has(row.itemGroup) || mapIP.has(row.itemParent)) continue;
          qty += row.qty; rows2++;
          const key = `${row.itemGroup}|${row.itemParent}`;
          const b = buckets.get(key) || {
            itemGroup: pvs.labels["Item Group"].get(row.itemGroup) || row.itemGroup || "(blank)",
            parentItem: pvs.labels.item_parent.get(row.itemParent) || row.itemParent || "(blank)",
            rows: 0, qty: 0,
          };
          b.rows++; b.qty = toGram(b.qty + row.qty); buckets.set(key, b);
          const ik = row.itemCode || row.itemName;
          if (ik) {
            const ib = items.get(ik) || {
              itemCode: pvs.labels["Item Code"].get(row.itemCode) || row.itemCode || "",
              itemName: pvs.labels["Item Name"].get(row.itemName) || row.itemName || "(blank)",
              parentItem: pvs.labels.item_parent.get(row.itemParent) || row.itemParent || "(blank)",
              rows: 0, qty: 0,
            };
            ib.rows++; ib.qty = toGram(ib.qty + row.qty); items.set(ik, ib);
          }
        }
        resid.pvs[m] = {
          qty: toGram(qty), rows: rows2,
          buckets: [...buckets.values()].sort((a, b) => b.qty - a.qty),
          items: [...items.entries()].map(([key, b]) => ({ key, ...b })).sort((a, b) => b.qty - a.qty),
        };
      }
    }
    for (const m of months) {
      const c = coverage[m];
      resid.fr[m] = c ? { qty: c.leftKg, rows: c.leftRows, buckets: c.buckets, items: c.items } : { qty: 0, rows: 0, buckets: [], items: [] };
    }

    // The breakup: one line per item, with what each file says about it and the
    // larger of the two. Parent Item is the key — Proj vs SO's `item_parent`
    // and the fill rate's `Parent Item` are the same labels — and the Group
    // label beside it is Proj vs SO's Item Group, which is the fill rate's NEW
    // MIS ITEM GROUP vocabulary, so one column serves both files. An item only
    // one file has still gets a line, with 0 against the other.
    for (const m of months) {
      const byItem = new Map();
      const at = key => {
        if (!byItem.has(key)) byItem.set(key, { label: "", parentItem: "", pvs: 0, pvsRows: 0, fr: 0, frRows: 0 });
        return byItem.get(key);
      };
      for (const b of (resid.pvs[m] ? resid.pvs[m].buckets : [])) {
        const e = at(norm(b.parentItem));
        e.parentItem = e.parentItem || b.parentItem;
        e.label = e.label || b.itemGroup;
        e.pvs = toGram(e.pvs + b.qty); e.pvsRows += b.rows;
      }
      for (const b of resid.fr[m].buckets) {
        const e = at(norm(b.parentItem));
        e.parentItem = e.parentItem || b.parentItem;
        e.label = e.label || b.newMis;
        e.fr = toGram(e.fr + b.qty); e.frRows += b.rows;
      }
      const list = [...byItem.values()].map(e => ({ ...e, max: Math.max(e.pvs, e.fr) })).sort((a, b) => b.max - a.max || (a.parentItem < b.parentItem ? -1 : 1));

      // The same again one level down, per item. Item Code is the key when both
      // files carry it — it is identical in the two — and the item name falls
      // back to it when one of them does not.
      const byCode = new Map();
      const atCode = key => {
        if (!byCode.has(key)) byCode.set(key, { itemCode: "", itemName: "", parentItem: "", pvs: 0, pvsRows: 0, fr: 0, frRows: 0 });
        return byCode.get(key);
      };
      const addItems = (side, from) => {
        for (const b of (from || [])) {
          const e = atCode(b.key);
          e.itemCode = e.itemCode || b.itemCode;
          e.itemName = e.itemName || b.itemName;
          e.parentItem = e.parentItem || b.parentItem;
          e[side] = toGram(e[side] + b.qty);
          e[`${side}Rows`] += b.rows;
        }
      };
      addItems("pvs", resid.pvs[m] && resid.pvs[m].items);
      addItems("fr", resid.fr[m].items);
      const items = [...byCode.values()].map(e => ({ ...e, max: Math.max(e.pvs, e.fr) })).sort((a, b) => b.max - a.max || (a.itemName < b.itemName ? -1 : 1));
      const total = { pvs: 0, fr: 0, max: 0, pvsRows: 0, frRows: 0 };
      for (const e of list) {
        total.pvs += e.pvs; total.fr += e.fr; total.max += e.max;
        total.pvsRows += e.pvsRows; total.frRows += e.frRows;
      }
      ["pvs", "fr", "max"].forEach(k => { total[k] = toGram(total[k]); });
      const itemTotal = { pvs: 0, fr: 0, max: 0, pvsRows: 0, frRows: 0 };
      for (const e of items) {
        itemTotal.pvs += e.pvs; itemTotal.fr += e.fr; itemTotal.max += e.max;
        itemTotal.pvsRows += e.pvsRows; itemTotal.frRows += e.frRows;
      }
      ["pvs", "fr", "max"].forEach(k => { itemTotal[k] = toGram(itemTotal[k]); });
      resid.merged[m] = { list, total, items, itemTotal };
    }

    {
      const values = {}, exact = {}, matched = {}, used = {}, pvsVal = {}, frVal = {};
      for (const m of months) {
        const p = resid.pvs[m], f = resid.fr[m];
        pvsVal[m] = p ? p.qty : null;
        frVal[m] = f.qty;
        const pick = p && p.rows > 0 ? PVS : (f.rows > 0 ? FR : (p ? PVS : FR));
        const side = pick === PVS ? p : f;
        used[m] = pick;
        values[m] = pick === PVS && missingPvsMonths.includes(m) ? null : (side ? side.qty : 0);
        exact[m] = side ? side.qty : 0;
        matched[m] = side ? side.rows : 0;
        if (side && side.qty) {
          const top = side.buckets.slice(0, 3).map(b => `${b.parentItem} ${fmt(b.qty)} kg`).join(", ");
          info(`${monthLabel(m)}: ${fmt(side.qty)} kg sits in "${RESIDUAL}" — no Group claims it. Largest: ${top}.`);
        }
      }
      rows.push({
        group: RESIDUAL, source: PVS, residual: true,
        rule: "everything no Group above claims", values, exact, matched, used, pvsVal, frVal, history: false,
      });
    }

    // A Group whose own name is a label in the fill rate and whose figure is
    // far below that label's kg is normally a mapping pointing at the wrong
    // column or an old value — Gifting read 1 kg from a stray item_parent
    // while the fill rate carried 41,198 kg under Item Group "Gifting".
    if (fr) {
      const byLabel = {};
      for (const { field } of FR_FILTERS) byLabel[field] = {};
      for (const row of fr.rows) {
        if (!months.includes(row.month)) continue;
        for (const { field } of FR_FILTERS) {
          const k = row[field];
          if (!k) continue;
          const t = byLabel[field][row.month] || (byLabel[field][row.month] = new Map());
          t.set(k, (t.get(k) || 0) + row.qty);
        }
      }
      for (const row of rows) {
        if (row.history) continue;
        const key = norm(row.group);
        for (const m of months) {
          let echo = 0;
          for (const { field } of FR_FILTERS) {
            const t = byLabel[field][m];
            if (t && t.has(key)) echo = Math.max(echo, t.get(key));
          }
          // A blank (no Proj vs SO rows for the month) is already reported above.
          const v = row.values[m];
          if (echo >= 100 && v != null && v < echo * 0.5) {
            warn(`${row.group}: ${monthLabel(m)} shows ${fmt(v)} kg while the fill rate has ${fmt(echo)} kg labelled "${row.group}" — check the rule or the mapping.`);
          }
        }
      }
    }

    // History from a previous output: its months are kept, a month computed
    // now replaces the old column, and Groups the master no longer has keep
    // their history at the bottom.
    let allMonths = months.slice();
    if (prev) {
      allMonths = [...new Set([...prev.months, ...months])].sort();
      const prevBy = new Map(prev.groups.map(p => [norm(p.group), p]));
      const used = new Set();
      for (const row of rows) {
        const p = prevBy.get(norm(row.group));
        if (!p) continue;
        used.add(norm(row.group));
        for (const [m, v] of Object.entries(p.values)) if (!months.includes(m)) row.values[m] = v;
      }
      for (const p of prev.groups) {
        if (used.has(norm(p.group))) continue;
        const values = {};
        for (const [m, v] of Object.entries(p.values)) if (!months.includes(m)) values[m] = v;
        months.forEach(m => { values[m] = null; });
        rows.push({ group: p.group, source: "Previous output", rule: "not in the master — history only", values, exact: {}, matched: {}, history: true });
        warn(`"${p.group}" is in the previous output but not in the master; its history is kept and ${months.map(monthLabel).join(", ")} is blank.`);
      }
      const replaced = months.filter(m => prev.months.includes(m));
      if (replaced.length) info(`${replaced.map(monthLabel).join(", ")} was already in the previous output and has been replaced with the figures computed now.`);
    }

    // Grand Total is a plain sum of the rows, as in the history: the size rows
    // (Makhana Roasted 20 g, Cashewnut Roasted 50 g …) sit inside their parent
    // row and are counted again in the total. Values stay unrounded so the
    // total is exact; they are only displayed as whole kg. A month carried from
    // a previous output keeps the totals it had there — some of those were
    // taken before rounding and differ from the sum of the rows by a kg or two.
    const totalKg = {}, totalTons = {}, totalFrom = {};
    for (const m of allMonths) {
      if (prev && !months.includes(m) && prev.totals.kg[m] != null) {
        totalKg[m] = prev.totals.kg[m];
        totalTons[m] = prev.totals.tons[m] != null ? prev.totals.tons[m] : Math.round(totalKg[m] / 1000);
        totalFrom[m] = "previous";
        continue;
      }
      let sum = 0, any = false;
      for (const row of rows) { const v = row.values[m]; if (v != null) { sum += v; any = true; } }
      totalKg[m] = any ? sum : null;
      totalTons[m] = any ? Math.round(sum / 1000) : null;
      totalFrom[m] = "sum";
    }

    // A pivot of each input file as it is, beside the output: the figures the
    // Groups were built from, with the Group each label is mapped to so the two
    // can be read against each other. A blank there is a label no mapping
    // claims — it is either answered by a fill-rate rule or sitting in the
    // residual row.
    const claimedBy = new Map();
    for (const [group, conds] of pvsRules.entries()) {
      for (const c of conds) if (!claimedBy.has(c.value)) claimedBy.set(c.value, group);
    }
    const pivots = { pvs: {}, fr: {}, claimedBy };
    for (const m of months) {
      if (pvs) {
        pivots.pvs[m] = buildPivot(pvs.rows, m, [
          { field: "itemGroup", labelMap: pvs.labels["Item Group"] },
          { field: "itemParent", labelMap: pvs.labels.item_parent },
        ]);
      }
      if (fr) {
        pivots.fr[m] = buildPivot(fr.rows, m, [
          { field: "itemGroup", labelMap: fr.labels["Item Group"] },
          { field: "newMis", labelMap: fr.labels["NEW MIS ITEM GROUP"] },
          { field: "parentItem", labelMap: fr.labels["Parent Item"] },
        ]);
      }
    }

    return { months: allMonths, newMonths: months, rows, totalKg, totalTons, totalFrom, coverage, resid, pivots, notes };
  }

  const fmt = n => Math.round(n).toLocaleString("en-IN");
  const pct = (n, of) => (of ? `${(n / of * 100).toFixed(1)}%` : "0%");

  /* ── master as a workbook ───────────────────────────────────────── */

  function masterToSheets(master) {
    return [
      {
        name: "Master - Groups",
        rows: [GROUP_HEADERS, ...master.groups.map(g => [g.group, g.source, g.itemGroup, g.newMis, g.parentItem, g.itemName])],
      },
      {
        name: "Master - Proj vs SO",
        rows: [MAP_HEADERS, ...master.pvsMap.map(m => [m.column, m.value, m.group])],
      },
    ];
  }

  // Reads the two master tables back from any workbook that has them —
  // an exported master or an output file, which carries the same sheets.
  function readMaster(sheets) {
    let groups = null, pvsMap = null;
    for (const s of sheets) {
      if (!groups) {
        const h = findHeader(s.rows, GROUP_HEADERS);
        if (h) {
          const c = h.col;
          groups = s.rows.slice(h.row + 1)
            .filter(r => r && clean(r[c.Group]))
            .map(r => ({
              group: clean(r[c.Group]),
              source: normSource(r[c.Source]) || FR,
              itemGroup: clean(r[c["Item Group"]]),
              newMis: clean(r[c["NEW MIS ITEM GROUP"]]),
              parentItem: clean(r[c["Parent Item"]]),
              itemName: clean(r[c["Item Name contains"]]),
            }));
          continue;
        }
      }
      if (!pvsMap) {
        const h = findHeader(s.rows, MAP_HEADERS);
        if (h) {
          const c = h.col;
          pvsMap = s.rows.slice(h.row + 1)
            .filter(r => r && (clean(r[c.Value]) || clean(r[c.Group])))
            .map(r => ({ column: normMapColumn(r[c["Match column"]]) === "itemGroup" ? "Item Group" : "item_parent", value: clean(r[c.Value]), group: clean(r[c.Group]) }));
        }
      }
    }
    if (!groups) throw new Error(`No Groups table found — expected a sheet with the headers ${GROUP_HEADERS.join(", ")}.`);
    if (!pvsMap) throw new Error(`No Proj vs SO mapping found — expected a sheet with the headers ${MAP_HEADERS.join(", ")}.`);
    return { groups, pvsMap };
  }

  // Fills missing fields so a master from storage or an older export is safe to use.
  function normaliseMaster(m) {
    const str = v => (v == null ? "" : String(v));
    return {
      groups: (m && Array.isArray(m.groups) ? m.groups : []).map(g => ({
        group: str(g.group), source: normSource(g.source) || FR,
        itemGroup: str(g.itemGroup), newMis: str(g.newMis), parentItem: str(g.parentItem), itemName: str(g.itemName),
      })),
      pvsMap: (m && Array.isArray(m.pvsMap) ? m.pvsMap : []).map(r => ({
        column: normMapColumn(r.column) === "itemGroup" ? "Item Group" : "item_parent", value: str(r.value), group: str(r.group),
      })),
    };
  }

  return {
    PVS, FR, RESIDUAL, PVS_COLS, FR_COLS, GROUP_HEADERS, MAP_HEADERS,
    norm, clean, parseYM, pvsMonth, monthKey, keyParts, monthLabel, nameTest,
    detect, readWorkbook, readProjVsSo, readFillRate, readPrevious, compute, buildPivot,
    masterToSheets, readMaster, normaliseMaster,
  };
});
