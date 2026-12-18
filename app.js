/*
 * Hourly Tracker (Novus Plant 1730) - app.js, shared by full.html, lite.html, lines.html and the practice pages.
 *
 * CONTENTS (search for "// ----------" to jump between sections)
 *    1. helpers
 *    2. reading the workbook (SheetJS)
 *    3. state helpers
 *    4. engine (same rules as the Python tracker)
 *    5. L2L records (saved by the GitHub job in l2l.json)
 *    6. reading the two data files the GitHub jobs keep up to date
 *    7. history: plans and actuals saved month by month in the data folder
 *    8. shared entries (optional): a free Supabase table keeps typed actuals, notes, ticks, running and units per case
 *    9. drawing
 *   10. Demand: cases the weekly schedules call for, per product per week
 *   11. Demand: one report per line + a metric builder
 *   12. Schedule page: every line, workbook style, counts typed right in the schedule
 *   13. Line speeds: target run rates from Run_Rates.xlsx, with notes on suggested changes and on why a line is not at
 *   14. Labor: standard headcount per line (product-dependent), cost per line-day with overtime and shift splits
 *   15. Trends: metrics built from every uploaded schedule (plus labor and speed standards), and a full Excel export
 *   16. Lite (manager view): Today / Week / Huddle / Actions, with each piece of information shown once
 *   17. Lite = manager view: are we on track? done / left, what is running, speed notes
 *   18. Startup reports: the app opens the Microsoft Form "startups" with the answers filled in; the Form fills Table1
 *   19. practice mode: simulated L2L counts for the practice day (only when window.TRAIN is set)
 *   20. CI loop: loss reasons per hour, needs-attention list, actions, daily huddle
 *   21. dialogs
 *   22. events
 *
 * Data flow: schedule (S.plans / REMOTE) + L2L counts (AUTO) + typed counts (S.acts, S.mrun) -> engine() per line-day
 * -> views (build* functions) -> render(). Shared entries sync through Supabase (sync kinds in applyRemote).
 */
(function () {
  "use strict";
  // one document-level click router: features register handlers with onClick(); each runs in order, isolated from the others' errors
  var CLICKS = [];
  function onClick(fn) {
    CLICKS.push(fn);
  }
  document.addEventListener("click", function (e) {
    for (var i = 0; i < CLICKS.length; i++) {
      try {
        CLICKS[i](e);
      } catch (err) {
        console.error(err);
      }
    }
  });
  var TRACKED = ["MP4", "PXM6", "2A", "PL1", "PL2", "2E"],
    ALL = ["2A", "PXM6", "PL1", "MP4", "PL2", "2E"],
    NH = 24,
    DAY0 = 360;
  var DEF_UPC = {
    "005307": 12,
    "005415": 6,
    "008184": 6,
    "005305": 12,
    "005306": 12,
    "005375": 6,
    "005381": 6,
    "005382": 6,
    "005383": 6,
    "005416": 6,
    "005417": 6,
    "005418": 6,
    "005419": 6,
    "008185": 6,
    "008246": 6,
    "008500": 6,
    "008545": 12,
    "005338": 6,
    "005339": 6,
    "005349": 6,
    "005361": 6,
    "005376": 6,
    "005403": 6,
    "005405": 6,
    "005406": 6,
    "005408": 6,
    "005409": 6,
    "008182": 8,
    "008183": 8,
    "008226": 6,
    "008227": 6,
    "008232": 6,
    "008252": 6,
    "008253": 6,
    "008225": 6,
    "005407": 6,
    "005362": 6,
    "005173": 6,
    "008175": 6,
    "008177": 6,
    "008179": 6,
    "008186": 6,
    "008234": 6,
    "005439": 12,
    "005401": 6,
    "008176": 6
  };
  var STORE = window.TRAIN ? "ht_practice_" + window.TRAIN.role : "hourly_tracker_html_v2",
    OLDSTORE = "hourly_tracker_html_v1";
  var S = {
    loss: {},
    act: {},
    su: {},
    cm: {},
    off: {},
    rnote: {},
    spd: {},
    dis: {},
    rates: null,
    labs: {},
    hc: { std: {}, prod: {} },
    lab: {},
    syncLast: "",
    syncMig: 0,
    capH: 20,
    plans: {},
    shift: {},
    useL2L: 0,
    acts: {},
    mrun: {},
    dones: {},
    notes: {},
    running: {},
    upc: {},
    l2l: {},
    stamp: ""
  };
  var REMOTE = {},
    RECENT = {},
    ARCH = {},
    IDX = {},
    HLOAD = {},
    TR = { from: "", to: "", group: "week", metric: "sched", busy: false, msg: "", once: false };
  var showAllChips = false,
    SEL = {},
    ARCHM = {},
    TRMISS = {};
  var AUTO = {},
    STATS = {},
    MISSING = {},
    tab = window.CREW ? "Lines" : window.LITE ? "Today" : "Board",
    view = "auto",
    l2lAt = null,
    l2lErr = "",
    feedUpdated = "",
    schedErr = "",
    pulling = false,
    rT = null;

  // ---------- helpers
  function $(id) {
    return document.getElementById(id);
  }
  function esc(t) {
    return String(t == null ? "" : t)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }
  function rnd(x) {
    return Math.floor(x + 0.5);
  }
  var NF = new Intl.NumberFormat("en-US", { maximumFractionDigits: 3 });
  function fmt(n) {
    return NF.format(Number(n));
  }
  function k6(x) {
    var s = String(x == null ? "" : x).replace(/\D/g, "");
    return s.slice(-6);
  }
  function hr(m) {
    var h = Math.floor(m / 60) % 24;
    return (h % 12 || 12) + (h >= 12 ? "pm" : "am");
  }
  function clock(m) {
    m = ((Math.round(m) % 1440) + 1440) % 1440;
    var h = Math.floor(m / 60);
    return (h % 12 || 12) + ":" + ("0" + (m % 60)).slice(-2) + (h >= 12 ? "pm" : "am");
  }
  function pretty(d) {
    var p = d.split("-");
    return p[1] + "/" + p[2] + "/" + p[0];
  }
  var DN = {},
    WDAYS = ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"];
  function dayname(d) {
    return DN[d] || (DN[d] = WDAYS[new Date(d + "T12:00:00").getDay()]);
  }
  function pad(n) {
    return (n < 10 ? "0" : "") + n;
  }
  function iso(dt) {
    return dt.getFullYear() + "-" + pad(dt.getMonth() + 1) + "-" + pad(dt.getDate());
  }
  function opDay() {
    return iso(new Date(Date.now() - 6 * 3600 * 1000));
  } // before 6am it is still yesterday's plan day
  function addDays(d, n) {
    var x = new Date(d + "T12:00:00");
    x.setDate(x.getDate() + n);
    return iso(x);
  }
  function serialToISO(v) {
    var d = new Date(Date.UTC(1899, 11, 30) + Math.floor(v) * 864e5);
    return d.getUTCFullYear() + "-" + pad(d.getUTCMonth() + 1) + "-" + pad(d.getUTCDate());
  }
  function nowRel(date) {
    return (Date.now() - new Date(date + "T00:00:00").getTime()) / 60000;
  }
  function pend(r) {
    return r._e != null ? r._e : r.hrs > 0 ? r.s + r.hrs * 60 : r.e;
  } // end of the run window (the scheduler's end, breaks included)
  function isNum(v) {
    return typeof v === "number";
  }
  // capacity: each line can run capH hours a day (20), 5 days a week (Mon-Fri)
  function capH() {
    var v = parseFloat($("cap").value);
    return v > 0 ? v : 20;
  }
  // cases made as recorded in the weekly workbook (CASES MFG.): the history source for past days
  function dayWb(line, date) {
    var t = 0;
    allRunsOf(line, date).forEach(function (r) {
      if (r.made > 0) t += r.made;
    });
    return t;
  }
  function dayWbNeed(line, date) {
    var t = 0;
    allRunsOf(line, date).forEach(function (r) {
      if (r.made > 0) t += r.need;
    });
    return t;
  } // cases scheduled on the runs that have a CASES MFG. entry
  function runHrs(r) {
    return r.hrs > 0 ? r.hrs : r.std > 0 ? r.need / r.std : 0;
  }
  function lineHrs(line, date) {
    return schedH(line, date);
  }
  // Scheduled hours of a line-day = first run start to last run end, so changeovers and the scheduler's in-run breaks count (that is what uses up capacity).
  // Runs without a start time add their own run hours. Cached per data version.
  function schedH(line, date) {
    var k = line + "|" + date;
    if (schedH.dv !== DV) {
      schedH.c = {};
      schedH.dv = DV;
    }
    if (k in schedH.c) return schedH.c[k];
    var all = allRunsOf(line, date),
      t = runsSorted(line, date),
      h = 0,
      a = Infinity,
      b = -Infinity;
    t.forEach(function (r) {
      var e = pend(r);
      if (!(e > r.s)) e = r.s + runHrs(r) * 60;
      if (r.s < a) a = r.s;
      if (e > b) b = e;
    });
    if (t.length && b > a) h = (b - a) / 60;
    all.forEach(function (r) {
      if (r.s == null) h += runHrs(r);
    });
    return (schedH.c[k] = h);
  }
  function runSum(line, date) {
    var t = 0;
    allRunsOf(line, date).forEach(function (r) {
      t += runHrs(r);
    });
    return t;
  }
  var DV = 0,
    saveT = null; // DV = data version: bumps on every change so cached calculations know to redo themselves
  function saveNow() {
    clearTimeout(saveT);
    saveT = null;
    try {
      localStorage.setItem(STORE, JSON.stringify(S));
    } catch (e) {}
  }
  function save() {
    DV++;
    clearTimeout(saveT);
    saveT = setTimeout(saveNow, 400);
  } // write to this device at most every 0.4 s, not on every keystroke
  function load() {
    var d = null;
    try {
      d = JSON.parse(localStorage.getItem(STORE) || "null");
    } catch (e) {}
    var old = false;
    if (!d) {
      try {
        d = JSON.parse(localStorage.getItem(OLDSTORE) || "null");
        old = !!d;
      } catch (e) {}
    }
    if (d) for (var k in S) if (d[k] != null) S[k] = d[k];
    if (window.TRAIN && window.TRAIN.seed) window.TRAIN.seed(S);
    if (!S.l2l) S.l2l = {};
    if (old || Object.keys(S.shift || {}).length) migrateShifts();
  }
  // older versions counted hours from a chosen shift start; hours now count from 6am of the plan day (0-23)
  function migrateShifts() {
    var ev = {};
    Object.keys(S.shift || {}).forEach(function (d) {
      if (S.shift[d] >= 1000) ev[d] = 1;
    });
    Object.keys(S.acts).forEach(function (k) {
      var p = k.split("|");
      if (p.length === 4 && ev[p[0]]) {
        S.acts[[p[0], p[1], +p[2] + 12, p[3]].join("|")] = S.acts[k];
        delete S.acts[k];
      }
    });
    Object.keys(S.notes).forEach(function (k) {
      var p = k.split("|");
      if (p.length === 3 && ev[p[0]]) {
        S.notes[[p[0], p[1], +p[2] + 12].join("|")] = S.notes[k];
        delete S.notes[k];
      }
    });
    Object.keys(S.dones).forEach(function (k) {
      if (ev[k.split("|")[0]] && typeof S.dones[k] === "number") S.dones[k] += 12;
    });
    S.shift = {};
    save();
  }

  // ---------- reading the workbook (SheetJS)
  var XLSXP = null;
  // the Excel library (xlsx.min.js, next to index.html) is only fetched when you load a workbook or export; falls back to a CDN copy
  function needXlsx() {
    if (window.XLSX) return Promise.resolve();
    if (XLSXP) return XLSXP;
    var load = function (src) {
      return new Promise(function (ok, no) {
        var el = document.createElement("script");
        el.src = src;
        el.onload = ok;
        el.onerror = function () {
          no(new Error("could not load " + src));
        };
        document.head.appendChild(el);
      });
    };
    XLSXP = load("xlsx.min.js")
      .catch(function () {
        return load("https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js");
      })
      .catch(function (e) {
        XLSXP = null;
        throw e;
      });
    return XLSXP;
  }
  function readRows(buf) {
    var wb = XLSX.read(buf, { type: "array" }),
      nm = null;
    wb.SheetNames.forEach(function (n) {
      if (n.trim().toUpperCase() === "SCHEDULE") nm = n;
    });
    if (!nm) throw new Error('The workbook has no sheet named "SCHEDULE".');
    var ws = wb.Sheets[nm],
      rows = {};
    Object.keys(ws).forEach(function (a) {
      if (a[0] === "!") return;
      var c = ws[a];
      if (!c || c.t === "e" || c.t === "b" || c.v === undefined || c.v === "") return;
      var p = XLSX.utils.decode_cell(a),
        v = c.v;
      if (c.t === "n") v = Number(v);
      else if (c.t === "s" || c.t === "str") v = String(v);
      else if (typeof v !== "number" && typeof v !== "string") return;
      (rows[p.r + 1] = rows[p.r + 1] || {})[p.c] = v;
    });
    return rows;
  }
  function colOf(d, label) {
    for (var k in d) {
      var v = d[k];
      if (typeof v === "string" && v.trim().toUpperCase() === label) return +k;
    }
    return -1;
  }
  // the week in a file name like "SCHEDULE FOR WEEK 12.14.26-12.18.26" (one day of slack each side), or null
  function weekOfName(name) {
    var m = /(\d\d)\.(\d\d)\.(\d\d)\s*-\s*(\d\d)\.(\d\d)\.(\d\d)/.exec(String(name || ""));
    if (!m) return null;
    var y2 = 2000 + +m[6],
      y1 = +m[1] > +m[4] ? y2 - 1 : y2,
      a = y1 + "-" + m[1] + "-" + m[2],
      b = y2 + "-" + m[4] + "-" + m[5];
    return [addDays(a, -1), addDays(b, 1)];
  }
  function parseSchedule(rows, week) {
    var keys = Object.keys(rows)
      .map(Number)
      .sort(function (a, b) {
        return a - b;
      });
    var cols = { item: -1, prod: -1, start: -1, need: -1, std: -1, hrs: -1, lbs: -1 };
    keys.forEach(function (r) {
      hdrCols(rows[r], cols);
    });
    function hdrCols(d, cols) {
      var i = colOf(d, "ITEM CODE"),
        p = colOf(d, "PRODUCT"),
        s = colOf(d, "CASES NEEDED"),
        e = colOf(d, "TIME END"),
        sd = colOf(d, "STANDARD/HR"),
        th = colOf(d, "TOTAL HR");
      if (cols.lbs < 0)
        for (var lk in d) {
          if (typeof d[lk] === "string" && /^TOTAL LBS\.? SCHED/i.test(d[lk].trim())) cols.lbs = +lk;
        }
      if (i >= 0) cols.item = i;
      if (p >= 0) cols.prod = p;
      if (s >= 0) cols.need = s;
      if (sd >= 0) cols.std = sd;
      if (th >= 0) cols.hrs = th;
      if (e > 0 && typeof d[e - 1] === "string" && d[e - 1].trim().toUpperCase() === "TIME START") cols.start = e - 1;
    }
    if (cols.prod < 0 || cols.start < 0 || cols.need < 0)
      throw new Error("Could not find the PRODUCT / CASES NEEDED / TIME START / TIME END headers.");
    var heads = keys.filter(function (r) {
        return colOf(rows[r], "LINE:") >= 0;
      }),
      out = {},
      warn = [],
      blocks = [];
    heads.forEach(function (r, bi) {
      var end = bi + 1 < heads.length ? heads[bi + 1] - 1 : keys[keys.length - 1];
      var lc = colOf(rows[r], "LINE:"),
        dc = colOf(rows[r], "DATE/DAY:");
      var line = String(rows[r][lc + 1] == null ? "" : rows[r][lc + 1])
        .trim()
        .toUpperCase();
      var dv = dc >= 0 ? rows[r][dc + 1] : null;
      if (!isNum(dv) || ALL.indexOf(line) < 0) return;
      var key = line + "|" + serialToISO(dv);
      blocks.push({ r: r, key: key, day: serialToISO(dv), line: line });
      out[key] = out[key] || [];
      // each block has its own header row, and the scheduler's blocks are not all laid out the same
      // (TIME START sits one column further right in some), so read the columns from this block's header
      var bc = Object.assign({}, cols),
        hr = -1;
      for (var q = r; q <= Math.min(end, r + 4) && hr < 0; q++)
        if (rows[q] && colOf(rows[q], "PRODUCT") >= 0) {
          hr = q;
          ["prod", "need", "start", "std", "hrs"].forEach(function (f) {
            bc[f] = -1;
          });
          hdrCols(rows[q], bc);
          ["prod", "need", "start", "std", "hrs", "item", "lbs"].forEach(function (f) {
            if (bc[f] < 0) bc[f] = cols[f];
          });
        }
      for (var rr = r + 1; rr <= end; rr++) {
        var d = rows[rr];
        if (!d || rr === hr) continue;
        var p = d[bc.prod];
        if (typeof p !== "string" || !p.trim()) continue;
        var s = d[bc.start],
          e = d[bc.start + 1];
        if (isNum(s) && isNum(e) && s >= 0 && s < 0.25 && e < 1.25) {
          s += 1;
          e += 1;
        } // before 6am belongs to the end of this plan day (after midnight), e.g. a 1:00 AM 2nd-shift run
        if (!isNum(s) || !isNum(e) || e <= s || s >= 2) {
          if (isNum(d[bc.need]) && d[bc.need] > 0)
            warn.push(
              line +
                " " +
                serialToISO(dv) +
                ": " +
                p.trim() +
                " (" +
                fmt(d[bc.need]) +
                " cases) - " +
                (!isNum(s) || !isNum(e)
                  ? "no start/end time"
                  : s >= 2
                    ? "start time is " + Math.floor(s) + " days out (" + clock(s * 1440) + ")"
                    : "end is not after start") +
                ", not loaded"
            );
          continue;
        }
        var std = bc.std >= 0 && isNum(d[bc.std]) ? d[bc.std] : 0,
          hrs = bc.hrs >= 0 && isNum(d[bc.hrs]) ? d[bc.hrs] : 0;
        var need = std * hrs > 0 ? std * hrs : isNum(d[bc.need]) ? d[bc.need] : 0;
        var it = bc.item >= 0 ? d[bc.item] : "";
        it = isNum(it) ? String(Math.floor(it)) : String(it || "");
        var run = { item: it, name: p.trim(), s: s * 1440, e: e * 1440, need: need, std: std, hrs: hrs };
        if (bc.lbs >= 0 && isNum(d[bc.lbs]) && d[bc.lbs] > 0) run.lbs = d[bc.lbs];
        out[key].push(run);
      }
    });
    // Blocks dated outside this workbook's week are old copies left in the sheet: skip them (they would overwrite
    // that old day). The week comes from the file name, else from the Monday most of the blocks fall in.
    if (!week && blocks.length) {
      var mc = {},
        best = null;
      blocks.forEach(function (b) {
        var mo = mondayOf(b.day);
        mc[mo] = (mc[mo] || 0) + 1;
        if (!best || mc[mo] > mc[best]) best = mo;
      });
      week = [addDays(best, -1), addDays(best, 7)];
    }
    var stale = {},
      empty = [];
    blocks.forEach(function (b) {
      if (week && (b.day < week[0] || b.day > week[1])) stale[b.key] = (stale[b.key] || 0) + 1;
    });
    Object.keys(out).forEach(function (k) {
      var p = k.split("|");
      if (stale[k]) delete out[k];
      else if (!out[k].length) {
        // the workbook is the truth for its own week: a block with no products means the line is not running that day,
        // even if an earlier upload had products there (saved as { clear: true } so it also hides the GitHub copy)
        out[k] = { clear: true };
        empty.push(p[0] + " " + dayname(p[1]) + " " + pretty(p[1]).slice(0, 5));
      }
    });
    var ns = Object.keys(stale).reduce(function (a, k) {
      return a + stale[k];
    }, 0);
    warn = warn.filter(function (w) {
      var m = /^(\S+) (\d{4}-\d\d-\d\d):/.exec(w);
      return !(m && stale[m[1] + "|" + m[2]]);
    });
    if (empty.length) warn.unshift("No products listed, so these show as not running: " + empty.join(", "));
    if (ns) warn.push(ns + " block" + (ns === 1 ? "" : "s") + " dated outside this week (" + pretty(addDays(week[0], 1)).slice(0, 5) + " to " + pretty(addDays(week[1], -1)).slice(0, 5) + ") skipped: old copies in the sheet");
    Object.defineProperty(out, "warn", { value: warn, enumerable: false });
    return out;
  }

  // ---------- state helpers
  function allRunsOf(line, date) {
    var p = (S.plans[date] || {})[line];
    if (p && p.clear) return []; // the newest workbook says this line is not running that day
    return (p && p.length ? p : (REMOTE[date] || {})[line] || []).slice();
  } // a schedule loaded in the app (shared to every device) wins over the saved files; an old empty save never blanks a line
  // runs with planned start/end times (older schedules have none: daily totals only)
  function runsSorted(line, date) {
    var r = allRunsOf(line, date).filter(function (x) {
      return x.s != null;
    });
    r.sort(function (a, b) {
      return a.s - b.s;
    });
    var o = (S.off || {})[date + "|" + line] || {},
      c = 0,
      C = 0;
    if (o.v === 2) {
      // moved schedule: o.t lists every product in its new order as [index in the planned schedule, start minute]
      var seen = {},
        out = [];
      (o.t || []).forEach(function (q) {
        var x = r[q[0]];
        if (!x || seen[q[0]]) return;
        seen[q[0]] = 1;
        out.push(Object.assign({}, x, { s: q[1], e: q[1] + (x.e - x.s), ps: x.s, oi: q[0] }));
      });
      r.forEach(function (x, i) {
        if (!seen[i]) out.push(Object.assign({}, x, { ps: x.s, oi: i })); // product added to the schedule after the move
      });
      return out.map(function (y) {
        C = runBreaks(y, C);
        return y;
      });
    }
    return r.map(function (x, i) {
      c += +o[i] || 0; // older format: minutes added to this run and every later one
      var y = Object.assign({}, x, { s: x.s + c, e: x.e + c, ps: x.s, oi: i });
      C = runBreaks(y, C);
      return y;
    });
  }
  // Breaks inside a run window. The scheduler adds 15 min for every 2 h of run time and 30 min (lunch, instead of the 15)
  // for every 4 h, counted on the line's running total of run time for the day (changeovers not counted).
  // The run window (start to end in the workbook) already holds that credit; the breaks are placed at those run-time marks
  // and the line makes nothing during them. Sets y._sg (production segments), y._pt (production minutes), y._e (window end).
  function runBreaks(y, C) {
    var P = runHrs(y) * 60,
      W = y.e - y.s;
    if (!(P > 0)) {
      y._e = y.e;
      y._sg = [[y.s, y.e]];
      y._pt = Math.max(0, W);
      return C;
    }
    var rb = [],
      k,
      sum = 0;
    for (k = Math.floor(C / 120) + 1; k * 120 < C + P - 1e-6; k++) {
      var L = k % 2 ? 15 : 30;
      rb.push([k * 120 - C, L]);
      sum += L;
    }
    var credit = W - P;
    if (!(credit >= -0.5) || credit > Math.max(120, sum + 60)) credit = credit < 0 ? 0 : sum; // a window that cannot be right falls back to the rule
    credit = Math.max(0, credit);
    var sg = [],
      t = y.s,
      bs = 0,
      rem = credit;
    rb.forEach(function (b) {
      if (rem < 0.01) return;
      var L = Math.min(b[1], rem),
        at = y.s + b[0] + bs;
      sg.push([t, at]);
      t = at + L;
      bs += L;
      rem -= L;
    });
    sg.push([t, y.s + P + bs]);
    y._sg = sg;
    y._pt = P;
    y._e = y.s + P + credit;
    return C + P;
  }
  function prodFrac(r, a, b) {
    var sg = r._sg || [[r.s, pend(r)]],
      tot = r._pt || pend(r) - r.s,
      m = 0;
    if (!(tot > 0)) return b > r.s ? 1 : 0;
    sg.forEach(function (x) {
      m += Math.max(0, Math.min(b, x[1]) - Math.max(a, x[0]));
    });
    return Math.min(1, m / tot);
  } // share of the run's production in [a,b]   // a start-time shift moves that run and every later run on the line; ps = the planned start
  // shift helpers: set run ri on a line-day to start at minute m (later runs move by the same amount)
  function shiftMin(v) {
    var p = /^(\d{1,2}):(\d{2})/.exec(v || "");
    if (!p) return null;
    var m = +p[1] * 60 + +p[2];
    if (m < DAY0 - 120) m += 1440;
    return m;
  }
  function hhmm(m) {
    m = ((Math.round(m) % 1440) + 1440) % 1440;
    return pad(Math.floor(m / 60)) + ":" + pad(m % 60);
  }
  // Move a product to a new start time. The products are put back in start-time order; the ones after the moved
  // product follow it with their own changeover gaps, and a gap the move leaves behind is closed.
  // keep = true (the "Line started" box): the order stays and the whole line moves with the first product.
  function setShift(d, l, ri, m, keep) {
    var rs = runsSorted(l, d);
    if (!rs[ri] || m == null || Math.round(m) === Math.round(rs[ri].s)) return;
    var it = rs.map(function (r, i) {
        return { oi: r.oi, s: r.s, dur: r.e - r.s, gap: i ? Math.max(0, r.s - rs[i - 1].e) : -1, cp: i };
      }),
      gs = it.filter(function (x) {
        return x.gap > 0;
      }),
      gDef = gs.length
        ? gs.reduce(function (a, x) {
            return a + x.gap;
          }, 0) / gs.length
        : 0,
      mv = it[ri],
      order = it.filter(function (x) {
        return x !== mv;
      }),
      pos = keep ? ri : 0;
    if (!keep)
      while (pos < order.length && order[pos].s <= m) pos++;
    order.splice(pos, 0, mv);
    var start0 = it[0].s,
      t = null;
    order.forEach(function (x, k) {
      var st;
      if (x === mv) st = k === 0 ? m : Math.max(m, t);
      else if (k === 0) st = start0;
      else if (keep && k < ri) st = x.s; // products before the one moved keep their times
      else st = t + (x.gap >= 0 ? x.gap : gDef);
      x.ns = Math.round(st);
      t = x.ns + x.dur;
    });
    applyOrder(d, l, order);
  }
  function resetShift(d, l, ri) {
    var rs = runsSorted(l, d);
    if (ri !== "all") {
      if (rs[ri]) setShift(d, l, ri, rs[ri].ps);
      return;
    }
    var it = rs.map(function (r, i) {
      return { oi: r.oi, cp: i, ns: r.ps };
    });
    it.sort(function (a, b) {
      return a.oi - b.oi;
    });
    applyOrder(d, l, it);
  }
  // order: products in their new sequence, each { oi: planned index, cp: current position, ns: new start }.
  // Typed counts, Done ticks, run totals and running flags are stored by position, so they move with their product.
  function applyOrder(d, l, order) {
    var k = d + "|" + l,
      map = {},
      moved = false,
      pfx = k + "|";
    order.forEach(function (x, n) {
      map[x.cp] = n;
      if (x.cp !== n) moved = true;
    });
    if (moved) {
      var remap = function (obj, kind, keyPos) {
        var take = {};
        Object.keys(obj).forEach(function (key) {
          if (key.indexOf(pfx) !== 0) return;
          var p = key.split("|"),
            cp = +p[keyPos];
          if (!(cp in map) || map[cp] === cp) return;
          take[key] = obj[key];
          delete obj[key];
        });
        var put = {};
        Object.keys(take).forEach(function (key) {
          var p = key.split("|");
          p[keyPos] = String(map[+p[keyPos]]);
          put[p.join("|")] = take[key];
        });
        Object.keys(take).forEach(function (key) {
          if (!(key in put)) syncPush(kind, key, null);
        });
        Object.keys(put).forEach(function (key) {
          obj[key] = put[key];
          syncPush(kind, key, put[key]);
        });
      };
      remap(S.acts, "a", 3);
      remap(S.dones, "d", 2);
      remap(S.mrun || (S.mrun = {}), "m", 2);
      remap(S.spd || (S.spd = {}), "v", 2);
      var rn = S.running[k];
      if (rn) {
        var nr = {};
        Object.keys(rn).forEach(function (cp) {
          nr[cp in map ? map[cp] : cp] = rn[cp];
        });
        Object.keys(rn).forEach(function (cp) {
          if (!(cp in nr)) syncPush("r", k + "|" + cp, null);
        });
        Object.keys(nr).forEach(function (cp) {
          syncPush("r", k + "|" + cp, nr[cp]);
        });
        S.running[k] = nr;
      }
    }
    var base = allRunsOf(l, d)
        .filter(function (x) {
          return x.s != null;
        })
        .sort(function (a, b) {
          return a.s - b.s;
        }),
      asPlan = order.every(function (x, n) {
        return x.oi === n && base[n] && Math.round(base[n].s) === x.ns;
      });
    if (asPlan) {
      delete S.off[k];
      syncPush("o", k, null);
    } else {
      S.off[k] = {
        v: 2,
        t: order.map(function (x) {
          return [x.oi, x.ns];
        })
      };
      syncPush("o", k, S.off[k]);
    }
    save();
  }
  function akey(d, l, h, r) {
    return d + "|" + l + "|" + h + "|" + r;
  }
  function effAct(d, l, h, r) {
    var k = akey(d, l, h, r);
    if (k in S.acts) return S.acts[k];
    if (S.mrun && d + "|" + l + "|" + r in S.mrun) return null;
    return k in AUTO ? AUTO[k] : null;
  } // a manual run total replaces L2L for that product
  function madeOf(d, l, ri) {
    var t = 0;
    for (var h = 0; h < NH; h++) {
      var v = effAct(d, l, h, ri);
      if (v != null) t += v;
    }
    return t;
  }
  function doneOf(d, l, ri) {
    var v = S.dones[d + "|" + l + "|" + ri];
    return v == null ? null : v;
  }
  function thr() {
    var v = parseFloat($("thr").value);
    return isNaN(v) ? 0.95 : Math.max(0, Math.min(1, v / 100));
  }
  function curDate() {
    return $("date").value || "";
  }

  // ---------- engine (same rules as the Python tracker)
  function engine(line, date) {
    var runs = runsSorted(line, date),
      shift = DAY0,
      n = runs.length;
    var A = [],
      SS = [],
      C = [],
      dn = [],
      i,
      ri;
    for (ri = 0; ri < n; ri++) {
      A.push(0);
      SS.push(0);
      C.push(0);
      dn.push(doneOf(date, line, ri));
    }
    var now = nowRel(date),
      live = shift - 60 <= now && now <= shift + NH * 60 + 120,
      hrs = [];
    for (i = 0; i < NH; i++) {
      var hs = shift + 60 * i,
        he = hs + 60,
        prods = [],
        tot = 0,
        sc = [],
        acts = [],
        any = false;
      for (ri = 0; ri < n; ri++) {
        var r = runs[ri];
        var sch = r.need * prodFrac(r, hs, he);
        var rem = Math.max(0, r.need - A[ri]),
          back = Math.max(0, C[ri] - A[ri]);
        var closed = rem < 0.5 || (dn[ri] != null && i > dn[ri]);
        var exp = closed ? 0 : Math.min(sch + back, rem);
        var act = effAct(date, line, i, ri);
        if (act != null) any = true;
        var isDone = dn[ri] === i;
        sc.push(sch);
        acts.push(act);
        if (exp >= 0.5 || act != null || isDone) {
          prods.push({ ri: ri, item: r.item, name: r.name, sch: sch, back: closed ? 0 : back, exp: exp, act: act, done: isDone });
          tot += exp;
        }
      }
      var hc = any || (live && he <= now);
      for (ri = 0; ri < n; ri++) {
        A[ri] += acts[ri] || 0;
        SS[ri] += sc[ri];
        if (hc) C[ri] += sc[ri];
      }
      prods.forEach(function (q) {
        if (q.done) q.short = Math.max(0, runs[q.ri].need - A[q.ri]);
      });
      hrs.push({ hs: hs, he: he, exp: rnd(tot), prods: prods, A: A.slice(), S: SS.slice() });
    }
    return { runs: runs, hours: hrs, dn: dn };
  }
  function hourOK(h, t) {
    var any = false,
      act = 0,
      exp = 0;
    h.prods.forEach(function (p) {
      if (p.act != null) any = true;
      act += p.act || 0;
      exp += p.done ? Math.min(p.exp, p.act || 0) : p.exp;
    });
    return any ? act >= exp * t - 1e-9 : null;
  }
  // efficiency = cases made / cases the schedule calls for in that hour (standard rate if the order ran past its planned end)
  function effHour(H, runs) {
    var act = 0,
      tgt = 0,
      seen = false;
    H.prods.forEach(function (q) {
      if (q.act == null) return;
      seen = true;
      act += q.act;
      var t = q.sch;
      if (t < 0.5) t = runs[q.ri].std || 0;
      tgt += t;
    });
    return seen && tgt > 0 ? { act: act, tgt: tgt } : null;
  }
  function effTotal(res, idx) {
    var a = 0,
      t = 0;
    idx.forEach(function (i) {
      var e = effHour(res.hours[i], res.runs);
      if (e) {
        a += e.act;
        t += e.tgt;
      }
    });
    return t > 0 ? { act: a, tgt: t } : null;
  }

  function lineStatus(line, date, t) {
    var runs = runsSorted(line, date),
      shift = DAY0,
      res = engine(line, date),
      now = nowRel(date);
    var live = shift - 60 <= now && now <= shift + NH * 60 + 120,
      last = -1,
      dn = -1,
      i,
      ri,
      info = [];
    for (i = 0; i < NH; i++) {
      if (
        res.hours[i].prods.some(function (q) {
          return q.act != null;
        })
      )
        last = i;
      if (live && res.hours[i].he <= now) dn = i;
    }
    var thru = Math.max(last, dn);
    if (thru < 0)
      return {
        cls: "none",
        head: live && now < shift ? "Shift starts at " + clock(shift) : "No hourly actuals yet",
        mt: "",
        info: info,
        nums: null
      };
    var past = now > shift + NH * 60 + 120,
      tE = live ? dn : past ? NH - 1 : thru,
      A = res.hours[NH - 1].A,
      cut = live || past ? dayCut(res, date) : tE >= 0 ? res.hours[tE].he : DAY0,
      expC = 0,
      actC = 0; // made = every count so far; due = finished hours only (a count posted mid-hour does not pull the whole hour in)
    for (ri = 0; ri < runs.length; ri++) {
      actC += A[ri];
      expC += dueAt(res, ri, cut);
    }
    var overdue = [];
    for (i = 0; i <= thru; i++)
      if (
        res.hours[i].prods.some(function (q) {
          return q.act == null && q.exp >= 0.5 && !q.done;
        })
      )
        overdue.push(hr(res.hours[i].hs) + "-" + hr(res.hours[i].he));
    expC = rnd(expC);
    var diff = actC - expC,
      tol = (1 - t) * expC;
    var nums = { act: actC, exp: expC, thru: "as of " + clock(cut), exp_now: null, part: null, hour_exp: null, hour_label: "" };
    var bn = "",
      tmin = lineDev(res, cut, past);
    var mins = rnd(Math.abs(tmin)),
      tm = mins >= 60 ? Math.floor(mins / 60) + " hr " + (mins % 60) + " min" : mins + " min",
      cls,
      head,
      mt;
    if (expC < 0.5 && actC < 0.5) {
      cls = "none";
      head = "Nothing due yet";
      mt = runs.length ? "first run at " + clock(runs[0].s) : "";
    } else if (diff >= 0) {
      cls = "ahead";
      head = "AHEAD +" + fmt(rnd(diff)) + " cases";
      mt = mins >= 1 ? "about " + tm + " ahead" : "";
    } else if (-diff <= tol) {
      cls = "on";
      head = "ON TARGET (" + fmt(rnd(diff)) + " cases, within " + rnd((1 - t) * 100) + "%)";
      mt = "";
    } else {
      cls = "behind";
      head = "BEHIND " + fmt(rnd(diff)) + " cases";
      mt = mins >= 1 ? "about " + tm + " behind" + bn : "";
    }
    if (overdue.length)
      info.push(["w", "Actual not entered for: " + overdue.join(", ") + ". Those hours count as 0 until entered."]);
    if (thru + 1 < NH) {
      var nh = res.hours[thru + 1],
        sp = nh.prods.filter(function (q) {
          return q.back >= 0.5;
        });
      if (sp.length)
        info.push([
          "w",
          "Spilling into " +
            hr(nh.hs) +
            "-" +
            hr(nh.he) +
            ": " +
            sp
              .map(function (q) {
                return q.item + " still owes " + fmt(rnd(q.back)) + " cases";
              })
              .join("; ") +
            ". Tick the order complete if it is being shorted."
        ]);
    }
    var shorted = [];
    runs.forEach(function (r, k) {
      if (res.dn[k] != null) {
        var sh = rnd(r.need - res.hours[NH - 1].A[k]);
        if (sh > 0) shorted.push(r.item + " ended short by " + fmt(sh) + " cases");
      }
    });
    if (shorted.length) info.push(["n", "Orders closed short: " + shorted.join("; ") + "."]);
    if (live) {
      var ex = 0;
      runs.forEach(function (r) {
        ex += r.need * prodFrac(r, -1e9, now);
      });
      var k = Math.floor((now - shift) / 60);
      nums.exp_now = rnd(ex);
      if (k >= 0 && k < NH) {
        var ih = res.hours[k],
          part = 0;
        runs.forEach(function (r) {
          part += r.need * prodFrac(r, ih.hs, now);
        });
        nums.part = rnd(part);
        nums.hour_exp = ih.exp;
        nums.hour_label = hr(ih.hs) + "-" + hr(ih.he);
      }
    }
    return { cls: cls, head: head, mt: mt, info: info, nums: nums };
  }

  // ---------- L2L records (saved by the GitHub job in l2l.json)
  function pitchMin(text, date) {
    var m = /(\d{4})-(\d{2})-(\d{2})[ T](\d{2}):(\d{2})/.exec(String(text == null ? "" : text));
    if (!m) return null;
    var d = Math.round(
      (Date.UTC(+m[1], +m[2] - 1, +m[3]) - Date.UTC(+date.slice(0, 4), +date.slice(5, 7) - 1, +date.slice(8, 10))) / 864e5
    );
    return d * 1440 + +m[4] * 60 + +m[5];
  }
  var ACTUAL_KEYS = ["actual", "actual_quantity", "actual_qty", "quantity", "total_actual", "actual_count", "good_quantity"];
  function recActual(r) {
    for (var i = 0; i < ACTUAL_KEYS.length; i++) {
      var v = r[ACTUAL_KEYS[i]];
      if (v != null && v !== "") {
        var f = parseFloat(v);
        if (!isNaN(f)) return f;
      }
    }
    return null;
  }
  function recCode(r) {
    var a = ["actual_product_code", "planned_product_code", "product_code", "productcode"];
    for (var i = 0; i < a.length; i++) if (r[a[i]]) return k6(r[a[i]]);
    return "";
  }
  function upcOf(k) {
    var v = S.upc[k] || rateUpc(k) || DEF_UPC[k];
    return v > 0 ? v : null;
  } // your setting, then the run rates file, then built-in defaults
  function recsFor(line, day) {
    return (IDX[line] && IDX[line][day]) || [];
  }
  // records by line and day: saved history first, then the fresh L2L file replaces the days it covers
  function buildIdx() {
    IDX = {};
    TRACKED.forEach(function (l) {
      var m = (IDX[l] = {}),
        a = ARCH[l] || {},
        seen = {};
      Object.keys(a).forEach(function (d) {
        m[d] = a[d];
      });
      (S.l2l[l] || []).forEach(function (r) {
        var d = String(r.pitch_start || r.start || "").slice(0, 10);
        if (!d) return;
        if (!seen[d]) {
          seen[d] = 1;
          m[d] = [];
        }
        m[d].push(r);
      });
    });
  }
  function applyL2L(date, missing) {
    Object.keys(AUTO).forEach(function (k) {
      if (k.indexOf(date + "|") === 0) delete AUTO[k];
    });
    var nx = addDays(date, 1),
      shift = DAY0;
    TRACKED.forEach(function (line) {
      var runs = runsSorted(line, date);
      if (!runs.length) return;
      var st = { records: 0, no_time: 0, blank_actual: 0, no_code: 0, used: 0, no_units: 0, off_schedule: 0, by_schedule: 0 },
        units = {},
        // early start: units made before 6am by today's startup count in today's first hour;
        // the same pitches are left out of the previous day so nothing is counted twice
        fu0 = firstUnitsCalc(line, date),
        early = fu0 && fu0.src === "L2L" && fu0.ps < shift ? fu0.ps : shift,
        fuN = runsSorted(line, nx).length ? firstUnitsCalc(line, nx) : null,
        cutN = fuN && fuN.src === "L2L" && fuN.ps < shift ? fuN.ps + 1440 : Infinity;
      recsFor(line, date)
        .concat(recsFor(line, nx))
        .forEach(function (r) {
          st.records++;
          var ps = pitchMin(r.pitch_start, date),
            pe = pitchMin(r.pitch_end, date);
          if (ps != null && pe == null) pe = (Math.floor(ps / 60) + 1) * 60;
          var a = recActual(r),
            k = recCode(r);
          if (ps == null || pe == null || pe < ps) {
            st.no_time++;
            return;
          }
          if (a == null) {
            st.blank_actual++;
            return;
          }
          if (ps >= cutN) return; // tomorrow's early startup
          if (!k) {
            var mid = (ps + pe) / 2,
              found = false,
              i;
            for (i = 0; i < runs.length; i++) {
              if (runs[i].s <= mid && mid < pend(runs[i])) {
                k = k6(runs[i].item);
                st.by_schedule++;
                found = true;
                break;
              }
            }
            if (!found) {
              var best = null;
              runs.forEach(function (rr) {
                if (rr.s <= mid && (!best || rr.s > best.s)) best = rr;
              }); // past the planned end: the latest started order is assumed still running
              if (best) {
                k = k6(best.item);
                st.by_schedule++;
              }
            }
          }
          if (!k) {
            st.no_code++;
            return;
          }
          st.used++;
          if (pe === ps) {
            var h0 = Math.floor((ps - shift) / 60);
            if (h0 >= 0 && h0 < NH) units[h0 + "|" + k] = (units[h0 + "|" + k] || 0) + a;
            return;
          }
          for (var h = 0; h < NH; h++) {
            var hs = shift + 60 * h,
              ov = Math.max(0, Math.min(pe, hs + 60) - Math.max(ps, h === 0 ? Math.min(hs, early) : hs));
            if (ov > 0) units[h + "|" + k] = (units[h + "|" + k] || 0) + (a * ov) / (pe - ps);
          }
        });
      Object.keys(units).forEach(function (hk) {
        var p = hk.split("|"),
          h = +p[0],
          k = p[1],
          upc = upcOf(k);
        if (!upc) {
          missing[k] = 1;
          st.no_units++;
          return;
        }
        var hs = shift + 60 * h,
          best = -1,
          bs = null;
        runs.forEach(function (r, ri) {
          if (k6(r.item) !== k) return;
          var ov = Math.max(0, Math.min(pend(r), hs + 60) - Math.max(r.s, hs)),
            score = ov > 0 ? ov : -Math.abs(r.s - hs) / 1000;
          if (best < 0 || score > bs) {
            best = ri;
            bs = score;
          }
        });
        if (best < 0) {
          missing["not on schedule: " + k] = 1;
          st.off_schedule++;
          return;
        }
        var key = akey(date, line, h, best);
        AUTO[key] = (AUTO[key] || 0) + rnd(units[hk] / upc);
      });
      STATS[date + "|" + line] = st;
    });
  }
  function allDates() {
    var o = {};
    Object.keys(S.plans)
      .concat(Object.keys(REMOTE))
      .forEach(function (d) {
        o[d] = 1;
      });
    return Object.keys(o).sort();
  }
  // cases made on a day from L2L when the schedule has no hourly times: whole plant day (6am to 6am), converted with units per case
  function dayMadeUntimed(line, date) {
    var nx = addDays(date, 1),
      units = {},
      miss = {};
    recsFor(line, date)
      .concat(recsFor(line, nx))
      .forEach(function (r) {
        var ps = pitchMin(r.pitch_start, date),
          pe = pitchMin(r.pitch_end, date),
          a = recActual(r),
          k = recCode(r);
        if (ps == null || a == null || !k) return;
        if (pe == null || pe < ps) pe = ps;
        var mid = (ps + pe) / 2;
        if (mid < DAY0 || mid >= DAY0 + 1440) return;
        units[k] = (units[k] || 0) + a;
      });
    var cases = 0;
    Object.keys(units).forEach(function (k) {
      var u = upcOf(k);
      if (u) cases += units[k] / u;
      else miss[k] = 1;
    });
    return { cases: rnd(cases), missing: Object.keys(miss) };
  }
  function untimedMetrics(date, line) {
    var all = allRunsOf(line, date),
      sched = 0;
    all.forEach(function (r) {
      sched += r.need;
    });
    var wb = dayWb(line, date),
      mm = wb > 0 ? { cases: 0, missing: [] } : dayMadeUntimed(line, date),
      made = wb > 0 ? wb : mm.cases;
    return {
      sched: sched,
      hrs: lineHrs(line, date),
      rh: runSum(line, date),
      made: made,
      hw: 0,
      ok: 0,
      okN: 0,
      ea: 0,
      et: 0,
      runs: all.length,
      has: made > 0,
      untimed: 1,
      wb: wb > 0 ? 1 : 0,
      schedW: wb > 0 ? dayWbNeed(line, date) : 0,
      missing: mm.missing
    };
  }
  function applyAll() {
    DV++;
    MISSING = {};
    STATS = {};
    buildIdx();
    var set = {},
      c = curDate();
    Object.keys(S.plans)
      .concat(Object.keys(RECENT))
      .forEach(function (d) {
        set[d] = 1;
      });
    if (c && allDates().indexOf(c) >= 0) set[c] = 1;
    Object.keys(set).forEach(function (d) {
      var m = {};
      applyL2L(d, m);
      MISSING[d] = m;
    });
    if (window.TRAIN) trainInject();
  }

  // ---------- reading the two data files the GitHub jobs keep up to date
  async function getJson(name) {
    var r = await fetch(name + "?t=" + Date.now(), { cache: "no-store" });
    if (!r.ok && name.indexOf("data/") === 0) r = await fetch(name.slice(5) + "?t=" + Date.now(), { cache: "no-store" }); // files uploaded loose in the main folder
    if (!r.ok) throw new Error(name + " not found (HTTP " + r.status + "). It must sit in the same folder as this page.");
    return r.json();
  }
  var l2lSrc = "",
    l2lLiveErr = "";
  // live pull: a Supabase function asks L2L right now (read only). Falls back to the l2l.json file the GitHub job saves.
  async function liveL2L(force) {
    var r = await fetch(SYNC.url + "/functions/v1/l2l" + (force ? "?force=1" : ""), { headers: sHead() });
    var j = await r.json().catch(function () {
      return {};
    });
    if (!r.ok || !j.lines) throw new Error(j.error || j.message || "HTTP " + r.status);
    return j;
  }
  async function pullAll(force) {
    if (window.TRAIN) {
      l2lAt = new Date();
      l2lErr = "";
      applyAll();
      softRender();
      return;
    }
    if (pulling) return;
    pulling = true;
    statusLabel();
    try {
      var j = null;
      l2lSrc = "file";
      l2lLiveErr = "";
      if (SYNC.on) {
        try {
          j = await liveL2L(force === true);
          l2lSrc = "live";
        } catch (e) {
          l2lLiveErr = (e && e.message) || String(e);
        }
      }
      if (!j) j = await getJson("l2l.json");
      TRACKED.forEach(function (l) {
        if (j.lines && Array.isArray(j.lines[l])) S.l2l[l] = j.lines[l];
      });
      feedUpdated = j.updated || "";
      l2lErr = (j.errors || []).join("; ");
      if (!feedUpdated && !l2lErr) l2lErr = "waiting for the first L2L pull (GitHub > Actions > Pull L2L data > Run workflow)";
      l2lAt = new Date();
    } catch (e) {
      l2lErr = (e && e.message) || String(e);
    }
    try {
      var s = await getJson("schedule.json"),
        nd = 0;
      schedErr = "";
      Object.keys(s.plans || {}).forEach(function (d) {
        if (!REMOTE[d]) nd++;
        REMOTE[d] = s.plans[d];
        RECENT[d] = 1;
      });
      if (nd || !curDate()) fillDates(curDate());
    } catch (e) {
      schedErr = (e && e.message) || String(e);
    }
    save();
    applyAll();
    pulling = false;
    softRender();
  }

  // ---------- history: plans and actuals saved month by month in the data folder
  async function loadHistory(plansOnly) {
    if (TR.busy) return;
    if (plansOnly !== true) plansOnly = false;
    TR.busy = true;
    if (!plansOnly) {
      TR.msg = "Loading history...";
      render();
    }
    var months = [],
      c = TR.from.slice(0, 7),
      last = TR.to.slice(0, 7),
      cur = opDay().slice(0, 7),
      gp = 0,
      ga = 0;
    while (c <= last && months.length < 40) {
      months.push(c);
      var y = +c.slice(0, 4),
        m = +c.slice(5, 7) + 1;
      if (m > 12) {
        m = 1;
        y++;
      }
      c = y + "-" + pad(m);
    }
    for (var i = 0; i < months.length; i++) {
      var m = months[i],
        hk = m + (plansOnly ? "p" : "a");
      if ((HLOAD[hk] || (plansOnly && HLOAD[m + "a"])) && m !== cur) continue;
      try {
        var j = await getJson("data/plans-" + m + ".json");
        Object.keys(j.plans || {}).forEach(function (d) {
          if (!RECENT[d]) REMOTE[d] = j.plans[d];
        });
        gp++;
      } catch (e) {}
      if (!plansOnly)
        try {
          var a = await getJson("data/l2l-" + m + ".json");
          ARCHM[m] = 0;
          Object.keys(a.lines || {}).forEach(function (l) {
            ARCHM[m] += a.lines[l].length;
            var byDay = (ARCH[l] = ARCH[l] || {});
            Object.keys(byDay).forEach(function (d) {
              if (d.slice(0, 7) === m) delete byDay[d];
            });
            a.lines[l].forEach(function (r) {
              var d = r[0].slice(0, 10);
              (byDay[d] = byDay[d] || []).push({
                pitch_start: r[0],
                pitch_end: r[1] || null,
                actual: r[2],
                actual_product_code: r[3]
              });
            });
          });
          ga++;
        } catch (e) {}
      if (!plansOnly && ARCHM[m] == null) ARCHM[m] = 0;
      HLOAD[hk] = Date.now();
    }
    TR.busy = false;
    if (plansOnly) {
      fillDates(curDate());
      applyAll();
      render();
      return;
    }
    TR.msg =
      (gp ? gp + " month(s) of schedule" : "No saved schedule found for this range") +
      (ga ? ", " + ga + " month(s) of L2L actuals" : ", no saved L2L actuals yet");
    fillDates(curDate());
    applyAll();
    render();
  }
  function mondayOf(d) {
    var x = new Date(d + "T12:00:00"),
      w = (x.getDay() + 6) % 7;
    x.setDate(x.getDate() - w);
    return iso(x);
  }

  function dayMetrics(date, line, t) {
    var res = engine(line, date),
      runs = res.runs,
      m = { sched: 0, hrs: 0, made: 0, hw: 0, ok: 0, okN: 0, ea: 0, et: 0, runs: runs.length };
    runs.forEach(function (r) {
      m.sched += r.need;
    });
    m.hrs = schedH(line, date);
    m.rh = runSum(line, date);
    res.hours.forEach(function (H) {
      var any = false;
      H.prods.forEach(function (q) {
        if (q.act != null) {
          any = true;
          m.made += q.act;
        }
      });
      if (any) m.hw++;
      var o = hourOK(H, t);
      if (o != null) {
        m.okN++;
        if (o) m.ok++;
      }
      var e = effHour(H, runs);
      if (e) {
        m.ea += e.act;
        m.et += e.tgt;
      }
    });
    m.has = m.hw > 0;
    if (!m.has) {
      var wb = dayWb(line, date);
      if (wb > 0) {
        m.made = wb;
        m.has = true;
        m.wb = 1;
        m.schedW = dayWbNeed(line, date);
      }
    }
    return m;
  }
  // one record per day and line inside the chosen dates
  function dailyData() {
    var t = thr(),
      out = [];
    out.days = [];
    out.miss = {};
    out.recDays = {};
    out.cntDays = {};
    TRMISS = {};
    allDates().forEach(function (d) {
      if (d < TR.from || d > TR.to) return;
      out.days.push(d);
      var mm = {};
      applyL2L(d, mm);
      out.miss[d] = mm;
      TRACKED.forEach(function (l) {
        if (IDX[l] && IDX[l][d] && IDX[l][d].length) out.recDays[d] = 1;
        if (!allRunsOf(l, d).length) return;
        var m = runsSorted(l, d).length ? dayMetrics(d, l, t) : untimedMetrics(d, l);
        m.date = d;
        m.line = l;
        if (m.has) out.cntDays[d] = 1;
        (m.missing || []).forEach(function (k) {
          mm[k] = 1;
        });
        out.push(m);
      });
      Object.keys(mm).forEach(function (k) {
        if (/^\d+$/.test(k)) TRMISS[k] = 1;
      });
    });
    return out;
  }

  var MET = {
    sched: "Cases scheduled",
    oee: "OEE % (estimate)",
    util: "Capacity utilization %",
    co: "Changeovers",
    eff: "Efficiency %",
    att: "Made vs scheduled %",
    ok: "Hours on target %",
    made: "Cases made"
  };
  var LCOL = ["#2f6fb0", "#e07b00", "#2a9d5b", "#b3261e", "#7a4fb5", "#5b6b7d"];

  // summary tables for the chosen dates: per line, weekly attainment, shortest orders

  async function exportXlsx() {
    try {
      await needXlsx();
    } catch (e) {
      alert("Could not load the Excel library. Upload xlsx.min.js next to index.html, or check the internet connection.");
      return;
    }
    if (typeof XLSX.writeFile !== "function") {
      alert("This copy of the page cannot make Excel files.");
      return;
    }
    await loadHistory();
    var t = thr(),
      D = [
        [
          "Date",
          "Line",
          "Scheduled cases",
          "Scheduled hours",
          "Capacity hours",
          "Utilization %",
          "Cases made",
          "Made vs scheduled %",
          "Hours with counts",
          "Hours on target",
          "Hours measured",
          "Efficiency made",
          "Efficiency scheduled-rate",
          "Efficiency %",
          "Runs",
          "Has counts",
          "Counts from",
          "Detail"
        ]
      ];
    var Hr = [
      [
        "Date",
        "Line",
        "Hour start",
        "Item",
        "Product",
        "Scheduled",
        "Expected (with owed)",
        "Owed from earlier hours",
        "Actual",
        "Marked done",
        "Short"
      ]
    ];
    var R = [["Date", "Line", "Item", "Product", "Start", "End", "Cases needed", "Standard/hr", "Cases made"]];
    allDates().forEach(function (d) {
      if (d < TR.from || d > TR.to) return;
      applyL2L(d, {});
      TRACKED.forEach(function (l) {
        var all = allRunsOf(l, d);
        if (!all.length) return;
        var runs = runsSorted(l, d),
          timed = runs.length > 0;
        var m = timed ? dayMetrics(d, l, t) : untimedMetrics(d, l),
          res = timed ? engine(l, d) : { hours: [] };
        D.push([
          d,
          l,
          rnd(m.sched),
          Math.round(m.hrs * 100) / 100,
          capH(),
          Math.round((1000 * m.hrs) / capH()) / 10,
          rnd(m.made),
          m.has && m.sched > 0 ? Math.round((1000 * m.made) / m.sched) / 10 : "",
          m.hw,
          m.ok,
          m.okN,
          rnd(m.ea),
          rnd(m.et),
          m.et > 0 ? Math.round((1000 * m.ea) / m.et) / 10 : "",
          m.runs,
          m.has ? "yes" : "no",
          m.wb ? "workbook" : m.has ? "L2L / typed" : "",
          timed ? "hourly" : "daily totals only"
        ]);
        res.hours.forEach(function (H) {
          H.prods.forEach(function (q) {
            Hr.push([
              d,
              l,
              clock(H.hs),
              q.item,
              q.name,
              Math.round(q.sch * 10) / 10,
              rnd(q.exp),
              rnd(q.back),
              q.act == null ? "" : rnd(q.act),
              q.done ? "yes" : "",
              q.done && q.short ? rnd(q.short) : ""
            ]);
          });
        });
        all.forEach(function (r) {
          var ri = runs.findIndex(function (x) {
            return x === r || (x.ps === r.s && x.item === r.item && x.need === r.need);
          });
          R.push([
            d,
            l,
            r.item,
            r.name,
            r.s == null ? "" : clock(r.s),
            r.s == null ? "" : clock(pend(r)),
            rnd(r.need),
            rnd(r.std),
            r.s == null ? "" : rnd(madeOf(d, l, ri >= 0 ? ri : 0))
          ]);
        });
      });
    });
    var wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(D), "Daily");
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(Hr), "Hourly");
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(R), "Runs");
    XLSX.writeFile(wb, "Hourly_Tracker_" + TR.from + "_to_" + TR.to + ".xlsx");
  }

  // ---------- shared entries (optional): a free Supabase table keeps typed actuals, notes, ticks, running and units per case the same on every device
  var SYNC = { on: false, url: "", key: "", last: "", pend: {}, timer: null, at: null, err: "", busy: false };
  function sHead() {
    var h = { apikey: SYNC.key, "Content-Type": "application/json" };
    if (/^eyJ/.test(SYNC.key)) h.Authorization = "Bearer " + SYNC.key;
    return h;
  }
  function syncPush(kind, k, val) {
    if (window.TRAIN || window.CREW || window.ROLE === "hub") return; // the crew page and the hub only read
    if (!SYNC.on) return;
    SYNC.pend[kind + "|" + k] = val;
    clearTimeout(SYNC.timer);
    SYNC.timer = setTimeout(syncFlush, 400);
  }
  async function syncFlush() {
    var keys = Object.keys(SYNC.pend);
    if (!keys.length || !SYNC.on) return;
    var sent = {};
    keys.forEach(function (k) {
      sent[k] = SYNC.pend[k];
    });
    var batch = keys.map(function (k) {
      var v = sent[k];
      return { k: k, v: v == null ? null : v, deleted: v == null };
    });
    try {
      var r = await fetch(SYNC.url + "/rest/v1/entries?on_conflict=k", {
        method: "POST",
        headers: Object.assign(sHead(), { Prefer: "resolution=merge-duplicates,return=minimal" }),
        body: JSON.stringify(batch)
      });
      if (!r.ok) throw new Error("HTTP " + r.status + " " + (await r.text()).slice(0, 100));
      keys.forEach(function (k) {
        if (SYNC.pend[k] === sent[k]) delete SYNC.pend[k];
      });
      SYNC.err = "";
    } catch (e) {
      SYNC.err = "could not save: " + ((e && e.message) || e);
      SYNC.timer = setTimeout(syncFlush, 10000);
    }
    statusLabel();
  }
  function applyRemote(x) {
    if (SYNC.pend[x.k] !== undefined) return false; // our own newer edit is still waiting to be sent
    var p = x.k.split("|"),
      kind = p[0],
      key = p.slice(1).join("|"),
      val = x.deleted ? null : x.v,
      store,
      cur;
    if (kind === "s") {
      var nv = val ? 1 : 0;
      if ((S.useL2L ? 1 : 0) === nv) return false;
      S.useL2L = nv;
      var cb = $("useL2L");
      if (cb) cb.checked = !!nv;
      return true;
    }
    if (kind === "m") store = S.mrun;
    else if (kind === "a") store = S.acts;
    else if (kind === "n") store = S.notes;
    else if (kind === "d") store = S.dones;
    else if (kind === "u") store = S.upc;
    else if (kind === "x" || kind === "y") {
      var nm = kind === "x" ? "labs" : "hc";
      if (JSON.stringify(S[nm]) === JSON.stringify(val)) return false;
      S[nm] = val || (kind === "y" ? { std: {}, prod: {} } : {});
      return true;
    } else if (kind === "j") {
      S.lab = S.lab || {};
      if (val == null) {
        if (!(key in S.lab)) return false;
        delete S.lab[key];
        return true;
      }
      if (JSON.stringify(S.lab[key]) === JSON.stringify(val)) return false;
      S.lab[key] = val;
      return true;
    } else if (kind === "l" || kind === "k") {
      var nm2 = kind === "l" ? "loss" : "act";
      S[nm2] = S[nm2] || {};
      if (val == null) {
        if (!(key in S[nm2])) return false;
        delete S[nm2][key];
        return true;
      }
      if (JSON.stringify(S[nm2][key]) === JSON.stringify(val)) return false;
      S[nm2][key] = val;
      return true;
    } else if (kind === "t") {
      S.su = S.su || {};
      if (val == null) {
        if (!(key in S.su)) return false;
        delete S.su[key];
        return true;
      }
      if (JSON.stringify(S.su[key]) === JSON.stringify(val)) return false;
      S.su[key] = val;
      return true;
    } else if (kind === "b") {
      S.dis = S.dis || {};
      if (val == null) {
        if (!(key in S.dis)) return false;
        delete S.dis[key];
        return true;
      }
      if (S.dis[key] === val) return false;
      S.dis[key] = val;
      return true;
    } else if (kind === "v") {
      S.spd = S.spd || {};
      if (val == null) {
        if (!(key in S.spd)) return false;
        delete S.spd[key];
        return true;
      }
      if (S.spd[key] === val) return false;
      S.spd[key] = val;
      return true;
    } else if (kind === "w") {
      S.rnote = S.rnote || {};
      if (val == null) {
        if (!(key in S.rnote)) return false;
        delete S.rnote[key];
        return true;
      }
      if (JSON.stringify(S.rnote[key]) === JSON.stringify(val)) return false;
      S.rnote[key] = val;
      return true;
    } else if (kind === "q") {
      if (JSON.stringify(S.rates) === JSON.stringify(val)) return false;
      S.rates = val;
      return true;
    } else if (kind === "o") {
      S.off = S.off || {};
      if (val == null) {
        if (!(key in S.off)) return false;
        delete S.off[key];
        return true;
      }
      if (JSON.stringify(S.off[key]) === JSON.stringify(val)) return false;
      S.off[key] = val;
      return true;
    } else if (kind === "c") {
      S.cm = S.cm || {};
      if (val == null) {
        if (!(key in S.cm)) return false;
        delete S.cm[key];
        return true;
      }
      if (JSON.stringify(S.cm[key]) === JSON.stringify(val)) return false;
      S.cm[key] = val;
      return true;
    } else if (kind === "p") {
      // a schedule loaded in the app on any device
      var pp = key.split("|"),
        pd = pp[0],
        pl = pp[1];
      if (val == null) {
        if (!(S.plans[pd] && S.plans[pd][pl])) return false;
        delete S.plans[pd][pl];
        return true;
      }
      if (JSON.stringify((S.plans[pd] || {})[pl]) === JSON.stringify(val)) return false;
      (S.plans[pd] = S.plans[pd] || {})[pl] = val;
      return true;
    } else if (kind === "r") {
      var rk = p[1] + "|" + p[2],
        ri = p[3],
        m = (S.running[rk] = S.running[rk] || {});
      cur = m[ri];
      if (val == null) {
        if (cur === undefined) return false;
        delete m[ri];
        return true;
      }
      if (cur === val) return false;
      m[ri] = val;
      return true;
    } else return false;
    cur = store[key];
    if (val == null) {
      if (cur === undefined) return false;
      delete store[key];
      return true;
    }
    if (cur === val) return false;
    store[key] = val;
    return true;
  }
  async function syncPull() {
    if (!SYNC.on || SYNC.busy) return;
    SYNC.busy = true;
    var changed = false;
    try {
      var off = 0,
        maxT = SYNC.last;
      for (;;) {
        var u =
          SYNC.url +
          "/rest/v1/entries?select=k,v,deleted,updated_at&order=updated_at.asc,k.asc&limit=1000&offset=" +
          off +
          (SYNC.last ? "&updated_at=gte." + encodeURIComponent(SYNC.last) : "");
        var r = await fetch(u, { headers: sHead() });
        if (!r.ok) throw new Error("HTTP " + r.status);
        var rows = await r.json();
        rows.forEach(function (x) {
          if (applyRemote(x)) changed = true;
          if (x.updated_at > maxT) maxT = x.updated_at;
        });
        if (rows.length < 1000) break;
        off += 1000;
      }
      SYNC.last = maxT;
      S.syncLast = maxT;
      SYNC.err = "";
      SYNC.at = new Date();
    } catch (e) {
      SYNC.err = "could not read: " + ((e && e.message) || e);
    }
    SYNC.busy = false;
    if (changed) {
      save();
      fillDates(curDate());
      applyAll();
      softRender();
    } else statusLabel();
  }
  function sharePlans() {
    var n = 0;
    Object.keys(S.plans).forEach(function (d) {
      Object.keys(S.plans[d]).forEach(function (l) {
        syncPush("p", d + "|" + l, S.plans[d][l]);
        n++;
      });
    });
    return n;
  }
  async function syncInit() {
    if (window.TRAIN) {
      statusLabel();
      return;
    }
    try {
      var c = await getJson("config.json");
      if (c && /^https:\/\/[^\/]+\.supabase\.co/.test(c.supabaseUrl || "") && c.supabaseKey && !/YOUR/i.test(c.supabaseKey)) {
        SYNC.url = c.supabaseUrl.replace(/\/+$/, "");
        SYNC.key = c.supabaseKey;
        SYNC.on = true;
      } else if (c && /^http:\/\/127\.0\.0\.1/.test(c.supabaseUrl || "") && c.supabaseKey) {
        SYNC.url = c.supabaseUrl;
        SYNC.key = c.supabaseKey;
        SYNC.on = true;
      } // local test only
    } catch (e) {}
    if (!SYNC.on) {
      statusLabel();
      return;
    }
    SYNC.last = S.syncLast || "";
    if (!S.syncMig) {
      // first time on this device: send what is already saved here
      Object.keys(S.acts).forEach(function (k) {
        syncPush("a", k, S.acts[k]);
      });
      Object.keys(S.notes).forEach(function (k) {
        syncPush("n", k, S.notes[k]);
      });
      Object.keys(S.dones).forEach(function (k) {
        syncPush("d", k, S.dones[k]);
      });
      Object.keys(S.upc).forEach(function (k) {
        syncPush("u", k, S.upc[k]);
      });
      Object.keys(S.mrun || {}).forEach(function (k) {
        syncPush("m", k, S.mrun[k]);
      });
      Object.keys(S.running).forEach(function (rk) {
        Object.keys(S.running[rk]).forEach(function (ri) {
          syncPush("r", rk + "|" + ri, S.running[rk][ri]);
        });
      });
      S.syncMig = 1;
      save();
    }
    if (!S.planMig) {
      sharePlans();
      S.planMig = 1;
      save();
    } // schedules loaded here before sharing existed
    setTimeout(function () {
      pullAll();
    }, 800);
    await syncPull();
    setInterval(function () {
      if (!document.hidden) syncPull();
    }, 4000); // shared entries every 4 s while on screen
  }

  // ---------- drawing
  var COL = {
    ahead: ["var(--okbg)", "var(--okfg)"],
    on: ["var(--warnbg)", "var(--warnfg)"],
    behind: ["var(--badbg)", "var(--badfg)"],
    none: ["#e8ecf2", "var(--muted)"]
  };
  var CLS = { ahead: "c-ok", on: "c-warn", behind: "c-bad", none: "c-mut" };

  function viewHours(live, curH) {
    if (view === "1") return rng(0, 12);
    if (view === "2") return rng(12, 24);
    if (view === "both") return rng(0, 24);
    if (live && curH >= 0 && curH < NH) {
      var s = 12 * Math.floor(curH / 12);
      return rng(s, s + 12);
    }
    return rng(0, 24);
  }
  function rng(a, b) {
    var o = [];
    for (var i = a; i < b; i++) o.push(i);
    return o;
  }

  // ---------- Demand: cases the weekly schedules call for, per product per week
  var DM = { view: "ALL", rk: "cases", sec: "ov", line: "ALL", wks: 9999, sort: "vol", q: "", pk: "" };
  function demandData() {
    var wk = {},
      prod = {},
      W = {},
      curMon = mondayOf(opDay()),
      dates = allDates().slice().sort();
    dates.forEach(function (d) {
      var mon = mondayOf(d);
      TRACKED.forEach(function (l) {
        var rs = allRunsOf(l, d).filter(function (r) {
          return r.need > 0;
        });
        if (!rs.length) return;
        var c = ((W[mon] = W[mon] || {})[l] = (W[mon] || {})[l] || { runs: 0, co: 0, hrs: 0, rh: 0, cases: 0, ld: 0 }); // every line, whatever the line filter: capacity and changeovers need them all
        c.ld++;
        c.runs += rs.length;
        c.co += rs.length - 1;
        c.hrs += schedH(l, d);
        rs.forEach(function (r) {
          c.rh = (c.rh || 0) + runHrs(r);
          c.cases += r.need;
        });
        if (DM.line !== "ALL" && l !== DM.line) return;
        rs.forEach(function (r) {
          var k = k6(r.item) || String(r.item),
            P = (prod[k] = prod[k] || { k: k, name: r.name || "", w: {}, rn: {}, hr: {}, ln: {} });
          if (r.name) P.name = r.name;
          P.w[mon] = (P.w[mon] || 0) + r.need;
          P.rn[mon] = (P.rn[mon] || 0) + 1;
          P.hr[mon] = (P.hr[mon] || 0) + runHrs(r);
          P.ln[l] = (P.ln[l] || 0) + r.need;
          wk[mon] = (wk[mon] || 0) + r.need;
        });
      });
    });
    var mons = Object.keys(wk).sort();
    if (!mons.length) return { weeks: [], prod: [], tot: null };
    var weeks = [],
      m = mons[0];
    while (m <= mons[mons.length - 1]) {
      weeks.push(m);
      m = addDays(m, 7);
    }
    var all = weeks.slice(),
      n = DM.wks;
    weeks = weeks.slice(-n);
    var fw = all.filter(function (x) {
        return x < curMon;
      }),
      cw = fw.filter(function (x) {
        return wk[x] > 0;
      }),
      miss = weeks.filter(function (x) {
        return x < curMon && !(wk[x] > 0);
      }); // finished weeks that have a schedule
    function trend(get) {
      var have = function (x) {
          return wk[x] > 0;
        },
        rec = fw.slice(-4).filter(have),
        pri = fw.slice(-8, -4).filter(have);
      var avg = function (a) {
        return a.length
          ? a.reduce(function (s, x) {
              return s + get(x);
            }, 0) / a.length
          : 0;
      };
      var ra = avg(rec),
        pa = avg(pri),
        o = {
          ra: ra,
          pa: pa,
          d: ra - pa,
          pct: null,
          st: "na",
          last: cw.length ? get(cw[cw.length - 1]) : 0,
          nr: rec.length,
          np: pri.length
        };
      if (rec.length < 2 || pri.length < 2) {
        o.st = "na";
        return o;
      }
      if (pa <= 0 && ra > 0) {
        o.st = "new";
        return o;
      }
      if (pa <= 0) {
        o.st = "flat";
        return o;
      }
      o.pct = (ra - pa) / pa;
      o.st = o.pct >= 0.1 ? "up" : o.pct <= -0.1 ? "down" : "flat";
      return o;
    }
    var list = Object.keys(prod)
      .map(function (k) {
        var P = prod[k];
        P.t = trend(function (x) {
          return P.w[x] || 0;
        });
        P.tot = weeks.reduce(function (s, x) {
          return s + (P.w[x] || 0);
        }, 0);
        return P;
      })
      .filter(function (P) {
        return P.tot > 0 || P.t.ra > 0 || P.t.pa > 0;
      });
    var cwin = weeks.filter(function (x) {
        return cw.indexOf(x) >= 0;
      }),
      rec = fw.slice(-4).filter(function (x) {
        return wk[x] > 0;
      }),
      pri = fw.slice(-8, -4).filter(function (x) {
        return wk[x] > 0;
      });
    var tc = cwin.reduce(function (s, x) {
        return s + (wk[x] || 0);
      }, 0),
      tr = rec.reduce(function (s, x) {
        return s + (wk[x] || 0);
      }, 0),
      tp = pri.reduce(function (s, x) {
        return s + (wk[x] || 0);
      }, 0);
    list.forEach(function (P) {
      var v = cwin.map(function (x) {
          return P.w[x] || 0;
        }),
        n = v.length || 1,
        mean =
          v.reduce(function (a, b) {
            return a + b;
          }, 0) / n,
        sd = Math.sqrt(
          v.reduce(function (a, b) {
            return a + (b - mean) * (b - mean);
          }, 0) / n
        );
      P.cases = v.reduce(function (a, b) {
        return a + b;
      }, 0);
      P.act = v.filter(function (x) {
        return x > 0;
      }).length;
      P.n = v.length;
      P.cv = mean > 0 ? sd / mean : null;
      P.sr =
        tr > 0
          ? rec.reduce(function (s, x) {
              return s + (P.w[x] || 0);
            }, 0) / tr
          : 0;
      P.sp =
        tp > 0
          ? pri.reduce(function (s, x) {
              return s + (P.w[x] || 0);
            }, 0) / tp
          : 0;
      P.steady =
        P.n < 4 || P.cv == null ? "na" : P.act < P.n * 0.5 ? "inter" : P.cv < 0.25 ? "steady" : P.cv < 0.6 ? "var" : "erratic";
    });
    list.sort(function (a, b) {
      return b.t.ra - a.t.ra;
    });
    return {
      weeks: weeks,
      all: all,
      cw: cw,
      cwin: cwin,
      rec: rec,
      pri: pri,
      miss: miss,
      curMon: curMon,
      wk: wk,
      W: W,
      prod: list,
      tc: tc,
      trend: trend,
      tot: trend(function (x) {
        return wk[x] || 0;
      })
    };
  }
  function dmChip(t) {
    var m = {
      up: ["c-ok", "Increasing"],
      down: ["c-bad", "Decreasing"],
      flat: ["c-mut", "Steady"],
      new: ["c-warn", "New"],
      na: ["c-none", "Not enough weeks"]
    }[t.st];
    return '<span class="pl ' + m[0] + '">' + m[1] + "</span>";
  }
  function dmPct(t) {
    return t.pct == null ? (t.st === "new" ? "new" : "&ndash;") : (t.pct >= 0 ? "+" : "") + (t.pct * 100).toFixed(0) + "%";
  }
  function dmSpark(vals) {
    var W = 110,
      H = 26,
      mx = Math.max.apply(null, vals.concat([1])),
      p = vals.map(function (v, i) {
        return (
          (vals.length < 2 ? 0 : (i * (W - 4)) / (vals.length - 1) + 2).toFixed(1) + "," + (H - 3 - (v / mx) * (H - 6)).toFixed(1)
        );
      });
    return (
      '<svg width="' +
      W +
      '" height="' +
      H +
      '" viewBox="0 0 ' +
      W +
      " " +
      H +
      '" style="vertical-align:middle"><polyline fill="none" stroke="#2f6fb0" stroke-width="1.8" stroke-linejoin="round" points="' +
      p.join(" ") +
      '"/><circle cx="' +
      p[p.length - 1].split(",")[0] +
      '" cy="' +
      p[p.length - 1].split(",")[1] +
      '" r="2.4" fill="#2f6fb0"/></svg>'
    );
  }
  function niceTop(mx) {
    var e = Math.pow(10, Math.floor(Math.log10(mx))),
      ms = [1, 1.2, 1.6, 2, 2.4, 3, 4, 5, 6, 8, 10];
    for (var i = 0; i < ms.length; i++) if (ms[i] * e >= mx * 1.02) return ms[i] * e;
    return 10 * e;
  } // axis top just above the tallest bar, splits into 4 clean steps
  function dmBars(D, ws, getv, o) {
    o = o || {};
    var W = 1000,
      H = 190,
      L = 54,
      B = 28,
      T = 12,
      R = 10,
      n = ws.length,
      vals = ws.map(getv),
      mx = Math.max.apply(null, vals.concat([o.ref || 0, 1])),
      top = niceTop(mx),
      bw = (W - L - R) / n,
      s = "",
      fy =
        o.fy ||
        function (v) {
          return fmt(rnd(v));
        },
      Y = function (v) {
        return H - B - ((H - B - T) * v) / top;
      };
    for (var g = 0; g <= 4; g++) {
      var y = Y((top * g) / 4);
      s +=
        '<line x1="' +
        L +
        '" x2="' +
        (W - R) +
        '" y1="' +
        y +
        '" y2="' +
        y +
        '" stroke="#dde3ec"/><text x="' +
        (L - 6) +
        '" y="' +
        (y + 4) +
        '" font-size="11" text-anchor="end" fill="#55627a">' +
        fy((top * g) / 4) +
        "</text>";
    }
    var ma = [],
      have =
        o.has ||
        function (x) {
          return D.wk[x] > 0;
        };
    ws.forEach(function (x, i) {
      var v = vals[i],
        part = x >= D.curMon,
        ok = have(x),
        xx = L + i * bw;
      if (ok || part) {
        s +=
          '<rect x="' +
          (xx + (bw - Math.min(bw * 0.76, 26)) / 2).toFixed(1) +
          '" y="' +
          Y(v).toFixed(1) +
          '" width="' +
          Math.min(bw * 0.76, 26).toFixed(1) +
          '" height="' +
          Math.max(0, H - B - Y(v)).toFixed(1) +
          '" rx="4" fill="' +
          (o.col || "#2f6fb0") +
          '" opacity="' +
          (part ? 0.3 : 0.75) +
          '"' +
          (part ? ' stroke="' + (o.col || "#2f6fb0") + '" stroke-dasharray="3 3"' : "") +
          "><title>Week of " +
          pretty(x) +
          ": " +
          (o.tip ? o.tip(x, v) : fy(v)) +
          (part ? " (week not finished)" : "") +
          "</title></rect>";
      }
      if (n <= 16 || i % Math.ceil(n / 12) === 0)
        s +=
          '<text x="' +
          (xx + bw / 2).toFixed(1) +
          '" y="' +
          (H - 8) +
          '" font-size="10" text-anchor="middle" fill="#55627a">' +
          pretty(x).slice(0, 5) +
          "</text>";
      if (!part && ok) {
        var a = [],
          k = i;
        while (k >= 0 && a.length < 4) {
          if (have(ws[k]) && ws[k] < D.curMon) a.push(ws[k]);
          k--;
        }
        var mv = o.ma
          ? o.ma(a)
          : a.reduce(function (t, q) {
              return t + getv(q);
            }, 0) / a.length;
        ma.push((xx + bw / 2).toFixed(1) + "," + Y(mv).toFixed(1));
      }
    });
    if (o.ref)
      s +=
        '<line x1="' +
        L +
        '" x2="' +
        (W - R) +
        '" y1="' +
        Y(o.ref) +
        '" y2="' +
        Y(o.ref) +
        '" stroke="#d9423a" stroke-width="2" stroke-dasharray="6 4"/><text x="' +
        (W - R) +
        '" y="' +
        (Y(o.ref) - 5) +
        '" font-size="11" text-anchor="end" fill="#b3261e">' +
        esc(o.refLabel || "limit") +
        "</text>";
    if (ma.length > 1)
      s += '<polyline fill="none" stroke="#e0a100" stroke-width="2.5" stroke-linejoin="round" points="' + ma.join(" ") + '"/>';
    return (
      '<div class="card tw u-p10"><svg viewBox="0 0 ' +
      W +
      " " +
      H +
      '" style="width:100%;min-width:560px;height:auto">' +
      s +
      '</svg><div class="sub" style="padding:2px 6px">' +
      (o.note || "Bars = one week each (faded dashed bar = current week, not finished). Gold line = 4-week moving average.") +
      "</div></div>"
    );
  }

  function dmSum(D, mon) {
    var q = D.W[mon] || {},
      o = { runs: 0, co: 0, hrs: 0, cases: 0, ld: 0 };
    TRACKED.forEach(function (l) {
      if (DM.line !== "ALL" && l !== DM.line) return;
      var c = q[l];
      if (c) {
        o.runs += c.runs;
        o.co += c.co;
        o.hrs += c.hrs;
        o.cases += c.cases;
        o.ld += c.ld;
      }
    });
    return o;
  }
  function dmKp(lab, val, sub) {
    return '<div class="kp"><span class="lab">' + lab + "</span><b>" + val + '</b><span class="sub">' + sub + "</span></div>";
  }
  function dmAvg(list, f) {
    return list.length
      ? list.reduce(function (s, x) {
          return s + f(x);
        }, 0) / list.length
      : 0;
  }
  function dmChg(a, b, pts, inv) {
    // chip for a change; inv = a rise is bad
    var d = a - b,
      th = pts ? 2 : 0.1 * Math.abs(b),
      flat = Math.abs(d) < (pts ? th : Math.max(th, 1e-9)),
      up = d > 0,
      good = flat ? null : inv ? !up : up;
    return { d: d, flat: flat, cls: flat ? "c-mut" : good ? "c-ok" : "c-bad" };
  }
  var STEADY = {
    steady: ["c-ok", "Steady"],
    var: ["c-warn", "Variable"],
    erratic: ["c-bad", "Erratic"],
    inter: ["c-mut", "Intermittent"],
    na: ["c-none", "Too new"]
  };
  function dmSteady(P) {
    var m = STEADY[P.steady];
    return (
      '<span class="pl ' +
      m[0] +
      '" title="week-to-week swing (stdev / average) ' +
      (P.cv == null ? "-" : (P.cv * 100).toFixed(0) + "%") +
      '">' +
      m[1] +
      (P.cv != null && P.steady !== "inter" && P.steady !== "na" ? " " + (P.cv * 100).toFixed(0) + "%" : "") +
      "</span>"
    );
  }
  function dmMix(D) {
    var rows = D.prod
        .filter(function (P) {
          return P.cases > 0;
        })
        .sort(function (a, b) {
          return b.cases - a.cases;
        }),
      cum = 0,
      aN = 0,
      top10 = 0;
    rows.forEach(function (P, i) {
      var sh = D.tc > 0 ? P.cases / D.tc : 0;
      P.sh = sh;
      cum += sh;
      P.cum = cum;
      P.abc = cum - sh < 0.8 ? "A" : cum - sh < 0.95 ? "B" : "C";
      if (P.abc === "A") aN++;
      if (i < 10) top10 += sh;
    });
    var h =
      '<div class="kps">' +
      dmKp("PRODUCTS", fmt(rows.length), "with demand in the " + D.cwin.length + " finished weeks") +
      dmKp(
        "MAKE 80% OF CASES",
        fmt(aN),
        "products (class A) = " + (rows.length ? Math.round((100 * aN) / rows.length) : 0) + "% of the list"
      ) +
      dmKp("TOP 10 SHARE", (top10 * 100).toFixed(0) + "%", "of all cases") +
      dmKp("BIGGEST PRODUCT", rows.length ? (rows[0].sh * 100).toFixed(0) + "%" : "-", rows.length ? esc(rows[0].k) : "") +
      "</div>";
    var nw = D.prod
        .filter(function (P) {
          return P.t.st === "new";
        })
        .sort(function (a, b) {
          return b.t.ra - a.t.ra;
        })
        .slice(0, 8),
      sp = D.prod
        .filter(function (P) {
          return P.t.st === "down" && P.t.ra <= 0 && P.t.pa > 0;
        })
        .sort(function (a, b) {
          return b.t.pa - a.t.pa;
        })
        .slice(0, 8);
    function lst(a, t, f) {
      return (
        '<div class="card" style="padding:12px 14px;flex:1;min-width:260px"><b>' +
        t +
        "</b>" +
        (a.length
          ? a
              .map(function (P) {
                return (
                  '<div style="display:flex;gap:8px;justify-content:space-between;padding:5px 0;border-top:1px solid var(--line);margin-top:5px" data-dmp="' +
                  esc(P.k) +
                  '"><span>' +
                  esc(P.k) +
                  ' <span class="sub">' +
                  esc(P.name.slice(0, 28)) +
                  '</span></span><b class="u-nw">' +
                  fmt(rnd(f(P))) +
                  '<span class="sub"> /wk</span></b></div>'
                );
              })
              .join("")
          : '<div class="sub">None</div>') +
        "</div>"
      );
    }
    h +=
      '<div style="display:flex;gap:10px;flex-wrap:wrap;margin-bottom:10px">' +
      lst(nw, "New products (not in the 4 weeks before)", function (P) {
        return P.t.ra;
      }) +
      lst(sp, "Stopped (ran before, nothing in the last 4 weeks)", function (P) {
        return P.t.pa;
      }) +
      "</div>";
    h +=
      '<div class="card tw"><table class="hr u-m0"><thead><tr><th>#</th><th>PRODUCT</th><th class="c">CASES</th><th>SHARE</th><th class="c">CUMULATIVE</th><th class="c">CLASS</th><th class="c">SHARE CHANGE</th><th>STEADINESS</th></tr></thead><tbody>';
    rows.slice(0, 60).forEach(function (P, i) {
      var dp = (P.sr - P.sp) * 100;
      h +=
        '<tr class="lg" data-dmp="' +
        esc(P.k) +
        '"><td>' +
        (i + 1) +
        '</td><td class="pr"><b>' +
        esc(P.k) +
        "</b> <span>" +
        esc(P.name) +
        '</span></td><td class="u-tc">' +
        fmt(rnd(P.cases)) +
        '</td><td style="min-width:120px"><div class="cbar"><i style="width:' +
        Math.min(100, P.sh * 100 * 3).toFixed(0) +
        '%;background:var(--accent)"></i></div><span class="sub">' +
        (P.sh * 100).toFixed(1) +
        '%</span></td><td class="u-tc">' +
        (P.cum * 100).toFixed(0) +
        '%</td><td class="u-tc"><span class="pl ' +
        (P.abc === "A" ? "c-ok" : P.abc === "B" ? "c-warn" : "c-mut") +
        '">' +
        P.abc +
        '</span></td><td style="text-align:center;color:' +
        (Math.abs(dp) < 0.05 ? "inherit" : dp > 0 ? "var(--okfg)" : "var(--badfg)") +
        '">' +
        (Math.abs(dp) < 0.05 ? "&ndash;" : (dp > 0 ? "+" : "") + dp.toFixed(1) + " pts") +
        "</td><td>" +
        dmSteady(P) +
        "</td></tr>";
    });
    h +=
      '</tbody></table></div><details class="hint"><summary>How this is calculated</summary>' +
      '<div class="hb">Class A = the products that together make the first 80% of cases, B = the next 15%, C = the last 5%. ' +
      'Share change = share of all cases in the last 4 weeks minus the 4 weeks before (percentage points). ' +
      'Steadiness = how much the weekly cases swing (standard deviation / average) over the finished weeks: under 25% steady, 25-60% variable, over 60% erratic. ' +
      'Intermittent = ran in under half the weeks. Tap a row for its detail.</div></details>';
    return h;
  }
  function dmCap(D) {
    var av = capH() * 5,
      ls = DM.line === "ALL" ? TRACKED : [DM.line],
      ws = D.weeks,
      hrsOf = function (x) {
        return dmSum(D, x).hrs;
      },
      ref = av * ls.length;
    var rec = D.rec,
      pri = D.pri,
      ra = dmAvg(rec, hrsOf),
      pa = dmAvg(pri, hrsOf),
      u = function (v) {
        return (100 * v) / ref;
      },
      ch = dmChg(ra, pa, false, true);
    var h =
      '<div class="kps">' +
      dmKp(
        "LAST FULL WEEK",
        fmt(rnd(D.cw.length ? hrsOf(D.cw[D.cw.length - 1]) : 0)) + " h",
        "of " + fmt(rnd(ref)) + " h available"
      ) +
      dmKp("LAST 4 WEEKS", u(ra).toFixed(0) + "%", "average load (" + fmt(rnd(ra)) + " h a week)") +
      dmKp("4 WEEKS BEFORE", u(pa).toFixed(0) + "%", "average load") +
      dmKp(
        "CHANGE",
        (u(ra) - u(pa) >= 0 ? "+" : "") + (u(ra) - u(pa)).toFixed(1) + " pts",
        "in load, " + (ra - pa >= 0 ? "+" : "") + fmt(rnd(ra - pa)) + " h a week"
      ) +
      "</div>";
    h += dmBars(D, ws, hrsOf, {
      fy: function (v) {
        return fmt(rnd(v)) + " h";
      },
      ref: ref,
      refLabel: "available " + fmt(rnd(ref)) + " h",
      col: "#7b6fd0",
      note:
        "Bars = line hours the schedule calls for that week (" +
        (DM.line === "ALL" ? "all lines" : DM.line) +
        "). Red dashed line = hours available (" +
        capH() +
        " h x 5 days x " +
        ls.length +
        " line" +
        (ls.length > 1 ? "s" : "") +
        "). Gold = 4-week average.",
      tip: function (x, v) {
        return fmt(rnd(v)) + " h (" + u(v).toFixed(0) + "% of available)";
      }
    });
    var st = function (x) {
      return x >= 100 ? ["c-bad", "Over capacity"] : x >= 90 ? ["c-warn", "Tight"] : ["c-ok", "Room"];
    };
    h +=
      '<div class="card tw u-mt10"><table class="hr u-m0"><thead><tr><th>LINE</th><th class="c">LAST 4-WK HOURS / WK</th><th class="c">LOAD</th><th class="c">PRIOR 4-WK LOAD</th><th class="c">CHANGE</th><th>STATUS</th></tr></thead><tbody>';
    ls.forEach(function (l) {
      var f = function (x) {
          return ((D.W[x] || {})[l] || { hrs: 0 }).hrs;
        },
        a = dmAvg(rec, f),
        b = dmAvg(pri, f),
        sx = st((100 * a) / av);
      h +=
        "<tr><td><b>" +
        l +
        '</b></td><td class="u-tc">' +
        fmt(rnd(a)) +
        ' h</td><td class="u-tc"><b>' +
        ((100 * a) / av).toFixed(0) +
        '%</b></td><td class="u-tc">' +
        ((100 * b) / av).toFixed(0) +
        '%</td><td class="u-tc">' +
        ((100 * (a - b)) / av >= 0 ? "+" : "") +
        ((100 * (a - b)) / av).toFixed(1) +
        ' pts</td><td><span class="pl ' +
        sx[0] +
        '">' +
        sx[1] +
        "</span></td></tr>";
    });
    h += "</tbody></table></div>";
    var wl = ws
      .slice()
      .reverse()
      .filter(function (x) {
        return D.W[x];
      });
    h +=
      '<details class="hu u-mt10"><summary>Load by week and line</summary><div class="card tw u-mt8"><table class="ov"><tr><th>WEEK OF</th>' +
      ls
        .map(function (l) {
          return "<th>" + l + "</th>";
        })
        .join("") +
      "</tr>" +
      wl
        .map(function (x) {
          return (
            '<tr><td class="ln u-fs13">' +
            pretty(x).slice(0, 5) +
            (x >= D.curMon ? ' <span class="sub">(partial)</span>' : "") +
            "</td>" +
            ls
              .map(function (l) {
                var c = (D.W[x] || {})[l];
                if (!c) return '<td class="c-none">&ndash;</td>';
                var p = (100 * c.hrs) / av;
                return (
                  '<td class="' +
                  (p >= 100 ? "c-bad" : p >= 90 ? "c-warn" : "c-ok") +
                  '"><b class="u-in">' +
                  p.toFixed(0) +
                  "%</b></td>"
                );
              })
              .join("") +
            "</tr>"
          );
        })
        .join("") +
      "</table></div></details>";
    var hp = D.prod
        .map(function (P) {
          return {
            P: P,
            h: dmAvg(rec, function (x) {
              return P.hr[x] || 0;
            })
          };
        })
        .filter(function (x) {
          return x.h > 0;
        })
        .sort(function (a, b) {
          return b.h - a.h;
        })
        .slice(0, 10),
      th = rec.length ? dmAvg(rec, hrsOf) : 0;
    h +=
      '<h3 class="gh">Products that use the most line time</h3><div class="card tw"><table class="hr u-m0"><thead><tr><th>PRODUCT</th><th class="c">HOURS / WK</th><th class="c">SHARE OF HOURS</th><th class="c">HOURS PER 1,000 CASES</th><th class="c">CASES / WK</th></tr></thead><tbody>' +
      hp
        .map(function (x) {
          var P = x.P,
            cs = dmAvg(rec, function (q) {
              return P.w[q] || 0;
            });
          return (
            '<tr class="lg" data-dmp="' +
            esc(P.k) +
            '"><td class="pr"><b>' +
            esc(P.k) +
            "</b> <span>" +
            esc(P.name) +
            '</span></td><td class="u-tc">' +
            x.h.toFixed(1) +
            '</td><td class="u-tc">' +
            (th > 0 ? ((100 * x.h) / th).toFixed(0) : 0) +
            '%</td><td class="u-tc">' +
            (cs > 0 ? ((1000 * x.h) / cs).toFixed(1) : "&ndash;") +
            '</td><td class="u-tc">' +
            fmt(rnd(cs)) +
            "</td></tr>"
          );
        })
        .join("") +
      "</tbody></table></div>";
    h +=
      '<details class="hint"><summary>How this is calculated</summary>' +
      '<div class="hb">Hours = scheduled hours per line-day: first run start to last run end, so changeovers and breaks are included. ' +
      'Products use their own run hours (total hours, or cases / standard rate). ' +
      'Available = the CAPACITY setting (gear panel) x 5 days a week per line, so load over 100% means the schedule asks for more hours than a normal 5-day week has. ' +
      'Tight = 90% or more. ' +
      'Last 4 weeks = the 4 weeks that ended before this one; weeks without a saved schedule are skipped.</div>' +
      '</details>';
    return h;
  }

  function dmDetail(D) {
    var rows = D.prod
      .filter(function (P) {
        return P.tot > 0 || P.t.ra > 0;
      })
      .sort(function (a, b) {
        return b.cases - a.cases || b.t.ra - a.t.ra;
      });
    if (!rows.length) return '<div class="card note-card">No products in this range.</div>';
    var P =
      rows.filter(function (x) {
        return x.k === DM.pk;
      })[0] || rows[0];
    DM.pk = P.k;
    var h =
      '<div class="card tools"><label>PRODUCT</label><select id="dmProd" style="max-width:100%">' +
      rows
        .slice(0, 300)
        .map(function (x) {
          return (
            '<option value="' +
            esc(x.k) +
            '"' +
            (x.k === P.k ? " selected" : "") +
            ">" +
            esc(x.k) +
            " " +
            esc(x.name.slice(0, 40)) +
            "</option>"
          );
        })
        .join("") +
      "</select></div>";
    var runsW = D.cwin.reduce(function (s, x) {
        return s + (P.rn[x] || 0);
      }, 0),
      cases = P.cases,
      hrsT = D.cwin.reduce(function (s, x) {
        return s + (P.hr[x] || 0);
      }, 0),
      rn = D.rec.length
        ? dmAvg(D.rec, function (x) {
            return P.rn[x] || 0;
          })
        : 0,
      hw = D.rec.length
        ? dmAvg(D.rec, function (x) {
            return P.hr[x] || 0;
          })
        : 0;
    h +=
      '<div class="kps">' +
      dmKp("LAST 4 WEEKS", fmt(rnd(P.t.ra)), "cases a week (" + dmPct(P.t).replace("&ndash;", "n/a") + " vs before)") +
      dmKp(
        "SHARE OF CASES",
        (P.sh != null ? P.sh * 100 : D.tc > 0 ? (100 * P.cases) / D.tc : 0).toFixed(1) + "%",
        "of all cases, finished weeks"
      ) +
      dmKp("RUNS A WEEK", rn.toFixed(1), runsW ? "avg run " + fmt(rnd(cases / runsW)) + " cases" : "") +
      dmKp(
        "LINE HOURS A WEEK",
        hw.toFixed(1),
        hrsT > 0 && cases > 0 ? ((1000 * hrsT) / cases).toFixed(1) + " h per 1,000 cases" : ""
      ) +
      "</div>";
    h +=
      '<div class="card note-card u-mb10"><b>' +
      esc(P.name) +
      "</b> &middot; " +
      dmChip(P.t) +
      " &nbsp; " +
      dmSteady(P) +
      "</div>";
    h += dmBars(
      D,
      D.weeks,
      function (x) {
        return P.w[x] || 0;
      },
      {
        note: "Bars = cases of this product scheduled each week. Weeks without any run show as zero. Gold = 4-week average.",
        tip: function (x, v) {
          return fmt(rnd(v)) + " cases in " + (P.rn[x] || 0) + " run(s)";
        }
      }
    );
    var lt = Object.keys(P.ln).reduce(function (s, l) {
      return s + P.ln[l];
    }, 0);
    h +=
      '<div style="display:flex;gap:10px;flex-wrap:wrap;margin-top:10px"><div class="card tw" style="flex:2;min-width:300px"><table class="hr u-m0"><thead><tr><th>WEEK OF</th><th class="c">CASES</th><th class="c">RUNS</th><th class="c">CASES / RUN</th><th class="c">HOURS</th></tr></thead><tbody>' +
      D.weeks
        .slice()
        .reverse()
        .filter(function (x) {
          return P.w[x];
        })
        .slice(0, 16)
        .map(function (x) {
          return (
            "<tr><td>" +
            pretty(x).slice(0, 5) +
            (x >= D.curMon ? ' <span class="sub">(partial)</span>' : "") +
            '</td><td class="u-tc">' +
            fmt(rnd(P.w[x])) +
            '</td><td class="u-tc">' +
            (P.rn[x] || 0) +
            '</td><td class="u-tc">' +
            fmt(rnd(P.w[x] / Math.max(1, P.rn[x] || 1))) +
            '</td><td class="u-tc">' +
            (P.hr[x] || 0).toFixed(1) +
            "</td></tr>"
          );
        })
        .join("") +
      "</tbody></table></div>" +
      '<div class="card tw" style="flex:1;min-width:220px"><table class="hr u-m0"><thead><tr><th>LINE</th><th class="c">CASES</th><th class="c">SHARE</th></tr></thead><tbody>' +
      Object.keys(P.ln)
        .sort(function (a, b) {
          return P.ln[b] - P.ln[a];
        })
        .map(function (l) {
          return (
            "<tr><td><b>" +
            l +
            '</b></td><td class="u-tc">' +
            fmt(rnd(P.ln[l])) +
            '</td><td class="u-tc">' +
            (lt > 0 ? ((100 * P.ln[l]) / lt).toFixed(0) : 0) +
            "%</td></tr>"
          );
        })
        .join("") +
      "</tbody></table></div></div>";
    h +=
      '<details class="hint"><summary>How this is calculated</summary><div class="hb">Lines = where this product ran in the weeks loaded. Steadiness and trend use finished weeks only.</div></details>';
    return h;
  }
  // ---------- Demand: one report per line + a metric builder
  var MEAS = {
    cases: [
      "Cases scheduled",
      function (x) {
        return x.need;
      }
    ],
    made: [
      "Cases made (workbook)",
      function (x) {
        return x.made;
      }
    ],
    madeNeed: [
      "Cases scheduled on runs that have a made count",
      function (x) {
        return x.made > 0 ? x.need : 0;
      }
    ],
    runs: [
      "Runs",
      function () {
        return 1;
      }
    ],
    sch: [
      "Scheduled hours (first start to last end, incl. changeovers)",
      function (x) {
        return x.sch;
      }
    ],
    hrs: [
      "Run hours",
      function (x) {
        return x.hrs;
      }
    ],
    co: [
      "Changeovers",
      function (x) {
        return x.first ? 0 : 1;
      }
    ],
    ld: [
      "Line-days run",
      function (x) {
        return x.first ? 1 : 0;
      }
    ],
    cap: [
      "Capacity hours (capacity x line-days run)",
      function (x) {
        return x.first ? capH() : 0;
      }
    ],
    prods: ["Distinct products", null]
  };
  var PRESETS = [
    ["Changeover %", "co", "runs", 1],
    ["Cases per run", "cases", "runs", 0],
    ["Cases per run hour", "cases", "hrs", 0],
    ["Attainment % (made / scheduled)", "made", "madeNeed", 1],
    ["Utilization % (scheduled hours / capacity)", "sch", "cap", 1],
    ["Cases per changeover", "cases", "co", 0],
    ["Products run", "prods", "", 0],
    ["Run hours", "hrs", "", 0],
    ["Cases scheduled", "cases", "", 0],
    ["Cases made", "made", "", 0]
  ];
  var SCOL = ["#2f6fb0", "#d9892f", "#3a9d6a", "#8a5cc7", "#c94b5b", "#2aa1a8", "#9a7b2c", "#5b6b82"];
  function dmFacts() {
    if (dmFacts.dv === DV && dmFacts.v) return dmFacts.v;
    dmFacts.dv = DV;
    var f = [];
    allDates()
      .slice()
      .sort()
      .forEach(function (d) {
        TRACKED.forEach(function (l) {
          allRunsOf(l, d)
            .filter(function (r) {
              return r.need > 0;
            })
            .forEach(function (r, i) {
              f.push({
                d: d,
                l: l,
                k: k6(r.item) || String(r.item),
                name: r.name || "",
                need: r.need,
                made: r.made > 0 ? r.made : 0,
                hrs: runHrs(r),
                sch: i === 0 ? schedH(l, d) : 0,
                first: i === 0
              });
            });
        });
      });
    dmFacts.v = f;
    return f;
  }
  function perKey(d, by) {
    if (by === "d") return d;
    if (by === "m") return d.slice(0, 7);
    if (by === "q") return d.slice(0, 4) + "-Q" + Math.ceil(+d.slice(5, 7) / 3);
    return mondayOf(d);
  }
  function perNext(p, by) {
    if (by === "d") return addDays(p, 1);
    if (by === "w") return addDays(p, 7);
    if (by === "m") {
      var y = +p.slice(0, 4),
        m = +p.slice(5, 7) + 1;
      if (m > 12) {
        m = 1;
        y++;
      }
      return y + "-" + pad(m);
    }
    var yy = +p.slice(0, 4),
      q = +p.slice(6) + 1;
    if (q > 4) {
      q = 1;
      yy++;
    }
    return yy + "-Q" + q;
  }
  function perLab(p, by, long) {
    if (by === "d") return pretty(p).slice(0, 5) + (long ? " " + dayname(p) : "");
    if (by === "m") {
      return (
        ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"][+p.slice(5, 7) - 1] +
        " " +
        p.slice(2, 4)
      );
    }
    if (by === "q") return p.slice(2, 4) + " " + p.slice(5);
    return pretty(p).slice(0, 5) + (long ? "/" + p.slice(2, 4) : "");
  }
  function evalMetric(b, F, L) {
    var line = b.line === "tab" ? L : b.line,
      q = (b.prod || "").trim().toLowerCase(),
      by = b.by || "w";
    var f = F.filter(function (x) {
        return line === "ALL" || x.l === line;
      }),
      has = {};
    f.forEach(function (x) {
      has[perKey(x.d, by)] = 1;
    });
    if (q)
      f = f.filter(function (x) {
        return (x.k + " " + x.name).toLowerCase().indexOf(q) >= 0;
      });
    var ks = Object.keys(has).sort();
    if (!ks.length) return { per: [], ser: [] };
    var per = [],
      p = ks[0];
    while (p <= ks[ks.length - 1]) {
      per.push(p);
      p = perNext(p, by);
    }
    var n = b.range === "all" ? per.length : Math.max(1, Math.round(+b.range / (by === "w" ? 1 : by === "m" ? 4.345 : 13.04)));
    per = per.slice(-n);
    var gk = function (x) {
        return b.split === "line" ? x.l : b.split === "prod" ? x.k : "all";
      },
      acc = {},
      tot = {},
      names = {};
    f.forEach(function (x) {
      var pk = perKey(x.d, by);
      if (per.indexOf(pk) < 0) return;
      var g = gk(x),
        a = ((acc[g] = acc[g] || {})[pk] = (acc[g] || {})[pk] || { n: 0, d: 0, s: {} });
      names[x.k] = x.name;
      if (b.num === "prods") a.s[x.k] = 1;
      else a.n += MEAS[b.num][1](x);
      if (b.den) a.d += b.den === "prods" ? 0 : MEAS[b.den][1](x);
      if (b.den === "prods") (a.s2 = a.s2 || {}), (a.s2[x.k] = 1);
      tot[g] = (tot[g] || 0) + (b.num === "prods" ? 0 : MEAS[b.num][1](x)) + (b.num === "prods" ? 1 : 0);
    });
    var gs = Object.keys(acc).sort(function (a, c) {
      return tot[c] - tot[a];
    });
    if (b.split === "prod") gs = gs.slice(0, 6);
    if (b.split === "line")
      gs = TRACKED.filter(function (l) {
        return acc[l];
      });
    var ser = gs.map(function (g) {
      return {
        name: b.split === "prod" ? g + " " + (names[g] || "").slice(0, 22) : g === "all" ? b.name || "Value" : g,
        vals: per.map(function (pk) {
          var a = (acc[g] || {})[pk];
          if (!has[pk]) return null;
          var N = a ? (b.num === "prods" ? Object.keys(a.s).length : a.n) : 0;
          if (!b.den) return N;
          var Dn = a ? (b.den === "prods" ? Object.keys(a.s2 || {}).length : a.d) : 0;
          return Dn > 0 ? (N / Dn) * (b.pct ? 100 : 1) : null;
        })
      };
    });
    return { per: per, ser: ser, by: by, cur: perKey(opDay(), by) };
  }
  function fmtV(v, b) {
    if (v == null) return "&ndash;";
    if (b.fmt) return b.fmt(v);
    if (b.pct) return v.toFixed(1) + "%";
    return Math.abs(v) >= 100 ? fmt(rnd(v)) : v.toFixed(Math.abs(v) >= 10 ? 1 : 2);
  }
  function xChart(R, b) {
    var W = 1000,
      H = 190,
      L = 58,
      B = 30,
      T = 14,
      Rr = 10,
      n = R.per.length;
    if (!n) return '<div class="sub">No data in this range.</div>';
    var all = [];
    R.ser.forEach(function (s) {
      s.vals.forEach(function (v) {
        if (v != null) all.push(v);
      });
    });
    var mx = Math.max.apply(null, all.concat([b.pct ? 10 : 1]));
    var top = niceTop(mx),
      bw = (W - L - Rr) / n,
      Y = function (v) {
        return H - B - ((H - B - T) * v) / top;
      },
      X = function (i) {
        return L + i * bw + bw / 2;
      },
      s = "",
      long = R.per.length && R.by === "w" && R.per[0].slice(0, 4) !== R.per[n - 1].slice(0, 4);
    for (var g = 0; g <= 4; g++) {
      var y = Y((top * g) / 4);
      s +=
        '<line x1="' +
        L +
        '" x2="' +
        (W - Rr) +
        '" y1="' +
        y +
        '" y2="' +
        y +
        '" stroke="#dde3ec"/><text x="' +
        (L - 6) +
        '" y="' +
        (y + 4) +
        '" font-size="11" text-anchor="end" fill="#55627a">' +
        fmtV((top * g) / 4, b).replace("&ndash;", "") +
        "</text>";
    }
    R.per.forEach(function (p, i) {
      if (n <= 16 || i % Math.ceil(n / 12) === 0)
        s +=
          '<text x="' +
          X(i).toFixed(1) +
          '" y="' +
          (H - 9) +
          '" font-size="10" text-anchor="middle" fill="#55627a">' +
          perLab(p, R.by, long) +
          "</text>";
    });
    var single = R.ser.length === 1 && b.chart !== "line";
    R.ser.forEach(function (se, si) {
      var c = SCOL[si % SCOL.length],
        pts = [];
      se.vals.forEach(function (v, i) {
        if (v == null) {
          if (pts.length > 1) s += '<polyline fill="none" stroke="' + c + '" stroke-width="2.2" points="' + pts.join(" ") + '"/>';
          pts = [];
          return;
        }
        var part = R.per[i] >= R.cur;
        if (single)
          s +=
            '<rect x="' +
            (X(i) - Math.min(bw * 0.76, 26) / 2).toFixed(1) +
            '" y="' +
            Y(v).toFixed(1) +
            '" width="' +
            Math.min(bw * 0.76, 26).toFixed(1) +
            '" height="' +
            Math.max(0, H - B - Y(v)).toFixed(1) +
            '" rx="3" fill="' +
            c +
            '" opacity="' +
            (part ? 0.3 : 0.75) +
            '"><title>' +
            perLab(R.per[i], R.by, true) +
            ": " +
            fmtV(v, b) +
            (part ? " (not finished)" : "") +
            "</title></rect>";
        else pts.push(X(i).toFixed(1) + "," + Y(v).toFixed(1));
      });
      if (!single && pts.length > 1)
        s +=
          '<polyline fill="none" stroke="' + c + '" stroke-width="2.2" stroke-linejoin="round" points="' + pts.join(" ") + '"/>';
      if (single) {
        var ma = [];
        se.vals.forEach(function (v, i) {
          if (v == null || R.per[i] >= R.cur) return;
          var a = [];
          for (var k = i; k >= 0 && a.length < 4; k--) if (se.vals[k] != null) a.push(se.vals[k]);
          ma.push(
            X(i).toFixed(1) +
              "," +
              Y(
                a.reduce(function (t, q) {
                  return t + q;
                }, 0) / a.length
              ).toFixed(1)
          );
        });
        if (ma.length > 1)
          s +=
            '<polyline fill="none" stroke="#e0a100" stroke-width="2.5" stroke-linejoin="round" points="' + ma.join(" ") + '"/>';
      }
    });
    var leg =
      R.ser.length > 1
        ? '<div class="leg" style="margin:6px 4px 0">' +
          R.ser
            .map(function (se, si) {
              return (
                '<span class="u-panel"><i style="display:inline-block;width:10px;height:10px;border-radius:2px;background:' +
                SCOL[si % SCOL.length] +
                ';margin-right:6px"></i>' +
                esc(se.name) +
                "</span>"
              );
            })
            .join("") +
          "</div>"
        : "";
    return (
      '<div class="tw"><svg viewBox="0 0 ' +
      W +
      " " +
      H +
      '" style="width:100%;min-width:540px;height:auto">' +
      s +
      "</svg></div>" +
      leg
    );
  }
  function trendLine(vals, unit, isPct) {
    // least-squares slope over the finished periods with data
    var pts = [];
    vals.forEach(function (v, i) {
      if (v != null) pts.push([i, v]);
    });
    if (pts.length < 4) return "Not enough weeks yet to call a trend.";
    var n = pts.length,
      mx = 0,
      my = 0;
    pts.forEach(function (p) {
      mx += p[0];
      my += p[1];
    });
    mx /= n;
    my /= n;
    var sxy = 0,
      sxx = 0;
    pts.forEach(function (p) {
      sxy += (p[0] - mx) * (p[1] - my);
      sxx += (p[0] - mx) * (p[0] - mx);
    });
    var sl = sxx > 0 ? sxy / sxx : 0,
      per13 = sl * 13,
      rel = my !== 0 ? per13 / Math.abs(my) : 0,
      word = isPct
        ? Math.abs(per13) < 2
          ? "flat"
          : per13 > 0
            ? "rising"
            : "falling"
        : Math.abs(rel) < 0.05
          ? "flat"
          : rel > 0
            ? "rising"
            : "falling";
    return (
      "<b>" +
      word.charAt(0).toUpperCase() +
      word.slice(1) +
      "</b> over " +
      n +
      " weeks: " +
      (isPct
        ? (per13 >= 0 ? "+" : "") + per13.toFixed(1) + " pts every 13 weeks"
        : (per13 >= 0 ? "+" : "") +
          fmt(rnd(per13)) +
          " " +
          unit +
          " a week every 13 weeks (" +
          (rel >= 0 ? "+" : "") +
          (rel * 100).toFixed(0) +
          "% of the average)") +
      ". Straight-line fit through every finished week."
    );
  }
  function dmOpenProd(k) {
    DM.pk = k;
    var D = demandData();
    modal(
      '<div class="u-rowsb"><h3>Product detail</h3><button class="btn" data-close="1">Close</button></div>' +
        dmDetail(D)
    );
  }
  function dmReport(L) {
    DM.line = L;
    var D = demandData(),
      lab = L === "ALL" ? "All lines" : L;
    if (!D.weeks.length) return '<div class="card note-card">No schedule history for ' + lab + " in this range.</div>";
    var sm = function (x) {
        return dmSum(D, x);
      },
      ratio = function (a) {
        var r = 0,
          c = 0;
        a.forEach(function (x) {
          var s = sm(x);
          r += s.runs;
          c += s.co;
        });
        return r > 0 ? (100 * c) / r : null;
      },
      tr = D.tot,
      cr = ratio(D.rec),
      cp = ratio(D.pri),
      runsW = D.cwin.reduce(function (s, x) {
        return s + sm(x).runs;
      }, 0),
      casesW = D.cwin.reduce(function (s, x) {
        return s + sm(x).cases;
      }, 0),
      nP = D.prod.filter(function (P) {
        return P.cases > 0;
      }).length;
    var h =
      '<div class="kps rep">' +
      dmKp(
        "CASES A WEEK",
        fmt(rnd(tr.ra)),
        "last 4 finished weeks" +
          (D.rec.length < 4 ? " (" + D.rec.length + " have a saved schedule)" : "") +
          " &middot; " +
          (tr.pct == null
            ? "no earlier weeks to compare"
            : (tr.pct >= 0 ? "&#9650; +" : "&#9660; ") + (tr.pct * 100).toFixed(0) + "% vs the 4 before")
      ) +
      dmKp(
        "CHANGEOVERS",
        cr == null ? "&ndash;" : cr.toFixed(0) + "%",
        "of runs, last 4 weeks" +
          (cp != null && cr != null ? " &middot; " + (cr - cp >= 0 ? "+" : "") + (cr - cp).toFixed(1) + " pts" : "")
      ) +
      dmKp("PRODUCTS RUN", fmt(nP), "in the " + D.cwin.length + " finished weeks shown") +
      dmKp("AVERAGE RUN", runsW ? fmt(rnd(casesW / runsW)) : "&ndash;", "cases per run, " + fmt(runsW) + " runs") +
      "</div>";
    // demand trend
    var dv = D.weeks.map(function (x) {
      return x < D.curMon && D.wk[x] > 0 ? D.wk[x] : null;
    });
    h +=
      '<div class="card rc"><div class="rh"><b>Demand trend</b><span class="sub">cases scheduled per week, ' +
      lab +
      "</span></div>" +
      dmBars(
        D,
        D.weeks,
        function (x) {
          return D.wk[x] || 0;
        },
        { note: trendLine(dv, "cases") + " Gold = 4-week average; faded bar = this week (not finished)." }
      ) +
      "</div>";
    // changeovers
    var cv = D.weeks.map(function (x) {
      var s = sm(x);
      return x < D.curMon && s.runs ? (100 * s.co) / s.runs : null;
    });
    h +=
      '<div class="card rc"><div class="rh"><b>Changeovers</b><span class="sub">% of runs that followed a different product on the same line-day</span></div>' +
      dmBars(
        D,
        D.weeks,
        function (x) {
          var s = sm(x);
          return s.runs ? (100 * s.co) / s.runs : 0;
        },
        {
          fy: function (v) {
            return v.toFixed(0) + "%";
          },
          col: "#d9892f",
          ma: ratio,
          tip: function (x, v) {
            var s = sm(x);
            return v.toFixed(1) + "% (" + s.co + " changeovers in " + s.runs + " runs)";
          },
          note: trendLine(cv, "", true) + " Lower is better."
        }
      ) +
      "</div>";
    // top / bottom
    var rk = DM.rk || "cases",
      val = function (P) {
        return rk === "runs"
          ? D.cwin.reduce(function (s, x) {
              return s + (P.rn[x] || 0);
            }, 0)
          : rk === "hrs"
            ? D.cwin.reduce(function (s, x) {
                return s + (P.hr[x] || 0);
              }, 0)
            : P.cases;
      },
      ps = D.prod
        .map(function (P) {
          return {
            P: P,
            v: val(P),
            r: D.cwin.reduce(function (s, x) {
              return s + (P.rn[x] || 0);
            }, 0)
          };
        })
        .filter(function (x) {
          return x.v > 0;
        })
        .sort(function (a, c) {
          return c.v - a.v;
        }),
      mx = ps.length ? ps[0].v : 1,
      unit = rk === "runs" ? "runs" : rk === "hrs" ? "h" : "cases";
    function list(a, t) {
      return (
        '<div class="card rc tb"><div class="rh"><b>' +
        t +
        "</b></div>" +
        (a.length
          ? a
              .map(function (x, i) {
                return (
                  '<div class="tbr" data-dmp="' +
                  esc(x.P.k) +
                  '"><span class="tbn">' +
                  (i + 1) +
                  '</span><span class="tbp"><b>' +
                  esc(x.P.k) +
                  "</b> " +
                  esc(x.P.name.slice(0, 34)) +
                  '<span class="cbar thin"><i style="width:' +
                  Math.max(2, (100 * x.v) / mx).toFixed(0) +
                  '%;background:var(--accent)"></i></span></span><span class="tbv"><b>' +
                  (rk === "hrs" ? x.v.toFixed(1) : fmt(rnd(x.v))) +
                  "</b> <small>" +
                  unit +
                  "</small><small>" +
                  x.r +
                  " run" +
                  (x.r === 1 ? "" : "s") +
                  (rk !== "runs" && x.r ? " &middot; avg " + fmt(rnd(x.P.cases / x.r)) : "") +
                  "</small></span></div>"
                );
              })
              .join("")
          : '<div class="sub u-p10">No products.</div>') +
        "</div>"
      );
    }
    h +=
      '<div class="rh2"><b>Products we run the most and the least</b><span class="sub">rank by</span>' +
      [
        ["cases", "Cases"],
        ["runs", "Runs"],
        ["hrs", "Hours"]
      ]
        .map(function (o) {
          return '<button class="pill' + (rk === o[0] ? " on" : "") + '" data-dmrk="' + o[0] + '">' + o[1] + "</button>";
        })
        .join("") +
      "</div>";
    h +=
      '<div class="tbw">' +
      list(ps.slice(0, 10), "Top 10") +
      list(ps.slice(Math.max(Math.min(10, ps.length), ps.length - 10)).reverse(), "Bottom 10") +
      "</div>";
    // products each week
    var pr = D.prod
        .filter(function (P) {
          return D.weeks.some(function (x) {
            return P.w[x];
          });
        })
        .sort(function (a, c) {
          return c.tot - a.tot;
        }),
      show = DM.gall ? pr : pr.slice(0, 15),
      ws = D.weeks;
    h +=
      '<div class="card rc"><div class="rh"><b>Products run each week</b><span class="sub">cases scheduled; darker = more; ' +
      pr.length +
      ' products</span></div><div class="tw pwrap"><table class="ov pw"><tr><th class="u-tl">PRODUCT</th>' +
      ws
        .map(function (x) {
          return "<th" + (x >= D.curMon ? ' class="now"' : "") + ">" + pretty(x).slice(0, 5) + "</th>";
        })
        .join("") +
      "<th>TOTAL</th></tr>" +
      show
        .map(function (P) {
          var m = Math.max.apply(
            null,
            ws
              .map(function (x) {
                return P.w[x] || 0;
              })
              .concat([1])
          );
          return (
            '<tr><td class="pwn" data-dmp="' +
            esc(P.k) +
            '"><b>' +
            esc(P.k) +
            '</b> <span class="sub">' +
            esc(P.name.slice(0, 22)) +
            "</span></td>" +
            ws
              .map(function (x) {
                var v = P.w[x] || 0;
                return v
                  ? '<td style="background:rgba(47,111,176,' +
                      (0.08 + (0.5 * v) / m).toFixed(2) +
                      ');color:var(--ink)" title="' +
                      P.rn[x] +
                      ' run(s)">' +
                      fmt(rnd(v)) +
                      "</td>"
                  : '<td class="c-none"></td>';
              })
              .join("") +
            '<td><b class="u-in">' +
            fmt(rnd(P.tot)) +
            "</b></td></tr>"
          );
        })
        .join("") +
      "</table></div>" +
      (pr.length > 15
        ? '<button class="btn" data-dmgall="1" style="margin:8px 10px 10px">' +
          (DM.gall ? "Show top 15 only" : "Show all " + pr.length + " products") +
          "</button>"
        : "") +
      "</div>";
    h += dmSavedMetrics(D, L);
    return h;
  }
  // Demand report: "My metrics" cards plus the mix and capacity drill-downs
  function dmSavedMetrics(D, L) {
    var h = "";
    var F = null,
      ids = Object.keys(S.cm || {});
    h += '<div class="rh2"><b>My metrics</b><button class="btn" data-dmt="build">+ Build a metric</button></div>';
    if (ids.length) {
      F = dmFacts();
      h +=
        '<div class="mgrid">' +
        ids
          .map(function (id) {
            var b = S.cm[id],
              R = evalMetric(Object.assign({}, b, { range: DM.wks >= 9999 ? "all" : DM.wks }), F, L);
            return (
              '<div class="card rc"><div class="rh"><b>' +
              esc(b.name || "Metric") +
              '</b><span class="sub">' +
              esc(metricDesc(b)) +
              '</span><span style="margin-left:auto;display:flex;gap:6px"><button class="lk" data-cmedit="' +
              id +
              '">edit</button><button class="lk" data-cmdel="' +
              id +
              '">remove</button></span></div>' +
              xChart(R, b) +
              "</div>"
            );
          })
          .join("") +
        "</div>";
    } else
      h +=
        '<div class="card note-card">Build your own chart from any of the schedule data (cases, runs, hours, changeovers, made, capacity) and it will show here for every line.</div>';
    h +=
      '<details class="hu u-mt12"><summary>More analysis: product mix &amp; steadiness</summary>' +
      dmMix(D) +
      "</details>";
    h += '<details class="hu"><summary>More analysis: capacity hours</summary>' + dmCap(D) + "</details>";
    return h;
  }
  function metricDesc(b) {
    return (
      (MEAS[b.num] || [""])[0] +
      (b.den ? " / " + MEAS[b.den][0] : "") +
      (b.pct ? " x 100" : "") +
      " \u00b7 by " +
      { w: "week", m: "month", q: "quarter" }[b.by || "w"] +
      (b.split && b.split !== "none" ? " \u00b7 split by " + b.split : "") +
      (b.line && b.line !== "tab" ? " \u00b7 " + b.line : "") +
      (b.prod ? ' \u00b7 "' + b.prod + '"' : "")
    );
  }
  function dmBuild() {
    var b = (DM.b = DM.b || {
        name: "Changeover %",
        num: "co",
        den: "runs",
        pct: 1,
        by: "w",
        split: "none",
        line: "tab",
        prod: "",
        range: "all",
        chart: "bar"
      }),
      L = DM.bl || "ALL",
      opt = function (o, v) {
        return o
          .map(function (x) {
            return '<option value="' + x[0] + '"' + (String(v) === String(x[0]) ? " selected" : "") + ">" + x[1] + "</option>";
          })
          .join("");
      },
      ms = Object.keys(MEAS).map(function (k) {
        return [k, MEAS[k][0]];
      });
    var h =
      '<div class="card rc bld"><div class="rh"><b>Build a metric</b><span class="sub">pick what to count, optionally divide by something else, and how to group it</span></div><div class="bf">' +
      '<label>START FROM<select data-bpre="1"><option value="">Choose a ready-made metric...</option>' +
      PRESETS.map(function (p, i) {
        return '<option value="' + i + '">' + p[0] + "</option>";
      }).join("") +
      "</select></label>" +
      '<label>NAME<input data-k="bname" data-b="name" value="' +
      esc(b.name || "") +
      '"></label>' +
      '<label>COUNT<select data-b="num">' +
      opt(ms, b.num) +
      "</select></label>" +
      '<label>DIVIDED BY<select data-b="den">' +
      opt([["", "(nothing)"]].concat(ms), b.den || "") +
      "</select></label>" +
      '<label class="ck"><input type="checkbox" data-b="pct"' +
      (b.pct ? " checked" : "") +
      "> show as %</label>" +
      '<label>GROUP BY<select data-b="by">' +
      opt(
        [
          ["w", "Week"],
          ["m", "Month"],
          ["q", "Quarter"]
        ],
        b.by
      ) +
      "</select></label>" +
      '<label>SPLIT BY<select data-b="split">' +
      opt(
        [
          ["none", "Nothing (one total)"],
          ["line", "Line"],
          ["prod", "Product (top 6)"]
        ],
        b.split
      ) +
      "</select></label>" +
      '<label>LINE<select data-b="line">' +
      opt(
        [
          ["tab", "Follow the line tab"],
          ["ALL", "All lines"]
        ].concat(
          TRACKED.map(function (l) {
            return [l, l];
          })
        ),
        b.line
      ) +
      "</select></label>" +
      '<label>PRODUCT CONTAINS<input data-k="bprod" data-b="prod" placeholder="item or name (optional)" value="' +
      esc(b.prod || "") +
      '"></label>' +
      '<label>RANGE<select data-b="range">' +
      opt(
        [
          ["all", "All time"],
          ["52", "Last 52 weeks"],
          ["26", "Last 26 weeks"],
          ["13", "Last 13 weeks"]
        ],
        b.range
      ) +
      "</select></label>" +
      '<label>CHART<select data-b="chart">' +
      opt(
        [
          ["bar", "Bars"],
          ["line", "Line"]
        ],
        b.chart
      ) +
      "</select></label>" +
      (b.line === "tab"
        ? '<label>PREVIEW FOR<select data-bl="1">' +
          opt(
            [["ALL", "All lines"]].concat(
              TRACKED.map(function (l) {
                return [l, l];
              })
            ),
            L
          ) +
          "</select></label>"
        : "") +
      "</div></div>";
    var R = evalMetric(b, dmFacts(), L);
    h +=
      '<div class="card rc"><div class="rh"><b>' +
      esc(b.name || "Preview") +
      '</b><span class="sub">' +
      esc(metricDesc(b)) +
      "</span></div>" +
      xChart(R, b);
    if (R.ser.length === 1)
      h +=
        '<div class="sub u-p410">' +
        trendLine(
          R.ser[0].vals.map(function (v, i) {
            return R.per[i] < R.cur ? v : null;
          }),
          b.pct ? "" : "",
          !!b.pct
        )
          .replace(" weeks", b.by === "w" ? " weeks" : " periods")
          .replace("every 13 weeks", b.by === "w" ? "every 13 weeks" : "every 13 " + (b.by === "m" ? "months" : "quarters")) +
        "</div>";
    h +=
      '<div style="display:flex;gap:8px;flex-wrap:wrap;padding:10px"><button class="btn pri" data-cmsave="1">' +
      (b.id ? "Save changes" : "Save to my metrics") +
      '</button><button class="btn" data-csv="1">Download CSV</button>' +
      (b.id ? '<button class="btn" data-cmnew="1">Start a new one</button>' : "") +
      "</div>";
    h +=
      '<details class="hu" style="margin:0 10px 10px"><summary>Numbers</summary><div class="tw"><table class="ov"><tr><th>PERIOD</th>' +
      R.ser
        .map(function (se) {
          return "<th>" + esc(se.name) + "</th>";
        })
        .join("") +
      "</tr>" +
      R.per
        .slice()
        .reverse()
        .map(function (p) {
          var i = R.per.indexOf(p);
          return (
            '<tr><td class="ln u-fs12">' +
            perLab(p, R.by, true) +
            (p >= R.cur ? ' <span class="sub">(partial)</span>' : "") +
            "</td>" +
            R.ser
              .map(function (se) {
                return "<td>" + fmtV(se.vals[i], b) + "</td>";
              })
              .join("") +
            "</tr>"
          );
        })
        .join("") +
      "</table></div></details></div>";
    h +=
      '<details class="hint"><summary>How this is calculated</summary>' +
      '<div class="hb">What each building block means: Runs = scheduled runs. ' +
      'Changeovers = every run after the first of a line\'s day. Line-days run = days a line had at least one run. ' +
      'Run hours = total hours (or cases / standard rate). ' +
      'Scheduled hours = first run start to last run end each line-day, so changeovers and breaks count. ' +
      'Capacity hours = the CAPACITY setting x line-days run. Cases made comes from the CASES MFG. ' +
      'column of the workbooks, so it exists for past weeks only. ' +
      '"Cases scheduled on runs that have a made count" is the fair denominator for attainment. ' +
      'Saved metrics are shared with your other devices.</div></details>';
    return h;
  }
  function buildDemand() {
    var v = DM.view || "ALL";
    var h =
      '<div class="rtop"><div><h2>Demand report</h2><div class="sub">Cases the weekly schedules call for, Monday to Sunday. Planned volume, not shipped orders. The current week is not finished and is left out of averages and trends.</div></div><div class="rtools"><select id="dmWks">' +
      [
        [9999, "All time"],
        [52, "Last 52 weeks"],
        [26, "Last 26 weeks"],
        [13, "Last 13 weeks"]
      ]
        .map(function (o) {
          return '<option value="' + o[0] + '"' + (DM.wks === o[0] ? " selected" : "") + ">" + o[1] + "</option>";
        })
        .join("") +
      '</select><button class="btn" data-print="1">Print / PDF</button></div></div>';
    h +=
      '<div class="seg rtabs">' +
      [["ALL", "All lines"]]
        .concat(
          TRACKED.map(function (l) {
            return [l, l];
          })
        )
        .map(function (x) {
          return '<button class="' + (v === x[0] ? "on" : "") + '" data-dmt="' + x[0] + '">' + x[1] + "</button>";
        })
        .join("") +
      '<button class="' +
      (v === "build" ? "on" : "") +
      '" data-dmt="build">+ Build a metric</button></div>';
    if (v === "build") return h + dmBuild();
    if (!allDates().length) return h + '<div class="card note-card">No schedule history loaded yet.</div>';
    return h + dmReport(v);
  }

  // ---------- Schedule page: every line, workbook style, counts typed right in the schedule
  var SX = {},
    SLF = null;
  function sxHours(l, d, res, ri, t) {
    var rr = res.runs[ri],
      rows =
        '<div class="shrow"><label>This product started at <input type="time" step="60" data-shl="' +
        l +
        '" data-shri="' +
        ri +
        '" value="' +
        hhmm(rr.s) +
        '"></label><span class="sub">planned ' +
        clock(rr.ps != null ? rr.ps : rr.s) +
        ". Changing it puts " +
        l +
        "'s products back in start-time order: the ones after it follow with their changeovers, and a gap it leaves is closed.</span>" +
        (rr.ps != null && Math.round(rr.ps) !== Math.round(rr.s)
          ? ' <button class="lk" data-shreset="' + l + "|" + ri + '">back to planned time</button>'
          : "") +
        "</div>";
    for (var h = 0; h < NH; h++) {
      var q = null;
      res.hours[h].prods.forEach(function (x) {
        if (x.ri === ri) q = x;
      });
      if (!q) continue;
      if (!(q.sch >= 0.5 || q.act != null || res.hours[h].hs <= nowRel(d) + 60)) continue; // future hours that only carry owed cases are left out
      var k = akey(d, l, h, ri),
        manual = k in S.acts,
        nk = d + "|" + l + "|" + h,
        cur = (function () {
          var n = nowRel(d);
          return n >= res.hours[h].hs && n < res.hours[h].he;
        })();
      rows +=
        '<div class="sh' +
        (cur ? " cur" : "") +
        '"><div class="hh">' +
        hr(res.hours[h].hs) +
        "-" +
        hr(res.hours[h].he) +
        (cur ? ' <span class="nowp" style="display:inline-block">NOW</span>' : "") +
        "</div>" +
        '<div class="sn"><small>PLANNED</small>' +
        (q.sch >= 0.5 ? fmt(rnd(q.sch)) : "&ndash;") +
        '</div><div class="sn"><small>OWED</small>' +
        (q.back >= 0.5 ? fmt(rnd(q.back)) : "&ndash;") +
        '</div><div class="sn"><small>EXPECTED</small><b>' +
        fmt(rnd(q.exp)) +
        "</b></div>" +
        '<div class="sn"><small>L2L</small>' +
        (k in AUTO
          ? '<span class="l2lref">' +
            fmt(rnd(AUTO[k])) +
            "</span>" +
            (manual && Math.round(AUTO[k]) === Math.round(S.acts[k])
              ? ""
              : ' <button class="lk" data-usel2l="' + k + '">use</button>')
          : "&ndash;") +
        "</div>" +
        '<div class="si"><input class="act' +
        (manual ? "" : " auto") +
        '" inputmode="decimal" placeholder="actual" data-k="' +
        k +
        '" data-act="' +
        k +
        '" value="' +
        (q.act == null ? "" : rnd(q.act)) +
        '"></div>' +
        '<div class="sno"><input class="note" placeholder="Note (downtime, jam...)" data-note="' +
        nk +
        '" value="' +
        esc(S.notes[nk] || "") +
        '">' +
        (function () {
          var lv = lossOf(d, l, h);
          return (
            '<button class="btn sm lrb" data-loss="' +
            l +
            "|" +
            h +
            "|" +
            d +
            '">' +
            (lv
              ? '<i class="ld" style="background:' + LCOL[lv.c] + '"></i>' + esc(LOSSN[lv.c]) + " " + lv.m + " min"
              : "+ Loss reason") +
            "</button>"
          );
        })() +
        "</div></div>";
    }
    return rows
      ? '<div class="shw"><div class="sub" style="padding:4px 2px 6px">Hour by hour for this product. Typing an hour replaces the run total above for that product.</div>' +
          rows +
          "</div>"
      : '<div class="shw sub">This product has no scheduled hours.</div>';
  }
  function buildSchedule(date) {
    var h =
      "<h2>Schedule &middot; " + pretty(date) + ' <span class="sub u-fw4">' + dayname(date) + "</span></h2>";
    h +=
      '<div class="sub u-mb8">Each column is a line. L2L fills the Made numbers automatically. If L2L is wrong, type the total in the Made box: it replaces L2L for that product until you clear it. Tick Done when the run is finished. Tap a row\'s arrow for its hour-by-hour detail and notes.</div>';
    var t = thr(),
      now = nowRel(date),
      idx = Math.min(NH - 1, Math.floor((now - DAY0) / 60) - 1),
      pills = "",
      blocks = "",
      any = false;
    var out = { blocks: "", pills: "", any: false };
    TRACKED.forEach(function (l) {
      schedLine(l, date, t, now, idx, out);
    });
    (blocks = out.blocks), (pills = out.pills), (any = out.any);
    if (!any) return h + '<div class="card note-card">No schedule for ' + pretty(date) + ".</div>";
    var nc = (blocks.match(/class="card sl"/g) || []).length;
    h += timelineHtml(date, now);
    h +=
      '<div class="jump"><span class="lab">LINES</span>' +
      pills +
      '</div><div class="cols" style="--n:' +
      nc +
      '">' +
      blocks +
      "</div>";
    h +=
      '<div class="sub u-my8">"Due now" runs to the current minute while counts are coming in for this hour; if nothing has been counted yet this hour, it stops at the start of the hour. ' +
      'A run total you type is spread over the hours that product was scheduled, so every view agrees with it. ' +
      'L2L counts are used automatically wherever nothing was typed. A run ticked Done owes nothing.</div>';
    h +=
      '<div style="display:flex;gap:8px;flex-wrap:wrap"><button class="btn" data-mcclear="day">Clear manual counts, all lines this day</button><button class="btn" data-mcclear="all">Clear ALL manual counts</button></div>';
    return h;
  }
  // ---------- Timeline: every line on one time grid; drag a product (or use the arrow keys) to move it
  var TL_SNAP = 5, // minutes a drag snaps to
    TL_PXH = 72; // width of one hour on the grid, in pixels
  function timelineHtml(date, now) {
    var L = [],
      lo = Infinity,
      hi = -Infinity;
    TRACKED.forEach(function (l) {
      var rs = runsSorted(l, date);
      if (!rs.length) return;
      L.push({ l: l, rs: rs });
      rs.forEach(function (r) {
        lo = Math.min(lo, r.s);
        hi = Math.max(hi, pend(r));
      });
    });
    if (!L.length) return "";
    var today = date === opDay();
    if (today) {
      lo = Math.min(lo, now);
      hi = Math.max(hi, now);
    }
    lo = Math.floor(lo / 60) * 60;
    hi = Math.ceil(hi / 60) * 60 + 60;
    var span = hi - lo,
      W = (span / 60) * TL_PXH,
      pc = function (m) {
        return ((100 * (m - lo)) / span).toFixed(3) + "%";
      },
      ticks = "";
    for (var m = lo; m <= hi; m += 60)
      ticks += '<span class="sgk" style="left:' + pc(m) + '">' + (m < hi ? clock(m).replace(":00", "") : "") + "</span>";
    var rows = L.map(function (x) {
      var bl = x.rs
        .map(function (r, ri) {
          var e = pend(r),
            dn = (S.dones[date + "|" + x.l + "|" + ri] != null),
            mv = r.ps != null && Math.round(r.ps) !== Math.round(r.s),
            run = today && r.s <= now && now < e && !dn,
            nm = String(r.name || "").replace(/^SIGNATURE CAFE\s+/i, ""),
            lab = x.l + " " + k6(r.item) + " " + clock(r.s) + " to " + clock(e) + (mv ? ", moved from " + clock(r.ps) : "") + (dn ? ", done" : "");
          return (
            '<div class="sgb' + (dn ? " dn" : "") + (mv ? " mv" : "") + (run ? " run" : "") + '" role="button" tabindex="0" data-k="tl|' + x.l + "|" + r.oi +
            '" data-tll="' + x.l + '" data-tlri="' + ri + '" data-s="' + r.s + '" style="left:' + pc(r.s) + ";width:calc(" + pc(lo + (e - r.s)) + ' - 2px)" title="' +
            esc(lab) + '. Drag to move; tap for detail." aria-label="' + esc(lab) + '. Arrow keys move it 5 minutes, Shift plus arrow 15, Enter opens detail."><b>' +
            k6(r.item) + '</b> <span class="sgt">' + clock(r.s) + "</span><i>" + esc(nm) + "</i></div>"
          );
        })
        .join("");
      return '<div class="sgr"><div class="sgl">' + x.l + '</div><div class="sgtr" data-lo="' + lo + '" data-span="' + span + '">' + bl + "</div></div>";
    }).join("");
    return (
      '<h3 class="gh">Timeline <span class="sub u-fw4">drag a product to a new time; the products after it follow and the order updates &middot; tap one for its detail</span></h3>' +
      '<div class="card sgw"><div class="sgin" style="width:calc(' + Math.round(W) + 'px + 64px)"><div class="sgr sgh"><div class="sgl"></div><div class="sgtr">' + ticks + "</div></div>" +
      rows +
      (today ? '<div class="sgn" style="left:calc(64px + (100% - 64px) * ' + ((now - lo) / span).toFixed(4) + ')" aria-hidden="true"></div>' : "") +
      '</div><div class="sgg sub"><span class="sgb sw"></span>planned <span class="sgb sw mv"></span>moved <span class="sgb sw run"></span>running now <span class="sgb sw dn"></span>done' +
      (today ? ' <span class="sgnk"></span>now' : "") + "</div></div>"
    );
  }
  var TLD = null;
  function tlEnd(cancel) {
    var d = TLD;
    TLD = null;
    if (!d) return;
    document.body.classList.remove("sgdrag");
    if (cancel || !d.moved) {
      d.b.style.transform = "";
      d.b.classList.remove("drag");
      if (!cancel) tlOpen(d.l, d.ri);
      return;
    }
    tlMove(d.l, d.ri, d.ns);
  }
  function tlMove(l, ri, ns) {
    setShift(curDate(), l, ri, ns);
    applyAll();
    render();
  }
  function tlOpen(l, ri) {
    SX[curDate() + "|" + l + "|" + ri] = true;
    render();
    var el = document.getElementById("run-" + l + "-" + ri);
    if (el) {
      el.classList.add("flash");
      el.scrollIntoView({ behavior: RM ? "auto" : "smooth", block: "center" });
    }
  }
  document.addEventListener("pointerdown", function (e) {
    var b = e.target.closest && e.target.closest(".sgtr .sgb");
    if (!b || e.button > 0) return;
    var tr = b.parentNode;
    TLD = { b: b, l: b.dataset.tll, ri: +b.dataset.tlri, x0: e.clientX, s0: +b.dataset.s, ns: +b.dataset.s, ppm: tr.getBoundingClientRect().width / +tr.dataset.span, moved: false };
    try {
      b.setPointerCapture(e.pointerId);
    } catch (x) {}
  });
  document.addEventListener("pointermove", function (e) {
    if (!TLD) return;
    var dx = e.clientX - TLD.x0;
    if (!TLD.moved && Math.abs(dx) < 5) return;
    if (!TLD.moved) {
      TLD.moved = true;
      TLD.b.classList.add("drag");
      document.body.classList.add("sgdrag");
    }
    e.preventDefault();
    TLD.ns = Math.round((TLD.s0 + dx / TLD.ppm) / TL_SNAP) * TL_SNAP;
    TLD.b.style.transform = "translateX(" + ((TLD.ns - TLD.s0) * TLD.ppm).toFixed(1) + "px)";
    var tt = TLD.b.querySelector(".sgt");
    if (tt) tt.textContent = clock(TLD.ns);
  });
  document.addEventListener("pointerup", function () {
    tlEnd(false);
  });
  document.addEventListener("pointercancel", function () {
    tlEnd(true);
  });
  document.addEventListener("keydown", function (e) {
    var b = e.target.closest && e.target.closest(".sgtr .sgb");
    if (!b) return;
    var l = b.dataset.tll,
      ri = +b.dataset.tlri;
    if (e.key === "Enter" || e.key === " ") {
      e.preventDefault();
      tlOpen(l, ri);
    } else if (e.key === "ArrowLeft" || e.key === "ArrowRight") {
      e.preventDefault();
      tlMove(l, ri, +b.dataset.s + (e.key === "ArrowLeft" ? -1 : 1) * (e.shiftKey ? 15 : TL_SNAP));
    }
  });
  // Schedule page: one line's column (its runs, counts, Done ticks, hour detail) and its chip in the jump bar
  function schedLine(l, date, t, now, idx, out) {
      var all = allRunsOf(l, date);
      if (!all.length) return;
      out.any = true;
      var runs = runsSorted(l, date);
      if (!runs.length) {
        out.blocks +=
          '<section class="card sl" id="ln-' +
          l +
          '"><div class="slh"><b class="sln">' +
          l +
          '</b><span class="sub">no run times in this schedule</span></div>' +
          untimedLine(l, date, all) +
          "</section>";
        out.pills += '<button class="chip" data-sline="' + l + '"><b>' + l + "</b><span>no times</span></button>";
        return;
      }
      var ls = lineStatus(l, date, t),
        col = COL[ls.cls],
        res = engine(l, date),
        last = res.hours[NH - 1];
      var cutS = dayCut(res, date),
        dueOf = function (ri) {
          return dueAt(res, ri, cutS);
        },
        gm = res.runs.map(function (r, ri) {
          return runMin(r, dueOf(ri) - last.A[ri]);
        }),
        sm = applyBrk(gm, brkCredit(res.runs[0].s, Math.min(now, Math.max.apply(null, res.runs.map(pend)))));
      var T = { need: 0, due: 0, made: 0, min: 0 },
        nman = 0,
        rows = "",
        runmap = S.running[date + "|" + l] || {};
      res.runs.forEach(function (r, ri) {
        var hasM = mrKey(date, l, ri) in S.mrun,
          l2l = 0,
          hasL = false,
          hasA = false;
        for (var hh = 0; hh < NH; hh++) {
          var k = akey(date, l, hh, ri);
          if (k in AUTO) {
            l2l += AUTO[k];
            hasL = true;
          }
          if (k in S.acts) hasA = true;
        }
        var made = last.A[ri],
          due = dueOf(ri),
          diff = made - due,
          dh = doneOf(date, l, ri),
          started = due > 0.5 || made > 0.5,
          pc = Math.min(100, (100 * made) / Math.max(1, r.need)),
          open = SX[date + "|" + l + "|" + ri],
          cur = now >= r.s && now < pend(r) && now >= DAY0 && now < DAY0 + NH * 60,
          c = prodColor(r.item);
        T.need += r.need;
        T.due += due;
        T.made += made;
        if (hasM) nman++;
        var st =
          dh != null
            ? '<span class="res y">COMPLETED</span>' +
              (r.need - made >= 0.5 ? '<div class="short">short ' + fmt(rnd(r.need - made)) + "</div>" : "")
            : !started
              ? '<span class="sub">not started</span>'
              : Math.abs(diff) < 0.5
                ? "<b>on pace</b>"
                : (diff > 0
                    ? '<b style="color:var(--okfg)">' + fmt(rnd(diff)) + " ahead</b>"
                    : '<b class="u-bad">' + fmt(rnd(-diff)) + " behind</b>") +
                  '<div class="sub">' +
                  fmtMin(diff > 0 ? runMin(r, diff) : sm[ri]) +
                  " of run time " +
                  (diff > 0 ? "ahead" : "behind") +
                  "</div>";
        rows +=
          '<div class="sr' +
          (cur ? " cur" : "") +
          (dh != null ? " fin" : "") +
          (hasM ? " ov-on" : "") +
          '" id="run-' +
          l +
          "-" +
          ri +
          '">' +
          '<div class="stm">' +
          clock(r.s) +
          " &ndash; " +
          clock(pend(r)) +
          "<small>" +
          (runHrs(r) ? runHrs(r).toFixed(1) + " h" : "") +
          (r.ps != null && Math.abs(r.ps - r.s) > 0.01
            ? ' &middot; <span class="shifted">planned ' +
              clock(r.ps) +
              " (" +
              (r.s > r.ps ? "+" : "-") +
              fmtMin(r.s - r.ps) +
              ")</span>"
            : "") +
          "</small></div>" +
          '<div class="sp"><span class="sw" style="background:' +
          c[1] +
          '"></span><b>' +
          esc(String(r.item).slice(-6)) +
          "</b> " +
          esc((r.name || "").slice(0, 46)) +
          (cur ? ' <span class="tg">on now</span>' : "") +
          (runmap[ri] != null ? ' <span class="tg">running</span>' : "") +
          '<div class="cbar thin"><i style="width:' +
          pc.toFixed(0) +
          "%;background:" +
          (dh != null ? "#4caf78" : "var(--accent)") +
          '"></i></div></div>' +
          (function () {
            var rt = rateOf(l, r.item);
            if (!rt || rt.rate == null) return "";
            var d = r.std && rt.cph ? (r.std - rt.cph) / rt.cph : null;
            return (
              '<div class="spd">Target speed <b>' +
              fmt(rt.rate) +
              " units/min</b>" +
              (rt.cph ? " (" + fmt(rnd(rt.cph)) + " cases/h)" : "") +
              (d != null && Math.abs(d) >= 0.05
                ? ' <span class="shifted">schedule uses ' + fmt(rnd(r.std)) + " cases/h</span>"
                : "") +
              "</div>"
            );
          })() +
          '<div class="sn"><small>RUN CASES</small>' +
          fmt(rnd(r.need)) +
          '</div><div class="sn"><small>DUE NOW</small>' +
          fmt(rnd(due)) +
          "</div>" +
          '<div class="si"><small>MADE (TYPE)</small><input class="mcin" inputmode="decimal" placeholder="' +
          (made > 0.5 ? fmt(rnd(made)) : "cases made") +
          '" data-mcl="' +
          l +
          '" data-mcrun="' +
          ri +
          '" data-k="mc|' +
          l +
          "|" +
          ri +
          '" value="' +
          (hasM ? rnd(S.mrun[mrKey(date, l, ri)]) : "") +
          '">' +
          (hasM
            ? '<div class="src man">manual &middot; ' + Math.round(pc) + "% of run</div>"
            : hasA
              ? '<div class="src man">typed by hour &middot; ' + Math.round(pc) + "% of run</div>"
              : hasL
                ? '<div class="src auto">from L2L &middot; ' + Math.round(pc) + "% of run &middot; type to override</div>"
                : '<div class="src">no count yet</div>') +
          (function () {
            var sk = mrKey(date, l, ri),
              sv = (S.spd || {})[sk],
              rt = rateOf(l, r.item);
            return (
              '<label class="spdin">Speed ran <input inputmode="decimal" data-spdin="' + sk + '" data-k="sp|' + sk + '" value="' + (sv != null ? sv : "") + '" placeholder="' + (rt && rt.rate ? fmt(rt.rate) : "") + '" aria-label="' + l + " " + k6(r.item) + ' speed ran, units per minute"> units/min</label>'
            );
          })() +
          "</div>" +
          '<div class="sa">' +
          st +
          "</div>" +
          '<label class="sd"><input type="checkbox" data-mcl="' +
          l +
          '" data-mcdone="' +
          ri +
          '"' +
          (dh != null ? " checked" : "") +
          "> Done</label>" +
          '<button class="sx' +
          (open ? " on" : "") +
          '" data-sx="' +
          date +
          "|" +
          l +
          "|" +
          ri +
          '" title="Hour by hour" aria-label="Hour by hour">&#9662;</button></div>' +
          (open ? sxHours(l, date, res, ri, t) : "");
      });
      var td = T.made - T.due,
        tmn = lineDev(res, cutS, now > DAY0 + NH * 60 + 120),
        bn = "";
      out.pills +=
        '<button class="chip" data-sline="' +
        l +
        '" style="background:' +
        col[0] +
        ";border-color:" +
        col[1] +
        '"><b>' +
        l +
        '</b><span style="color:' +
        col[1] +
        '">' +
        (ls.cls === "none"
          ? "no counts"
          : ls.cls === "ahead"
            ? "ahead"
            : ls.cls === "on"
              ? "on target"
              : "behind" + (tmn >= 1 ? " " + fmtMin(tmn) : "")) +
        "</span></button>";
      out.blocks +=
        '<section class="card sl" id="ln-' +
        l +
        '"><div class="slh"><b class="sln">' +
        l +
        '</b><span class="pl" style="background:' +
        col[0] +
        ";color:" +
        col[1] +
        '">' +
        esc(ls.head) +
        '</span><span class="sub">' +
        esc(ls.mt) +
        '</span><span class="slr">made <b>' +
        fmt(rnd(T.made)) +
        "</b> of <b>" +
        fmt(rnd(T.due)) +
        "</b> due now &middot; " +
        fmt(rnd(T.need)) +
        " for the day" +
        (nman ? " &middot; " + nman + " manual" : "") +
        "</span>" +
        (function () {
          var lx = laborDay(date, l);
          if (!lx) return "";
          return (
            '<div class="lbchip ' +
            (lx.crews > 1 ? "lb2" : lx.ot > 0.01 ? "lbo" : "lbr") +
            '" data-lbd="' +
            date +
            "|" +
            l +
            '">Labor <b>$' +
            fmt(rnd(lx.cost)) +
            "</b> &middot; " +
            lx.crew +
            " ppl &middot; " +
            lx.paid.toFixed(1) +
            " paid h" +
            (lx.crews > 1 ? " &middot; 2 shifts" : lx.ot > 0.01 ? " &middot; OT " + lx.ot.toFixed(1) + " h" : "") +
            "</div>"
          );
        })() +
        '<div class="shl"><label>Line started <input type="time" step="60" data-shall="1" data-shl="' +
        l +
        '" data-shri="0" value="' +
        hhmm(res.runs[0].s) +
        '"></label>' +
        (S.off[date + "|" + l]
          ? '<span class="tg">schedule shifted</span><button class="lk" data-shreset="' + l + '|all">back to plan</button>'
          : '<span class="sub">planned ' + clock(res.runs[0].s) + "</span>") +
        (function () {
          var fu = firstUnits(l, date);
          return fu
            ? '<span class="sut st-' + startClass(fu).replace(" ", "") + '" title="First ' + fu.src + " units in the " + clock(fu.ps) + "-" + clock(fu.pe) + " pitch (" + fmt(rnd(fu.units)) + " units); estimated from the " + fu.how + "; compared with the start " + clock(fu.sched) + (fu.plan0 !== fu.sched ? ", moved from " + clock(fu.plan0) : "") + '">' + fu.src + " first units " + startText(fu, true) + (fu.plan0 !== fu.sched ? " vs moved start " + clock(fu.sched) : "") + "</span>"
            : "";
        })() +
        "</div></div>" +
        rows +
        '<div class="slf"><span class="sub">Behind schedule on the clock, changeovers included: ' +
        (Math.abs(tmn) < 0.5 ? "0 min" : fmtMin(tmn) + (tmn > 0 ? "" : " ahead")) +
        (tmn > 0 ? bn : "") +
        "</span>" +
        (nman ? '<button class="btn" data-mcl="' + l + '" data-mcclear="line">Clear manual counts</button>' : "") +
        "</div></section>";
  }
  // ---------- Line speeds: target run rates from Run_Rates.xlsx, with notes on suggested changes and on why a line is not at speed
  var RATES = null,
    SP = { line: "ALL", q: "" };
  function parseRates(wb) {
    var norm = function (v) {
        return String(v == null ? "" : v)
          .trim()
          .toUpperCase();
      },
      rows = [],
      by = {};
    function sheetRows(n) {
      return XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, defval: null });
    }
    function hdrMap(r) {
      var m = {};
      (r || []).forEach(function (v, i) {
        m[norm(v)] = i;
      });
      return m;
    }
    var main = null,
      pr = null;
    wb.SheetNames.forEach(function (n) {
      var a = sheetRows(n);
      for (var i = 0; i < Math.min(5, a.length); i++) {
        var m = hdrMap(a[i]);
        if ("IDEAL RUN RATE" in m && "ITEM #" in m && !main) main = { a: a, h: i, m: m };
        if ("CASES/HOUR" in m && "ITEM #" in m && !pr) pr = { a: a, h: i, m: m };
      }
    });
    if (!main && !pr) throw new Error('No sheet with "Item #" and "Ideal Run Rate" or "Cases/Hour" headers was found.');
    var num = function (v) {
      var x = parseFloat(v);
      return isNaN(x) ? null : x;
    };
    if (pr)
      pr.a.slice(pr.h + 1).forEach(function (r) {
        var it = k6(r[pr.m["ITEM #"]]);
        if (!it) return;
        String(r[pr.m["LINE"]] || "")
          .split(/[\/,&]+/)
          .map(function (s) {
            return s.trim().toUpperCase();
          })
          .filter(Boolean)
          .forEach(function (l) {
            by[l + "|" + it] = {
              uph: num(r[pr.m["UNITS/HOUR"]]),
              cph: num(r[pr.m["CASES/HOUR"]]),
              rate: num(r[pr.m["RUN RATE"]])
            };
          });
      });
    var seen = {};
    var src = main || pr;
    src.a.slice(src.h + 1).forEach(function (r) {
      var m = src.m,
        it = k6(r[m["ITEM #"]]);
      if (!it) return;
      var lines = String(r[m["LINE"]] || "")
        .split(/[\/,&]+/)
        .map(function (s) {
          return s.trim().toUpperCase();
        })
        .filter(Boolean);
      lines.forEach(function (l) {
        var key = l + "|" + it;
        if (seen[key]) return;
        seen[key] = 1;
        var p =
          by[key] ||
          Object.keys(by)
            .filter(function (k) {
              return k.split("|")[1] === it;
            })
            .map(function (k) {
              return by[k];
            })[0] ||
          {};
        var rate = num(r[m["IDEAL RUN RATE"]]);
        if (rate == null) rate = p.rate != null ? p.rate : num(r[m["RUN RATE"]]);
        var sch = num(r[m["SCHEDULING %"]]),
          uph = p.uph != null ? p.uph : rate != null ? rate * 60 * (sch || 1) : null,
          cph = p.cph != null ? p.cph : null;
        rows.push({
          k: it,
          item: String(r[m["ITEM #"]]).trim(),
          name: String(r[m["PRODUCT DESCRIPTION"]] || "").trim(),
          line: l,
          rate: rate,
          cyc: num(r[m["IDEAL CYCLE TIME"]]),
          sch: sch,
          oee: num(r[m["OEE"]]),
          lbsh: num(r[m["LBS. PER HOUR"]]),
          uph: uph,
          cph: cph,
          upc: uph && cph ? Math.round((uph / cph) * 100) / 100 : null,
          people: num(r[m["NUMBER OF PEOPLE"]])
        });
      });
    });
    return { updated: new Date().toISOString().slice(0, 10), rows: rows };
  }
  function rateBase() {
    return (S.rates && S.rates.rows && S.rates.rows.length ? S.rates : RATES || { rows: [] }).rows;
  }
  // Target rows with your Units per case applied: cases/hour = units/hour / units per case, so changing units per case moves every
  // cases-based target (Line speeds, catch-up rate, OEE performance, schedule speed vs target, pounds per case).
  var RRC = { b: null, dv: -1, v: null, u: null };
  function rateRows() {
    var base = rateBase();
    if (RRC.b === base && RRC.dv === DV) return RRC.v;
    var u = {},
      v = base.map(function (r) {
        if (r.k && r.upc > 0 && u[r.k] == null) u[r.k] = r.upc;
        var x = S.upc[r.k];
        if (x > 0 && r.uph > 0 && Math.abs(x - (r.upc || 0)) > 1e-9) {
          var o = Object.assign({}, r);
          o.upc0 = r.upc;
          o.upc = x;
          o.cph = r.uph / x;
          return o;
        }
        return r;
      });
    RRC = { b: base, dv: DV, v: v, u: u };
    return v;
  }
  function rateUpc(k) {
    rateRows();
    return (RRC.u || {})[k] || null;
  }
  function rateOf(line, item) {
    var k = k6(item);
    if (!k) return null;
    var rs = rateRows(),
      hit = null;
    rs.forEach(function (r) {
      if (r.k === k && r.line === line) hit = r;
    });
    if (!hit)
      rs.forEach(function (r) {
        if (!hit && r.k === k) hit = r;
      });
    return hit;
  }
  function spHist() {
    // scheduler standard (latest schedule) and achieved cases per scheduled run hour (workbook CASES MFG., last 13 weeks)
    var o = {},
      from = addDays(opDay(), -91);
    allDates()
      .slice()
      .sort()
      .forEach(function (d) {
        TRACKED.forEach(function (l) {
          allRunsOf(l, d).forEach(function (r) {
            var k = k6(r.item);
            if (!k) return;
            var key = l + "|" + k,
              x = (o[key] = o[key] || { std: null, stdD: "", made: 0, hrs: 0, runs: 0 });
            if (r.std > 0) {
              x.std = r.std;
              x.stdD = d;
            }
            if (d >= from && r.made > 0 && runHrs(r) > 0) {
              x.made += r.made;
              x.hrs += runHrs(r);
              x.runs++;
            }
          });
        });
      });
    return o;
  }
  // speeds the supervisors noted on runs (Schedule > Speed ran), last 13 weeks, per line|product
  function spNoted() {
    var o = {},
      from = addDays(opDay(), -91);
    Object.keys(S.spd || {}).forEach(function (key) {
      var p = key.split("|"),
        d = p[0];
      if (d < from) return;
      var r = runsSorted(p[1], d)[+p[2]];
      if (!r) return;
      var k = p[1] + "|" + k6(r.item),
        x = (o[k] = o[k] || { sum: 0, n: 0, last: "" });
      x.sum += S.spd[key];
      x.n++;
      if (d > x.last) x.last = d;
    });
    return o;
  }
  function buildSpeeds() {
    var rs = rateRows(),
      L = SP.line,
      q = SP.q.trim().toLowerCase(),
      H = spHist(),
      NS = spNoted(),
      src = S.rates && S.rates.rows ? S.rates : RATES;
    var h =
      '<div class="rtop"><div><h2>Line speeds</h2><div class="sub">Target speeds from the run rates file' +
      (src && src.updated ? " (loaded " + pretty(src.updated) + ")" : "") +
      ". Ideal run rate = units per minute at full speed. Target cases/hour = ideal rate x 60 x scheduling % / units per case.</div></div>" +
      '<div class="rtools"><button class="btn" id="bRates">Load run rates file...</button><input type="file" id="rfile" accept=".xlsx,.xls,.xlsb" style="display:none"></div></div>';
    if (!rs.length)
      return (
        h +
        '<div class="card note-card">No run rates yet. Tap <b>Load run rates file</b> and choose Run_Rates.xlsx (it is shared to every device).</div>'
      );
    var lines = TRACKED.filter(function (l) {
      return rs.some(function (r) {
        return r.line === l;
      });
    });
    h +=
      '<div class="seg rtabs">' +
      [["ALL", "All lines"]]
        .concat(
          lines.map(function (l) {
            return [l, l];
          })
        )
        .map(function (x) {
          return '<button class="' + (L === x[0] ? "on" : "") + '" data-spl="' + x[0] + '">' + x[1] + "</button>";
        })
        .join("") +
      "</div>";
    h +=
      '<div class="card tools"><label>FIND</label><input data-k="spq" value="' +
      esc(SP.q) +
      '" placeholder="item or product"><label class="ck2"><input type="checkbox" id="spNotes"' +
      (SP.notes ? " checked" : "") +
      '> only with notes</label><label class="ck2"><input type="checkbox" id="spDiff"' +
      (SP.diff ? " checked" : "") +
      "> only where the schedule uses a different speed</label></div>";
    var list = rs.filter(function (r) {
      return (L === "ALL" || r.line === L) && (!q || (r.k + " " + r.item + " " + r.name).toLowerCase().indexOf(q) >= 0);
    });
    var info = function (r) {
      var x = H[r.line + "|" + r.k] || {},
        nt = (S.rnote || {})[r.line + "|" + r.k] || {};
      return { x: x, nt: nt, dif: x.std && r.cph ? (x.std - r.cph) / r.cph : null, ach: x.hrs > 0 ? x.made / x.hrs : null };
    };
    if (SP.notes)
      list = list.filter(function (r) {
        var n = info(r).nt;
        return n.sug || n.why;
      });
    if (SP.diff)
      list = list.filter(function (r) {
        var d = info(r).dif;
        return d != null && Math.abs(d) >= 0.05;
      });
    var nd = 0,
      nn = 0;
    rs.filter(function (r) {
      return L === "ALL" || r.line === L;
    }).forEach(function (r) {
      var i = info(r);
      if (i.dif != null && Math.abs(i.dif) >= 0.05) nd++;
      if (i.nt.sug || i.nt.why) nn++;
    });
    h +=
      '<div class="kps rep">' +
      dmKp(
        "PRODUCTS",
        fmt(
          rs.filter(function (r) {
            return L === "ALL" || r.line === L;
          }).length
        ),
        "with a target speed" + (L === "ALL" ? "" : " on " + L)
      ) +
      dmKp("SCHEDULE USES A DIFFERENT SPEED", fmt(nd), "standard/hr in the workbook is 5%+ off the target") +
      dmKp("PRODUCTS WITH NOTES", fmt(nn), "suggested changes or reasons") +
      "</div>";
    list.sort(function (a, b) {
      return TRACKED.indexOf(a.line) - TRACKED.indexOf(b.line) || (b.rate || 0) - (a.rate || 0) || a.name.localeCompare(b.name);
    });
    h += list
      .map(function (r) {
        var i = info(r),
          x = i.x,
          nt = i.nt,
          key = r.line + "|" + r.k,
          pc = i.ach != null && r.cph ? (100 * i.ach) / r.cph : null;
        return (
          '<div class="card spr"><div class="spp"><span class="pl c-mut">' +
          r.line +
          "</span> <b>" +
          esc(r.k) +
          "</b> " +
          esc(r.name) +
          (r.people ? '<div class="sub">' + r.people + " people</div>" : "") +
          "</div>" +
          '<div class="spn"><small>TARGET SPEED</small><b>' +
          (r.rate != null ? fmt(r.rate) + " units/min" : "&ndash;") +
          '</b><div class="sub">' +
          (r.cph ? fmt(rnd(r.cph)) + " cases/h" : "") +
          (r.sch ? " at " + Math.round(r.sch * 100) + "%" : "") +
          (r.cyc ? " &middot; " + r.cyc.toFixed(2) + " s/unit" : "") +
          (r.upc ? " &middot; " + fmt(r.upc) + " units/case" + (r.upc0 ? " (yours; file says " + fmt(r.upc0) + ")" : "") : "") +
          "</div></div>" +
          '<div class="spn"><small>SCHEDULE USES</small><b>' +
          (x.std ? fmt(rnd(x.std)) + " cases/h" : "&ndash;") +
          '</b><div class="sub">' +
          (i.dif == null
            ? x.std
              ? ""
              : "not in a saved schedule"
            : Math.abs(i.dif) < 0.05
              ? "matches the target"
              : '<span class="' +
                (i.dif > 0 ? "shifted" : "short") +
                '">' +
                (i.dif > 0 ? "+" : "") +
                Math.round(i.dif * 100) +
                "% vs target</span>") +
          "</div></div>" +
          '<div class="spn"><small>ACHIEVED, LAST 13 WEEKS</small><b>' +
          (i.ach != null ? fmt(rnd(i.ach)) + " cases/h" : "&ndash;") +
          '</b><div class="sub">' +
          (i.ach != null
            ? (pc != null ? Math.round(pc) + "% of target &middot; " : "") + x.runs + " run" + (x.runs === 1 ? "" : "s")
            : "no made counts") +
          "</div></div>" +
          (function () {
            var ns = NS[key];
            if (!ns) return '<div class="spn"><small>NOTED BY SUPERVISORS</small><b>&ndash;</b><div class="sub">no speeds noted yet</div></div>';
            var av = ns.sum / ns.n;
            return (
              '<div class="spn"><small>NOTED BY SUPERVISORS</small><b>' + fmt(Math.round(av)) + " units/min</b>" +
              '<div class="sub">' + (r.rate ? '<span class="' + (av < 0.95 * r.rate ? "short" : "") + '">' + Math.round((100 * av) / r.rate) + "% of target</span> &middot; " : "") +
              ns.n + " run" + (ns.n === 1 ? "" : "s") + ", last " + pretty(ns.last).slice(0, 5) + "</div></div>"
            );
          })() +
          '<div class="spt"><label>SUGGESTED SPEED CHANGE<textarea rows="2" data-rn="' +
          key +
          '|sug" placeholder="e.g. raise to 150 units/min after new filler head">' +
          esc(nt.sug || "") +
          "</textarea></label>" +
          '<label>WHY WE ARE NOT RUNNING AT THIS SPEED<textarea rows="2" data-rn="' +
          key +
          '|why" placeholder="e.g. capper jams above 120 units/min">' +
          esc(nt.why || "") +
          "</textarea></label>" +
          (nt.at
            ? '<div class="sub">last edited ' +
              new Date(nt.at).toLocaleString("en-US", { month: "numeric", day: "numeric", hour: "numeric", minute: "2-digit" }) +
              "</div>"
            : "") +
          "</div></div>"
        );
      })
      .join("");
    if (!list.length) h += '<div class="card note-card">No products match.</div>';
    h +=
      '<details class="hint"><summary>How this is calculated</summary>' +
      '<div class="hb">Achieved = cases made (CASES MFG. ' +
      'in the weekly workbooks) / scheduled run hours of the same runs, last 13 weeks. ' +
      'Schedule uses = STANDARD/HR in the most recent saved schedule for that product on that line. ' +
      'Notes are shared with every device.</div></details>';
    return h;
  }
  // ---------- Labor: standard headcount per line (product-dependent), cost per line-day with overtime and shift splits
  var LB = { wk: null };
  function labSet() {
    var s = S.labs || {};
    return {
      rate: s.rate > 0 ? s.rate : 30,
      otm: s.otm > 0 ? s.otm : 1.5,
      ot: s.ot > 0 ? s.ot : 8,
      split: s.split > 0 ? s.split : 16,
      lunch: s.lunch >= 0 && s.lunch !== "" && s.lunch != null ? +s.lunch : 0.5
    };
  }
  function hcLineStd(l) {
    var h = (S.hc || {}).std || {};
    if (h[l] > 0) return +h[l];
    var c = {};
    rateRows().forEach(function (r) {
      if (r.line === l && r.people > 0) c[r.people] = (c[r.people] || 0) + 1;
    });
    var best = 0,
      bn = 0;
    Object.keys(c).forEach(function (p) {
      if (c[p] > bn || (c[p] === bn && +p > best)) {
        best = +p;
        bn = c[p];
      }
    });
    return best;
  } // the most common headcount on that line in the run rates file
  function hcProd(l, item) {
    var k = k6(item),
      o = ((S.hc || {}).prod || {})[l + "|" + k];
    if (o > 0) return +o;
    var r = rateOf(l, item);
    return r && r.people > 0 ? r.people : null;
  }
  function laborDay(d, l) {
    var all = allRunsOf(l, d);
    if (!all.length) return null;
    var runs = runsSorted(l, d),
      L = labSet(),
      adj = (S.lab || {})[d + "|" + l] || {},
      runH = 0,
      need = 0,
      crew = 0,
      why = "",
      lbs = 0,
      lbsEst = 0;
    all.forEach(function (r) {
      runH += runHrs(r);
      need += r.need || 0;
      if (r.lbs > 0) lbs += r.lbs;
      else {
        var rr = rateOf(l, r.item);
        if (rr && rr.lbsh > 0 && rr.cph > 0 && r.need > 0) {
          lbs += (r.need * rr.lbsh) / rr.cph;
          lbsEst++;
        }
      }
      var p = hcProd(l, r.item);
      if (p && p > crew) {
        crew = p;
        why = k6(r.item);
      }
    });
    var std = hcLineStd(l);
    if (!crew) {
      crew = std;
      why = "line standard";
    }
    var span = runs.length
      ? (Math.max.apply(null, runs.map(pend)) -
          Math.min.apply(
            null,
            runs.map(function (r) {
              return r.s;
            })
          )) /
        60
      : runH;
    var lunches = Math.floor(runH / 4 + 1e-9),
      paid = Math.max(0, span - lunches * L.lunch);
    if (adj.hrs > 0) paid = +adj.hrs;
    if (adj.crew > 0) crew = +adj.crew;
    var crews = adj.crews > 0 ? +adj.crews : paid > L.split + 1e-9 ? 2 : 1,
      per = paid / crews,
      reg = Math.min(L.ot, per),
      ot = Math.max(0, per - L.ot);
    var regC = crews * crew * reg * L.rate,
      otC = crews * crew * ot * L.rate * L.otm;
    return {
      d: d,
      l: l,
      span: span,
      lunches: lunches,
      paid: paid,
      crews: crews,
      crew: crew,
      why: why,
      std: std,
      per: per,
      reg: reg * crews,
      ot: ot * crews,
      cost: regC + otC,
      otCost: otC,
      need: need,
      lbs: lbs,
      lbsEst: lbsEst,
      runH: runH,
      adj: adj,
      note: adj.note || ""
    };
  }
  function labCell(x) {
    if (!x) return '<td class="c-none"></td>';
    var cls = x.crews > 1 ? "lb2" : x.ot > 0.01 ? "lbo" : "lbr",
      ad = x.adj && (x.adj.crew || x.adj.hrs || x.adj.crews || x.adj.note);
    return (
      '<td class="lbc ' +
      cls +
      '" data-lbd="' +
      x.d +
      "|" +
      x.l +
      '"><b>$' +
      fmt(rnd(x.cost)) +
      "</b><span>" +
      x.paid.toFixed(1) +
      " h &middot; " +
      x.crew +
      " ppl" +
      (x.crews > 1 ? " &middot; 2 shifts" : "") +
      "</span>" +
      (x.ot > 0.01 ? '<span class="lbot">OT ' + x.ot.toFixed(1) + " h</span>" : "") +
      (x.lbs > 0
        ? '<span class="lblb">' + fmt(rnd(x.lbs)) + ' lb</span><span class="lbpl">$' + (x.cost / x.lbs).toFixed(3) + "/lb</span>"
        : "") +
      (ad ? '<i class="lbadj" title="adjusted">&#9998;</i>' : "") +
      "</td>"
    );
  }
  function buildLabor() {
    var L = labSet(),
      wk = LB.wk || mondayOf(curDate() || opDay()),
      days = [0, 1, 2, 3, 4, 5, 6].map(function (i) {
        return addDays(wk, i);
      });
    LB.wk = wk;
    var h =
      '<div class="rtop"><div><h2>Labor &amp; headcount</h2><div class="sub">Cost per line-day = people x paid hours x rate, with overtime past ' +
      L.ot +
      " h at " +
      L.otm +
      "x. Over " +
      L.split +
      " h the day is split evenly between two shifts. Paid hours = first run start to last run end, minus a " +
      Math.round(L.lunch * 60) +
      "-min unpaid lunch for every 4 h of run time. Cost per pound = that labor cost / pounds scheduled (TOTAL LBS. SCHEDULED in the workbook; if a run has none, cases x the pounds per case from the run rates file). Tap a day to adjust it.</div></div>" +
      '<div class="rtools"><button class="btn ico" data-lbw="-7" title="Earlier week">&#8249;</button><b class="u-nw">Week of ' +
      pretty(wk) +
      '</b><button class="btn ico" data-lbw="7" title="Later week">&#8250;</button></div></div>';
    h +=
      '<details class="hu lbsd"' +
      (LB.set ? " open" : "") +
      ' id="lbSet"><summary>Settings: $' +
      L.rate +
      "/h &middot; overtime after " +
      L.ot +
      " h at " +
      L.otm +
      "x &middot; two shifts over " +
      L.split +
      " h &middot; lunch " +
      L.lunch +
      ' h</summary><div class="card tools lbset"><label>$ PER PERSON-HOUR<input type="number" step="0.5" data-lbs="rate" value="' +
      L.rate +
      '"></label><label>OVERTIME AFTER (H)<input type="number" step="0.5" data-lbs="ot" value="' +
      L.ot +
      '"></label><label>OVERTIME RATE (x)<input type="number" step="0.1" data-lbs="otm" value="' +
      L.otm +
      '"></label><label>TWO SHIFTS OVER (H)<input type="number" step="0.5" data-lbs="split" value="' +
      L.split +
      '"></label><label>UNPAID LUNCH (H)<input type="number" step="0.25" data-lbs="lunch" value="' +
      L.lunch +
      '"></label></div></details>';
    var T = { cost: 0, ot: 0, otC: 0, hrs: 0, need: 0, two: 0, otd: 0, lbs: 0, est: 0 },
      rows = "",
      colT = days.map(function () {
        return 0;
      }),
      colL = days.map(function () {
        return 0;
      });
    TRACKED.forEach(function (l) {
      var xs = days.map(function (d) {
        return laborDay(d, l);
      });
      if (!xs.some(Boolean)) return;
      var lt = 0;
      xs.forEach(function (x, i) {
        if (!x) return;
        lt += x.cost;
        colT[i] += x.cost;
        colL[i] += x.lbs;
        T.lbs += x.lbs;
        T.est += x.lbsEst;
        T.cost += x.cost;
        T.ot += x.ot;
        T.otC += x.otCost;
        T.hrs += x.paid * x.crew;
        T.need += x.need;
        if (x.crews > 1) T.two++;
        else if (x.ot > 0.01) T.otd++;
      });
      var llb = xs.reduce(function (s, x) {
        return s + (x ? x.lbs : 0);
      }, 0);
      rows +=
        '<tr><td class="ln u-tl"><b>' +
        l +
        '</b><div class="sub">std ' +
        (hcLineStd(l) || "?") +
        " ppl</div></td>" +
        xs.map(labCell).join("") +
        '<td class="lbt"><b class="u-db">$' +
        fmt(rnd(lt)) +
        "</b>" +
        (llb > 0
          ? '<span class="lblb">' + fmt(rnd(llb)) + ' lb</span><span class="lbpl">$' + (lt / llb).toFixed(3) + "/lb</span>"
          : "") +
        "</td></tr>";
    });
    h +=
      '<div class="kps rep">' +
      dmKp("LABOR COST THIS WEEK", "$" + fmt(rnd(T.cost)), fmt(rnd(T.hrs)) + " person-hours") +
      dmKp(
        "OVERTIME",
        "$" + fmt(rnd(T.otC)),
        T.ot.toFixed(1) + " crew-hours past " + L.ot + " h &middot; " + T.otd + " line-day" + (T.otd === 1 ? "" : "s")
      ) +
      dmKp("TWO-SHIFT DAYS", fmt(T.two), "line-days over " + L.split + " h") +
      dmKp("LABOR PER CASE", T.need > 0 ? "$" + (T.cost / T.need).toFixed(2) : "&ndash;", fmt(rnd(T.need)) + " cases scheduled") +
      dmKp(
        "LABOR PER POUND",
        T.lbs > 0 ? "$" + (T.cost / T.lbs).toFixed(3) : "&ndash;",
        fmt(rnd(T.lbs)) + " lb scheduled" + (T.est ? " (" + T.est + " run" + (T.est === 1 ? "" : "s") + " estimated)" : "")
      ) +
      "</div>";
    if (!rows) h += '<div class="card note-card">No schedule for the week of ' + pretty(wk) + ".</div>";
    else
      h +=
        '<div class="card tw"><table class="ov lbt2"><tr><th>LINE</th>' +
        days
          .map(function (d) {
            return "<th>" + dayname(d) + " " + pretty(d).slice(0, 5) + "</th>";
          })
          .join("") +
        "<th>WEEK</th></tr>" +
        rows +
        '<tr><td class="ln u-tl">TOTAL</td>' +
        colT
          .map(function (c, i) {
            return (
              '<td><b class="u-db">' +
              (c ? "$" + fmt(rnd(c)) : "") +
              "</b>" +
              (c && colL[i] > 0
                ? '<span class="lblb">' +
                  fmt(rnd(colL[i])) +
                  ' lb</span><span class="lbpl">$' +
                  (c / colL[i]).toFixed(3) +
                  "/lb</span>"
                : "") +
              "</td>"
            );
          })
          .join("") +
        '<td class="lbt"><b class="u-db">$' +
        fmt(rnd(T.cost)) +
        "</b>" +
        (T.lbs > 0
          ? '<span class="lblb">' +
            fmt(rnd(T.lbs)) +
            ' lb</span><span class="lbpl">$' +
            (T.cost / T.lbs).toFixed(3) +
            "/lb</span>"
          : "") +
        "</td></tr></table></div>" +
        '<div class="leg" style="margin:8px 2px"><span class="lbr">Regular (8 h or less)</span><span class="lbo">Overtime (over ' +
        L.ot +
        ' h)</span><span class="lb2">Two shifts (over ' +
        L.split +
        ' h)</span><span class="u-panel">&#9998; adjusted by hand</span></div>';
    h += labStdSection(L);
    return h;
  }
  // Labor: headcount standards by line and product (editable)
  function labStdSection(L) {
    var h = "";
    h +=
      '<details class="hu" style="margin-top:12px"' +
      (LB.std ? " open" : "") +
      ' id="lbStd"><summary>Headcount standards by line and product</summary>' +
      '<div class="sub" style="margin:4px 0 8px">The line standard is used when a product has no headcount. ' +
      'A day is staffed for the largest headcount among that day\'s products (people stay for the whole day). ' +
      'Defaults come from the run rates file; type to change them for everyone.</div>';
    TRACKED.forEach(function (l) {
      var prods = rateRows().filter(function (r) {
        return r.line === l;
      });
      var sv = ((S.hc || {}).std || {})[l];
      h +=
        '<div class="card" style="padding:10px 12px;margin-bottom:8px"><div style="display:flex;align-items:center;gap:10px;flex-wrap:wrap"><b style="font-size:16px">' +
        l +
        '</b><label class="ck2">Line standard <input type="number" min="0" class="hcin" data-hcl="' +
        l +
        '" value="' +
        (sv > 0 ? sv : "") +
        '" placeholder="' +
        (hcLineStd(l) || "") +
        '"> people</label>' +
        (prods.length ? '<button class="btn" data-hcall="' + l + '">Set all ' + l + " products to this</button>" : "") +
        "</div>" +
        (prods.length
          ? '<div class="hcg">' +
            prods
              .map(function (r) {
                var o = ((S.hc || {}).prod || {})[l + "|" + r.k];
                return (
                  "<label><span><b>" +
                  esc(r.k) +
                  "</b> " +
                  esc(r.name.slice(0, 30)) +
                  '</span><input type="number" min="0" class="hcin" data-hcp="' +
                  l +
                  "|" +
                  r.k +
                  '" value="' +
                  (o > 0 ? o : "") +
                  '" placeholder="' +
                  (r.people || "") +
                  '"></label>'
                );
              })
              .join("") +
            "</div>"
          : '<div class="sub">No products for this line in the run rates file.</div>') +
        "</div>";
    });
    h += "</details>";
    return h;
  }
  function labDialog(d, l) {
    var x = laborDay(d, l);
    if (!x) return;
    var L = labSet(),
      a = x.adj || {};
    modal(
      '<div class="u-rowsb"><h3>' +
        l +
        " &middot; " +
        dayname(d) +
        " " +
        pretty(d) +
        '</h3><button class="btn" data-close="1">Close</button></div>' +
        '<div class="sub" style="margin:4px 0 10px">Schedule: ' +
        x.span.toFixed(2) +
        " h from first start to last end, " +
        x.runH.toFixed(2) +
        " h of run time, " +
        x.lunches +
        " unpaid lunch" +
        (x.lunches === 1 ? "" : "es") +
        ". Crew from " +
        (x.why === "line standard" ? "the line standard" : "product " + esc(x.why)) +
        ".</div>" +
        '<div class="bf" style="padding:0"><label>PEOPLE ON THE LINE<input type="number" min="0" data-lba="crew" value="' +
        (a.crew || "") +
        '" placeholder="' +
        (x.adj.crew ? "" : x.crew) +
        '"></label><label>PAID HOURS (WHOLE DAY)<input type="number" step="0.25" min="0" data-lba="hrs" value="' +
        (a.hrs || "") +
        '" placeholder="' +
        (a.hrs ? "" : x.paid.toFixed(2)) +
        '"></label><label>SHIFTS<select data-lba="crews"><option value="">Auto (' +
        (x.paid > L.split ? 2 : 1) +
        ')</option><option value="1"' +
        (a.crews == 1 ? " selected" : "") +
        '>1</option><option value="2"' +
        (a.crews == 2 ? " selected" : "") +
        '>2</option><option value="3"' +
        (a.crews == 3 ? " selected" : "") +
        '>3</option></select></label><label style="grid-column:1/-1">NOTE<input data-lba="note" value="' +
        esc(a.note || "") +
        '" placeholder="why it was adjusted"></label></div>' +
        '<div class="card" style="padding:10px 12px;margin-top:10px"><b>$' +
        fmt(rnd(x.cost)) +
        "</b> = " +
        x.crews +
        " shift" +
        (x.crews > 1 ? "s" : "") +
        " x " +
        x.crew +
        " people x (" +
        Math.min(L.ot, x.per).toFixed(2) +
        " h x $" +
        L.rate +
        (x.per > L.ot ? " + " + (x.per - L.ot).toFixed(2) + " h x $" + L.rate + " x " + L.otm : "") +
        ')<div class="sub">' +
        (x.need ? "$" + (x.cost / x.need).toFixed(2) + " per case scheduled" : "") +
        (x.lbs > 0
          ? " &middot; $" +
            (x.cost / x.lbs).toFixed(3) +
            " per lb (" +
            fmt(rnd(x.lbs)) +
            " lb scheduled" +
            (x.lbsEst ? ", " + x.lbsEst + " run" + (x.lbsEst === 1 ? "" : "s") + " estimated from the run rates file" : "") +
            ")"
          : "") +
        "</div></div>" +
        '<div style="display:flex;gap:8px;margin-top:10px"><button class="btn pri" data-lbsave="' +
        d +
        "|" +
        l +
        '">Save</button><button class="btn" data-lbclr="' +
        d +
        "|" +
        l +
        '">Back to the schedule</button></div>'
    );
  }
  // ---------- Trends: metrics built from every uploaded schedule (plus labor and speed standards), and a full Excel export
  var TX = { by: "w", range: "52", line: "ALL", m: "cases", split: 0 };
  var TMET = [
    [
      "Volume",
      [
        ["cases", "Cases scheduled", "n"],
        ["lbs", "Pounds scheduled", "n"],
        ["runs", "Runs", "n"],
        ["prods", "Products run", "n"],
        ["ld", "Line-days run", "n"]
      ]
    ],
    [
      "Output",
      [
        ["made", "Cases made (workbook)", "n"],
        ["att", "Attainment (made / scheduled)", "p"]
      ]
    ],
    [
      "Startups (first units from L2L)",
      [
        ["stOk", "Started on time or early (%)", "p"],
        ["stAvg", "Average start vs plan (min, + late / - early)", "n1"],
        ["stN", "Line-days with a detected start", "n"]
      ]
    ],
    [
      "Time and changeovers",
      [
        ["sch", "Scheduled hours (incl. changeovers)", "n1"],
        ["hrs", "Run hours", "n1"],
        ["coh", "Changeover hours", "n1"],
        ["util", "Utilization (scheduled h / capacity)", "p"],
        ["co", "Changeovers", "n"],
        ["cop", "Changeover %", "p"],
        ["size", "Average run size (cases)", "n"],
        ["cpco", "Cases per changeover", "n"]
      ]
    ],
    [
      "Labor (estimated)",
      [
        ["labor", "Labor cost", "$"],
        ["otc", "Overtime cost", "$"],
        ["oth", "Overtime crew-hours", "n1"],
        ["pph", "Person-hours", "n"],
        ["pcase", "Labor per case", "$2"],
        ["plb", "Labor per pound", "$3"],
        ["two", "Two-shift days", "n"]
      ]
    ],
    [
      "OEE (estimate)",
      [
        ["oee", "OEE (A x P x Q)", "p"],
        ["oeeA", "Availability (run h / scheduled h)", "p"],
        ["oeeP", "Performance (made / ideal at target speed)", "p"],
        ["oeeQ", "Quality (no reject data, 100%)", "p"],
        ["oeeD", "Line-days in OEE", "n"]
      ]
    ],
    [
      "Speed",
      [
        ["spd", "Schedule speed vs target", "p"],
        ["off", "Runs scheduled 5%+ off target", "p"]
      ]
    ]
  ];
  var TMAP = {};
  TMET.forEach(function (g) {
    g[1].forEach(function (m) {
      TMAP[m[0]] = m;
    });
  });
  function tAgg() {
    return {
      cases: 0,
      lbs: 0,
      runs: 0,
      ps: {},
      ld: 0,
      made: 0,
      madeNeed: 0,
      hrs: 0,
      sch: 0,
      cap: 0,
      oR: 0,
      oS: 0,
      oM: 0,
      oI: 0,
      oD: 0,
      co: 0,
      labor: 0,
      otc: 0,
      oth: 0,
      pph: 0,
      two: 0,
      sn: 0,
      sd: 0,
      off: 0,
      sr: 0,
      stN: 0,
      stOk: 0,
      stD: 0
    };
  }
  function tVal(a, k) {
    if (!a) return null;
    switch (k) {
      case "cases":
        return a.cases;
      case "lbs":
        return a.lbs;
      case "runs":
        return a.runs;
      case "prods":
        return Object.keys(a.ps).length;
      case "ld":
        return a.ld;
      case "stN":
        return a.stN;
      case "stOk":
        return a.stN > 0 ? (100 * a.stOk) / a.stN : null;
      case "stAvg":
        return a.stN > 0 ? a.stD / a.stN : null;
      case "made":
        return a.madeNeed > 0 ? a.made : null;
      case "att":
        return a.madeNeed > 0 ? (100 * a.made) / a.madeNeed : null;
      case "oeeA":
        return a.oS > 0 ? (100 * a.oR) / a.oS : null;
      case "oeeP":
        return a.oI > 0 ? (100 * a.oM) / a.oI : null;
      case "oeeQ":
        return a.oD ? 100 : null;
      case "oee":
        return a.oS > 0 && a.oI > 0 ? 100 * (a.oR / a.oS) * (a.oM / a.oI) : null;
      case "oeeD":
        return a.oD;
      case "hrs":
        return a.hrs;
      case "sch":
        return a.sch;
      case "coh":
        return Math.max(0, a.sch - a.hrs);
      case "util":
        return a.cap > 0 ? (100 * a.sch) / a.cap : null;
      case "co":
        return a.co;
      case "cop":
        return a.runs ? (100 * a.co) / a.runs : null;
      case "size":
        return a.runs ? a.cases / a.runs : null;
      case "cpco":
        return a.co ? a.cases / a.co : null;
      case "labor":
        return a.labor;
      case "otc":
        return a.otc;
      case "oth":
        return a.oth;
      case "pph":
        return a.pph;
      case "pcase":
        return a.cases ? a.labor / a.cases : null;
      case "plb":
        return a.lbs ? a.labor / a.lbs : null;
      case "two":
        return a.two;
      case "spd":
        return a.sd > 0 ? (100 * a.sn) / a.sd : null;
      case "off":
        return a.sr ? (100 * a.off) / a.sr : null;
    }
    return null;
  }
  function tFmt(k, v) {
    if (v == null) return "&ndash;";
    var t = TMAP[k][2];
    if (t === "p") return v.toFixed(1) + "%";
    if (t === "$") return "$" + fmt(rnd(v));
    if (t === "$2") return "$" + v.toFixed(2);
    if (t === "$3") return "$" + v.toFixed(3);
    if (t === "n1") return v >= 100 ? fmt(rnd(v)) : v.toFixed(1);
    return fmt(rnd(v));
  }
  // OEE pieces for one line-day. Only days where every run has a CASES MFG. entry, so time and output cover the same runs.
  // Availability = run hours / scheduled hours (first start to last end; changeovers and breaks are lost time).
  // Performance = cases made / ideal cases, ideal = run hours x target cases/h (Line speeds tab; the schedule's STANDARD/HR if no target).
  // Quality = 100% (no reject data).
  function oeeDay(l, d, rs) {
    rs =
      rs ||
      allRunsOf(l, d).filter(function (r) {
        return r.need > 0;
      });
    if (
      !rs.length ||
      rs.some(function (r) {
        return !(r.made > 0);
      })
    )
      return null;
    var rh = 0,
      md = 0,
      id = 0,
      fb = 0;
    rs.forEach(function (r) {
      var h = runHrs(r),
        rt = rateOf(l, r.item),
        c = rt && rt.cph > 0 ? rt.cph : r.std > 0 ? r.std : 0;
      if (!(rt && rt.cph > 0)) fb++;
      rh += h;
      md += r.made;
      id += c > 0 ? h * c : r.need;
    });
    var sh = schedH(l, d);
    if (!(sh > 0) || !(id > 0)) return null;
    return { rh: rh, sh: sh, made: md, ideal: id, fb: fb, A: rh / sh, P: md / id, Q: 1, oee: (rh / sh) * (md / id) };
  }
  function tLineDays() {
    // one record per line-day with everything the trends and the export need
    if (tLineDays.dv === DV && tLineDays.v) return tLineDays.v;
    tLineDays.dv = DV;
    var o = [];
    allDates()
      .slice()
      .sort()
      .forEach(function (d) {
        TRACKED.forEach(function (l) {
          var rs = allRunsOf(l, d).filter(function (r) {
            return r.need > 0;
          });
          if (!rs.length) return;
          var x = laborDay(d, l) || {};
          o.push({ d: d, l: l, rs: rs, lab: x });
        });
      });
    tLineDays.v = o;
    return o;
  }
  function tData(LD, by, line) {
    var acc = {},
      has = {};
    LD.forEach(function (z) {
      if (line !== "ALL" && z.l !== line) return;
      var p = perKey(z.d, by),
        a = (acc[p] = acc[p] || tAgg()),
        x = z.lab;
      has[p] = 1;
      a.ld++;
      a.cap += capH();
      a.co += z.rs.length - 1;
      a.sch += schedH(z.l, z.d);
      var fu = firstUnits(z.l, z.d);
      if (fu) {
        a.stN++;
        a.stD += fu.delta;
        if (fu.delta <= START_TOL) a.stOk++;
      }
      var oe = oeeDay(z.l, z.d, z.rs);
      if (oe) {
        a.oR += oe.rh;
        a.oS += oe.sh;
        a.oM += oe.made;
        a.oI += oe.ideal;
        a.oD++;
      }
      z.rs.forEach(function (r) {
        var k = k6(r.item) || String(r.item),
          h = runHrs(r),
          rt = rateOf(z.l, r.item);
        a.cases += r.need;
        a.runs++;
        a.ps[k] = 1;
        a.hrs += h;
        if (r.lbs > 0) a.lbs += r.lbs;
        else if (rt && rt.lbsh > 0 && rt.cph > 0) a.lbs += (r.need * rt.lbsh) / rt.cph;
        if (r.made > 0) {
          a.made += r.made;
          a.madeNeed += r.need;
        }
        if (rt && rt.cph > 0 && r.std > 0 && h > 0) {
          a.sn += (h * r.std) / rt.cph;
          a.sd += h;
          a.sr++;
          if (Math.abs(r.std / rt.cph - 1) >= 0.05) a.off++;
        }
      });
      if (x.cost != null) {
        a.labor += x.cost;
        a.otc += x.otCost;
        a.oth += x.ot;
        a.pph += x.paid * x.crew;
        if (x.crews > 1) a.two++;
      }
    });
    var ks = Object.keys(acc).sort();
    if (!ks.length) return { per: [], acc: {}, by: by, cur: perKey(opDay(), by) };
    var per = [],
      q = ks[0];
    while (q <= ks[ks.length - 1]) {
      per.push(q);
      q = perNext(q, by);
    }
    var n =
      TX.range === "all"
        ? per.length
        : Math.max(
            1,
            Math.round((+TX.range * (by === "d" ? 7 : 1)) / (by === "w" || by === "d" ? 1 : by === "m" ? 4.345 : 13.04))
          );
    return { per: per.slice(-n), acc: acc, by: by, cur: perKey(opDay(), by) };
  }
  function tCard(T, k) {
    var m = TMAP[k],
      vals = T.per.map(function (p) {
        return p < T.cur ? tVal(T.acc[p], k) : null;
      }),
      fin = vals.filter(function (v) {
        return v != null;
      }),
      last = fin.length ? fin[fin.length - 1] : null,
      prev = fin.length > 1 ? fin[fin.length - 2] : null,
      isP = m[2] === "p";
    var ch =
      last != null && prev != null
        ? isP
          ? (last - prev).toFixed(1) + " pts"
          : prev
            ? (((last - prev) / Math.abs(prev)) * 100).toFixed(0) + "%"
            : ""
        : "";
    return (
      '<button class="tcard' +
      (TX.m === k ? " on" : "") +
      '" data-txm="' +
      k +
      '"><span class="lab">' +
      esc(m[1]).toUpperCase() +
      "</span><b>" +
      tFmt(k, last) +
      '</b><span class="sub">' +
      (ch
        ? (ch.charAt(0) === "-" ? "" : "+") +
          ch +
          " vs the " +
          { d: "day", w: "week", m: "month", q: "quarter" }[T.by] +
          " before"
        : "&nbsp;") +
      "</span>" +
      (fin.length > 1 ? dmSpark(fin) : "") +
      "</button>"
    );
  }
  function buildTrends2() {
    var LD = tLineDays(),
      T = tData(LD, TX.by, TX.line),
      lab = { d: "day", w: "week", m: "month", q: "quarter" }[TX.by];
    var opt = function (o, v) {
      return o
        .map(function (x) {
          return '<option value="' + x[0] + '"' + (String(v) === String(x[0]) ? " selected" : "") + ">" + x[1] + "</option>";
        })
        .join("");
    };
    var h =
      '<div class="rtop"><div><h2>Trends</h2><div class="sub">Every metric here comes from all the weekly schedules uploaded so far (' +
      (LD.length ? pretty(LD[0].d) + " to " + pretty(LD[LD.length - 1].d) : "none yet") +
      ", " +
      fmt(LD.length) +
      " line-days), plus the run rates and labor settings. The current " +
      lab +
      " is not finished, so it is drawn faded and left out of the trend lines.</div></div>" +
      '<div class="rtools"><button class="btn pri" data-txx="1">Download everything (.xlsx)</button></div></div>';
    h +=
      '<div class="card tools"><label>LINE<select id="txLine">' +
      opt(
        [["ALL", "All lines"]].concat(
          TRACKED.map(function (l) {
            return [l, l];
          })
        ),
        TX.line
      ) +
      '</select></label><label>GROUP BY<select id="txBy">' +
      opt(
        [
          ["d", "Day"],
          ["w", "Week"],
          ["m", "Month"],
          ["q", "Quarter"]
        ],
        TX.by
      ) +
      '</select></label><label>RANGE<select id="txRange">' +
      opt(
        [
          ["all", "All time"],
          ["52", "Last 52 weeks"],
          ["26", "Last 26 weeks"],
          ["13", "Last 13 weeks"]
        ],
        TX.range
      ) +
      "</select></label></div>";
    if (!T.per.length) return h + '<div class="card note-card">No schedule history loaded yet.</div>';
    TMET.forEach(function (g) {
      h +=
        '<div class="tgrp"><div class="tgh">' +
        g[0] +
        '</div><div class="tcards">' +
        g[1]
          .map(function (m) {
            return tCard(T, m[0]);
          })
          .join("") +
        "</div></div>";
    });
    // detail of the chosen metric
    var k = TX.m,
      m = TMAP[k],
      isP = m[2] === "p",
      R;
    if (TX.split && TX.line === "ALL") {
      R = {
        per: T.per,
        by: T.by,
        cur: T.cur,
        ser: TRACKED.map(function (l) {
          var Tl = tData(LD, TX.by, l);
          return {
            name: l,
            vals: T.per.map(function (p) {
              return tVal(Tl.acc[p], k);
            })
          };
        }).filter(function (s) {
          return s.vals.some(function (v) {
            return v;
          });
        })
      };
    } else
      R = {
        per: T.per,
        by: T.by,
        cur: T.cur,
        ser: [
          {
            name: m[1],
            vals: T.per.map(function (p) {
              return tVal(T.acc[p], k);
            })
          }
        ]
      };
    var b = {
      pct: isP,
      chart: R.ser.length > 1 ? "line" : "bar",
      fmt: function (v) {
        return tFmt(k, v).replace("&ndash;", "");
      }
    };
    h +=
      '<div class="card rc" id="txDetail"><div class="rh"><b>' +
      esc(m[1]) +
      '</b><span class="sub">by ' +
      lab +
      ", " +
      (TX.line === "ALL" ? "all lines" : TX.line) +
      "</span>" +
      (TX.line === "ALL"
        ? '<label class="ck2" style="margin-left:auto"><input type="checkbox" id="txSplit"' +
          (TX.split ? " checked" : "") +
          "> one line per production line</label>"
        : "") +
      "</div>" +
      xChart(R, b);
    if (R.ser.length === 1)
      h +=
        '<div class="sub u-p410">' +
        trendLine(
          R.ser[0].vals.map(function (v, i) {
            return R.per[i] < R.cur ? v : null;
          }),
          "",
          isP
        )
          .replace(/weeks/g, lab + "s")
          .replace(/ a week every 13 /, " a " + lab + " every 13 ")
          .replace("cases a", "a") +
        "</div>";
    h +=
      '<details class="hu" style="margin:6px 10px 10px"><summary>Numbers</summary><div class="tw"><table class="ov"><tr><th>' +
      lab.toUpperCase() +
      "</th>" +
      R.ser
        .map(function (s) {
          return "<th>" + esc(s.name) + "</th>";
        })
        .join("") +
      "</tr>" +
      R.per
        .slice()
        .reverse()
        .map(function (p) {
          var i = R.per.indexOf(p);
          return (
            '<tr><td class="ln u-fs12">' +
            perLab(p, R.by, true) +
            (p >= R.cur ? ' <span class="sub">(partial)</span>' : "") +
            "</td>" +
            R.ser
              .map(function (s) {
                return "<td>" + tFmt(k, s.vals[i]) + "</td>";
              })
              .join("") +
            "</tr>"
          );
        })
        .join("") +
      "</table></div></details></div>";
    // shortest runs, clearly labelled
    h += '<details class="hu"><summary>Shortest runs by line</summary>' + tShortest(LD, T) + "</details>";
    h +=
      '<details class="hint"><summary>How this is calculated</summary>' +
      '<div class="hb">Definitions: Attainment = cases made / cases scheduled, on runs that have a CASES MFG. entry. ' +
      'Utilization = scheduled hours (first run start to last run end, changeovers included) / (capacity hours x line-days run). ' +
      'OEE = Availability x Performance x Quality, using only line-days where every run has a CASES MFG. ' +
      'entry: Availability = run hours / scheduled hours (changeovers and breaks are lost time); Performance = cases made / (run hours x target cases per hour from Line speeds, or the schedule\'s STANDARD/HR when a product has no target); Quality = 100% because rejects are not recorded. ' +
      'Changeover % = (runs - line-days) / runs. ' +
      'Labor = the Labor tab\'s estimate for each line-day (people x paid hours x rate, overtime and two-shift rules, your adjustments). ' +
      'Schedule speed vs target = the scheduler\'s STANDARD/HR / the run rates target, weighted by run hours; over 100% means the schedule asks for more than the target speed. ' +
      'Want another metric? Use Demand &rarr; Build a metric.</div></details>';
    return h;
  }
  function tShortest(LD, T) {
    var from = T.per[0] || "",
      h = '<div class="tbw" style="grid-template-columns:repeat(auto-fit,minmax(260px,1fr));margin-top:8px">';
    TRACKED.forEach(function (l) {
      var rs = [];
      LD.forEach(function (z) {
        if (z.l === l && perKey(z.d, TX.by) >= from)
          z.rs.forEach(function (r) {
            rs.push({ d: z.d, r: r });
          });
      });
      if (!rs.length) return;
      var sz = rs
          .map(function (x) {
            return x.r.need;
          })
          .sort(function (a, b) {
            return a - b;
          }),
        med = sz[Math.floor(sz.length / 2)],
        avg = {};
      rs.forEach(function (x) {
        var k = k6(x.r.item),
          q = (avg[k] = avg[k] || { n: 0, t: 0 });
        q.n++;
        q.t += x.r.need;
      });
      rs.sort(function (a, b) {
        return a.r.need - b.r.need;
      });
      h +=
        '<div class="card rc tb"><div class="rh"><b>' +
        l +
        '</b><span class="sub">typical run ' +
        fmt(rnd(med)) +
        " cases (median of " +
        fmt(rs.length) +
        " runs)</span></div>" +
        rs
          .slice(0, 10)
          .map(function (x, i) {
            var q = avg[k6(x.r.item)];
            return (
              '<div class="tbr" data-dmp="' +
              esc(k6(x.r.item)) +
              '"><span class="tbn">' +
              (i + 1) +
              '</span><span class="tbp"><b>' +
              esc(k6(x.r.item)) +
              "</b> " +
              esc((x.r.name || "").slice(0, 30)) +
              '<span class="sub u-db">' +
              pretty(x.d) +
              " &middot; this product usually runs " +
              fmt(rnd(q.t / q.n)) +
              " cases (" +
              q.n +
              ' runs)</span></span><span class="tbv"><b>' +
              fmt(rnd(x.r.need)) +
              "</b> <small>cases</small><small>" +
              Math.round((100 * x.r.need) / med) +
              "% of a typical run</small></span></div>"
            );
          })
          .join("") +
        "</div>";
    });
    return h + "</div>";
  }
  async function exportAll() {
    if (window.trainEv) trainEv("export");
    try {
      await needXlsx();
    } catch (e) {
      alert("Could not load the Excel library: " + e.message);
      return;
    }
    toast("Building the Excel file...");
    await loadHistory();
    var LD = tLineDays(),
      wb = XLSX.utils.book_new(),
      add = function (name, rows) {
        var ws = XLSX.utils.aoa_to_sheet(rows);
        ws["!cols"] = rows[0].map(function (hh) {
          return { wch: Math.max(10, Math.min(42, String(hh).length + 2)) };
        });
        XLSX.utils.book_append_sheet(wb, ws, name);
      },
      r2 = function (v, n) {
        return v == null || isNaN(v) ? "" : Math.round(v * Math.pow(10, n || 0)) / Math.pow(10, n || 0);
      };
    var runs = [
      [
        "Date",
        "Week of",
        "Line",
        "Item",
        "Product",
        "Start",
        "End",
        "Run hours",
        "Cases scheduled",
        "Cases made",
        "Pounds scheduled",
        "Scheduler cases/h",
        "Target cases/h",
        "Target units/min",
        "Schedule vs target %",
        "Product headcount",
        "Cases counted (L2L / typed)"
      ]
    ];
    var hrs = [
        [
          "Date",
          "Line",
          "Hour start",
          "Item",
          "Product",
          "Planned",
          "Expected (with owed)",
          "Owed from earlier hours",
          "Actual",
          "Marked done",
          "Short"
        ]
      ],
      seenD = {};
    LD.forEach(function (z) {
      var srt = runsSorted(z.l, z.d);
      if (!seenD[z.d]) {
        seenD[z.d] = 1;
        applyL2L(z.d, {});
      }
      if (srt.length) {
        var res = engine(z.l, z.d);
        if (
          res.hours.some(function (H) {
            return H.prods.some(function (q) {
              return q.act != null;
            });
          })
        )
          res.hours.forEach(function (H) {
            H.prods.forEach(function (q) {
              hrs.push([
                z.d,
                z.l,
                clock(H.hs),
                q.item,
                q.name,
                r2(q.sch, 1),
                rnd(q.exp),
                rnd(q.back),
                q.act == null ? "" : rnd(q.act),
                q.done ? "yes" : "",
                q.done && q.short ? rnd(q.short) : ""
              ]);
            });
          });
      }
      z.rs.forEach(function (r) {
        var rt = rateOf(z.l, r.item),
          sr = srt.filter(function (x) {
            return x.item === r.item && x.need === r.need && x.ps === r.s;
          })[0];
        runs.push([
          z.d,
          mondayOf(z.d),
          z.l,
          r.item,
          r.name,
          r.s != null ? clock(r.s) : "",
          r.s != null ? clock(sr ? pend(sr) : r.e) : "",
          r2(runHrs(r), 2),
          r2(r.need),
          r.made > 0 ? r2(r.made) : "",
          r2(r.lbs > 0 ? r.lbs : rt && rt.lbsh && rt.cph ? (r.need * rt.lbsh) / rt.cph : null),
          r2(r.std),
          rt && rt.cph ? r2(rt.cph) : "",
          rt && rt.rate != null ? rt.rate : "",
          rt && rt.cph && r.std ? r2((100 * r.std) / rt.cph, 1) : "",
          hcProd(z.l, r.item) || "",
          (function () {
            var ri = srt.indexOf(sr);
            if (ri < 0) return "";
            var v = madeOf(z.d, z.l, ri);
            return v > 0 ? rnd(v) : "";
          })()
        ]);
      });
    });
    applyAll();
    add("Runs", runs);
    var lds = [
      [
        "Date",
        "Line",
        "Runs",
        "Changeovers",
        "Run hours",
        "Scheduled hours (incl. changeovers)",
        "Changeover hours",
        "OEE %",
        "Availability %",
        "Performance %",
        "Paid hours",
        "Shifts",
        "People",
        "Regular crew-hours",
        "Overtime crew-hours",
        "Labor $",
        "Overtime $",
        "Cases scheduled",
        "Pounds scheduled",
        "Cases made",
        "Attainment %",
        "Labor $/case",
        "Labor $/lb",
        "Adjusted",
        "Note",
        "Planned start",
        "First units (est.)",
        "Start vs plan (min, + late)",
        "Start source"
      ]
    ];
    LD.forEach(function (z) {
      var x = z.lab,
        c = 0,
        lb = 0,
        md = 0,
        mn = 0;
      z.rs.forEach(function (r) {
        c += r.need;
        var rt = rateOf(z.l, r.item);
        lb += r.lbs > 0 ? r.lbs : rt && rt.lbsh && rt.cph ? (r.need * rt.lbsh) / rt.cph : 0;
        if (r.made > 0) {
          md += r.made;
          mn += r.need;
        }
      });
      lds.push(
        [
          z.d,
          z.l,
          z.rs.length,
          z.rs.length - 1,
          r2(x.runH, 2),
          r2(schedH(z.l, z.d), 2),
          r2(Math.max(0, schedH(z.l, z.d) - runSum(z.l, z.d)), 2)
        ].concat(
          (function () {
            var o = oeeDay(z.l, z.d, z.rs);
            return o ? [r2(100 * o.oee, 1), r2(100 * o.A, 1), r2(100 * o.P, 1)] : ["", "", ""];
          })(),
          [
            r2(x.paid, 2),
            x.crews,
            x.crew,
            r2(x.reg, 2),
            r2(x.ot, 2),
            r2(x.cost, 2),
            r2(x.otCost, 2),
            r2(c),
            r2(lb),
            mn ? r2(md) : "",
            mn ? r2((100 * md) / mn, 1) : "",
            c ? r2(x.cost / c, 3) : "",
            lb ? r2(x.cost / lb, 4) : "",
            x.adj && Object.keys(x.adj).length ? "yes" : "",
            x.note || ""
          ],
          (function () {
            var fu = firstUnits(z.l, z.d);
            return fu ? [clock(fu.sched), clock(fu.t), Math.round(fu.delta), fu.src] : ["", "", "", ""];
          })()
        )
      );
    });
    add("Line-days", lds);
    var lsx = [["Date", "Line", "Hour start", "Loss reason", "Minutes lost", "Note"]];
    Object.keys(S.loss || {})
      .sort()
      .forEach(function (k) {
        var p = k.split("|"),
          v = S.loss[k];
        lsx.push([p[0], p[1], clock(DAY0 + +p[2] * 60), LOSSN[v.c] || v.c, v.m || 0, S.notes[k] || ""]);
      });
    add("Losses", lsx);
    var acx = [["Created", "Line-day", "Line", "Action", "Cause", "Owner", "Due", "Status", "Closed", "Notes", "Source"]];
    Object.keys(S.act || {}).forEach(function (id) {
      var a = S.act[id];
      acx.push([
        a.at ? new Date(a.at).toLocaleDateString() : "",
        a.d || "",
        a.l || "",
        a.t,
        a.cause ? LOSSN[a.cause] : "",
        a.own || "",
        a.due || "",
        { open: "Open", doing: "In progress", done: "Done" }[a.st] || a.st,
        a.done || "",
        a.note || "",
        a.src || ""
      ]);
    });
    add("Actions", acx);
    if (hrs.length > 1) add("Hourly counts", hrs);
    exportSummarySheets(LD, add, r2);
    XLSX.writeFile(wb, "Plant1730_schedule_data_" + opDay() + ".xlsx");
    toast("Excel file downloaded");
  }
  // Excel export: weekly/monthly trend sheets, line speeds, headcount and settings
  function exportSummarySheets(LD, add, r2) {
    [
      ["w", "Weekly"],
      ["m", "Monthly"]
    ].forEach(function (g) {
      var hdr = ["Period", "Line"].concat(
          TMET.reduce(function (a, gg) {
            return a.concat(
              gg[1].map(function (m) {
                return m[1];
              })
            );
          }, [])
        ),
        rows = [hdr],
        keep = TX.range;
      TX.range = "all";
      ["ALL"].concat(TRACKED).forEach(function (l) {
        var T = tData(LD, g[0], l);
        T.per.forEach(function (p) {
          var a = T.acc[p];
          if (!a) return;
          rows.push(
            [g[0] === "w" ? p : p, l === "ALL" ? "All lines" : l].concat(
              TMET.reduce(function (acc, gg) {
                return acc.concat(
                  gg[1].map(function (m) {
                    var v = tVal(a, m[0]);
                    return v == null ? "" : r2(v, m[2] === "$3" ? 4 : 2);
                  })
                );
              }, [])
            )
          );
        });
      });
      TX.range = keep;
      add(g[1], rows);
    });
    var sp = [
      [
        "Line",
        "Item",
        "Product",
        "Target units/min",
        "Target cases/h",
        "Scheduling %",
        "People",
        "Suggested speed change",
        "Why we are not at this speed",
        "Notes last edited"
      ]
    ];
    rateRows().forEach(function (r) {
      var nt = (S.rnote || {})[r.line + "|" + r.k] || {};
      sp.push([
        r.line,
        r.item,
        r.name,
        r.rate,
        r2(r.cph),
        r.sch,
        r.people,
        nt.sug || "",
        nt.why || "",
        nt.at ? new Date(nt.at).toLocaleString() : ""
      ]);
    });
    add("Line speeds", sp);
    var hc = [["Line", "Item", "Product", "Headcount (yours)", "Headcount (run rates file)"]];
    TRACKED.forEach(function (l) {
      hc.push([l, "(line standard)", "", ((S.hc || {}).std || {})[l] || "", hcLineStd(l)]);
      rateRows()
        .filter(function (r) {
          return r.line === l;
        })
        .forEach(function (r) {
          hc.push([l, r.item, r.name, ((S.hc || {}).prod || {})[l + "|" + r.k] || "", r.people || ""]);
        });
    });
    add("Headcount", hc);
    var L = labSet();
    add("Settings", [
      ["Setting", "Value"],
      ["$ per person-hour", L.rate],
      ["Overtime after (h)", L.ot],
      ["Overtime rate (x)", L.otm],
      ["Two shifts over (h)", L.split],
      ["Unpaid lunch per 4 h of run time (h)", L.lunch],
      ["Capacity hours per line-day", capH()],
      ["Exported", new Date().toLocaleString()]
    ]);
  }
  var pendR = false;
  // background refreshes (sync, L2L, timers) never redraw under someone's fingers: they wait until typing stops or the dialog closes
  function busyUI() {
    var a = document.activeElement;
    return !!(
      ($("modal") || {}).innerHTML ||
      (a &&
        (a.tagName === "TEXTAREA" ||
          a.tagName === "SELECT" ||
          (a.tagName === "INPUT" && !/^(checkbox|radio|button)$/.test(a.type))) &&
        a.closest &&
        a.closest("#main,#panel"))
    );
  }
  function softRender() {
    if (busyUI()) {
      pendR = true;
      return;
    }
    render();
  }
  document.addEventListener("focusout", function () {
    if (pendR)
      setTimeout(function () {
        if (pendR && !busyUI()) render();
      }, 250);
  });
  function uiState(m) {
    var o = { d: [], s: [] };
    m.querySelectorAll("details").forEach(function (x, i) {
      o.d.push((x.querySelector("summary") || {}).textContent + "|" + x.open);
    });
    m.querySelectorAll(".cols,.tw,.pwrap,.rtabs,.seg,.jump").forEach(function (x, i) {
      o.s.push(x.scrollLeft);
    });
    return o;
  }
  function uiRestore(m, o) {
    var ds = m.querySelectorAll("details"),
      open = {};
    o.d.forEach(function (s) {
      var p = s.lastIndexOf("|");
      open[s.slice(0, p)] = s.slice(p + 1) === "true";
    });
    ds.forEach(function (x) {
      var k = (x.querySelector("summary") || {}).textContent;
      if (k in open) x.open = open[k];
    });
    m.querySelectorAll(".cols,.tw,.pwrap,.rtabs,.seg,.jump").forEach(function (x, i) {
      if (o.s[i]) x.scrollLeft = o.s[i];
    });
  }
  // ---------- Lite (manager view): Today / Week / Huddle / Actions, with each piece of information shown once
  // ---------- roles: each page (hub, supervisor, CI, manager, crew, full) shows only the tabs that fit the job
  var ROLE = window.ROLE || (window.CREW ? "crew" : window.LITE ? "mgr" : "all"),
    ROLE_TABS = {
      all: [["Board", ""], ["Schedule", ""], ["Huddle", ""], ["Actions", ""], ["Line speeds", ""], ["Labor", ""], ["Trends", " sep"], ["Full schedule", ""], ["Demand", ""]],
      mgr: [["Today", ""], ["Week", ""], ["Plan", ""]],
      sup: [["Board", ""], ["Schedule", ""], ["Huddle", ""]],
      ci: [["Board", ""], ["Line speeds", ""], ["Actions", ""], ["Trends", " sep"], ["Labor", ""], ["Full schedule", ""], ["Demand", ""]],
      hub: [],
      crew: []
    };
  function roleTabs() {
    return ROLE_TABS[ROLE] || ROLE_TABS.all;
  }
  function roleHas(t) {
    return roleTabs().some(function (x) {
      return x[0] === t;
    });
  }
  var LITE = !!window.LITE,
    LT = { wk: "grid", ins: "trends", line: "ALL" };
  function liteLine(v) {
    LT.line = v;
    TX.line = v;
    SP.line = v;
    DM.view = v;
    DM.line = v;
    FS.line = v;
  }
  function liteSeg(list, cur, attr) {
    return (
      '<div class="seg lseg">' +
      list
        .map(function (x) {
          return '<button class="' + (x[0] === cur ? "on" : "") + '" data-' + attr + '="' + x[0] + '">' + x[1] + "</button>";
        })
        .join("") +
      "</div>"
    );
  }
  function buildToday(date) {
    if (!date) return '<div class="card note-card">No schedule loaded yet. Open the gear to load the weekly workbook.</div>';
    var h = buildSchedule(date);
    var g = ganttHtml(date),
      ov = buildOverview(date)
        .replace(capacityHtml(date), "")
        .replace(/<h2>Overview<\/h2><div class="sub"[^>]*>.*?<\/div>/, "");
    if (g)
      h +=
        '<details class="hu"><summary>Timeline (every line)</summary>' +
        g.replace(/<h3 class="gh">[^<]*<\/h3>/, "") +
        "</details>";
    h += '<details class="hu"><summary>Hour by hour (every line)</summary>' + ov + "</details>";
    return h;
  }
  function buildWeek(date) {
    var h = liteSeg(
      [
        ["grid", "Cost & hours"],
        ["cp", "Compliance"],
        ["pb", "Problems"],
        ["ln", "Lines & products"],
        ["day", "Day detail"]
      ],
      LT.wk,
      "lwk"
    );
    if (LT.wk === "grid") return h + buildLabor();
    FS.sec = LT.wk;
    var f = buildFull(date || opDay());
    f = f.replace(/^<h2>Full schedule<\/h2>/, "").replace(/<div class="seg">[\s\S]*?<\/div>/, ""); // its own section buttons are replaced by the ones above
    return h + f;
  }
  function buildInsights() {
    var ln = [["ALL", "All lines"]].concat(
      TRACKED.map(function (l) {
        return [l, l];
      })
    );
    var h =
      '<div class="lbar">' +
      liteSeg(ln, LT.line, "lln") +
      liteSeg(
        [
          ["trends", "Trends"],
          ["products", "Products"],
          ["speeds", "Speeds & notes"],
          ["more", "More"]
        ],
        LT.ins,
        "lins"
      ) +
      "</div>";
    if (LT.ins === "trends") return h + buildTrends2().replace(/<label>LINE<select id="txLine">[\s\S]*?<\/select><\/label>/, "");
    if (LT.ins === "speeds") return h + buildSpeeds().replace(/<div class="seg rtabs">[\s\S]*?<\/div>/, "");
    var D = demandData(),
      L = LT.line;
    DM.line = L;
    if (LT.ins === "products") {
      var rep = dmReport(L),
        cut = rep.indexOf('<div class="rh2"><b>Products we run');
      var end = rep.indexOf('<div class="rh2"><b>My metrics');
      return h + (cut >= 0 ? rep.slice(cut, end > 0 ? end : undefined) : rep);
    }
    // more: custom metrics, product mix, capacity
    var r2 = dmReport(L),
      m0 = r2.indexOf('<div class="rh2"><b>My metrics');
    return h + (DM.view === "build" || LT.build ? dmBuild() : "") + (m0 >= 0 ? r2.slice(m0) : "");
  }
  // ---------- Lite = manager view: are we on track? done / left, what is running, speed notes
  // ---------- Startup reports: the app opens the Microsoft Form "startups" with the answers filled in; the Form fills Table1 (Form1 tab) of the startups workbook as before.
  var SU = {
    url: "https://forms.cloud.microsoft/Pages/ResponsePage.aspx?id=p824Vm5UsUmrQZV9b6-s3euvz32DQYBItaitOZLbNdhUNzNCWkUzRlRWU1lWMENJREwxT1o1NFJRQy4u",
    q: {
      date: "r26ad9d201ff543feb0759f59fb1d1e2e",
      line: "rfdb0581d6d7e49d2b0375fab0300f1a0",
      ok: "r78e44d3be89a44afa0336c7fbbb0532e",
      why: "ree1f5e499ba14725948aa628fe736bf3",
      opp: "rc004b27d0a644c2697425c8aba4d4823"
    },
    lines: ["2A", "PXM6", "PL1", "MP4", "PL2", "2E"]
  };
  function suFmtDate(d) {
    var p = d.split("-");
    return +p[1] + "/" + +p[2] + "/" + p[0];
  } // the Form's date answer is M/d/yyyy
  // Suggestion only: "Yes" when counts (L2L or typed) show up in the hour the first run is scheduled to start, "No" when the first counts come in a later hour.
  // ---------- actual start: when the line first made units, from L2L (or typed hourly counts when L2L has none)
  var START_TOL = 10; // minutes either side of the scheduled start that still count as "on time"
  var FUC = { dv: -1, m: {} };
  function firstUnits(l, d) {
    if (FUC.dv !== DV) FUC = { dv: DV, m: {} };
    var key = l + "|" + d;
    if (!(key in FUC.m)) FUC.m[key] = firstUnitsCalc(l, d);
    return FUC.m[key];
  }
  function firstUnitsCalc(l, d) {
    var runs = runsSorted(l, d);
    if (!runs.length) return null;
    // compare with the schedule as it stands now: a start moved with "Line started" (or a re-loaded schedule) is the plan
    var s0 = runs[0].s,
      p0 = runs[0].ps != null ? runs[0].ps : s0,
      codes = {},
      pits = [];
    runs.forEach(function (r) {
      if (k6(r.item)) codes[k6(r.item)] = r;
    });
    recsFor(l, d)
      .concat(recsFor(l, addDays(d, 1)))
      .forEach(function (r) {
        var ps = pitchMin(r.pitch_start, d),
          pe = pitchMin(r.pitch_end, d),
          a = recActual(r),
          k = recCode(r);
        if (ps == null || a == null || a <= 0) return;
        if (k && !codes[k]) return; // another day's product still running past 6am
        if (pe == null || pe <= ps) pe = ps + 60;
        if (ps < s0 - 240 || ps >= DAY0 + NH * 60) return;
        pits.push({ ps: ps, pe: pe, a: a, k: k });
      });
    pits.sort(function (x, y) {
      return x.ps - y.ps;
    });
    // the start = the earliest pitch of the unbroken run of producing pitches that reaches the planned start
    // (a non-producing pitch in between means those earlier units were the previous day's run, not this startup)
    var j = -1;
    for (var q = 0; q < pits.length; q++)
      if (pits[q].pe > s0) {
        j = q;
        break;
      }
    if (j < 0) j = pits.length - 1;
    while (j > 0 && pits[j - 1].pe >= pits[j].ps - 0.5 && pits[j - 1].ps >= s0 - 240) j--;
    var f = pits[j];
    if (!f) {
      // no L2L units: fall back to the first hour with a typed count (hour precision)
      for (var h = 0; h < NH; h++)
        for (var i = 0; i < runs.length; i++) {
          var key = akey(d, l, h, i);
          if (key in S.acts && S.acts[key] > 0) {
            var t = DAY0 + h * 60;
            return { t: t, ps: t, pe: t + 60, units: S.acts[key], how: "first typed hourly count", sched: s0, plan0: p0, delta: t - s0, src: "typed" };
          }
        }
      return null;
    }
    // L2L gives units per pitch, not a start time: assume the line ran at its real speed (next pitch) until the pitch ended,
    // so start = pitch end - units / speed, never before the pitch start. Falls back to the Line speeds target, then the pitch start.
    var n1 = pits[j + 1],
      nx = n1 && n1.ps >= f.pe - 0.5 && n1.ps <= f.pe + 0.5 ? n1 : null,
      upm = nx ? nx.a / (nx.pe - nx.ps) : 0,
      how = "speed of the next pitch";
    if (!(upm > 0)) {
      var rr = (f.k && codes[f.k]) || runs[0],
        rt = rateOf(l, rr.item);
      upm = rt && rt.rate > 0 ? rt.rate : 0;
      how = "target speed";
    }
    var est = upm > 0 ? Math.max(f.ps, f.pe - f.a / upm) : f.ps;
    if (!(upm > 0)) how = "start of the first pitch with units";
    return { t: est, ps: f.ps, pe: f.pe, units: f.a, how: how, sched: s0, plan0: p0, delta: est - s0, src: "L2L" };
  }
  function startClass(fu) {
    return !fu ? "" : fu.delta < -START_TOL ? "early" : fu.delta > START_TOL ? "late" : "on time";
  }
  function startText(fu, short) {
    if (!fu) return "";
    var c = startClass(fu),
      m = Math.round(Math.abs(fu.delta));
    return (short ? "" : "started ") + "~" + clock(fu.t) + " &middot; " + (c === "on time" ? "on time" + (m && !short ? " (" + (fu.delta < 0 ? "-" : "+") + m + " min)" : "") : m + " min " + c);
  }
  function suGuess(l, d) {
    var fu = firstUnits(l, d);
    if (fu)
      return {
        ans: fu.delta > START_TOL ? "No" : "Yes",
        s0: fu.sched,
        fu: fu,
        why: "first " + fu.src + " units ~" + clock(fu.t) + " (" + fu.how + "), scheduled " + clock(fu.sched) + (fu.plan0 !== fu.sched ? " (moved from " + clock(fu.plan0) + ")" : "") + ": " + startText(fu, true).replace(/&middot;/g, "-")
      };
    var runs = runsSorted(l, d);
    if (!runs.length) return null;
    var s0 = runs[0].s,
      h0 = Math.floor((s0 - DAY0) / 60),
      first = -1;
    for (var h = 0; h < NH && first < 0; h++)
      for (var i = 0; i < runs.length; i++) {
        var v = effAct(d, l, h, i);
        if (v != null && v > 0) {
          first = h;
          break;
        }
      }
    if (first < 0) return { ans: "", s0: s0, why: "no counts yet" };
    return first <= h0
      ? { ans: "Yes", s0: s0, why: "counts in the " + clock(DAY0 + first * 60) + " hour, start " + clock(s0) }
      : { ans: "No", s0: s0, why: "first counts in the " + clock(DAY0 + first * 60) + " hour, start " + clock(s0) };
  }
  function suLink(l, d, ans) {
    var q = SU.q,
      u = SU.url,
      v = function (x) {
        return encodeURIComponent(JSON.stringify(x));
      };
    u += "&" + q.date + "=" + v(suFmtDate(d));
    if (SU.lines.indexOf(l) >= 0) u += "&" + q.line + "=" + v(l);
    if (ans) {
      u += "&" + q.ok + "=" + v(ans);
      if (ans === "Yes") u += "&" + q.why + "=" + v("N/A");
    }
    return u;
  }
  function suChip(l, d, big) {
    var k = d + "|" + l,
      rep = (S.su || {})[k],
      g = suGuess(l, d);
    if (!g) return "";
    if (rep)
      return (
        '<span class="suc su-ok">' +
        (big ? "" : "<b>" + l + "</b> ") +
        "&#10003; reported" +
        (rep.at ? " " + new Date(rep.at).toLocaleTimeString("en-US", { hour: "numeric", minute: "2-digit" }) : "") +
        (rep.ans ? " (" + rep.ans + ")" : "") +
        (g.fu ? ' <small class="sut st-' + startClass(g.fu).replace(" ", "") + '">' + startText(g.fu, true) + "</small>" : "") +
        ' <button class="lk" data-suclr="' +
        k +
        '" title="Clear the reported mark">clear</button></span>'
      );
    var a = g.ans,
      t = a ? "suggested " + a + ": " + g.why : "start " + clock(g.s0) + ", no counts yet";
    return (
      '<a class="suc su-go" href="' +
      esc(suLink(l, d, a)) +
      '" target="_blank" rel="noopener" data-su="' +
      k +
      "|" +
      a +
      '" title="' +
      esc(t) +
      '">' +
      (big ? "" : "<b>" + l + "</b> ") +
      "Report startup" +
      (a ? ' <i class="' + (a === "Yes" ? "sy" : "sn") + '">' + a + "?</i>" : "") +
      (g.fu ? ' <small class="sut st-' + startClass(g.fu).replace(" ", "") + '">' + startText(g.fu, true) + "</small>" : "") +
      "</a>"
    );
  }
  function suStrip(date) {
    var ls = TRACKED.filter(function (l) {
      return runsSorted(l, date).length;
    });
    if (!ls.length) return "";
    var n = ls.filter(function (l) {
      return (S.su || {})[date + "|" + l];
    }).length;
    return (
      '<div class="sustrip"><span class="lab">STARTUPS ' +
      n +
      " of " +
      ls.length +
      " reported</span>" +
      ls
        .map(function (l) {
          return suChip(l, date);
        })
        .join("") +
      "</div>"
    );
  }
  // ---------- practice mode: simulated L2L counts for the practice day (only when window.TRAIN is set)
  var TRC = { k: "", m: {} };
  function trainInject() {
    var T = window.TRAIN;
    if (!T) return;
    if (TRC.k !== String(T.t)) {
      TRC.k = String(T.t);
      TRC.m = trainCounts();
    }
    for (var k in TRC.m) AUTO[k] = TRC.m[k];
  }
  function trainCounts() {
    var T = window.TRAIN,
      sv = { a: S.acts, d: S.dones, o: S.off, m: S.mrun },
      keep = AUTO,
      fix = T.t >= new Date("2026-11-17T15:40:00").getTime();
    S.acts = {};
    S.dones = {};
    S.off = {};
    S.mrun = {};
    AUTO = {};
    try {
      [
        ["2026-11-16", 1, { PXM6: { 3: 0.45, 4: 0.6 }, MP4: { 6: 0.55 } }, 11],
        [
          "2026-11-17",
          0,
          {
            PXM6: { 1: 0, 2: 0.35, 3: 0.9, 4: 0.95, 5: 0.97, 6: 0.9, 7: 0.92 },
            MP4: { 9: 0.62, 14: 0.45 },
            "2E": fix ? {} : { 2: 0.6, 3: 0.6, 4: 0.6, 5: 0.6, 6: 0.6 }
          },
          5
        ],
        ["2026-11-18", 0, {}, 9]
      ].forEach(function (z) {
        var d = z[0],
          simple = z[1],
          F = z[2],
          upto = nowRel(d);
        if (upto < DAY0) return;
        TRACKED.forEach(function (l, li) {
          if (!runsSorted(l, d).length) return;
          for (var h = 0; h < NH; h++) {
            var res = engine(l, d),
              H = res.hours[h];
            if (H.he > upto) break;
            var ps = H.prods.slice().sort(function (x, y) {
                return x.ri - y.ri;
              }),
              cap = 0,
              owedStd = 0;
            ps.forEach(function (q) {
              cap += q.sch || 0;
              if (q.back >= 0.5 && res.runs[q.ri].std > 0) owedStd = Math.max(owedStd, res.runs[q.ri].std);
            });
            if (cap < 0.5 && !simple) cap = owedStd;
            if (cap < 0.5) continue;
            var sd = (z[3] * 7919 + li * 104729 + h * 13) % 2147483647 || 1;
            sd = (sd * 16807) % 2147483647;
            sd = (sd * 16807) % 2147483647;
            var f = F[l] && F[l][h] != null ? F[l][h] : 0.95 + (0.08 * sd) / 2147483647,
              left = cap * f;
            ps.forEach(function (q) {
              var want = (q.sch || 0) + (simple ? 0 : q.back || 0),
                g = Math.max(0, Math.min(left, want));
              left -= g;
              if (want >= 0.5) AUTO[akey(d, l, h, q.ri)] = Math.round(g);
            });
          }
        });
      });
    } catch (e) {
      console.error(e);
    }
    var out = AUTO;
    AUTO = keep;
    S.acts = sv.a;
    S.dones = sv.d;
    S.off = sv.o;
    S.mrun = sv.m;
    return out;
  }
  // ---------- CI loop: loss reasons per hour, needs-attention list, actions, daily huddle
  var LOSS = [
    ["MECH", "Mechanical / breakdown"],
    ["MAT", "Material or packaging short"],
    ["LAB", "Short-staffed"],
    ["CO", "Changeover ran long"],
    ["QH", "Quality hold / rework"],
    ["SAN", "Sanitation / allergen"],
    ["SPD", "Slow running / minor stops"],
    ["UP", "Waiting on batching / upstream"],
    ["OTH", "Other"]
  ];
  var LOSSMIN = 10; // hours that miss by under 10 min of production are not chased for a reason
  var LOSSN = {};
  LOSS.forEach(function (x) {
    LOSSN[x[0]] = x[1];
  });
  var LCOL = {
    MECH: "#c94b5b",
    MAT: "#d9892f",
    LAB: "#8a5cc7",
    CO: "#2f6fb0",
    QH: "#b3261e",
    SAN: "#2aa1a8",
    SPD: "#9a7b2c",
    UP: "#5b6b82",
    OTH: "#8896a7"
  };
  var AC = { f: "open", line: "ALL" };
  function hourAct(H) {
    var a = 0,
      any = false;
    H.prods.forEach(function (q) {
      if (q.act != null) {
        any = true;
        a += q.act;
      }
    });
    return any ? a : null;
  }
  function hourPlan(H) {
    var p = 0;
    H.prods.forEach(function (q) {
      p += q.sch || 0;
    });
    return p >= 0.5 ? p : H.exp;
  } // this hour's own planned cases (owed cases from earlier hours are not this hour's loss)
  function hourMissMin(H) {
    var a = hourAct(H),
      p = hourPlan(H);
    if (a == null || !(p > 0)) return 0;
    return Math.max(0, Math.min(60, Math.round(((p - a) / p) * 60)));
  }
  function lossOf(d, l, h) {
    return (S.loss || {})[d + "|" + l + "|" + h] || null;
  }
  function lossDialog(l, d, h) {
    var res = engine(l, d),
      H = res.hours[h],
      a = hourAct(H),
      cur = lossOf(d, l, h) || {},
      nk = d + "|" + l + "|" + h,
      mm = cur.m != null ? cur.m : hourMissMin(H);
    var prods = H.prods
      .map(function (q) {
        return esc(k6(q.item));
      })
      .join(", ");
    modal(
      '<div class="u-rowsb"><h3>' +
        l +
        " &middot; " +
        hr(H.hs) +
        "-" +
        hr(H.he) +
        '</h3><button class="btn" data-close="1">Close</button></div>' +
        '<div class="sub u-mb10">' +
        dayname(d) +
        " " +
        pretty(d) +
        (prods ? " &middot; " + prods : "") +
        "<br>Planned this hour <b>" +
        fmt(rnd(hourPlan(H))) +
        "</b> &middot; made <b>" +
        (a == null ? "no count yet" : fmt(rnd(a))) +
        "</b>" +
        (a != null && a < hourPlan(H)
          ? " &middot; short <b>" + fmt(rnd(hourPlan(H) - a)) + "</b> (about " + hourMissMin(H) + " min of production)"
          : "") +
        (H.exp - hourPlan(H) >= 0.5
          ? "<br>Plus " + fmt(rnd(H.exp - hourPlan(H))) + " cases still owed from earlier hours (not counted as this hour's loss)"
          : "") +
        "</div>" +
        '<div class="lab2">WHAT LOST TIME THIS HOUR?</div><div class="lchips">' +
        LOSS.map(function (x) {
          return (
            '<label class="lchip"><input type="radio" name="lcode" value="' +
            x[0] +
            '"' +
            (cur.c === x[0] ? " checked" : "") +
            '><span><i style="background:' +
            LCOL[x[0]] +
            '"></i>' +
            x[1] +
            "</span></label>"
          );
        }).join("") +
        "</div>" +
        '<div class="lrow"><label>MINUTES LOST<input type="number" min="0" max="60" id="lMin" inputmode="numeric" value="' +
        (mm || "") +
        '"></label><label style="flex:2">NOTE<input id="lNote" placeholder="what happened (optional)" value="' +
        esc(S.notes[nk] || "") +
        '"></label></div>' +
        '<label class="lmk lact"><input type="checkbox" id="lAct"' +
        (cur.c ? "" : "") +
        "> Also create an action to fix this</label>" +
        '<div style="display:flex;gap:8px;margin-top:12px;flex-wrap:wrap"><button class="btn pri" data-lsave="' +
        nk +
        '">Save</button>' +
        (cur.c ? '<button class="btn" data-lclr="' + nk + '">Remove reason</button>' : "") +
        "</div>"
    );
  }
  function saveLoss(nk) {
    var c = (document.querySelector("input[name=lcode]:checked") || {}).value,
      m = parseFloat($("lMin").value),
      note = $("lNote").value.trim(),
      mk = $("lAct").checked;
    if (!c) {
      toast("Pick what lost time first");
      return;
    }
    var v = { c: c, m: isNaN(m) ? 0 : Math.max(0, Math.min(60, Math.round(m))), at: Date.now() };
    S.loss = S.loss || {};
    S.loss[nk] = v;
    syncPush("l", nk, v);
    if (note !== (S.notes[nk] || "")) {
      if (note) S.notes[nk] = note;
      else delete S.notes[nk];
      syncPush("n", nk, note || null);
    }
    save();
    closeModal();
    var p = nk.split("|");
    if (mk) {
      actDialog(null, { t: LOSSN[c] + " on " + p[1] + (note ? ": " + note : ""), l: p[1], d: p[0], cause: c, src: "loss" });
      return;
    }
    toast("Reason saved for " + p[1] + " " + hr(DAY0 + +p[2] * 60));
    render();
  }
  // ----- needs attention
  // cached per data version, day and minute: the Board, the tab badges and the huddle all ask for it in one render
  var ATI = { k: "", v: null };
  // an item's dismiss key: its line and wording with the numbers taken out, so "3 h behind" and "3 h 10 min behind" match
  function attnKey(d, x) {
    return (
      d +
      "|" +
      String(x.txt || "")
        .replace(/<[^>]+>/g, "")
        .replace(/[~\d][\d.,:]*\s*(h|min|hours?|cases|am|pm)?\b/gi, "#")
        .replace(/(#\s*)+/g, "# ")
        .trim()
    );
  }
  function attnItems(d) {
    var ck = DV + "|" + d + "|" + Math.floor(Date.now() / 60000);
    if (ATI.k === ck && ATI.v) return ATI.v;
    var all = attnItemsCalc(d),
      dis = S.dis || {};
    all.forEach(function (x) {
      x.key = attnKey(d, x);
    });
    ATI.v = all.filter(function (x) {
      return !dis[x.key];
    });
    ATI.v.hidden = all.length - ATI.v.length; // dismissed for this day
    ATI.k = ck;
    return ATI.v;
  }
  function attnItemsCalc(d) {
    var o = [],
      suL = [],
      now = nowRel(d),
      today = d === opDay(),
      t = thr();
    if (!d) return o;
    TRACKED.forEach(function (l) {
      var x = mgrLine(l, d);
      if (!x) return;
      var res = x.res,
        runs = x.runs;
      if (today && !x.finished && x.dev >= 30) {
        var sub = [],
          r = x.cur >= 0 ? runs[x.cur] : null;
        if (r) {
          var mr = res.hours[NH - 1].A[x.cur],
            left = Math.max(0, r.need - mr),
            ml = pend(r) - now,
            rt = rateOf(l, r.item),
            tg = rt && rt.cph > 0 ? rt.cph : r.std || 0;
          if (ml > 5 && left > 0) {
            var need = left / (ml / 60);
            sub.push(
              "To finish " +
                esc(k6(r.item)) +
                " by " +
                clock(pend(r)) +
                " it needs <b>" +
                fmt(rnd(need)) +
                " cases/h</b>" +
                (tg ? " (target " + fmt(rnd(tg)) + "/h)" : "") +
                (tg && need > tg * 1.1 ? " &rarr; <b>not recoverable in this run</b>" : "")
            );
          }
        }
        sub.push("Projected finish ~" + clock(x.eta) + " vs plan " + clock(x.end));
        o.push({
          sev: x.dev >= 90 ? 3 : 2,
          l: l,
          d: d,
          txt: l + " is " + fmtMin(x.dev) + " behind",
          sub: sub.join("<br>"),
          act: l + " " + fmtMin(x.dev) + " behind on " + pretty(d).slice(0, 5),
          go: 1
        });
      }
      var red = [],
        miss = [];
      res.hours.forEach(function (H, h) {
        if (H.he > now) return;
        var ok = hourOK(H, t),
          dn = H.prods.every(function (q) {
            return q.done;
          });
        if (ok === false && !lossOf(d, l, h) && hourMissMin(H) >= LOSSMIN) red.push(h);
        if (ok == null && H.exp >= 0.5 && !dn) miss.push(h);
      });
      if (red.length)
        o.push({
          sev: 2,
          l: l,
          d: d,
          txt: l + ": " + red.length + " hour" + (red.length > 1 ? "s" : "") + " lost 10+ min with no reason",
          sub:
            red
              .slice(0, 6)
              .map(function (h) {
                return hr(DAY0 + h * 60);
              })
              .join(", ") + (red.length > 6 ? " &hellip;" : ""),
          loss: red[0]
        });
      var anyC = res.hours.some(function (H) {
        return H.prods.some(function (q) {
          return q.act != null;
        });
      });
      if (miss.length >= (today ? 2 : 1) && (today || anyC))
        o.push({
          sev: today ? 2 : 1,
          l: l,
          d: d,
          txt: l + ": " + miss.length + " hour" + (miss.length > 1 ? "s" : "") + " with no count",
          sub:
            miss
              .slice(0, 6)
              .map(function (h) {
                return hr(DAY0 + h * 60);
              })
              .join(", ") + " &middot; enter counts or check L2L. If the line was down, log the reason.",
          go: 1,
          loss: miss[0]
        });
      runs.forEach(function (r, i) {
        var m = res.hours[NH - 1].A[i];
        if (m > r.need * 1.05 + 10)
          o.push({
            sev: 2,
            l: l,
            d: d,
            txt: l + ": " + esc(k6(r.item)) + " over-ran by " + fmt(rnd(m - r.need)) + " cases",
            sub:
              "made " +
              fmt(rnd(m)) +
              " of " +
              fmt(rnd(r.need)) +
              " ordered. Check the count, or stop the run to avoid extra inventory.",
            act: l + " over-ran " + k6(r.item) + " by " + fmt(rnd(m - r.need)) + " cases",
            go: 1
          });
      });
      if (today && runs.length && now > runs[0].s + 60 && !(S.su || {})[d + "|" + l]) suL.push(l);
    });
    if (suL.length)
      o.push({
        sev: 1,
        l: suL[0],
        d: d,
        txt: "Startup not reported: " + suL.join(", "),
        sub:
          "over an hour past the first scheduled start. Use Report startup" +
          (LITE ? " on each line card." : " above the schedule board.")
      });
    var td = opDay();
    Object.keys(S.act || {}).forEach(function (id) {
      var a = S.act[id];
      if (a.st !== "done" && a.due && a.due < td)
        o.push({
          sev: 2,
          l: a.l || "",
          d: a.d,
          txt: "Overdue action: " + esc(a.t),
          sub: (a.own ? esc(a.own) + " &middot; " : "") + "due " + pretty(a.due).slice(0, 5),
          aid: id
        });
    });
    return o.sort(function (a, b) {
      return b.sev - a.sev;
    });
  }
  // "Needs attention" is for the people who act on it: supervisors and CI (and the all-tabs view)
  function attnOK() {
    return ROLE === "sup" || ROLE === "ci" || ROLE === "all";
  }
  function attnHtml(d, lite) {
    if (!attnOK()) return "";
    var it = attnItems(d),
      hid = it.hidden
        ? '<div class="adis">' + it.hidden + " dismissed for this day &middot; <button class=\"lk\" data-attundis=\"" + d + '">Bring back</button></div>'
        : "";
    if (!it.length)
      return (
        '<div class="attn ok"><b>&#10003; Nothing needs attention' +
        (d === opDay() ? " right now" : " for this day") +
        ".</b>" + hid + "</div>"
      );
    var show = AC.all ? it : it.slice(0, lite ? 3 : 6);
    return (
      '<div class="attn"><div class="ah"><b>Needs attention</b><span class="sub">' +
      it.length +
      " item" +
      (it.length > 1 ? "s" : "") +
      ", worst first</span></div>" +
      show
        .map(function (x) {
          var b = "";
          if (x.loss != null)
            b += '<button class="btn sm pri" data-loss="' + x.l + "|" + x.loss + "|" + x.d + '">Add reason</button>';
          if (x.su) {
            var sc = suChip(x.l, x.d, true);
            b += sc;
          }
          if (x.go && !LITE) b += '<button class="btn sm" data-attgo="' + x.l + '">Open line</button>';
          if (x.act)
            b +=
              '<button class="btn sm" data-actnew="' +
              esc(x.act) +
              '" data-actl="' +
              x.l +
              '" data-actd="' +
              x.d +
              '">+ Action</button>';
          if (x.aid) b += '<button class="btn sm" data-actedit="' + x.aid + '">Open action</button>';
          b += '<button class="ax" data-attdis="' + esc(x.key) + '" title="Dismiss for this day" aria-label="Dismiss for this day: ' + esc(String(x.txt).replace(/<[^>]+>/g, "")) + '">&times;</button>';
          return (
            '<div class="ai s' +
            x.sev +
            '"><div class="at"><b>' +
            x.txt +
            "</b>" +
            (x.sub ? '<div class="sub">' + x.sub + "</div>" : "") +
            '</div><div class="ab">' +
            b +
            "</div></div>"
          );
        })
        .join("") +
      (it.length > show.length
        ? '<button class="lk" data-attall="1">Show all ' + it.length + "</button>"
        : AC.all && it.length > 6
          ? '<button class="lk" data-attall="0">Show fewer</button>'
          : "") +
      hid +
      "</div>"
    );
  }
  onClick(function (e) {
    var t = e.target.closest && e.target.closest("[data-attdis],[data-attundis]");
    if (!t) return;
    S.dis = S.dis || {};
    if (t.dataset.attdis) {
      var k = t.dataset.attdis;
      S.dis[k] = Date.now();
      syncPush("b", k, S.dis[k]);
      save();
      render();
      toast("Dismissed for this day", function () {
        delete S.dis[k];
        syncPush("b", k, null);
        save();
        render();
      });
    } else {
      var pf = t.dataset.attundis + "|";
      Object.keys(S.dis).forEach(function (k) {
        if (k.indexOf(pf) === 0) {
          delete S.dis[k];
          syncPush("b", k, null);
        }
      });
      save();
      render();
    }
  });
  // ----- actions
  function owners() {
    var o = {};
    Object.keys(S.act || {}).forEach(function (k) {
      var w = (S.act[k].own || "").trim();
      if (w) o[w] = 1;
    });
    return Object.keys(o).sort();
  }
  function actDialog(id, pre) {
    var a = id
      ? S.act[id]
      : Object.assign(
          {
            t: "",
            l: "",
            d: curDate() || opDay(),
            own: "",
            due: addDays(opDay(), 2),
            st: "open",
            note: "",
            cause: "",
            src: "manual"
          },
          pre || {}
        );
    var lo = [["", "(no line)"]].concat(
        ALL.map(function (l) {
          return [l, l];
        })
      ),
      opt = function (o, v) {
        return o
          .map(function (x) {
            return '<option value="' + x[0] + '"' + (String(v) === String(x[0]) ? " selected" : "") + ">" + x[1] + "</option>";
          })
          .join("");
      };
    modal(
      '<div class="u-rowsb"><h3>' +
        (id ? "Action" : "New action") +
        '</h3><button class="btn" data-close="1">Close</button></div>' +
        '<div class="aform"><label class="w">WHAT NEEDS TO HAPPEN<textarea rows="2" id="aT" placeholder="e.g. Replace worn filler nozzle on PXM6">' +
        esc(a.t) +
        "</textarea></label>" +
        '<label>LINE<select id="aL">' +
        opt(lo, a.l) +
        '</select></label><label>CAUSE<select id="aC">' +
        opt([["", "(none)"]].concat(LOSS), a.cause) +
        "</select></label>" +
        '<label>OWNER<input id="aO" list="aOl" value="' +
        esc(a.own || "") +
        '" placeholder="name"><datalist id="aOl">' +
        owners()
          .map(function (o) {
            return '<option value="' + esc(o) + '">';
          })
          .join("") +
        "</datalist></label>" +
        '<label>DUE<input type="date" id="aD" value="' +
        (a.due || "") +
        '"></label>' +
        '<label>STATUS<select id="aS">' +
        opt(
          [
            ["open", "Open"],
            ["doing", "In progress"],
            ["done", "Done"]
          ],
          a.st
        ) +
        "</select></label>" +
        '<label class="w">NOTES / COUNTERMEASURE<textarea rows="2" id="aN">' +
        esc(a.note || "") +
        "</textarea></label></div>" +
        '<div class="sub u-mt6">' +
        (a.src && a.src !== "manual" ? "From " + (a.src === "loss" ? "a missed hour" : a.src) + " &middot; " : "") +
        (a.d ? "line-day " + pretty(a.d) : "") +
        (a.at ? " &middot; created " + new Date(a.at).toLocaleDateString() : "") +
        "</div>" +
        '<div style="display:flex;gap:8px;margin-top:12px;flex-wrap:wrap"><button class="btn pri" data-actsave="' +
        (id || "") +
        '" data-actsrc="' +
        esc(a.src || "manual") +
        '" data-actday="' +
        (a.d || "") +
        '">Save</button>' +
        (id ? '<button class="btn" data-actdel="' + id + '">Delete</button>' : "") +
        "</div>"
    );
  }
  function saveAct(id, src, day) {
    var t = $("aT").value.trim();
    if (!t) {
      toast("Describe the action first");
      return;
    }
    var o = id && S.act[id] ? Object.assign({}, S.act[id]) : { at: Date.now(), src: src || "manual", d: day || opDay() };
    o.t = t;
    o.l = $("aL").value;
    o.cause = $("aC").value;
    o.own = $("aO").value.trim();
    o.due = $("aD").value;
    var st = $("aS").value;
    if (st === "done" && o.st !== "done") o.done = opDay();
    if (st !== "done") delete o.done;
    o.st = st;
    o.note = $("aN").value.trim();
    o.up = Date.now();
    id = id || "a" + Date.now().toString(36) + Math.random().toString(36).slice(2, 5);
    S.act = S.act || {};
    S.act[id] = o;
    syncPush("k", id, o);
    save();
    closeModal();
    render();
    toast("Action saved");
  }
  function setActSt(id, st) {
    var o = Object.assign({}, S.act[id]),
      old = S.act[id];
    o.st = st;
    if (st === "done") o.done = opDay();
    else delete o.done;
    o.up = Date.now();
    S.act[id] = o;
    syncPush("k", id, o);
    save();
    render();
    toast(st === "done" ? "Action closed" : "Action updated", function () {
      S.act[id] = old;
      syncPush("k", id, old);
      save();
      render();
    });
  }
  function lossMinutes(l, code, from, to) {
    var t = 0;
    Object.keys(S.loss || {}).forEach(function (k) {
      var p = k.split("|"),
        v = S.loss[k];
      if (p[0] >= from && p[0] <= to && (!l || p[1] === l) && (!code || v.c === code)) t += v.m || 0;
    });
    return t;
  }
  function actEffect(a) {
    // loss minutes per week for this line + cause, 4 weeks before the action closed vs after
    if (a.st !== "done" || !a.done || !a.cause) return "";
    var b = lossMinutes(a.l, a.cause, addDays(a.done, -28), addDays(a.done, -1)) / 4,
      td = opDay(),
      days = Math.max(1, (new Date(td) - new Date(a.done)) / 864e5 + 1),
      af = lossMinutes(a.l, a.cause, a.done, td) / (days / 7);
    if (!b && !af) return "";
    if (days < 7)
      return (
        '<div class="sub">' +
        esc(LOSSN[a.cause]) +
        (a.l ? " on " + a.l : "") +
        ": <b>" +
        Math.round(b) +
        "</b> min/week in the 4 weeks before. Check back after " +
        pretty(addDays(a.done, 7)).slice(0, 5) +
        " to see if the fix held.</div>"
      );
    return (
      '<div class="sub">' +
      esc(LOSSN[a.cause]) +
      (a.l ? " on " + a.l : "") +
      ": <b>" +
      Math.round(b) +
      '</b> min/week before &rarr; <b class="' +
      (af <= b * 0.7 ? "okc" : "badc") +
      '">' +
      Math.round(af) +
      "</b> min/week since" +
      (days < 7 ? " (under a week of data)" : "") +
      "</div>"
    );
  }
  function buildActions() {
    var td = opDay(),
      ids = Object.keys(S.act || {}),
      all = ids.map(function (id) {
        return Object.assign({ id: id }, S.act[id]);
      });
    var f = all.filter(function (a) {
      return (AC.line === "ALL" || a.l === AC.line) && (AC.f === "all" || (AC.f === "done" ? a.st === "done" : a.st !== "done"));
    });
    var od = all.filter(function (a) {
        return a.st !== "done" && a.due && a.due < td;
      }).length,
      op = all.filter(function (a) {
        return a.st !== "done";
      }).length;
    f.sort(function (a, b) {
      var ao = a.st !== "done" && a.due && a.due < td ? 0 : 1,
        bo = b.st !== "done" && b.due && b.due < td ? 0 : 1;
      if (ao !== bo) return ao - bo;
      if (AC.f === "done") return (b.done || "").localeCompare(a.done || "");
      return (a.due || "9999").localeCompare(b.due || "9999");
    });
    var h =
      '<div class="rtop"><div><h2>Actions</h2><div class="sub">' +
      op +
      " open" +
      (od ? ' &middot; <b class="u-bad">' + od + " overdue</b>" : "") +
      ' &middot; shared with every device</div></div><button class="btn pri" data-actnew="">+ New action</button></div>';
    // CI owns actions: show where the minutes went this week right above them
    h +=
      '<details class="card apar"' + (ROLE === "ci" ? " open" : "") + '><summary><b>Top losses this week</b> <span class="sub">' +
      pretty(mondayOf(td)).slice(0, 5) + " to " + pretty(td).slice(0, 5) + ", minutes logged on missed hours</span></summary>" +
      paretoHtml(paretoData(mondayOf(td), td, "")) + "</details>";
    h +=
      '<div class="seg rtabs">' +
      [
        ["open", "Open"],
        ["done", "Done"],
        ["all", "All"]
      ]
        .map(function (x) {
          return '<button class="' + (AC.f === x[0] ? "on" : "") + '" data-acf="' + x[0] + '">' + x[1] + "</button>";
        })
        .join("") +
      "</div>";
    h +=
      '<div class="seg rtabs u-mt6">' +
      [["ALL", "All lines"]]
        .concat(
          TRACKED.map(function (l) {
            return [l, l];
          })
        )
        .map(function (x) {
          return '<button class="' + (AC.line === x[0] ? "on" : "") + '" data-acl="' + x[0] + '">' + x[1] + "</button>";
        })
        .join("") +
      "</div>";
    if (!f.length)
      h +=
        '<div class="card note-card u-mt10">' +
        (AC.f === "done"
          ? "No closed actions yet."
          : "No open actions. Create one from a missed hour, an alert on the Board, or + New action.") +
        "</div>";
    h +=
      '<div class="alist">' +
      f
        .map(function (a) {
          var over = a.st !== "done" && a.due && a.due < td;
          return (
            '<div class="card acard' +
            (over ? " over" : "") +
            (a.st === "done" ? " done" : "") +
            '"><div class="aht"><b>' +
            esc(a.t) +
            "</b>" +
            (a.l ? '<span class="pl">' + a.l + "</span>" : "") +
            "</div>" +
            '<div class="amt">' +
            (a.own ? "<span>&#128100; " + esc(a.own) + "</span>" : '<span class="badc">no owner</span>') +
            "<span>" +
            (a.st === "done"
              ? "closed " + pretty(a.done || td).slice(0, 5)
              : a.due
                ? (over ? '<b class="badc">overdue, was due ' : "due ") + pretty(a.due).slice(0, 5) + (over ? "</b>" : "")
                : "no due date") +
            "</span>" +
            (a.cause
              ? '<span><i class="ld" style="background:' + LCOL[a.cause] + '"></i>' + esc(LOSSN[a.cause]) + "</span>"
              : "") +
            "<span>" +
            ({ open: "Open", doing: "In progress", done: "Done" }[a.st] || "Open") +
            "</span></div>" +
            (a.note ? '<div class="sub" style="margin-top:4px">' + esc(a.note) + "</div>" : "") +
            actEffect(a) +
            '<div class="abt">' +
            (a.st === "open" ? '<button class="btn sm" data-actst="' + a.id + '|doing">Start</button>' : "") +
            (a.st !== "done"
              ? '<button class="btn sm pri" data-actst="' + a.id + '|done">Mark done</button>'
              : '<button class="btn sm" data-actst="' + a.id + '|open">Reopen</button>') +
            '<button class="btn sm" data-actedit="' +
            a.id +
            '">Edit</button></div></div>'
          );
        })
        .join("") +
      "</div>";
    h +=
      '<details class="hint"><summary>How this is calculated</summary><div class="hb">Close an action with a cause and a line, and the card shows that loss in minutes per week for the 4 weeks before it closed vs since, so you can see whether the fix held.</div></details>';
    return h;
  }
  // ----- huddle
  function prevDay(d) {
    var ds = allDates()
      .filter(function (x) {
        return (
          x < d &&
          TRACKED.some(function (l) {
            return allRunsOf(l, x).length;
          })
        );
      })
      .sort();
    return ds.length ? ds[ds.length - 1] : null;
  }
  function dayRow(l, d) {
    var x = mgrLine(l, d);
    if (!x) {
      var all = allRunsOf(l, d);
      if (!all.length) return null;
      var n = 0,
        m = 0;
      all.forEach(function (r) {
        n += r.need;
        if (r.made > 0) m += r.made;
      });
      return {
        l: l,
        need: n,
        made: m,
        dev: null,
        su: (S.su || {})[d + "|" + l],
        loss: lossMinutes(l, "", d, d),
        lab: laborDay(d, l)
      };
    }
    return {
      l: l,
      need: x.need,
      made: x.made,
      dev: x.finished ? null : x.dev,
      su: (S.su || {})[d + "|" + l],
      loss: lossMinutes(l, "", d, d),
      lab: laborDay(d, l),
      x: x
    };
  }
  function paretoData(from, to, l) {
    var o = {};
    Object.keys(S.loss || {}).forEach(function (k) {
      var p = k.split("|"),
        v = S.loss[k];
      if (p[0] < from || p[0] > to || (l && p[1] !== l)) return;
      var z = (o[v.c] = o[v.c] || { m: 0, n: 0, ls: {} });
      z.m += v.m || 0;
      z.n++;
      z.ls[p[1]] = (z.ls[p[1]] || 0) + (v.m || 0);
    });
    return Object.keys(o)
      .map(function (c) {
        return { c: c, m: o[c].m, n: o[c].n, ls: o[c].ls };
      })
      .sort(function (a, b) {
        return b.m - a.m;
      });
  }
  function paretoHtml(P) {
    if (!P.length)
      return '<div class="sub">No loss reasons logged yet. Tap a red hour on the Board (or a missed-hour alert) to add one.</div>';
    var tot =
        P.reduce(function (s, x) {
          return s + x.m;
        }, 0) || 1,
      mx = P[0].m || 1,
      cum = 0;
    return (
      '<div class="par">' +
      P.map(function (x) {
        cum += x.m;
        var ls = Object.keys(x.ls)
          .sort(function (a, b) {
            return x.ls[b] - x.ls[a];
          })
          .map(function (l) {
            return l + " " + x.ls[l];
          })
          .join(", ");
        return (
          '<div class="pr"><span class="pn"><i class="ld" style="background:' +
          LCOL[x.c] +
          '"></i>' +
          esc(LOSSN[x.c] || x.c) +
          '</span><span class="pb"><i style="width:' +
          ((100 * x.m) / mx).toFixed(1) +
          "%;background:" +
          LCOL[x.c] +
          '"></i></span><span class="pv"><b>' +
          fmt(x.m) +
          "</b> min <small>" +
          Math.round((100 * cum) / tot) +
          '% cum.</small></span><span class="pls sub">' +
          ls +
          "</span></div>"
        );
      }).join("") +
      "</div>"
    );
  }
  // where a line-day's counts came from: L2L, typed in the app, or both
  function countSource(d, l) {
    var p = d + "|" + l + "|",
      typed = false,
      auto = false,
      k;
    for (k in S.acts) if (k.indexOf(p) === 0) { typed = true; break; }
    if (!typed) for (k in S.mrun || {}) if (k.indexOf(p) === 0) { typed = true; break; }
    for (k in AUTO) if (k.indexOf(p) === 0) { auto = true; break; }
    return typed && auto ? "L2L + typed" : typed ? "typed" : auto ? "L2L" : "";
  }
  // today so far, per line: made vs planned for the day and vs what is due by now, time behind/ahead, count source
  function todayRows(d) {
    return TRACKED.map(function (l) {
      var x = mgrLine(l, d);
      if (!x) return null;
      var res = x.res,
        cut = dayCut(res, d),
        due = 0;
      res.runs.forEach(function (r, ri) {
        due += dueAt(res, ri, cut);
      });
      return { l: l, made: x.made, need: x.need, due: due, dev: x.dev, finished: x.finished, src: countSource(d, l), fu: firstUnits(l, d) };
    }).filter(Boolean);
  }
  function huddleData(d) {
    var y = prevDay(d),
      mon = mondayOf(d),
      rows = [],
      T = { need: 0, made: 0, cost: 0, lbs: 0, late: 0, rep: 0, ln: 0 };
    if (y)
      TRACKED.forEach(function (l) {
        var r = dayRow(l, y);
        if (!r) return;
        rows.push(r);
        r.fu = firstUnits(l, y);
        r.nc = r.made < 0.5;
        if (!r.nc) {
          T.need += r.need;
          T.made += r.made;
        } else T.nc = (T.nc || 0) + 1;
        T.ln++;
        if (r.lab && r.lab.cost != null) {
          T.cost += r.lab.cost;
          T.lbs += r.lab.lbs || 0;
        }
        if (r.su) {
          T.rep++;
          if (r.su.ans === "No") T.late++;
        }
      });
    var P = paretoData(mon, d, "");
    var acts = Object.keys(S.act || {})
      .map(function (id) {
        return Object.assign({ id: id }, S.act[id]);
      })
      .filter(function (a) {
        return a.st !== "done";
      })
      .sort(function (a, b) {
        return (a.due || "9999").localeCompare(b.due || "9999");
      });
    return {
      y: y,
      rows: rows,
      T: T,
      P: P,
      acts: acts,
      risk: d === opDay() ? attnItems(d) : [],
      now: d === opDay() ? todayRows(d) : [],
      today: TRACKED.map(function (l) {
        return mgrLine(l, d);
      }).filter(Boolean)
    };
  }
  function huddleText(d) {
    var D = huddleData(d),
      o = [],
      td = opDay();
    o.push("DAILY HUDDLE " + pretty(d));
    if (D.y) {
      o.push(
        "",
        "YESTERDAY (" +
          dayname(D.y) +
          " " +
          pretty(D.y).slice(0, 5) +
          "): " +
          (D.T.need
            ? fmt(rnd(D.T.made)) + " of " + fmt(rnd(D.T.need)) + " cases (" + Math.round((100 * D.T.made) / D.T.need) + "%)"
            : "no counts recorded") +
          (D.T.lbs ? ", labor $" + (D.T.cost / D.T.lbs).toFixed(3) + "/lb" : "")
      );
      D.rows.forEach(function (r) {
        o.push(
          "- " +
            r.l +
            ": " +
            (r.nc ? "no counts" : Math.round((100 * r.made) / r.need) + "% (" + fmt(rnd(r.made)) + "/" + fmt(rnd(r.need)) + ")") +
            (r.su
              ? ", startup " + (r.su.ans === "No" ? "LATE" : r.su.ans === "Yes" ? "on time" : "reported")
              : ", startup not reported") +
            (r.fu ? " (" + startText(r.fu).replace(/&middot;/g, "-") + ")" : "") +
            (r.loss ? ", " + r.loss + " min loss logged" : "")
        );
      });
    }
    if (D.now.length) {
      var tm = 0,
        tn = 0,
        tdue = 0;
      D.now.forEach(function (r) {
        tm += r.made;
        tn += r.need;
        tdue += r.due;
      });
      o.push("", "TODAY SO FAR (" + clock(nowRel(d)) + "): " + fmt(rnd(tm)) + " made of " + fmt(rnd(tdue)) + " due by now (" + (tdue ? Math.round((100 * tm) / tdue) : 0) + "%), " + fmt(rnd(tn)) + " planned for the day");
      D.now.forEach(function (r) {
        o.push("- " + r.l + ": " + fmt(rnd(r.made)) + " of " + fmt(rnd(r.due)) + " due" + (r.fu ? ", " + startText(r.fu).replace(/&middot;/g, "-") : "") + (r.finished ? ", done for the day" : Math.abs(r.dev) < 1 ? ", on schedule" : ", " + fmtMin(r.dev) + (r.dev > 0 ? " behind" : " ahead")) + (r.src ? " (" + r.src + ")" : ", no counts yet"));
      });
    }
    if (D.P.length) {
      o.push("", "TOP LOSSES THIS WEEK:");
      D.P.slice(0, 3).forEach(function (x) {
        o.push("- " + LOSSN[x.c] + ": " + x.m + " min (" + Object.keys(x.ls).join(", ") + ")");
      });
    }
    if (D.risk.length) {
      o.push("", "NEEDS ATTENTION NOW:");
      D.risk.slice(0, 5).forEach(function (x) {
        o.push("- " + x.txt.replace(/<[^>]+>/g, ""));
      });
    }
    if (D.acts.length) {
      o.push("", "OPEN ACTIONS:");
      D.acts.slice(0, 8).forEach(function (a) {
        o.push(
          "- " +
            (a.due && a.due < td ? "[OVERDUE] " : "") +
            a.t +
            " | " +
            (a.own || "no owner") +
            (a.due ? " | due " + pretty(a.due).slice(0, 5) : "")
        );
      });
    }
    return o.join("\n");
  }
  function handoffText(d) {
    var o = ["SHIFT HANDOFF " + pretty(d) + " " + clock(nowRel(d))],
      now = nowRel(d);
    TRACKED.forEach(function (l) {
      var x = mgrLine(l, d);
      if (!x) return;
      var r = x.cur >= 0 ? x.runs[x.cur] : null,
        nx = x.nxt >= 0 ? x.runs[x.nxt] : null;
      o.push(
        "",
        l +
          ": " +
          (x.finished
            ? "done for the day"
            : Math.abs(x.dev) < 1
              ? "on schedule"
              : fmtMin(x.dev) + (x.dev > 0 ? " behind" : " ahead")) +
          ", " +
          fmt(rnd(x.made)) +
          " of " +
          fmt(rnd(x.need)) +
          " made, " +
          fmt(rnd(x.left)) +
          " left" +
          (x.finished ? "" : ", finish ~" + clock(x.eta))
      );
      if (r)
        o.push(
          "  running " +
            k6(r.item) +
            " " +
            (r.name || "").slice(0, 40) +
            " (" +
            fmt(rnd(x.res.hours[NH - 1].A[x.cur])) +
            "/" +
            fmt(rnd(r.need)) +
            ")"
        );
      if (nx) o.push("  next " + clock(nx.s) + " " + k6(nx.item) + " " + (nx.name || "").slice(0, 40));
      var lo = [];
      for (var h = 0; h < NH; h++) {
        var v = lossOf(d, l, h),
          n = S.notes[d + "|" + l + "|" + h];
        if ((v || n) && DAY0 + h * 60 >= now - 240 && DAY0 + h * 60 < now)
          lo.push(hr(DAY0 + h * 60) + " " + (v ? LOSSN[v.c] + " " + v.m + " min" : "") + (n ? (v ? ": " : "") + n : ""));
      }
      if (lo.length) o.push("  last 4 h: " + lo.join("; "));
    });
    var op = Object.keys(S.act || {}).filter(function (id) {
      return S.act[id].st !== "done";
    }).length;
    if (op) o.push("", "Open actions: " + op);
    return o.join("\n");
  }
  function buildHuddle(date) {
    var d = date || opDay(),
      D = huddleData(d),
      td = opDay();
    var h =
      '<div class="rtop"><div><h2>Huddle &middot; ' +
      dayname(d) +
      " " +
      pretty(d).slice(0, 5) +
      '</h2><div class="sub">One screen for the daily meeting and shift change.</div></div><div class="rtools"><button class="btn pri" data-hcopy="h">Copy huddle summary</button><button class="btn" data-hcopy="s">Copy shift handoff</button></div></div>';
    if (D.y) {
      var T = D.T,
        pc = T.need ? (100 * T.made) / T.need : 0;
      h +=
        '<h3 class="gh">Yesterday &middot; ' +
        dayname(D.y) +
        " " +
        pretty(D.y).slice(0, 5) +
        '</h3><div class="kps">' +
        dmKp(
          "MADE VS SCHEDULED",
          T.need ? Math.round(pc) + "%" : "&ndash;",
          T.need
            ? fmt(rnd(T.made)) +
                " of " +
                fmt(rnd(T.need)) +
                " cases" +
                (T.nc ? " &middot; " + T.nc + " line(s) with no counts left out" : "")
            : "no counts recorded"
        ) +
        dmKp(
          "STARTUPS ON TIME",
          T.rep ? T.rep - T.late + " of " + T.rep : "&ndash;",
          T.rep < T.ln ? T.ln - T.rep + " not reported" : "all reported"
        ) +
        dmKp("LABOR $/LB", T.lbs ? "$" + (T.cost / T.lbs).toFixed(3) : "&ndash;", "$" + fmt(rnd(T.cost)) + " labor") +
        dmKp(
          "LOSS LOGGED",
          fmt(
            D.rows.reduce(function (s, r) {
              return s + r.loss;
            }, 0)
          ) + " min",
          "reasons on missed hours"
        ) +
        "</div>";
      h +=
        '<div class="card tw"><table class="hr u-m0"><thead><tr><th>LINE</th><th class="c">MADE / SCHED.</th><th class="c">%</th><th class="c">STARTUP</th><th class="c">LOSS MIN</th><th class="c">$/LB</th></tr></thead><tbody>' +
        D.rows
          .map(function (r) {
            var p = r.need ? (100 * r.made) / r.need : 0;
            return (
              "<tr><td><b>" +
              r.l +
              '</b></td><td class="u-tc">' +
              (r.nc ? '<span class="sub">no counts</span> / ' : fmt(rnd(r.made)) + " / ") +
              fmt(rnd(r.need)) +
              (function () {
                var cs = r.nc ? "" : countSource(D.y, r.l);
                return cs && cs !== "L2L" ? '<div class="sub">' + cs + "</div>" : "";
              })() +
              '</td><td class="' +
              (r.nc ? "c-mut" : p >= 95 ? "c-ok" : p >= 85 ? "c-warn" : "c-bad") +
              '" style="text-align:center"><b>' +
              (r.nc ? "&ndash;" : Math.round(p) + "%") +
              '</b></td><td class="u-tc">' +
              (r.su
                ? r.su.ans === "No"
                  ? '<b class="badc">late</b>'
                  : r.su.ans === "Yes"
                    ? "on time"
                    : "reported"
                : '<span class="sub">not reported</span>') +
              (r.fu ? '<div class="sut st-' + startClass(r.fu).replace(" ", "") + '">' + startText(r.fu, true) + "</div>" : "") +
              '</td><td class="u-tc">' +
              (r.loss || "&ndash;") +
              '</td><td class="u-tc">' +
              (r.lab && r.lab.lbs ? "$" + (r.lab.cost / r.lab.lbs).toFixed(3) : "&ndash;") +
              "</td></tr>"
            );
          })
          .join("") +
        "</tbody></table></div>";
    }
    if (D.now.length) {
      var nm = 0,
        nd = 0,
        nn = 0;
      D.now.forEach(function (r) {
        nm += r.made;
        nd += r.due;
        nn += r.need;
      });
      h +=
        '<h3 class="gh">Today so far <span class="sub u-fw4">' +
        clock(nowRel(d)) +
        " &middot; " +
        fmt(rnd(nm)) +
        " made of " +
        fmt(rnd(nd)) +
        " due by now (" +
        (nd ? Math.round((100 * nm) / nd) : 0) +
        "%) &middot; " +
        fmt(rnd(nn)) +
        ' planned for the day</span></h3><div class="card tw"><table class="hr u-m0"><thead><tr><th>LINE</th><th class="c">MADE / DUE NOW</th>' +
        '<th class="c">%</th><th class="c">STARTED</th><th class="c">STATUS</th><th class="c">COUNTS FROM</th></tr></thead><tbody>' +
        D.now
          .map(function (r) {
            var p = r.due > 0.5 ? (100 * r.made) / r.due : null;
            return (
              "<tr><td><b>" + r.l + '</b></td><td class="u-tc">' + fmt(rnd(r.made)) + " / " + fmt(rnd(r.due)) +
              '</td><td class="' + (p == null ? "c-mut" : p >= 95 ? "c-ok" : p >= 85 ? "c-warn" : "c-bad") + ' u-tc"><b>' +
              (p == null ? "&ndash;" : Math.round(p) + "%") + '</b></td><td class="u-tc">' +
              (r.fu ? '<span class="sut st-' + startClass(r.fu).replace(" ", "") + '">' + startText(r.fu, true) + "</span>" : '<span class="sub">no units yet</span>') +
              '</td><td class="u-tc">' +
              (r.finished ? "done for the day" : Math.abs(r.dev) < 1 ? "on schedule" : fmtMin(r.dev) + (r.dev > 0 ? " behind" : " ahead")) +
              '</td><td class="u-tc">' + (r.src || '<span class="sub">no counts yet</span>') + "</td></tr>"
            );
          })
          .join("") +
        "</tbody></table></div>";
    }
    h +=
      '<h3 class="gh">Top losses this week <span class="sub u-fw4">' +
      pretty(mondayOf(d)).slice(0, 5) +
      " to " +
      pretty(d).slice(0, 5) +
      ', minutes logged on missed hours</span></h3><div class="card">' +
      paretoHtml(D.P) +
      "</div>";
    if (d === td) h += '<h3 class="gh">Right now</h3>' + attnHtml(d, LITE);
    h += '<h3 class="gh">Open actions <span class="sub u-fw4">' + D.acts.length + "</span></h3>";
    h += D.acts.length
      ? '<div class="card" style="padding:4px 14px">' +
        D.acts
          .slice(0, 8)
          .map(function (a) {
            var over = a.due && a.due < td;
            return (
              '<div class="hact"><span><b>' +
              esc(a.t) +
              "</b>" +
              (a.l ? ' <span class="pl">' + a.l + "</span>" : "") +
              '</span><span class="sub">' +
              (a.own ? esc(a.own) : '<span class="badc">no owner</span>') +
              " &middot; " +
              (a.due
                ? over
                  ? '<b class="badc">overdue ' + pretty(a.due).slice(0, 5) + "</b>"
                  : "due " + pretty(a.due).slice(0, 5)
                : "no due date") +
              ' <button class="lk" data-actedit="' +
              a.id +
              '">open</button></span></div>'
            );
          })
          .join("") +
        (D.acts.length > 8
          ? '<div class="sub" style="padding:6px 0">+ ' + (D.acts.length - 8) + " more on the Actions tab</div>"
          : "") +
        "</div>"
      : '<div class="card note-card">No open actions.</div>';
    return h;
  }
  function copyText(s, what) {
    if (window.trainEv) trainEv("copy", what);
    var ok = function () {
      toast(what + " copied. Paste it into Teams or email.");
    };
    if (navigator.clipboard && navigator.clipboard.writeText)
      navigator.clipboard.writeText(s).then(ok, function () {
        fallback();
      });
    else fallback();
    function fallback() {
      modal(
        '<div style="display:flex;justify-content:space-between;align-items:center"><h3>' +
          what +
          '</h3><button class="btn" data-close="1">Close</button></div><div class="sub">Select all and copy.</div><textarea id="cpT" rows="14" style="width:100%;font-family:inherit;font-size:13px">' +
          esc(s) +
          "</textarea>"
      );
      setTimeout(function () {
        var t = $("cpT");
        if (t) {
          t.focus();
          t.select();
        }
      }, 50);
    }
  }
  onClick(function (e) {
    var t =
      e.target.closest &&
      e.target.closest(
        "[data-loss],[data-lsave],[data-lclr],[data-actnew],[data-actedit],[data-actsave],[data-actdel],[data-actst],[data-acf],[data-acl],[data-hcopy],[data-attgo],[data-attall]"
      );
    if (!t) return;
    var ds = t.dataset;
    if (ds.loss) {
      var p = ds.loss.split("|");
      lossDialog(p[0], p[2] || curDate(), +p[1]);
      return;
    }
    if (ds.lsave) {
      saveLoss(ds.lsave);
      return;
    }
    if (ds.lclr) {
      var k = ds.lclr,
        old = S.loss[k];
      delete S.loss[k];
      syncPush("l", k, null);
      save();
      closeModal();
      render();
      toast("Reason removed", function () {
        S.loss[k] = old;
        syncPush("l", k, old);
        save();
        render();
      });
      return;
    }
    if (ds.actnew != null) {
      actDialog(null, ds.actnew ? { t: ds.actnew, l: ds.actl || "", d: ds.actd || curDate(), src: "alert" } : {});
      return;
    }
    if (ds.actedit) {
      actDialog(ds.actedit);
      return;
    }
    if (ds.actsave != null) {
      saveAct(ds.actsave || null, ds.actsrc, ds.actday);
      return;
    }
    if (ds.actdel) {
      var id = ds.actdel,
        o = S.act[id];
      delete S.act[id];
      syncPush("k", id, null);
      save();
      closeModal();
      render();
      toast("Action deleted", function () {
        S.act[id] = o;
        syncPush("k", id, o);
        save();
        render();
      });
      return;
    }
    if (ds.actst) {
      var q = ds.actst.split("|");
      setActSt(q[0], q[1]);
      return;
    }
    if (ds.acf) {
      AC.f = ds.acf;
      render();
      return;
    }
    if (ds.acl) {
      AC.line = ds.acl;
      render();
      return;
    }
    if (ds.attall != null) {
      AC.all = ds.attall === "1";
      render();
      return;
    }
    if (ds.hcopy) {
      var d = curDate() || opDay();
      copyText(ds.hcopy === "h" ? huddleText(d) : handoffText(d), ds.hcopy === "h" ? "Huddle summary" : "Shift handoff");
      return;
    }
    if (ds.attgo) {
      tab = "Schedule";
      render();
      setTimeout(function () {
        var el = $("ln-" + ds.attgo);
        if (el) el.scrollIntoView({ behavior: "smooth", block: "start", inline: "center" });
      }, 60);
      return;
    }
  });

  function mgrLine(l, d) {
    var runs = runsSorted(l, d);
    if (!runs.length) return null;
    var res = engine(l, d),
      now = nowRel(d),
      live = now >= DAY0 - 60 && now <= DAY0 + NH * 60 + 120,
      past = now > DAY0 + NH * 60 + 120,
      idx = Math.min(NH - 1, Math.floor((now - DAY0) / 60) - 1),
      last = res.hours[NH - 1].A;
    var need = 0,
      made = 0,
      left = 0,
      doneN = 0;
    runs.forEach(function (r, i) {
      need += r.need;
      made += last[i];
      if (res.dn[i] != null) doneN++;
      else left += Math.max(0, r.need - last[i]);
    });
    var wb = dayWb(l, d);
    if (made < 0.5 && wb > 0) {
      made = wb;
      left = Math.max(0, need - wb);
    } // a past day with no hourly counts: use the workbook's CASES MFG.
    var dev = lineDev(res, dayCut(res, d), past),
      end = Math.max.apply(null, runs.map(pend));
    var cur = -1,
      nxt = -1,
      rk = S.running[d + "|" + l] || {};
    runs.forEach(function (r, i) {
      if (cur < 0 && res.dn[i] == null && now >= r.s && now < pend(r)) cur = i;
    });
    Object.keys(rk).forEach(function (i) {
      if (res.dn[+i] == null) cur = +i;
    });
    runs.forEach(function (r, i) {
      if (nxt < 0 && i !== cur && res.dn[i] == null && r.s > now) nxt = i;
    });
    var ls = lineStatus(l, d, thr());
    return {
      l: l,
      d: d,
      runs: runs,
      res: res,
      need: need,
      made: made,
      left: left,
      doneN: doneN,
      dev: dev,
      end: end,
      eta: end + Math.max(-120, dev),
      cur: cur,
      nxt: nxt,
      ls: ls,
      live: live,
      past: past,
      now: now,
      finished: left < 0.5 || doneN === runs.length
    };
  }
  function mgrNotes(l, d, runs) {
    // speed notes for the products on this line-day, newest first
    var seen = {},
      o = [];
    runs.forEach(function (r) {
      var k = k6(r.item);
      if (seen[k]) return;
      seen[k] = 1;
      var n = (S.rnote || {})[l + "|" + k];
      if (n && (n.sug || n.why)) o.push({ k: k, name: r.name, n: n });
    });
    return o.sort(function (a, b) {
      return (b.n.at || 0) - (a.n.at || 0);
    });
  }
  // ---------- Plan (Lite): the manager sets each line's start time, crew size and shifts for a day.
  // Changes are a draft until "Save plan" (they reach every device), with the cost recalculated live and Undo after saving.
  var PLN = { d: null, dr: {} };
  function plDraft(d) {
    if (PLN.d !== d) PLN = { d: d, dr: {} };
    return PLN.dr;
  }
  function plOffFor(l, d, st) {
    var rs = runsSorted(l, d),
      dl = st - rs[0].s;
    var t = rs.map(function (r) {
      return [r.oi, Math.round(r.s + dl)];
    });
    var base = allRunsOf(l, d)
      .filter(function (x) {
        return x.s != null;
      })
      .sort(function (a, b) {
        return a.s - b.s;
      });
    var asPlan = t.every(function (q, n) {
      return q[0] === n && base[n] && Math.round(base[n].s) === q[1];
    });
    return asPlan ? null : { v: 2, t: t };
  }
  function plLabFor(d, l, dr, base) {
    var a = Object.assign({}, (S.lab || {})[d + "|" + l] || {});
    if (dr.crew != null) {
      if (dr.crew === base) delete a.crew;
      else a.crew = dr.crew;
    }
    if (dr.crews != null) {
      if (dr.crews) a.crews = dr.crews;
      else delete a.crews;
    }
    return Object.keys(a).length ? a : null;
  }
  // run fn with this line's draft applied, then put everything back
  function plWith(d, l, dr, fn) {
    var k = d + "|" + l,
      hadO = k in S.off,
      o0 = S.off[k];
    S.lab = S.lab || {};
    var hadJ = k in S.lab,
      j0 = S.lab[k];
    try {
      if (dr && dr.st != null) {
        var no = plOffFor(l, d, dr.st);
        if (no) S.off[k] = no;
        else delete S.off[k];
      }
      if (dr && (dr.crew != null || dr.crews != null)) {
        var nj = plLabFor(d, l, dr, plBaseCrew(d, l));
        if (nj) S.lab[k] = nj;
        else delete S.lab[k];
      }
      DV++;
      return fn();
    } finally {
      if (hadO) S.off[k] = o0;
      else delete S.off[k];
      if (hadJ) S.lab[k] = j0;
      else delete S.lab[k];
      DV++;
    }
  }
  // the crew the app would use with no manager change (product headcount, else the line standard)
  function plBaseCrew(d, l) {
    var k = d + "|" + l;
    S.lab = S.lab || {};
    var j0 = S.lab[k];
    if (!j0 || !j0.crew) {
      var x0 = laborDay(d, l);
      return x0 ? x0.crew : 0;
    }
    var a = Object.assign({}, j0);
    delete a.crew;
    S.lab[k] = a;
    try {
      var x = laborDay(d, l);
      return x ? x.crew : 0;
    } finally {
      S.lab[k] = j0;
    }
  }
  function plSaved(d, l) {
    var rs = runsSorted(l, d),
      x = laborDay(d, l),
      adj = ((S.lab || {})[d + "|" + l]) || {};
    return { st: rs.length ? rs[0].s : null, ps: rs.length ? rs[0].ps : null, crew: x ? x.crew : 0, crews: adj.crews || 0, autoCrews: x ? x.crews : 1 };
  }
  function plSet(d, l, f, v) {
    var dr = plDraft(d),
      cur = plSaved(d, l),
      o = Object.assign({}, dr[l] || {});
    o[f] = v;
    if (o[f] === cur[f]) delete o[f];
    if (Object.keys(o).length) dr[l] = o;
    else delete dr[l];
    render();
  }
  function plCount(d) {
    var dr = plDraft(d),
      n = 0;
    Object.keys(dr).forEach(function (l) {
      n += l === "BATCH" ? 1 : Object.keys(dr[l]).length;
    });
    return n;
  }
  // Batching: crews that are not on a line, in one or more shifts.
  // Saved per day as S.lab["date|BATCH"] = { sh: [{ st, hrs, crew }, ...] } (st in minutes, hrs = paid hours per person).
  // Older saves ({ crew, st, hrs }) read as one shift.
  function batchSaved(d) {
    var a = (S.lab || {})[d + "|BATCH"] || {},
      lo = Infinity;
    TRACKED.forEach(function (l) {
      runsSorted(l, d).forEach(function (r) {
        lo = Math.min(lo, r.s);
      });
    });
    if (!isFinite(lo)) lo = DAY0;
    var sh = a.sh && a.sh.length ? a.sh : a.crew > 0 ? [{ st: a.st, hrs: a.hrs, crew: a.crew }] : [];
    sh = sh.map(function (x) {
      return { st: x.st != null ? +x.st : Math.round(lo), hrs: x.hrs > 0 ? +x.hrs : 8, crew: x.crew > 0 ? +x.crew : 0 };
    });
    if (!sh.length) sh = [{ st: Math.round(lo), hrs: 8, crew: 0 }];
    return { sh: sh };
  }
  function batchCost1(b) {
    var L = labSet(),
      paid = Math.max(0, b.hrs),
      reg = Math.min(L.ot, paid),
      ot = Math.max(0, paid - L.ot);
    return { paid: paid, ot: ot * b.crew, cost: b.crew * (reg * L.rate + ot * L.rate * L.otm) };
  }
  function batchCost(sh) {
    var o = { cost: 0, ot: 0, ppl: 0 };
    sh.forEach(function (x) {
      var c = batchCost1(x);
      o.cost += c.cost;
      o.ot += c.ot;
      o.ppl += x.crew;
    });
    return o;
  }
  function batchNow(d) {
    var dr = plDraft(d);
    return dr.BATCH ? dr.BATCH.sh : batchSaved(d).sh;
  }
  // put a changed shift list in the draft (or take it out when it matches what's saved)
  function batchPut(d, sh) {
    var dr = plDraft(d);
    if (JSON.stringify(sh) === JSON.stringify(batchSaved(d).sh)) delete dr.BATCH;
    else dr.BATCH = { sh: sh };
    render();
  }
  function batchSet(d, i, f, v) {
    var sh = JSON.parse(JSON.stringify(batchNow(d)));
    if (!sh[i]) return;
    sh[i][f] = v;
    batchPut(d, sh);
  }
  // a new shift takes half of the last shift's hours and starts when that half ends; same people by default
  function batchAdd(d) {
    var sh = JSON.parse(JSON.stringify(batchNow(d))),
      last = sh[sh.length - 1],
      half = Math.max(0.5, Math.round(last.hrs * 2) / 4);
    last.hrs = half;
    sh.push({ st: Math.round(last.st + half * 60), hrs: half, crew: last.crew });
    batchPut(d, sh);
  }
  function batchDel(d, i) {
    var sh = JSON.parse(JSON.stringify(batchNow(d)));
    if (sh.length < 2) return;
    var gone = sh.splice(i, 1)[0];
    (sh[i - 1] || sh[0]).hrs += gone.hrs; // its hours go back to the shift before it
    batchPut(d, sh);
  }
  function buildPlan(date) {
    if (!date) return '<div class="card note-card">No schedule loaded yet.</div>';
    var dr = plDraft(date),
      ds = allDates(),
      di = ds.indexOf(date),
      L = TRACKED.filter(function (l) {
        return runsSorted(l, date).length;
      }),
      T = { ppl: 0, cost: 0, lbs: 0, ot: 0, ph: 0, cases: 0 },
      cards = "";
    L.forEach(function (l) {
      var cur = plSaved(date, l),
        d0 = dr[l] || {},
        base = plBaseCrew(date, l),
        res = plWith(date, l, d0, function () {
          var rs = runsSorted(l, date);
          return { rs: rs, x: laborDay(date, l) };
        }),
        x = res.x,
        rs = res.rs,
        st = rs[0].s,
        en = Math.max.apply(null, rs.map(pend)),
        cases = rs.reduce(function (a, r) {
          return a + (r.need || 0);
        }, 0),
        chg = Object.keys(d0).length;
      if (x) {
        T.ppl += x.crew * x.crews;
        T.cost += x.cost || 0;
        T.lbs += x.lbs || 0;
        T.ot += x.ot || 0;
        T.ph += x.paid * x.crew;
      }
      T.cases += cases;
      var stMoved = cur.ps != null && Math.round(st) !== Math.round(cur.ps),
        shAuto = x && !(d0.crews != null ? d0.crews : cur.crews),
        shv = d0.crews != null ? d0.crews : cur.crews;
      cards +=
        '<section class="card mpc' + (chg ? " mpchg" : "") + '" aria-label="' + l + ' plan">' +
        '<div class="mph"><b>' + l + '</b><span class="sub">' + fmt(rnd(cases)) + " cases &middot; done about " + clock(en) + "</span></div>" +
        '<div class="mpr2">' +
        // start time
        '<div class="mpf"><span class="mpl" id="mpls-' + l + '">STARTS</span>' +
        '<input type="time" step="300" class="mpv mpt" data-mpst="' + l + '" data-k="mp|st|' + l + '" value="' + hhmm(st) + '" aria-labelledby="mpls-' + l + '">' +
        '<div class="mpctl"><button class="mpb" data-mps="' + l + '|-15" aria-label="' + l + ' start 15 minutes earlier">&minus;15 min</button>' +
        '<button class="mpb" data-mps="' + l + '|15" aria-label="' + l + ' start 15 minutes later">+15 min</button></div>' +
        '<span class="mpn">' + (d0.st != null ? '<b class="mpwas">was ' + clock(cur.st) + "</b>" : "&nbsp;") + "</span></div>" +
        // people
        '<div class="mpf"><span class="mpl" id="mplc-' + l + '">PEOPLE</span>' +
        '<div class="mpctl"><button class="mpb mpbig" data-mpc="' + l + '|-1" aria-label="' + l + ' one fewer person">&minus;</button>' +
        '<input type="text" inputmode="numeric" pattern="[0-9]*" class="mpv mpcn" data-mpcn="' + l + '" data-k="mp|cn|' + l + '" value="' + (x ? x.crew : 0) + '" aria-labelledby="mplc-' + l + '">' +
        '<button class="mpb mpbig" data-mpc="' + l + '|1" aria-label="' + l + ' one more person">+</button></div>' +
        '<span class="mpn">' + (d0.crew != null ? '<b class="mpwas">was ' + cur.crew + "</b>" : "usual " + base) + (x && x.crews > 1 ? " &middot; 2 shifts" : "") + "</span></div>" +
        "</div></section>";
    });
    var bsv = batchSaved(date).sh,
      bsh = batchNow(date),
      bchg = !!dr.BATCH,
      btot = batchCost(bsh);
    T.ppl += btot.ppl;
    T.cost += btot.cost;
    var was = function (i, f, show) {
      var o = bsv[i];
      if (!bchg) return "&nbsp;";
      if (!o) return '<b class="mpwas">new shift</b>';
      return o[f] !== bsh[i][f] ? '<b class="mpwas">was ' + show(o[f]) + "</b>" : "&nbsp;";
    };
    cards +=
      '<section class="card mpc mpbat' + (bchg ? " mpchg" : "") + '" aria-label="Batching plan">' +
      '<div class="mph"><b>Batching</b><span class="sub">' +
      (btot.ppl ? btot.ppl + " people &middot; $" + fmt(Math.round(btot.cost)) + (btot.ot > 0.01 ? " &middot; includes overtime" : "") : "add the batching crew") +
      "</span></div>" +
      bsh
        .map(function (x, i) {
          var id = "mb" + i,
            nm = "Batching" + (bsh.length > 1 ? " shift " + (i + 1) : "");
          return (
            (bsh.length > 1
              ? '<div class="mbsh"><b>Shift ' + (i + 1) + "</b><span class=\"sub\">" + clock(x.st) + "&ndash;" + clock(x.st + x.hrs * 60) + "</span>" +
                '<button class="btn sm" data-mbdel="' + i + '" aria-label="Remove ' + nm + '">Remove</button></div>'
              : "") +
            '<div class="mpr2">' +
            '<div class="mpf"><span class="mpl" id="' + id + 's">STARTS</span>' +
            '<input type="time" step="300" class="mpv mpt" data-mbst="' + i + '" data-k="mb|st|' + i + '" value="' + hhmm(x.st) + '" aria-labelledby="' + id + 's">' +
            '<div class="mpctl"><button class="mpb" data-mbs="' + i + '|-15" aria-label="' + nm + ' start 15 minutes earlier">&minus;15 min</button><button class="mpb" data-mbs="' + i + '|15" aria-label="' + nm + ' start 15 minutes later">+15 min</button></div>' +
            '<span class="mpn">' + was(i, "st", clock) + "</span></div>" +
            '<div class="mpf"><span class="mpl" id="' + id + 'h">HOURS EACH</span>' +
            '<div class="mpctl"><button class="mpb mpbig" data-mbh="' + i + '|-0.5" aria-label="' + nm + ' half an hour less">&minus;</button>' +
            '<input type="text" inputmode="decimal" class="mpv mpcn" data-mbhn="' + i + '" data-k="mb|hn|' + i + '" value="' + x.hrs + '" aria-labelledby="' + id + 'h">' +
            '<button class="mpb mpbig" data-mbh="' + i + '|0.5" aria-label="' + nm + ' half an hour more">+</button></div>' +
            '<span class="mpn">' + (was(i, "hrs", String) === "&nbsp;" ? "paid hours per person" : was(i, "hrs", String)) + "</span></div>" +
            '<div class="mpf"><span class="mpl" id="' + id + 'c">PEOPLE</span>' +
            '<div class="mpctl"><button class="mpb mpbig" data-mbc="' + i + '|-1" aria-label="' + nm + ' one fewer person">&minus;</button>' +
            '<input type="text" inputmode="numeric" pattern="[0-9]*" class="mpv mpcn" data-mbcn="' + i + '" data-k="mb|cn|' + i + '" value="' + x.crew + '" aria-labelledby="' + id + 'c">' +
            '<button class="mpb mpbig" data-mbc="' + i + '|1" aria-label="' + nm + ' one more person">+</button></div>' +
            '<span class="mpn">' + was(i, "crew", String) + "</span></div>" +
            "</div>"
          );
        })
        .join("") +
      (bsh.length < 3 ? '<button class="btn mbadd" data-mbadd="1">+ Add a shift <span class="sub">(splits the last shift\'s hours in half)</span></button>' : "") +
      "</section>";
    var n = plCount(date);
    var h =
      '<div class="mpday">' +
      (di > 0 ? '<button class="btn" data-mpday="-1">&lsaquo; ' + dayname(ds[di - 1]) + "</button>" : "<span></span>") +
      "<h2>Plan for " + dayname(date) + " " + pretty(date).slice(0, 5) + "</h2>" +
      (di >= 0 && di < ds.length - 1 ? '<button class="btn" data-mpday="1">' + dayname(ds[di + 1]) + " &rsaquo;</button>" : "<span></span>") +
      "</div>" +
      '<div class="mphint">Change a start time or the number of people, then tap <b>Save changes</b>.</div>';
    if (!L.length) return h + '<div class="card note-card">Nothing scheduled on ' + pretty(date) + ".</div>";
    h += '<div class="mpw">' + cards + "</div>";
    h +=
      '<div class="mpbar' + (n ? " on" : "") + '" role="region" aria-label="Day totals">' +
      '<div class="mptot"><span>Total: <b>' + fmt(T.ppl) + "</b> people</span><span>Labor: <b>$" + fmt(Math.round(T.cost)) + "</b></span></div>" +
      (n
        ? '<div class="mpact"><button class="btn mpbtn" data-mpdiscard="1">Cancel</button><button class="btn pri mpbtn" data-mpsave="1">Save changes (' + n + ")</button></div>"
        : '<div class="mpcnt0">No changes</div>') +
      "</div>";
    return h;
  }
  function plSave(d) {
    var dr = plDraft(d),
      before = {};
    S.lab = S.lab || {};
    Object.keys(dr).forEach(function (l) {
      var k = d + "|" + l,
        o = dr[l];
      before[k] = { o: k in S.off ? S.off[k] : undefined, j: k in S.lab ? S.lab[k] : undefined };
      if (l === "BATCH") {
        var keep = o.sh.filter(function (x) {
            return x.crew > 0;
          }),
          nb = keep.length ? { sh: keep } : null;
        if (nb) S.lab[k] = nb;
        else delete S.lab[k];
        syncPush("j", k, nb);
        return;
      }
      if (o.st != null) {
        var no = plOffFor(l, d, o.st);
        if (no) S.off[k] = no;
        else delete S.off[k];
        syncPush("o", k, no);
      }
      if (o.crew != null || o.crews != null) {
        var nj = plLabFor(d, l, o, plBaseCrew(d, l));
        if (nj) S.lab[k] = nj;
        else delete S.lab[k];
        syncPush("j", k, nj);
      }
    });
    var n = plCount(d);
    PLN.dr = {};
    save();
    applyAll();
    render();
    toast("Saved. Everyone sees the new plan.", function () {
      Object.keys(before).forEach(function (k) {
        var b = before[k];
        if (!/\|BATCH$/.test(k)) {
          if (b.o === undefined) delete S.off[k];
          else S.off[k] = b.o;
          syncPush("o", k, b.o === undefined ? null : b.o);
        }
        if (b.j === undefined) delete S.lab[k];
        else S.lab[k] = b.j;
        syncPush("j", k, b.j === undefined ? null : b.j);
      });
      save();
      applyAll();
      render();
    });
  }
  onClick(function (e) {
    var t = e.target.closest && e.target.closest("[data-mps],[data-mpc],[data-mpsh],[data-mpsave],[data-mpdiscard],[data-mpday],[data-mbs],[data-mbc],[data-mbh],[data-mbadd],[data-mbdel]");
    if (!t) return;
    var d = curDate(),
      p;
    if (t.dataset.mps) {
      p = t.dataset.mps.split("|");
      var dr = plDraft(d)[p[0]] || {},
        st0 = dr.st != null ? dr.st : plSaved(d, p[0]).st;
      plSet(d, p[0], "st", Math.round((st0 + +p[1]) / 5) * 5);
    } else if (t.dataset.mpc) {
      p = t.dataset.mpc.split("|");
      var dc = plDraft(d)[p[0]] || {},
        c0 = dc.crew != null ? dc.crew : plSaved(d, p[0]).crew;
      plSet(d, p[0], "crew", Math.max(1, Math.min(60, c0 + +p[1])));
    } else if (t.dataset.mbs || t.dataset.mbh || t.dataset.mbc) {
      p = (t.dataset.mbs || t.dataset.mbh || t.dataset.mbc).split("|");
      var bi = +p[0],
        bx = batchNow(d)[bi];
      if (!bx) return;
      if (t.dataset.mbs) batchSet(d, bi, "st", Math.round((bx.st + +p[1]) / 5) * 5);
      else if (t.dataset.mbh) batchSet(d, bi, "hrs", Math.max(0.5, Math.min(16, bx.hrs + +p[1])));
      else batchSet(d, bi, "crew", Math.max(0, Math.min(60, bx.crew + +p[1])));
    } else if (t.dataset.mbadd) {
      batchAdd(d);
    } else if (t.dataset.mbdel) {
      batchDel(d, +t.dataset.mbdel);
    } else if (t.dataset.mpsh) {
      p = t.dataset.mpsh.split("|");
      plSet(d, p[0], "crews", +p[1]);
    } else if (t.dataset.mpsave) plSave(d);
    else if (t.dataset.mpdiscard) {
      PLN.dr = {};
      render();
    } else if (t.dataset.mpday) {
      var ds = allDates(),
        i = ds.indexOf(d) + +t.dataset.mpday;
      if (ds[i]) {
        $("date").value = ds[i];
        render();
      }
    }
  });
  document.addEventListener("change", function (e) {
    var t = e.target;
    if (!t.dataset) return;
    if (t.dataset.mpst) {
      var m = shiftMin(t.value);
      if (m != null) plSet(curDate(), t.dataset.mpst, "st", m);
    } else if (t.dataset.mbst != null && t.dataset.mbst !== "") {
      var bm = shiftMin(t.value);
      if (bm != null) batchSet(curDate(), +t.dataset.mbst, "st", bm);
    } else if (t.dataset.mbhn != null && t.dataset.mbhn !== "") {
      var bhv = Math.round(parseFloat(t.value) * 4) / 4;
      if (bhv > 0 && bhv <= 16) batchSet(curDate(), +t.dataset.mbhn, "hrs", bhv);
      else render();
    } else if (t.dataset.mbcn != null && t.dataset.mbcn !== "") {
      var bn = parseInt(t.value, 10);
      if (bn >= 0 && bn <= 60) batchSet(curDate(), +t.dataset.mbcn, "crew", bn);
      else render();
    } else if (t.dataset.mpcn) {
      var v = parseInt(t.value, 10);
      if (v >= 1 && v <= 60) plSet(curDate(), t.dataset.mpcn, "crew", v);
      else render();
    }
  });
  window.addEventListener("beforeunload", function (e) {
    if (PLN.d && plCount(PLN.d)) {
      e.preventDefault();
      e.returnValue = "";
    }
  });
  // ---------- Crew page (lines.html): read-only, which lines run each day this week and when
  var CW = { off: 0 };
  function buildCrewWeek() {
    var td = opDay(),
      mon = addDays(mondayOf(td), 7 * CW.off),
      days = [],
      h = "";
    for (var i = 0; i < 7; i++) {
      var d = addDays(mon, i),
        any = TRACKED.some(function (l) {
          return runsSorted(l, d).length;
        });
      if (i < 5 || any) days.push(d);
    }
    h +=
      '<div class="cwhead"><button class="btn cwnav" data-cwk="-1">&lsaquo; Last week</button><div><h2>Lines running</h2><div class="cwsub">Week of ' +
      pretty(mon).slice(0, 5) + " &middot; updated " + clock(nowRel(td)) + "</div></div>" +
      '<button class="btn cwnav" data-cwk="1">Next week &rsaquo;</button></div>' +
      (CW.off ? '<div class="cwback"><button class="btn sm" data-cwk="0">Back to this week</button></div>' : "");
    h += '<div class="cwgrid">';
    days.forEach(function (d) {
      var rows = TRACKED.map(function (l) {
          var rs = runsSorted(l, d);
          if (!rs.length) return { l: l, on: false };
          return { l: l, on: true, s: rs[0].s, e: Math.max.apply(null, rs.map(pend)) };
        }),
        on = rows.filter(function (r) {
          return r.on;
        }).sort(function (a, b) {
          return a.s - b.s;
        }),
        off = rows.filter(function (r) {
          return !r.on;
        }),
        isT = d === td;
      h +=
        '<section class="card cwday' + (isT ? " cwtoday" : "") + (d < td ? " cwpast" : "") + '" aria-label="' + dayname(d) + '">' +
        '<div class="cwdh"><b>' + ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"][new Date(d + "T12:00:00").getDay()] + "</b><span>" + pretty(d).slice(0, 5) + (isT ? ' <i class="cwt">TODAY</i>' : "") + "</span></div>" +
        (on.length
          ? on
              .map(function (r) {
                return '<div class="cwl on"><b>' + r.l + '</b><span>' + clock(r.s) + " &ndash; " + clock(r.e) + "</span></div>";
              })
              .join("")
          : '<div class="cwnone">No lines running</div>') +
        (on.length && off.length
          ? '<div class="cwoff">Not running: ' + off.map(function (r) {
              return r.l;
            }).join(", ") + "</div>"
          : "") +
        "</section>";
    });
    return h + "</div>";
  }
  onClick(function (e) {
    var t = e.target.closest && e.target.closest("[data-cwk]");
    if (!t) return;
    var v = +t.dataset.cwk;
    CW.off = v === 0 ? 0 : CW.off + v;
    render();
  });
  // the views bar at the top of every page: highlight the page you're on
  (function () {
    var f = (location.pathname.split("/").pop() || "index.html").replace(/\.html$/, "");
    if (f === "hub") f = "index";
    if (f === "practice-lite") f = "lite";
    document.querySelectorAll(".vnav a").forEach(function (a) {
      if (a.dataset.vn === f) {
        a.classList.add("on");
        a.setAttribute("aria-current", "page");
      }
    });
  })();
  // ---------- Hub (index.html): pick your view; below it, today's Board to look at (no buttons)
  function hubHtml() {
    var card = function (href, t, pill, tabs, d) {
      return (
        '<a class="hubc" href="' + href + '"><span class="hubt"><b>' + t + '</b><i>' + pill + "</i></span>" +
        '<span class="hubtabs">' + tabs.map(function (x) {
          return "<span>" + x + "</span>";
        }).join("") + "</span><span class=\"hubd\">" + d + '</span><span class="hubgo">Open &rarr;</span></a>'
      );
    };
    return (
      '<div class="hubw"><h2 class="hubh">Hourly Tracker &middot; Plant 1730</h2><div class="hubs">Pick your view</div><div class="hubg">' +
      card("lite.html", "Manager", "PLAN THE DAY", ["Today", "Week", "Plan"], "Are we on track, the week at a glance, and tomorrow's start times and people (lines and batching).") +
      card("supervisor.html", "Supervisor", "RUN THE FLOOR", ["Board", "Schedule", "Huddle"], "Type what each product made, note the speed it ran, tick runs done, log lost-hour reasons and startups, run the huddle.") +
      card("ci.html", "CI", "IMPROVE", ["Board", "Line speeds", "Actions", "Trends", "Labor", "Full schedule", "Demand"], "Line-speed notes and suggested changes, actions, and all the data to analyze.") +
      '</div><div class="hubl"><a class="hubcrew" href="lines.html">Lines running this week <span>(for everyone)</span> &rarr;</a>' +
      '<span class="hubmore"><a href="full.html">All tabs</a> &middot; <a href="practice-lite.html">Practice: manager</a> &middot; <a href="practice.html">Practice: supervisor / CI</a></span></div></div>' +
      '<h3 class="gh hubbh">Board right now <span class="sub u-fw4">view only &middot; open Supervisor to enter anything</span></h3>'
    );
  }
  function buildMgrToday(date) {
    if (!date) return '<div class="card note-card">No schedule loaded yet.</div>';
    var L = TRACKED.map(function (l) {
      return mgrLine(l, date);
    }).filter(Boolean);
    if (!L.length) return '<div class="card note-card">Nothing scheduled on ' + pretty(date) + ".</div>";
    var T = { need: 0, made: 0, left: 0, behind: 0 },
      wk = mgrWeekTotals(date);
    L.forEach(function (x) {
      T.need += x.need;
      T.made += x.made;
      T.left += x.left;
      if (x.dev >= 1 && !x.finished) T.behind++;
    });
    var pc = T.need ? Math.min(100, (100 * T.made) / T.need) : 0;
    var h =
      '<div class="mtop"><div class="mbig"><span class="lab">TODAY &middot; ' +
      dayname(date) +
      " " +
      pretty(date).slice(0, 5) +
      "</span><b>" +
      Math.round(pc) +
      '% done</b><div class="mbar"><i style="width:' +
      pc.toFixed(1) +
      '%"></i></div><span>' +
      fmt(rnd(T.made)) +
      " of " +
      fmt(rnd(T.need)) +
      " cases made &middot; <b>" +
      fmt(rnd(T.left)) +
      " left</b></span></div>" +
      '<div class="mkp"><span class="lab">LINES BEHIND</span><b class="' +
      (T.behind ? "bad" : "ok") +
      '">' +
      T.behind +
      " of " +
      L.length +
      "</b></div>" +
      '<div class="mkp"><span class="lab">THIS WEEK</span><b>' +
      (wk.need ? Math.round((100 * wk.made) / wk.need) : 0) +
      "% done</b><span>" +
      fmt(rnd(wk.left)) +
      " cases left</span></div></div>";
    h += attnHtml(date, true);
    h +=
      '<div class="mgrid">' +
      L.map(function (x) {
        var cls = x.finished ? "ok" : x.dev >= 1 ? (x.ls.cls === "on" ? "warn" : "bad") : "ok",
          pcl = x.need ? Math.min(100, (100 * x.made) / x.need) : 0,
          r = x.cur >= 0 ? x.runs[x.cur] : null,
          nx = x.nxt >= 0 ? x.runs[x.nxt] : null;
        var stat = x.finished
          ? "Done for the day"
          : x.ls.cls === "none" && x.made < 0.5
            ? "Not started"
            : Math.abs(x.dev) < 1
              ? "On schedule"
              : x.dev > 0
                ? fmtMin(x.dev) + " behind"
                : fmtMin(-x.dev) + " ahead";
        var h2 =
          '<div class="card mline m-' + cls + '"><div class="mh"><b>' + x.l + '</b><span class="mst">' + stat + "</span></div>";
        h2 +=
          '<div class="mbar sm"><i style="width:' +
          pcl.toFixed(1) +
          '%"></i></div><div class="mrow"><span><b>' +
          fmt(rnd(x.made)) +
          "</b> of " +
          fmt(rnd(x.need)) +
          " made (" +
          Math.round(pcl) +
          "%)</span><span><b>" +
          fmt(rnd(x.left)) +
          "</b> left</span></div>";
        h2 +=
          '<div class="mrow sub"><span>' +
          x.doneN +
          " of " +
          x.runs.length +
          " runs done</span><span>" +
          (x.finished ? "" : "finish ~" + clock(x.eta) + (Math.abs(x.dev) >= 1 ? " (plan " + clock(x.end) + ")" : "")) +
          "</span></div>";
        if (r) {
          var i = x.cur,
            mr = x.res.hours[NH - 1].A[i],
            rp = r.need ? Math.min(100, (100 * mr) / r.need) : 0,
            rt = rateOf(x.l, r.item);
          h2 +=
            '<div class="mnow"><span class="lab">RUNNING NOW</span><div><b>' +
            esc(k6(r.item)) +
            "</b> " +
            esc((r.name || "").slice(0, 40)) +
            '</div><div class="mbar xs"><i style="width:' +
            rp.toFixed(1) +
            '%"></i></div><div class="mrow sub"><span>' +
            fmt(rnd(mr)) +
            " of " +
            fmt(rnd(r.need)) +
            " cases</span><span>" +
            clock(r.s) +
            " &ndash; " +
            clock(pend(r)) +
            "</span></div>" +
            (rt && rt.rate != null
              ? '<div class="sub">target speed ' +
                fmt(rt.rate) +
                " units/min" +
                (r.std && rt.cph && Math.abs(r.std / rt.cph - 1) >= 0.05
                  ? ' &middot; <span class="shifted">schedule uses ' +
                    fmt(rnd(r.std)) +
                    " cases/h vs " +
                    fmt(rnd(rt.cph)) +
                    "</span>"
                  : "") +
                "</div>"
              : "") +
            "</div>";
        }
        if (nx)
          h2 +=
            '<div class="mnext"><span class="lab">' +
            (r ? "NEXT" : "UP NEXT") +
            "</span> " +
            clock(nx.s) +
            " &middot; <b>" +
            esc(k6(nx.item)) +
            "</b> " +
            esc((nx.name || "").slice(0, 34)) +
            "</div>";
        var sc = suChip(x.l, date, true);
        if (sc) h2 += '<div class="msu"><span class="lab">STARTUP</span>' + sc + "</div>";
        var ns = mgrNotes(x.l, date, x.runs);
        h2 +=
          '<div class="mnotes"><span class="lab">SPEED NOTES</span>' +
          (ns.length
            ? ns
                .slice(0, 3)
                .map(function (q) {
                  return (
                    '<div class="mnote"><b>' +
                    esc(q.k) +
                    "</b> " +
                    (q.n.sug ? '<span class="tg">change</span> ' + esc(q.n.sug) : "") +
                    (q.n.why ? (q.n.sug ? "<br>" : "") + '<span class="tg why">why not at speed</span> ' + esc(q.n.why) : "") +
                    "</div>"
                  );
                })
                .join("") +
              (ns.length > 3 ? '<div class="sub">+' + (ns.length - 3) + " more on Full view &rarr; Line speeds</div>" : "")
            : '<div class="sub">none for today\'s products</div>') +
          (r
            ? '<button class="lk" data-mnote="' +
              x.l +
              "|" +
              k6(r.item) +
              '">' +
              ((S.rnote || {})[x.l + "|" + k6(r.item)] ? "edit" : "add") +
              " note for " +
              esc(k6(r.item)) +
              "</button>"
            : "") +
          "</div>";
        return h2 + "</div>";
      }).join("") +
      "</div>";
    return h;
  }
  function mgrWeekTotals(date) {
    var mon = mondayOf(date),
      o = { need: 0, made: 0, left: 0 };
    for (var i = 0; i < 7; i++) {
      var d = addDays(mon, i);
      TRACKED.forEach(function (l) {
        var x = mgrLine(l, d);
        if (x) {
          o.need += x.need;
          o.made += x.made;
          o.left += x.left;
        }
      });
    }
    return o;
  }
  function buildMgrWeek(date) {
    var mon = mondayOf(date || opDay()),
      days = [0, 1, 2, 3, 4, 5, 6].map(function (i) {
        return addDays(mon, i);
      }),
      today = opDay(),
      T = { need: 0, made: 0, left: 0 };
    var h = '<div class="mtop"><div class="mbig"><span class="lab">WEEK OF ' + pretty(mon).slice(0, 5) + "</span>",
      rows = "",
      col = days.map(function () {
        return { need: 0, made: 0 };
      });
    TRACKED.forEach(function (l) {
      var xs = days.map(function (d) {
        return mgrLine(l, d);
      });
      if (!xs.some(Boolean)) return;
      var t = { need: 0, made: 0, left: 0 };
      rows +=
        '<tr><td class="ln"><b>' +
        l +
        "</b></td>" +
        xs
          .map(function (x, i) {
            if (!x) return '<td class="c-none"></td>';
            t.need += x.need;
            t.made += x.made;
            t.left += x.left;
            col[i].need += x.need;
            col[i].made += x.made;
            var p = x.need ? (100 * x.made) / x.need : 0,
              fut = days[i] > today,
              isT = days[i] === today && !x.finished,
              cl = fut
                ? "c-mut"
                : isT
                  ? x.dev < 1
                    ? "c-ok"
                    : x.dev < 60
                      ? "c-warn"
                      : "c-bad"
                  : p >= 95
                    ? "c-ok"
                    : p >= 85
                      ? "c-warn"
                      : "c-bad"; // today is judged on schedule, not on the whole day
            return (
              '<td class="' +
              cl +
              '" data-fday="' +
              days[i] +
              '" style="cursor:pointer"><b class="u-in">' +
              (fut ? fmt(rnd(x.need)) : Math.round(p) + "%") +
              '</b><span class="sub u-db">' +
              (fut
                ? "planned"
                : isT
                  ? Math.abs(x.dev) < 1
                    ? "on schedule"
                    : fmtMin(Math.abs(x.dev)) + (x.dev > 0 ? " behind" : " ahead")
                  : fmt(rnd(x.left)) + " left") +
              "</span></td>"
            );
          })
          .join("") +
        '<td><b class="u-in">' +
        (t.need ? Math.round((100 * t.made) / t.need) : 0) +
        '%</b><span class="sub u-db">' +
        fmt(rnd(t.left)) +
        " left</span></td></tr>";
      T.need += t.need;
      T.made += t.made;
      T.left += t.left;
    });
    var pc = T.need ? Math.min(100, (100 * T.made) / T.need) : 0;
    h +=
      "<b>" +
      Math.round(pc) +
      '% done</b><div class="mbar"><i style="width:' +
      pc.toFixed(1) +
      '%"></i></div><span>' +
      fmt(rnd(T.made)) +
      " of " +
      fmt(rnd(T.need)) +
      " cases &middot; <b>" +
      fmt(rnd(T.left)) +
      " left</b></span></div></div>";
    if (!rows) return h + '<div class="card note-card">Nothing scheduled this week.</div>';
    h +=
      '<div class="card tw"><table class="ov"><tr><th>LINE</th>' +
      days
        .map(function (d) {
          return "<th" + (d === today ? ' class="now"' : "") + ">" + dayname(d) + " " + pretty(d).slice(0, 5) + "</th>";
        })
        .join("") +
      "<th>WEEK</th></tr>" +
      rows +
      '<tr><td class="ln">ALL</td>' +
      col
        .map(function (c, i) {
          return c.need
            ? '<td><b class="u-in">' +
                (days[i] > today ? fmt(rnd(c.need)) : Math.round((100 * c.made) / c.need) + "%") +
                "</b></td>"
            : "<td></td>";
        })
        .join("") +
      '<td><b class="u-in">' +
      Math.round(pc) +
      "%</b></td></tr></table></div>";
    h +=
      '<div class="leg" style="margin:8px 2px"><span class="c-ok">95%+ made</span><span class="c-warn">85-95%</span><span class="c-bad">under 85%</span><span class="c-mut">later this week (planned cases)</span></div>';
    // all speed notes on this week's products
    var seen = {},
      ns = [];
    days.forEach(function (d) {
      TRACKED.forEach(function (l) {
        allRunsOf(l, d).forEach(function (r) {
          var k = l + "|" + k6(r.item);
          if (seen[k]) return;
          seen[k] = 1;
          var n = (S.rnote || {})[k];
          if (n && (n.sug || n.why)) ns.push({ l: l, k: k6(r.item), name: r.name, n: n });
        });
      });
    });
    ns.sort(function (a, b) {
      return (b.n.at || 0) - (a.n.at || 0);
    });
    h +=
      '<h3 class="gh">Speed notes for this week\'s products</h3>' +
      (ns.length
        ? '<div class="card" style="padding:4px 14px">' +
          ns
            .map(function (q) {
              return (
                '<div class="mnote" style="padding:8px 0;border-top:1px solid var(--line)"><span class="pl c-mut">' +
                q.l +
                "</span> <b>" +
                esc(q.k) +
                "</b> " +
                esc((q.name || "").slice(0, 36)) +
                (q.n.sug ? '<div><span class="tg">change</span> ' + esc(q.n.sug) + "</div>" : "") +
                (q.n.why ? '<div><span class="tg why">why not at speed</span> ' + esc(q.n.why) + "</div>" : "") +
                (q.n.at
                  ? '<div class="sub">' +
                    new Date(q.n.at).toLocaleString("en-US", {
                      month: "numeric",
                      day: "numeric",
                      hour: "numeric",
                      minute: "2-digit"
                    }) +
                    "</div>"
                  : "") +
                "</div>"
              );
            })
            .join("") +
          "</div>"
        : '<div class="card note-card">No speed notes yet. Add them from a line card (Today) or on Full view &rarr; Line speeds.</div>');
    return h;
  }
  function noteDialog(l, k) {
    var n = (S.rnote || {})[l + "|" + k] || {},
      rt = rateOf(l, k);
    modal(
      '<div style="display:flex;justify-content:space-between;align-items:center"><h3>' +
        l +
        " &middot; " +
        esc(k) +
        '</h3><button class="btn" data-close="1">Close</button></div><div class="sub u-mb8">' +
        esc(rt ? rt.name : "") +
        (rt && rt.rate != null ? " &middot; target " + fmt(rt.rate) + " units/min" : "") +
        "</div>" +
        '<div class="spt"><label>SUGGESTED SPEED CHANGE<textarea rows="3" id="mnSug">' +
        esc(n.sug || "") +
        '</textarea></label><label>WHY WE ARE NOT RUNNING AT THIS SPEED<textarea rows="3" id="mnWhy">' +
        esc(n.why || "") +
        "</textarea></label></div>" +
        '<div style="display:flex;gap:8px;margin-top:10px"><button class="btn pri" data-mnsave="' +
        l +
        "|" +
        k +
        '">Save</button></div>'
    );
  }
  var LAST = { t: "", m: "" };
  function sigNow() {
    return (
      tab +
      "|" +
      curDate() +
      "|" +
      LT.wk +
      "|" +
      LT.ins +
      "|" +
      LT.line +
      "|" +
      SP.line +
      "|" +
      LB.wk +
      "|" +
      TX.m +
      "|" +
      DM.view +
      "|" +
      DM.sec +
      "|" +
      FS.sec +
      "|" +
      TR.sec
    );
  }
  // counts of waiting work on the tabs: open/overdue actions, and what needs attention today
  var ATC = { k: "", n: 0 };
  function attnCount(d) {
    var k = DV + "|" + d + "|" + Math.floor(Date.now() / 60000);
    if (ATC.k !== k) {
      ATC.k = k;
      try {
        ATC.n = attnItems(d).filter(function (x) {
          return x.sev >= 2;
        }).length;
      } catch (e) {
        ATC.n = 0;
      }
    }
    return ATC.n;
  }
  function tabBadge(name) {
    if (name === "Actions") {
      var td = opDay(),
        o = 0,
        od = 0;
      Object.keys(S.act || {}).forEach(function (k) {
        var a = S.act[k];
        if (a.st !== "done") {
          o++;
          if (a.due && a.due < td) od++;
        }
      });
      return od
        ? '<span class="bdg bad" title="' + od + " overdue of " + o + ' open">' + od + "</span>"
        : o
          ? '<span class="bdg" title="' + o + ' open">' + o + "</span>"
          : "";
    }
    if ((name === "Board" || name === "Today") && attnOK()) {
      var d = curDate();
      if (!d || d !== opDay()) return "";
      var n = attnCount(d);
      return n ? '<span class="bdg warn" title="' + n + ' need attention">' + n + "</span>" : "";
    }
    return "";
  }
  // accessible names for controls built in HTML strings, and keyboard access to scrolling tables
  function a11yFix(root) {
    root = root || document;
    root
      .querySelectorAll("select:not([aria-label]),input:not([aria-label]):not([type=hidden]):not([type=file])")
      .forEach(function (el) {
        if (el.id && document.querySelector('label[for="' + el.id + '"]')) return;
        var lb = el.closest("label");
        if (lb && lb.textContent.trim()) return;
        var pv = el.previousElementSibling,
          t =
            el.getAttribute("title") ||
            el.getAttribute("placeholder") ||
            (pv && pv.tagName === "LABEL" ? pv.textContent : "") ||
            (el.dataset && (el.dataset.k || "")) ||
            el.id ||
            "value";
        el.setAttribute("aria-label", String(t).trim().slice(0, 80));
      });
    root.querySelectorAll("button:not([aria-label])").forEach(function (b) {
      if (!b.textContent.trim()) b.setAttribute("aria-label", b.getAttribute("title") || "button");
    });
    root.querySelectorAll(".tw,.pwrap").forEach(function (w) {
      if (w.scrollWidth > w.clientWidth + 2 && !w.hasAttribute("tabindex")) {
        var pv = w.previousElementSibling;
        w.setAttribute("tabindex", "0");
        w.setAttribute("role", "region");
        w.setAttribute("aria-label", (pv && /^H\d$/.test(pv.tagName) ? pv.textContent : "Scrollable table").trim().slice(0, 60));
      }
    });
  }
  function render() {
    rT = null;
    var ae = document.activeElement,
      fk = null,
      fpos = 0;
    if (ae && ae.dataset && ae.dataset.k) {
      fk = ae.dataset.k;
      try {
        fpos = ae.selectionStart;
      } catch (e) {}
    }
    var date = curDate(),
      t = thr(),
      th = "";
    roleTabs()
.forEach(function (x) {
      th +=
        '<button class="tab' +
        (x[0] === tab ? " on" : "") +
        x[1] +
        '" data-tab="' +
        x[0] +
        '"' +
        (x[0] === tab ? ' aria-current="page"' : "") +
        ">" +
        x[0] +
        tabBadge(x[0]) +
        "</button>";
    });
    if (th !== LAST.t) {
      $("tabs").innerHTML = th;
      LAST.t = th;
    }
    var h = "";
    if (tab === "Today") h = LITE ? buildMgrToday(date) : buildToday(date);
    else if (tab === "Week") h = LITE ? buildMgrWeek(date) : buildWeek(date);
    else if (tab === "Insights") h = buildInsights();
    else if (tab === "Trends") h = buildTrends2();
    else if (tab === "Demand") h = buildDemand();
    else if (tab === "Line speeds") h = buildSpeeds();
    else if (tab === "Labor") h = buildLabor();
    else if (tab === "Actions") h = buildActions();
    else if (tab === "Plan") h = buildPlan(date);
    else if (tab === "Lines") h = buildCrewWeek();
    else if (tab === "Huddle") h = buildHuddle(date);
    else if (!date)
      h =
        '<div class="card welcome"><h2>Waiting for the schedule</h2><p class="sub" style="font-size:15px">It loads by itself from schedule.json. Or open Settings (gear) and choose the weekly workbook.</p>' +
        (schedErr ? '<p class="sub u-bad">' + esc(schedErr) + "</p>" : "") +
        "</div>";
    else if (tab === "Schedule") h = buildSchedule(date);
    else if (tab === "Board") h = ROLE === "hub" ? hubHtml() + '<div class="hubro" aria-label="Board, read only">' + buildBoard(date).replace(/^<h2>Board<\/h2>/, "") + "</div>" : buildBoard(date);
    else if (tab === "Full schedule") h = buildFull(date);
    else h = buildBoard(date);
    var same = h === LAST.m;
    if (!same) {
      var sy = window.scrollY,
        fresh0 = sigNow() !== lastSig,
        mn = $("main"),
        keep = fresh0 ? null : uiState(mn);
      mn.innerHTML = h;
      LAST.m = h;
      if (keep) uiRestore(mn, keep);
      if (!fresh0 && Math.abs(window.scrollY - sy) > 1) window.scrollTo(0, sy);
    }
    pendR = false;
    statusLabel();
    if (!same) {
      polish();
      document.querySelectorAll(".pwrap").forEach(function (w) {
        w.scrollLeft = w.scrollWidth;
      });
    }
    try {
      a11yFix($("main"));
    } catch (e) {}
    document.body.classList.add("ready");
    if (fk) {
      var e = document.querySelector('[data-k="' + fk + '"]');
      if (e) {
        e.focus();
        try {
          e.setSelectionRange(fpos, fpos);
        } catch (x) {}
      }
    }
  }
  function later(ms) {
    clearTimeout(rT);
    rT = setTimeout(render, ms || 900);
  }
  function hm(s) {
    var m = /(\d{2}):(\d{2})$/.exec(s || "");
    if (!m) return "";
    var h = +m[1];
    return (h % 12 || 12) + ":" + m[2] + (h >= 12 ? " PM" : " AM");
  }
  function statusLabel() {
    var p = $("l2lpill"),
      chk = l2lAt ? l2lAt.toLocaleTimeString("en-US", { hour: "numeric", minute: "2-digit" }) : "",
      cls = "",
      txt;
    if (pulling) txt = "L2L: checking...";
    else if (l2lErr && !feedUpdated) {
      cls = "bad";
      txt = "L2L problem";
    } else if (l2lErr) {
      cls = "warn";
      txt = "L2L " + hm(feedUpdated) + " (problem)";
    } else if (l2lAt) {
      var fa = feedUpdated ? (Date.now() - new Date(feedUpdated.replace(" ", "T")).getTime()) / 60000 : 0;
      if (fa > 15 && fa < 1440 * 3) {
        cls = "warn";
        txt = "L2L " + hm(feedUpdated) + " · " + fmtMin(fa) + " old";
      } else {
        cls = "ok";
        txt = "L2L " + hm(feedUpdated);
      }
    } else txt = "L2L: no data yet";
    if (window.TRAIN) {
      cls = "ok";
      txt = "Practice day · L2L simulated";
    }
    p.className = "stat l2l" + (cls ? " " + cls : "");
    p.lastChild.textContent = txt;
    p.setAttribute("aria-label", txt + " (open settings)");
    var d = curDate(),
      t = [],
      miss = Object.keys(MISSING[d] || {});
    if (l2lErr) t.push([1, "Problem: " + l2lErr]);
    if (l2lSrc === "live") t.push([0, "L2L source: pulled live from L2L just now (Refresh L2L pulls again)."]);
    else if (l2lSrc === "file")
      t.push([
        0,
        "L2L source: the l2l.json file from GitHub (updated by the 5-minute job, which can run late)." +
          (SYNC.on && l2lLiveErr ? " Live pull not available: " + l2lLiveErr : "")
      ]);
    if (schedErr && !allDates().length) t.push([1, "Schedule: " + schedErr]);
    t.push([
      0,
      "Counts: L2L fills every product automatically. A number typed in the app (run total or hour) replaces L2L for that product until it is cleared."
    ]);
    if (l2lAt && !l2lErr) t.push([0, "L2L (reference) last changed " + hm(feedUpdated) + ", checked " + chk + "."]);
    if (miss.length) t.push([0, "Units per case needed for: " + miss.sort().join(", ") + " (Settings > Units per case)"]);
    TRACKED.forEach(function (line) {
      var st = STATS[d + "|" + line];
      if (st && st.records) {
        var x = line + ": " + st.records + " L2L records, " + st.used + " used";
        [
          ["by_schedule", "matched to the schedule by time"],
          ["blank_actual", "blank actual"],
          ["no_code", "no product code"],
          ["no_time", "bad time"],
          ["no_units", "hours waiting for units per case"],
          ["off_schedule", "hours whose product is not on the schedule"]
        ].forEach(function (q) {
          if (st[q[0]]) x += ", " + st[q[0]] + " " + q[1];
        });
        t.push([0, x]);
      }
    });
    t.push([
      SYNC.err ? 1 : 0,
      SYNC.on
        ? SYNC.err
          ? "Shared entries: " + SYNC.err
          : "Shared entries: on, last checked " +
            (SYNC.at ? SYNC.at.toLocaleTimeString("en-US", { hour: "numeric", minute: "2-digit" }) : "...") +
            " (typed actuals, notes, ticks and schedules loaded in the app are the same on every device; " +
            Object.keys(S.plans).length +
            " schedule day(s) on this device)"
        : "Shared entries: off, so typed entries stay in this browser only (see SETUP, part E)"
    ]);
    $("foot").textContent = SYNC.on
      ? "Entries are shared across devices."
      : "Entries (actuals you type, notes, ticks) save in this browser only.";
    $("stats").innerHTML = t
      .map(function (x) {
        return "<div" + (x[0] ? ' class="bad"' : "") + ">" + esc(x[1]) + "</div>";
      })
      .join("");
  }
  function untimedLine(line, date, all) {
    var sched = 0;
    all.forEach(function (r) {
      sched += r.need;
    });
    var wbm = dayWb(line, date),
      mm = dayMadeUntimed(line, date),
      has = IDX[line] && (IDX[line][date] || IDX[line][addDays(date, 1)]);
    if (wbm > 0) {
      mm = { cases: rnd(wbm), missing: [] };
      has = true;
    }
    var h =
      "<h2>" +
      line +
      " &middot; " +
      pretty(date) +
      '</h2><div class="card note-card u-mt10"><b>Daily totals only.</b> This older schedule has no start/end times, so there is no hourly view. See the Trends tab for the history.<br><br>';
    h += "Planned: <b>" + fmt(rnd(sched)) + " cases</b> in " + all.length + " run" + (all.length === 1 ? "" : "s") + ". ";
    h += has
      ? "Made (" +
        (wbm > 0 ? "from the workbook" : "from L2L, whole plant day") +
        "): <b>" +
        fmt(mm.cases) +
        " cases</b>" +
        (sched > 0 ? " (" + Math.round((100 * mm.cases) / sched) + "% of planned)" : "") +
        "." +
        (mm.missing.length ? " Units per case missing for " + mm.missing.join(", ") + "." : "")
      : "No saved L2L actuals for this day yet (Trends tab loads the history).";
    h += '</div><div class="card fs tw u-mt12">' + runTable(all, null) + "</div>";
    return h;
  }
  // ---- product colors: soft fill + stronger edge, used only to tell products apart (status colors stay for good/bad)
  var PFILL = ["#dbe7f6", "#fde4cf", "#dff1e3", "#efe0f5", "#f9f0c8", "#d9f0ee", "#f6dce2", "#e4e7d0", "#e1dff5", "#f0e3d3"];
  var PEDGE = ["#6c9bd0", "#e5a05c", "#5fb27a", "#a77bc4", "#d1b840", "#4aa8a0", "#d0788c", "#9aa35a", "#8a82cf", "#b98c5a"];
  function prodColor(item) {
    var k = k6(item) || String(item),
      n = 0;
    for (var i = 0; i < k.length; i++) n = (n * 31 + k.charCodeAt(i)) % 1000;
    return [PFILL[n % 10], PEDGE[n % 10]];
  }
  function lanes(runs) {
    // stack overlapping bars on separate lanes
    var ends = [],
      out = [];
    runs
      .map(function (r, ri) {
        return { r: r, ri: ri };
      })
      .sort(function (a, b) {
        return a.r.s - b.r.s;
      })
      .forEach(function (x) {
        var l = 0;
        while (ends[l] != null && ends[l] > x.r.s + 0.5) l++;
        ends[l] = pend(x.r);
        out[x.ri] = l;
      });
    return { lane: out, count: Math.max(1, ends.length) };
  }
  function barsHtml(line, date, runs, w0, span, now, live, click) {
    var L = lanes(runs),
      h = '<div class="tlt" style="height:' + (L.count * 34 + 6) + 'px">';
    for (var g = 1; g < span / 60; g++) h += '<u style="left:' + (g * 6000) / span + '%"></u>';
    runs.forEach(function (r, ri) {
      var s = Math.max(r.s, w0),
        e = Math.min(pend(r), w0 + span);
      if (e <= s) return;
      var made = madeOf(date, line, ri),
        pct = r.need > 0 ? Math.min(1, made / r.need) : 0,
        c = prodColor(r.item);
      h +=
        '<div class="tlb"' +
        (click ? ' data-gline="' + line + '"' : "") +
        ' style="left:' +
        ((s - w0) / span) * 100 +
        "%;width:" +
        ((e - s) / span) * 100 +
        "%;top:" +
        (L.lane[ri] * 34 + 4) +
        "px;background:" +
        c[0] +
        ";border-color:" +
        c[1] +
        '" title="' +
        esc(
          r.item +
            " " +
            r.name +
            " | " +
            clock(r.s) +
            " - " +
            clock(pend(r)) +
            " | " +
            fmt(rnd(made)) +
            " of " +
            fmt(rnd(r.need)) +
            " cases"
        ) +
        '"><i style="width:' +
        pct * 100 +
        "%;background:" +
        c[1] +
        '"></i><span>' +
        esc(r.item.slice(-4)) +
        " " +
        esc(r.name) +
        "</span></div>";
    });
    if (live && now >= w0 && now <= w0 + span)
      h += '<div class="tlnow" style="left:' + (((now - w0) / span) * 100).toFixed(1) + '%"></div>';
    return h + "</div>";
  }
  function hourHead(w0, n) {
    var h = '<div class="tlh" style="grid-template-columns:repeat(' + n + ',1fr)">';
    for (var i = 0; i < n; i++) h += "<div>" + hr(w0 + 60 * i) + "</div>";
    return h + "</div>";
  }
  var CURSEL = { k: "", h: 0 };
  // every line on one 24-hour board: the schedule as bars, with progress and a now marker
  function ganttHtml(date) {
    var lines = TRACKED.filter(function (l) {
      return runsSorted(l, date).length;
    });
    if (!lines.length) return "";
    var now = nowRel(date),
      live = DAY0 - 60 <= now && now <= DAY0 + NH * 60 + 120,
      H = capH();
    var h =
      '<h3 class="gh">Schedule board</h3><div class="sub u-mb6">Each bar is a run (colored by product); the dark fill is how much of it is made. Tap a bar to open that line.</div><div class="tw"><div class="gantt"><div class="gl"></div>' +
      hourHead(DAY0, 24) +
      '<div class="gr"></div>';
    lines.forEach(function (l) {
      var runs = runsSorted(l, date),
        u = Math.round((100 * lineHrs(l, date)) / H);
      h +=
        '<div class="gl"><b>' +
        l +
        "</b><small>" +
        u +
        "% of " +
        H +
        " h</small></div>" +
        '<div class="gt">' +
        barsHtml(l, date, runs, DAY0, NH * 60, now, live, true) +
        '</div><div class="gr"></div>';
    });
    return h + "</div></div>";
  }
  function buildBoard(date) {
    var h = '<h2>Board</h2><div class="sub" style="margin-bottom:4px">' + dayname(date) + " " + pretty(date) + "</div>";
    var g = attnHtml(date) + suStrip(date) + ganttHtml(date);
    if (
      !g &&
      !ALL.some(function (l) {
        return runsSorted(l, date).length;
      })
    )
      return h + buildOverview(date).replace(/^<h2>.*?<\/div>/, "");
    return (
      h +
      g +
      buildOverview(date).replace(/<h2>Overview<\/h2><div class="sub"[^>]*>.*?<\/div>/, '<h3 class="gh">Hourly results</h3>')
    );
  }
  function capacityHtml(date) {
    var H = capH(),
      mon = mondayOf(date),
      days = [];
    for (var i = 0; i < 7; i++) days.push(addDays(mon, i));
    var h =
        '<h3 class="gh">Capacity utilization</h3><div class="sub u-mb6">Scheduled hours (first run start to last run end, so changeovers and breaks count) vs what a line can run: ' +
        H +
        " h a day, 5 days a week (" +
        H * 5 +
        " h). Week of " +
        pretty(mon) +
        '.</div><div class="card tw"><table class="ov"><tr><th>LINE</th><th>THIS DAY (h)</th><th>OF ' +
        H +
        " h</th><th>WEEK (h)</th><th>OF " +
        H * 5 +
        " h</th></tr>",
      any = false,
      tD = 0,
      tW = 0;
    function bar(p) {
      return (
        '<td style="background:linear-gradient(90deg,#cfe3f8 ' +
        Math.min(100, p) +
        "%,#fff " +
        Math.min(100, p) +
        '%)"><b class="u-in">' +
        p.toFixed(0) +
        "%</b></td>"
      );
    }
    TRACKED.forEach(function (l) {
      var d = lineHrs(l, date),
        w = 0;
      days.forEach(function (x) {
        w += lineHrs(l, x);
      });
      tD += d;
      tW += w;
      if (d > 0 || w > 0) any = true;
      h +=
        '<tr><td class="ln">' +
        l +
        '</td><td><b class="u-in">' +
        d.toFixed(1) +
        "</b></td>" +
        bar((100 * d) / H) +
        '<td><b class="u-in">' +
        w.toFixed(1) +
        "</b></td>" +
        bar((100 * w) / (H * 5)) +
        "</tr>";
    });
    var n = TRACKED.length;
    h +=
      '<tr><td class="ln">ALL</td><td><b class="u-in">' +
      tD.toFixed(1) +
      "</b></td>" +
      bar((100 * tD) / (H * n)) +
      '<td><b class="u-in">' +
      tW.toFixed(1) +
      "</b></td>" +
      bar((100 * tW) / (H * 5 * n)) +
      "</tr></table></div>";
    return any ? h : "";
  }
  function buildOverview(date) {
    var lines = ALL.filter(function (l) {
      return runsSorted(l, date).length;
    });
    var h =
      '<h2>Overview</h2><div class="sub" style="margin-bottom:4px">' +
      dayname(date) +
      " " +
      pretty(date) +
      " &nbsp;&middot;&nbsp; every line, hour by hour</div>";
    if (!lines.length)
      return (
        h +
        '<div class="card note-card">' +
        (ALL.some(function (l) {
          return allRunsOf(l, date).length;
        })
          ? "This day comes from an older schedule without start/end times, so there is no hourly view. See the line tabs or Trends for daily totals."
          : "No schedule for this day.") +
        "</div>" +
        capacityHtml(date)
      );
    var t = thr(),
      sm = DAY0,
      now = nowRel(date),
      live = sm - 60 <= now && now <= sm + NH * 60 + 120,
      curH = live ? Math.floor((now - sm) / 60) : -1;
    var shown = viewHours(live, curH),
      groups = [rng(0, 12), rng(12, 24)].filter(function (g) {
        return shown.indexOf(g[0]) >= 0;
      }),
      results = {};
    lines.forEach(function (l) {
      results[l] = engine(l, date);
    });
    groups.forEach(function (grp) {
      h +=
        '<h3 class="gh">' +
        (grp[0] < 12 ? "1st" : "2nd") +
        " shift &nbsp; " +
        clock(sm + 60 * grp[0]) +
        " - " +
        clock(sm + 60 * (grp[grp.length - 1] + 1)) +
        '</h3><div class="card tw"><table class="ov"><tr><th>LINE</th>';
      grp.forEach(function (i) {
        h += '<th class="' + (i === curH ? "now" : "") + '">' + hr(sm + 60 * i) + "-" + hr(sm + 60 * i + 60) + "</th>";
      });
      h += "<th>SHIFT TOTAL</th><th>DAY STATUS</th></tr>";
      lines.forEach(function (l) {
        var res = results[l],
          tot = 0;
        h += '<tr><td class="ln">' + l + "</td>";
        grp.forEach(function (k) {
          var H = res.hours[k];
          tot += H.exp;
          var any = H.prods.some(function (q) {
              return q.act != null;
            }),
            ended = live && H.he <= now,
            cc = k === curH ? " cur" : "";
          if (H.exp < 0.5 && !any) {
            h += '<td class="c-none' + cc + '">&ndash;</td>';
            return;
          }
          var codes = H.prods.length ? H.prods[0].item.slice(-4) + (H.prods.length > 1 ? " +" + (H.prods.length - 1) : "") : "";
          var ok = hourOK(H, t),
            big,
            sm2,
            c;
          if (ok != null) {
            var a = 0;
            H.prods.forEach(function (q) {
              a += q.act || 0;
            });
            big = fmt(rnd(a));
            sm2 = "of " + fmt(H.exp);
            c = ok ? "c-ok" : "c-bad";
            if (!ok && H.exp > 0) {
              var mm = hourMissMin(H);
              sm2 += mm > 0 ? "<br>-" + mm + " min" : "<br>owed only";
            }
          } else {
            big = fmt(H.exp);
            sm2 = codes;
            c = ended ? "c-warn" : "";
          }
          var lv = lossOf(date, l, k),
            clk = ok === false || (ended && ok == null) || lv || k === curH;
          h +=
            '<td class="' +
            c +
            cc +
            (clk ? " lcl" : "") +
            '"' +
            (clk ? ' data-loss="' + l + "|" + k + "|" + date + '" title="Tap to log what lost time"' : "") +
            "><b>" +
            big +
            "</b>" +
            sm2 +
            (lv
              ? '<span class="ltag" style="background:' + LCOL[lv.c] + '">' + lv.c + " " + lv.m + "m</span>"
              : ok === false && hourMissMin(H) >= LOSSMIN
                ? '<span class="ltag q">+ reason</span>'
                : "") +
            "</td>";
        });
        h += '<td style="font-weight:700;font-size:14px">' + fmt(tot) + "</td>";
        var s = lineStatus(l, date, t),
          cases = s.head.split(" (")[0];
        h +=
          '<td class="' +
          CLS[s.cls] +
          '" style="white-space:nowrap">' +
          (s.mt
            ? '<b class="u-fs13">' +
              esc(
                s.mt.replace("about ", "").replace(/^./, function (c) {
                  return c.toUpperCase();
                })
              ) +
              "</b>" +
              esc(cases)
            : '<b class="u-fs12">' + esc(cases) + "</b>") +
          "</td></tr>";
      });
      h += "</table></div>";
    });
    h += capacityHtml(date);
    h +=
      '<div class="leg u-mt10"><span class="c-ok">Hour met target</span><span class="c-bad">Hour below target</span>' +
      '<span class="c-warn">Hour ended, no count entered</span><span class="u-panel">Scheduled only</span>' +
      '<span class="sub" style="font-weight:400;padding:0">Big number = made / expected cases. ' +
      'Red hours show minutes lost. Gold = current hour.</span></div>';
    return h;
  }
  // every field the workbook gave for each run (hidden columns appear only when some run has a value)
  function runTable(runs, now, full) {
    var has = function (f) {
      return runs.some(function (r) {
        return r[f] != null && r[f] !== "";
      });
    };
    var C = [
      [
        "START",
        function (r) {
          return r.s == null ? "&ndash;" : clock(r.s);
        }
      ],
      [
        "END",
        function (r) {
          return r.e == null ? "&ndash;" : clock(r.e);
        }
      ],
      [
        "ITEM",
        function (r) {
          return "<b>" + esc(r.item) + "</b>";
        }
      ],
      [
        "PRODUCT",
        function (r) {
          return esc(r.name);
        }
      ],
      [
        "PACK",
        function (r) {
          return esc(r.pack || "");
        },
        has("pack")
      ],
      [
        "CASES",
        function (r) {
          return "<b>" + fmt(rnd(r.need)) + "</b>";
        },
        1,
        1
      ],
      [
        "LBS",
        function (r) {
          return r.lbs ? fmt(rnd(r.lbs)) : "";
        },
        has("lbs"),
        1
      ],
      [
        "STD/HR",
        function (r) {
          return r.std ? fmt(rnd(r.std)) : "";
        },
        1,
        1
      ],
      [
        "HOURS",
        function (r) {
          return r.hrs ? r.hrs.toFixed(2) : "";
        },
        1,
        1
      ],
      [
        "SHIFT",
        function (r) {
          return esc(r.shift || "");
        },
        has("shift")
      ],
      [
        "PROCESS ORDER",
        function (r) {
          return esc(r.po || "");
        },
        has("po")
      ],
      [
        "FORMULA",
        function (r) {
          return esc(r.form || "");
        },
        has("form")
      ],
      [
        "BATCHES",
        function (r) {
          return r.batches != null ? esc(r.batches) : "";
        },
        has("batches"),
        1
      ],
      [
        "HOURS CHECK",
        function (r) {
          if (!(r.std > 0)) return "";
          var c = r.need / r.std,
            bad = r.hrs > 0 && Math.abs(c - r.hrs) > 0.05 * r.hrs;
          return (
            '<span class="sub"' +
            (bad ? ' style="color:var(--badfg);font-weight:700"' : "") +
            ">" +
            fmt(rnd(r.need)) +
            " &divide; " +
            fmt(rnd(r.std)) +
            " = " +
            c.toFixed(2) +
            " h" +
            (bad ? " (workbook " + r.hrs.toFixed(2) + ")" : "") +
            "</span>"
          );
        },
        full &&
          runs.some(function (r) {
            return r.std > 0;
          })
      ],
      [
        "MADE",
        function (r) {
          return r.made > 0 ? "<b>" + fmt(rnd(r.made)) + "</b>" : "";
        },
        has("made"),
        1
      ],
      [
        "vs PLAN",
        function (r) {
          if (!(r.made > 0)) return "";
          var p = (100 * r.made) / r.need,
            d = rnd(r.made - r.need);
          return (
            '<b style="color:' +
            (p >= 95 ? "var(--okfg,#1b7a3a)" : "var(--badfg)") +
            '">' +
            p.toFixed(0) +
            '%</b> <span class="sub">' +
            (d >= 0 ? "+" : "") +
            fmt(d) +
            "</span>"
          );
        },
        full && has("made"),
        1
      ],
      [
        "NOTES",
        function (r) {
          return esc([r.cmt, r.info].filter(Boolean).join(" | "));
        },
        has("cmt") || has("info")
      ]
    ].filter(function (c) {
      return c[2] === undefined || c[2];
    });
    var h =
      "<table><tr>" +
      C.map(function (c) {
        return "<th" + (c[3] ? ' class="r"' : "") + ">" + c[0] + "</th>";
      }).join("") +
      "</tr>";
    runs.forEach(function (r) {
      var cur = now != null && r.s != null && r.s <= now && now < r.e ? ' class="cur"' : "";
      h +=
        "<tr" +
        cur +
        ">" +
        C.map(function (c) {
          return "<td" + (c[3] ? ' class="r"' : "") + ">" + c[1](r) + "</td>";
        }).join("") +
        "</tr>";
    });
    return h + "</table>";
  }
  var FS = { metric: "util", sec: "ov", per: "today", line: "ALL", all: false };
  function segNav(list, cur, attr) {
    return (
      '<div class="seg">' +
      list
        .map(function (x) {
          return '<button class="' + (x[0] === cur ? "on" : "") + '" data-' + attr + '="' + x[0] + '">' + x[1] + "</button>";
        })
        .join("") +
      "</div>"
    );
  }
  function pickSec(h, cur) {
    var p = h.split("\u0001"),
      head = p[0],
      map = {};
    for (var i = 1; i < p.length; i += 2) map[p[i]] = p[i + 1] || "";
    return { head: head, body: cur in map ? map[cur] : "" };
  }
  function fsStats() {
    var H = capH(),
      days = {},
      runsAll = [],
      prod = {},
      line = {};
    allDates().forEach(function (d) {
      var o = { hrs: 0, need: 0, made: 0, madeNeed: 0, runs: 0, lines: 0 };
      TRACKED.forEach(function (l) {
        var rs = allRunsOf(l, d);
        if (!rs.length) return;
        o.lines++;
        var L = (line[l] = line[l] || { days: 0, runs: 0, hrs: 0, rh: 0, need: 0, made: 0, madeNeed: 0 });
        L.days++;
        var sh = schedH(l, d);
        o.hrs += sh;
        L.hrs += sh;
        rs.forEach(function (r) {
          var h = runHrs(r),
            m = r.made > 0 ? r.made : 0;
          o.need += r.need;
          o.runs++;
          if (m) {
            o.made += m;
            o.madeNeed += r.need;
          }
          L.runs++;
          L.rh += h;
          L.need += r.need;
          if (m) {
            L.made += m;
            L.madeNeed += r.need;
          }
          var k = k6(r.item) || r.item,
            P = (prod[k] = prod[k] || { name: r.name, runs: 0, hrs: 0, need: 0, made: 0, madeNeed: 0, lines: {} });
          P.runs++;
          P.hrs += h;
          P.need += r.need;
          if (m) {
            P.made += m;
            P.madeNeed += r.need;
          }
          P.lines[l] = 1;
          runsAll.push({ d: d, l: l, r: r, h: h });
        });
        var lh = sh;
        if (lh > H + 0.05) (o.over = o.over || []).push([l, lh]);
      });
      if (o.runs) days[d] = o;
    });
    return { H: H, days: days, runs: runsAll, prod: prod, line: line };
  }
  function fsRanges(ds) {
    var out = [],
      i = 0;
    while (i < ds.length) {
      var j = i;
      while (j + 1 < ds.length && ds[j + 1] === addDays(ds[j], dowI(ds[j]) === 4 ? 3 : 1)) j++;
      out.push(j > i ? pretty(ds[i]) + " to " + pretty(ds[j]) : pretty(ds[i]));
      i = j + 1;
    }
    return out;
  }
  function dowI(d) {
    return (new Date(d + "T12:00:00").getDay() + 6) % 7;
  }
  function fsCtl() {
    return (
      '<div class="ctl"><label>PERIOD</label><select id="fsPer">' +
      [
        ["today", "Today"],
        ["wk", "This week"],
        ["4w", "Last 4 weeks"],
        ["all", "Whole year"]
      ]
        .map(function (o) {
          return '<option value="' + o[0] + '"' + (FS.per === o[0] ? " selected" : "") + ">" + o[1] + "</option>";
        })
        .join("") +
      '</select><label>LINE</label><select id="fsLine"><option value="ALL">All lines</option>' +
      TRACKED.map(function (l) {
        return "<option" + (FS.line === l ? " selected" : "") + ">" + l + "</option>";
      }).join("") +
      "</select></div>"
    );
  }
  function fmtMin(m) {
    m = Math.round(Math.abs(m));
    if (m < 1) return "0 min";
    if (m < 60) return m + " min";
    var hh = Math.floor(m / 60),
      mm = m % 60;
    return hh + " h" + (mm ? " " + mm + " min" : "");
  }
  // break/lunch credit removed: time behind is the plain minutes of line time the missing cases represent
  function brkCredit(start, cut) {
    return 0;
  }
  // credit only reduces the minutes behind (positive entries); minutes ahead are left alone
  function applyBrk(mins, credit) {
    var P = 0;
    mins.forEach(function (x) {
      if (x > 0) P += x;
    });
    var f = P > 0 ? Math.max(0, (P - credit) / P) : 1;
    return mins.map(function (x) {
      return x > 0 ? x * f : x;
    });
  }
  function brkNote(raw, net) {
    var g = 0,
      n = 0;
    raw.forEach(function (x) {
      if (x > 0) g += x;
    });
    net.forEach(function (x) {
      if (x > 0) n += x;
    });
    return g - n >= 1 ? " (after " + Math.round(g - n) + " min break credit)" : "";
  }

  // Line time behind/ahead = clock time between now and the moment the PLAN reached the cases actually made.
  // The plan curve P(t) adds each run's cases linearly over its own window (start to planned end) and stays flat
  // in the gaps between runs, so scheduled changeovers count: a line still finishing a late run also pushes its
  // next changeover and run back. A run ticked Done is closed at the start of the hour it was ticked (matching "due now"), with its
  // cases set to what was made. Positive = behind, negative = ahead.
  function lineDev(res, cut, over) {
    // over = the plan day is finished: stop the clock at the last planned end
    var runs = res.runs,
      A = res.hours[NH - 1].A,
      parts = [],
      made = 0,
      lo = Infinity,
      hi = -Infinity;
    runs.forEach(function (r, i) {
      var s = r.s,
        e = pend(r),
        nd = r.need;
      if (res.dn[i] != null) {
        nd = A[i];
        e = Math.min(e, DAY0 + 60 * res.dn[i]);
        if (e <= s) e = s + 1e-6;
      }
      var full = prodFrac(r, -1e9, e);
      parts.push([r, e, nd, full]);
      made += A[i];
      lo = Math.min(lo, s);
      hi = Math.max(hi, e);
    });
    if (!parts.length) return 0;
    if (over) cut = Math.min(cut, hi);
    var P = function (t) {
        var p = 0;
        parts.forEach(function (x) {
          p += x[2] * (x[3] > 0 ? Math.min(1, prodFrac(x[0], -1e9, Math.min(t, x[1])) / x[3]) : t >= x[1] ? 1 : 0);
        });
        return p;
      },
      pc = P(cut),
      a,
      b,
      k,
      m;
    if (pc > made + 0.5) {
      a = Math.min(lo, cut);
      b = cut;
      for (k = 0; k < 60; k++) {
        m = (a + b) / 2;
        if (P(m) <= made) a = m;
        else b = m;
      }
      return cut - a;
    }
    if (made > pc + 0.5) {
      a = cut;
      b = Math.max(hi, cut);
      if (P(b) < made) return -(b - cut);
      for (k = 0; k < 60; k++) {
        m = (a + b) / 2;
        if (P(m) >= made) b = m;
        else a = m;
      }
      return -(b - cut);
    }
    return 0;
  }

  // "Due now" point in time. While counts are coming in for the current hour (L2L posts as it goes, or someone typed one),
  // due runs up to this minute; otherwise it stops at the start of the current hour so an hour nobody has entered yet
  // is not counted against the line. Finished days use the whole day.
  function dayCut(res, date) {
    var now = nowRel(date);
    if (now > DAY0 + NH * 60 + 120) return DAY0 + NH * 60;
    if (now <= DAY0) return DAY0;
    var h = Math.min(NH - 1, Math.floor((now - DAY0) / 60));
    return res.hours[h].prods.some(function (q) {
      return q.act != null;
    })
      ? Math.min(now, DAY0 + NH * 60)
      : DAY0 + 60 * h;
  }
  function dueAt(res, ri, cut) {
    var r = res.runs[ri];
    return res.dn[ri] != null ? res.hours[NH - 1].A[ri] : Math.min(r.need, r.need * prodFrac(r, -1e9, cut));
  }
  function runMin(r, cases) {
    return r.need > 0 ? ((cases * runHrs(r)) / r.need) * 60 : 0;
  } // minutes of line time that many cases represent
  function fsToday() {
    var d = opDay(),
      now = nowRel(d),
      idx = Math.min(NH - 1, Math.floor((now - DAY0) / 60) - 1),
      P = {},
      LM = {},
      any = false,
      BRK = 0;
    TRACKED.forEach(function (l) {
      if ((FS.line !== "ALL" && l !== FS.line) || !runsSorted(l, d).length) return;
      any = true;
      var res = engine(l, d),
        last = res.hours[NH - 1];
      var cutF = dayCut(res, d),
        dueOf = function (ri) {
          return dueAt(res, ri, cutF);
        }, // a run marked complete is closed: nothing is owed on it
        gm = res.runs.map(function (r, ri) {
          return runMin(r, dueOf(ri) - last.A[ri]);
        }),
        sm = applyBrk(gm, brkCredit(res.runs[0].s, Math.min(now, Math.max.apply(null, res.runs.map(pend)))));
      BRK =
        BRK +
        (brkNote(gm, sm)
          ? gm.reduce(function (a, x) {
              return a + (x > 0 ? x : 0);
            }, 0) -
            sm.reduce(function (a, x) {
              return a + (x > 0 ? x : 0);
            }, 0)
          : 0);
      res.runs.forEach(function (r, ri) {
        var k = k6(r.item) || r.item,
          p = (P[k] = P[k] || { name: r.name, day: 0, made: 0, now: 0, min: 0, lines: {} }),
          due = dueOf(ri),
          mn = sm[ri];
        p.day += r.need;
        p.made += last.A[ri];
        p.now += due;
        p.min += mn;
        p.lines[l] = 1;
      });
      LM[l] = lineDev(res, cutF);
    });
    var h = "";
    if (!any)
      return {
        any: false,
        h:
          '<div class="card note-card">Nothing is scheduled with times for today (' +
          pretty(d) +
          "), so there is no live compliance. Use This week or Last 4 weeks for finished days.</div>"
      };
    var ks = Object.keys(P),
      T = { day: 0, made: 0, now: 0 };
    ks.forEach(function (k) {
      T.day += P[k].day;
      T.made += P[k].made;
      T.now += P[k].now;
    });
    ks.sort(function (a, b) {
      return P[b].now - P[b].made - (P[a].now - P[a].made);
    });
    var col = function (p) {
      return p >= 95 ? "#4caf78" : p >= 85 ? "#e8b93c" : "#d9665a";
    };
    var pace = T.now > 0 ? (100 * T.made) / T.now : null;
    h +=
      '<div class="card" style="padding:12px 16px;margin-bottom:10px"><div style="display:flex;align-items:baseline;gap:12px;flex-wrap:wrap"><b style="font-size:26px">' +
      (pace == null ? "&ndash;" : pace.toFixed(0) + "%") +
      "</b><span>of what should be made by now (" +
      fmt(rnd(T.made)) +
      " of " +
      fmt(rnd(T.now)) +
      " cases)</span></div>" +
      (pace != null
        ? '<div class="cbar u-mt8"><i style="width:' +
          Math.min(100, pace) +
          "%;background:" +
          col(pace) +
          '"></i></div>'
        : "") +
      '<div style="display:flex;gap:8px;flex-wrap:wrap;margin-top:10px">' +
      Object.keys(LM)
        .map(function (l) {
          var m = LM[l];
          return (
            '<span class="tg" style="font-size:13px;padding:4px 12px;' +
            (m > 0.5 ? "background:#fadcd8;color:#8a2a20" : "background:#e2f4e6;color:#1b5e32") +
            '"><b>' +
            l +
            "</b> " +
            (Math.abs(m) < 0.5 ? "on pace" : fmtMin(m) + (m > 0 ? " behind" : " ahead")) +
            "</span>"
          );
        })
        .join("") +
      '</div>' +
      '<div class="sub u-mt6">Line chips = time behind schedule on the clock: how far back in the plan the cases made would put you, counting the scheduled changeover gaps between runs. ' +
      'Product column = that product\'s own run time (cases behind / its run rate), so the products do not add up to the line. ' +
      'Whole day: ' +
      fmt(rnd(T.made)) +
      " of " +
      fmt(rnd(T.day)) +
      " scheduled (" +
      (T.day > 0 ? ((100 * T.made) / T.day).toFixed(0) : 0) +
      '%). "By now" = due up to this minute while counts are coming in for this hour (otherwise the start of the hour), as of ' +
      clock(now) +
      ".</div></div>";
    var rows = ks
      .map(function (k) {
        var p = P[k],
          pc = p.now > 0 ? (100 * p.made) / p.now : null,
          sh = p.now - p.made;
        return (
          "<tr><td><b>" +
          esc(p.name.slice(0, 48)) +
          '</b><div class="sub">' +
          esc(k) +
          " &middot; " +
          Object.keys(p.lines).join(", ") +
          '</div></td><td style="min-width:160px">' +
          (pc == null
            ? '<span class="sub">not started</span>'
            : '<div class="cbar"><i style="width:' + Math.min(100, pc) + "%;background:" + col(pc) + '"></i></div>') +
          '</td><td class="r"><b>' +
          (pc == null ? "&ndash;" : pc.toFixed(0) + "%") +
          '</b></td><td class="r">' +
          fmt(rnd(p.made)) +
          " of " +
          fmt(rnd(p.now)) +
          '</td><td class="r">' +
          fmt(rnd(p.day)) +
          '</td><td class="r" style="color:' +
          (sh > 0.5 ? "var(--badfg)" : "var(--okfg)") +
          '">' +
          (p.now <= 0 ? "" : sh > 0.5 ? "-" + fmt(rnd(sh)) : "+" + fmt(rnd(-sh))) +
          '</td><td class="r" style="font-weight:700;color:' +
          (p.min > 0.5 ? "var(--badfg)" : "var(--okfg)") +
          '">' +
          (p.now <= 0 ? "" : Math.abs(p.min) < 0.5 ? "on pace" : fmtMin(p.min) + (p.min > 0 ? "" : " ahead")) +
          "</td></tr>"
        );
      })
      .join("");
    h +=
      '<div class="sub u-mb6">Biggest gaps first. Green 95%+, amber 85-95%, red under 85%. ' +
      'Counts come from L2L and anything typed on the Manual counts tab.</div><div class="card fs tw"><table><tr>' +
      '<th>PRODUCT</th><th></th><th class="r">ON PACE</th><th class="r">MADE OF DUE BY NOW</th>' +
      '<th class="r">DAY TOTAL</th><th class="r">CASES BEHIND</th><th class="r">TIME BEHIND</th></tr>' +
      rows +
      "</table></div>";
    return { any: true, h: h };
  }
  function fsCompliance(st, today) {
    if (FS.per === "today") {
      var tdy = fsToday();
      return '<h3 class="gh">Compliance by product</h3>' + fsCtl() + tdy.h;
    }
    var from = FS.per === "wk" ? mondayOf(today) : FS.per === "4w" ? addDays(today, -27) : "0000-00-00";
    var P = {},
      tot = { need: 0, made: 0, none: 0, runs: 0 };
    st.runs.forEach(function (x) {
      if (x.d < from || x.d > today || (FS.line !== "ALL" && x.l !== FS.line)) return;
      var k = k6(x.r.item) || x.r.item,
        p = (P[k] = P[k] || { name: x.r.name, need: 0, made: 0, none: 0, runs: 0, lines: {} });
      p.runs++;
      tot.runs++;
      p.lines[x.l] = 1;
      if (x.r.made > 0) {
        p.need += x.r.need;
        p.made += x.r.made;
        tot.need += x.r.need;
        tot.made += x.r.made;
      } else {
        p.none++;
        tot.none++;
      }
    });
    var ks = Object.keys(P)
      .filter(function (k) {
        return P[k].need > 0;
      })
      .sort(function (a, b) {
        return P[b].need - P[b].made - (P[a].need - P[a].made);
      });
    var col = function (p) {
      return p >= 95 ? "#4caf78" : p >= 85 ? "#e8b93c" : "#d9665a";
    };
    var row = function (k) {
      var p = P[k],
        pc = (100 * p.made) / p.need,
        sh = p.need - p.made;
      return (
        "<tr><td><b>" +
        esc(p.name.slice(0, 48)) +
        '</b><div class="sub">' +
        esc(k) +
        " &middot; " +
        Object.keys(p.lines).join(", ") +
        '</div></td><td style="min-width:180px"><div class="cbar"><i style="width:' +
        Math.min(100, pc) +
        "%;background:" +
        col(pc) +
        '"></i></div></td><td class="r"><b>' +
        pc.toFixed(0) +
        '%</b></td><td class="r">' +
        fmt(rnd(p.made)) +
        " of " +
        fmt(rnd(p.need)) +
        '</td><td class="r" style="color:' +
        (sh > 0.5 ? "var(--badfg)" : "var(--okfg)") +
        '">' +
        (sh > 0.5 ? "-" + fmt(rnd(sh)) : "+" + fmt(rnd(-sh))) +
        "</td></tr>"
      );
    };
    var head =
      '<table><tr><th>PRODUCT</th><th></th><th class="r">DONE</th><th class="r">MADE OF SCHEDULED</th><th class="r">SHORT</th></tr>';
    var h = '<h3 class="gh">Compliance by product</h3>' + fsCtl();
    if (!tot.need) return h + '<div class="card note-card">No cases made are recorded for this period yet.</div>';
    var oc = (100 * tot.made) / tot.need;
    h +=
      '<div class="card" style="padding:12px 16px;margin-bottom:10px"><div style="display:flex;align-items:baseline;gap:12px;flex-wrap:wrap"><b style="font-size:26px">' +
      oc.toFixed(1) +
      "%</b><span>of scheduled cases were made (" +
      fmt(rnd(tot.made)) +
      " of " +
      fmt(rnd(tot.need)) +
      ')</span></div><div class="cbar u-mt8"><i style="width:' +
      Math.min(100, oc) +
      "%;background:" +
      col(oc) +
      '"></i></div>' +
      (tot.none
        ? '<div class="sub u-mt6">' +
          tot.none +
          " of " +
          tot.runs +
          " runs have no cases-made entry and are left out.</div>"
        : "") +
      "</div>";
    h +=
      '<div class="sub u-mb6">Biggest shortfalls first. Green 95%+, amber 85-95%, red under 85%.</div><div class="card fs tw">' +
      head +
      ks.slice(0, 12).map(row).join("") +
      "</table></div>";
    if (ks.length > 12)
      h +=
        '<details class="u-mb8"><summary class="sub u-cp">Show the other ' +
        (ks.length - 12) +
        ' products</summary><div class="card fs tw">' +
        head +
        ks.slice(12).map(row).join("") +
        "</table></div></details>";
    return h;
  }
  var MC = { line: "MP4" },
    MCT = null;
  function mcSame(t) {
    var l = t.dataset.mcl || MC.line,
      k = mrKey(curDate(), l, +t.dataset.mcrun),
      v = String(t.value).replace(/[^0-9.]/g, "");
    return v === "" ? !(k in S.mrun) : k in S.mrun && Math.round(parseFloat(v)) === S.mrun[k];
  }
  function mrKey(d, l, ri) {
    return d + "|" + l + "|" + ri;
  }
  function mcClearRun(d, l, ri) {
    for (var h = 0; h < NH; h++) {
      var k = akey(d, l, h, ri);
      if (k in S.acts) {
        delete S.acts[k];
        syncPush("a", k, null);
      }
    }
    var mk = mrKey(d, l, ri);
    if (mk in S.mrun) {
      delete S.mrun[mk];
      syncPush("m", mk, null);
    }
  }
  function mcClear(d, l) {
    Object.keys(S.acts).forEach(function (k) {
      var p = k.split("|");
      if (p[0] === d && (!l || p[1] === l)) {
        delete S.acts[k];
        syncPush("a", k, null);
      }
    });
    Object.keys(S.mrun).forEach(function (k) {
      var p = k.split("|");
      if (p[0] === d && (!l || p[1] === l)) {
        delete S.mrun[k];
        syncPush("m", k, null);
      }
    });
  }
  // the typed total for a run is spread over the hours the run was scheduled (up to now), so every hourly view stays consistent
  function mcSetRun(d, l, ri, txt) {
    mcClearRun(d, l, ri);
    txt = String(txt).replace(/[^0-9.]/g, "");
    if (txt === "") {
      save();
      return;
    }
    var M = Math.round(parseFloat(txt));
    if (isNaN(M)) {
      save();
      return;
    }
    var res = engine(l, d),
      r = res.runs[ri];
    if (!r) {
      save();
      return;
    }
    var now = nowRel(d),
      w = [],
      sum = 0,
      h;
    for (h = 0; h < NH; h++) {
      var hs = DAY0 + 60 * h,
        ov = prodFrac(r, hs, hs + 60);
      if (hs >= now) ov = 0;
      w.push(ov);
      sum += ov;
    }
    if (sum <= 0) {
      for (h = 0; h < NH; h++) {
        var hs2 = DAY0 + 60 * h;
        if (Math.min(hs2 + 60, pend(r)) - Math.max(hs2, r.s) > 0) {
          w[h] = 1;
          sum = 1;
          break;
        }
      }
    }
    if (sum <= 0) {
      w[0] = 1;
      sum = 1;
    }
    var raw = w.map(function (x) {
        return (M * x) / sum;
      }),
      vals = raw.map(Math.floor),
      left =
        M -
        vals.reduce(function (a, b) {
          return a + b;
        }, 0);
    raw
      .map(function (v, i) {
        return [v - Math.floor(v), i];
      })
      .filter(function (x) {
        return w[x[1]] > 0;
      })
      .sort(function (a, b) {
        return b[0] - a[0];
      })
      .forEach(function (x) {
        if (left > 0) {
          vals[x[1]]++;
          left--;
        }
      }); // largest remainders: the hours add up to exactly what was typed
    vals.forEach(function (v, i) {
      if (w[i] > 0) {
        var k = akey(d, l, i, ri);
        S.acts[k] = v;
        syncPush("a", k, v);
      }
    });
    S.mrun[mrKey(d, l, ri)] = M;
    syncPush("m", mrKey(d, l, ri), M);
    save();
  }
  function buildFull(date) {
    var h = buildFullAll(date),
      p = h.split("\u0001");
    if (p.length < 3) return h;
    var pk = pickSec(h, FS.sec);
    return (
      pk.head +
      segNav(
        [
          ["ov", "Overview"],
          ["cp", "Compliance"],
          ["ln", "Lines and products"],
          ["pb", "Problems"],
          ["day", "Day detail"]
        ],
        FS.sec,
        "fsec"
      ) +
      pk.body
    );
  }
  function buildFullAll(date) {
    var st = fsStats(),
      days = st.days,
      ds = Object.keys(days).sort(),
      H = st.H,
      nL = TRACKED.length;
    var h = "<h2>Full schedule</h2>";
    if (!ds.length) return h + '<div class="sub">No schedule loaded yet.</div>';
    var T = { need: 0, made: 0, madeNeed: 0, hrs: 0, runs: 0 };
    ds.forEach(function (d) {
      var o = days[d];
      T.need += o.need;
      T.made += o.made;
      T.madeNeed += o.madeNeed;
      T.hrs += o.hrs;
      T.runs += o.runs;
    });
    var kpi = function (a, b, c) {
      return '<div class="kp"><b>' + a + "</b><span>" + b + "</span><i>" + c + "</i></div>";
    };
    h += "\u0001ov\u0001";
    h +=
      '<div class="sub u-mb8">Everything in the schedule data: ' +
      pretty(ds[0]) +
      " to " +
      pretty(ds[ds.length - 1]) +
      '. Tap a week below to open its first day.</div><div class="kps">' +
      kpi(ds.length, "days scheduled", "with at least one run") +
      kpi(fmt(rnd(T.runs)), "runs", "across " + TRACKED.join(", ")) +
      kpi(fmt(rnd(T.need)), "cases scheduled", "sum of CASES NEEDED") +
      kpi(
        T.madeNeed > 0 ? ((100 * T.made) / T.madeNeed).toFixed(1) + "%" : "&ndash;",
        "made vs scheduled",
        "CASES MFG. &divide; CASES NEEDED on runs that have a CASES MFG. entry"
      ) +
      kpi(
        ((100 * T.hrs) / (H * nL * ds.length)).toFixed(0) + "%",
        "avg utilization",
        "scheduled hours (first start to last end, changeovers included) &divide; (" +
          H +
          " h &times; " +
          nL +
          " lines) per scheduled day"
      ) +
      "</div>";
    // weekly grid: one row per week, one column per line
    var today = opDay();
    var mon0 = mondayOf(ds[0]),
      mon1 = mondayOf(ds[ds.length - 1]),
      weeks = [];
    for (var w = mon1; w >= mon0; w = addDays(w, -7)) weeks.push(w);
    var WK = {};
    weeks.forEach(function (wk) {
      var o = { all: { hrs: 0, made: 0, mn: 0 } },
        first = "";
      for (var i = 0; i < 7; i++) {
        var d = addDays(wk, i);
        if (days[d] && !first) first = d;
      }
      TRACKED.forEach(function (l) {
        var x = (o[l] = { hrs: 0, made: 0, mn: 0 });
        for (var i = 0; i < 7; i++) {
          var d = addDays(wk, i);
          x.hrs += schedH(l, d);
          allRunsOf(l, d).forEach(function (r) {
            if (r.made > 0) {
              x.made += r.made;
              x.mn += r.need;
            }
          });
        }
        o.all.hrs += x.hrs;
        o.all.made += x.made;
        o.all.mn += x.mn;
      });
      o.first = first;
      WK[wk] = o;
    });
    var wcell = function (x, n) {
      if (FS.metric === "att") {
        if (!(x.mn > 0)) return '<td class="c-none">&ndash;</td>';
        var p = (100 * x.made) / x.mn;
        return (
          '<td style="background:' +
          (p >= 95 ? "#e2f4e6" : p >= 85 ? "#fdf3d0" : "#fadcd8") +
          '"><b>' +
          p.toFixed(0) +
          "%</b></td>"
        );
      }
      if (!(x.hrs > 0)) return '<td class="c-none">&ndash;</td>';
      var u = (100 * x.hrs) / (H * 5 * n);
      return (
        '<td style="background:linear-gradient(90deg,#cfe3f8 ' +
        Math.min(100, u) +
        "%,#fff " +
        Math.min(100, u) +
        '%)"><b>' +
        u.toFixed(0) +
        "%</b></td>"
      );
    };
    var wrow = function (wk) {
      var o = WK[wk],
        on = date >= wk && date <= addDays(wk, 6);
      return (
        "<tr" +
        (o.first ? ' class="wk" data-fday="' + (on ? date : o.first) + '"' : "") +
        (on ? ' style="outline:2px solid var(--gold);outline-offset:-2px"' : "") +
        '><td class="ln" style="font-size:13px;text-align:left">' +
        pretty(wk).slice(0, 5) +
        "</td>" +
        TRACKED.map(function (l) {
          return wcell(o[l], 1);
        }).join("") +
        wcell(o.all, nL) +
        "</tr>"
      );
    };
    var whead =
      "<tr><th>WEEK OF</th>" +
      TRACKED.map(function (l) {
        return "<th>" + l + "</th>";
      }).join("") +
      "<th>ALL</th></tr>";
    h +=
      '<h3 class="gh">By week &nbsp;<select id="fsMetric" style="font-size:14px;padding:8px 10px;border-radius:10px;border:1px solid var(--line);min-height:40px"><option value="util"' +
      (FS.metric === "util" ? " selected" : "") +
      '>Capacity utilization %</option><option value="att"' +
      (FS.metric === "att" ? " selected" : "") +
      ">Made vs scheduled %</option></select></h3>";
    h +=
      '<div class="sub u-mb6">' +
      (FS.metric === "util"
        ? "Utilization = scheduled hours in the week (first run start to last run end each day, changeovers included) &divide; (" +
          H +
          " h &times; 5 days) per line."
        : "Made vs scheduled = CASES MFG. &divide; CASES NEEDED on runs that have a CASES MFG. entry.") +
      " Tap a week to open its first day below.</div>";
    h += '<div class="card tw"><table class="ov wkt">' + whead + weeks.slice(0, 12).map(wrow).join("") + "</table></div>";
    if (weeks.length > 12)
      h +=
        '<details class="u-mb8"><summary class="sub u-cp">Show the other ' +
        (weeks.length - 12) +
        ' weeks</summary><div class="card tw"><table class="ov wkt">' +
        whead +
        weeks.slice(12).map(wrow).join("") +
        "</table></div></details>";
    h += fsLinesTable(st, ds, days, H, today, date, nL);
    h += fsProducts(st, ds, days, H, today, date, nL);
    h += fsProblems(st, ds, days, H, today, date, nL);
    h += fsDayDetail(st, ds, days, H, today, date, nL);
    return h;
  }
  // Full schedule: by-line table
  function fsLinesTable(st, ds, days, H, today, date, nL) {
    var h = "";
    h +=
      '\u0001ln\u0001<h3 class="gh">By line</h3><div class="card fs tw"><table><tr><th>LINE</th>' +
      '<th class="r">DAYS RUN</th><th class="r">RUNS</th><th class="r">RUNS / DAY</th><th class="r">CHANGEOVERS</th>' +
      '<th class="r">AVG RUN (h)</th><th class="r">SCHEDULED HOURS</th><th class="r">UTILIZATION</th>' +
      '<th class="r">CASES SCHEDULED</th><th class="r">MADE vs SCHEDULED</th></tr>';
    TRACKED.forEach(function (l) {
      var L = st.line[l];
      if (!L) return;
      h +=
        "<tr><td><b>" +
        l +
        '</b></td><td class="r">' +
        L.days +
        '</td><td class="r">' +
        L.runs +
        '</td><td class="r">' +
        (L.runs / L.days).toFixed(1) +
        '</td><td class="r">' +
        Math.max(0, L.runs - L.days) +
        '</td><td class="r">' +
        (L.rh / L.runs).toFixed(1) +
        '</td><td class="r">' +
        fmt(rnd(L.hrs)) +
        '</td><td class="r"><b>' +
        ((100 * L.hrs) / (H * L.days)).toFixed(0) +
        '%</b></td><td class="r">' +
        fmt(rnd(L.need)) +
        '</td><td class="r">' +
        (L.madeNeed > 0 ? "<b>" + ((100 * L.made) / L.madeNeed).toFixed(1) + "%</b>" : "&ndash;") +
        "</td></tr>";
    });
    h +=
      '</table></div>' +
      '<div class="sub">Changeovers = runs minus days run (each extra run on the same day is a product change). ' +
      'Scheduled hours = first run start to last run end each day, so changeovers and breaks count; avg run = run hours only. ' +
      'Utilization = scheduled hours &divide; capacity on days the line had a run.</div>';
    return h;
  }
  // Full schedule: product mix
  function fsProducts(st, ds, days, H, today, date, nL) {
    var h = "";
    var pk = Object.keys(st.prod).sort(function (a, b) {
      return st.prod[b].need - st.prod[a].need;
    });
    var prow = function (k) {
      var P = st.prod[k];
      return (
        "<tr><td><b>" +
        esc(k) +
        "</b></td><td>" +
        esc(P.name) +
        "</td><td>" +
        Object.keys(P.lines).join(", ") +
        '</td><td class="r">' +
        P.runs +
        '</td><td class="r">' +
        fmt(rnd(P.need)) +
        '</td><td class="r">' +
        (P.hrs / P.runs).toFixed(1) +
        '</td><td class="r">' +
        (P.madeNeed > 0 ? ((100 * P.made) / P.madeNeed).toFixed(1) + "%" : "&ndash;") +
        "</td></tr>"
      );
    };
    var phead =
      '<table><tr><th>ITEM</th><th>PRODUCT</th><th>LINES</th><th class="r">RUNS</th><th class="r">CASES SCHEDULED</th><th class="r">AVG RUN (h)</th><th class="r">MADE vs SCHEDULED</th></tr>';
    h +=
      '<h3 class="gh">Product mix <span class="sub u-fw4">(' +
      pk.length +
      ' products, by cases scheduled)</span></h3><div class="card fs tw">' +
      phead +
      pk.slice(0, 12).map(prow).join("") +
      "</table></div>";
    if (pk.length > 12)
      h +=
        '<details class="u-mb10"><summary class="sub u-cp">Show the other ' +
        (pk.length - 12) +
        ' products</summary><div class="card fs tw">' +
        phead +
        pk.slice(12).map(prow).join("") +
        "</table></div></details>";
    return h;
  }
  // Full schedule: compliance and gaps / problems sections
  function fsProblems(st, ds, days, H, today, date, nL) {
    var h = "";
    var miss = [];
    for (var d = ds[0]; d <= ds[ds.length - 1] && d <= today; d = addDays(d, 1)) if (dowI(d) < 5 && !days[d]) miss.push(d);
    var over = [];
    ds.forEach(function (d) {
      (days[d].over || []).forEach(function (x) {
        over.push([d, x[0], x[1]]);
      });
    });
    var slow = st.runs
      .filter(function (x) {
        return x.r.made > 0 && x.r.need >= 500 && x.r.made < 0.9 * x.r.need;
      })
      .sort(function (a, b) {
        return b.r.need - b.r.made - (a.r.need - a.r.made);
      });
    var hmis = st.runs.filter(function (x) {
      return x.r.hrs > 0 && x.r.std > 0 && Math.abs(x.r.hrs - x.r.need / x.r.std) > 0.05 * x.r.hrs;
    });
    var noAct = ds.filter(function (d) {
      return d < today && days[d].made === 0;
    }).length;
    h += "\u0001cp\u0001" + fsCompliance(st, today);
    h += '\u0001pb\u0001<h3 class="gh">Gaps and problems</h3><div class="card" style="padding:12px 14px">';
    h +=
      "<p><b>" +
      miss.length +
      "</b> weekday(s) with no schedule loaded" +
      (miss.length ? ": " + esc(fsRanges(miss).slice(0, 14).join("; ")) + (fsRanges(miss).length > 14 ? " ..." : "") : "") +
      ". Upload those weeks to fill the gaps.</p>";
    h += "<p><b>" + noAct + "</b> past day(s) have no CASES MFG. entries, so they have no made vs scheduled number.</p>";
    h +=
      "<p><b>" +
      over.length +
      "</b> line-day(s) scheduled for more than " +
      H +
      " h" +
      (over.length
        ? ": " +
          over
            .sort(function (a, b) {
              return b[2] - a[2];
            })
            .slice(0, 6)
            .map(function (x) {
              return pretty(x[0]) + " " + x[1] + " (" + x[2].toFixed(1) + " h)";
            })
            .join("; ")
        : "") +
      ".</p>";
    h +=
      "<p><b>" +
      slow.length +
      "</b> run(s) made under 90% of cases scheduled" +
      (slow.length
        ? '. Biggest shortfalls:</p><table style="width:100%;font-size:13px">' +
          slow
            .slice(0, 8)
            .map(function (x) {
              return (
                "<tr><td>" +
                pretty(x.d) +
                "</td><td>" +
                x.l +
                "</td><td>" +
                esc(x.r.name.slice(0, 44)) +
                '</td><td class="r">' +
                fmt(rnd(x.r.made)) +
                " of " +
                fmt(rnd(x.r.need)) +
                '</td><td class="r"><b>-' +
                fmt(rnd(x.r.need - x.r.made)) +
                "</b></td></tr>"
              );
            })
            .join("") +
          "</table>"
        : ".</p>");
    h +=
      '<p class="u-mt8"><b>' +
      hmis.length +
      "</b> run(s) where the workbook HOURS differ from cases &divide; standard rate by more than 5% (worth a look; the app uses the workbook hours).</p></div>";
    h +=
      '<details class="u-my8"><summary class="sub u-cp">How these numbers are calculated</summary>' +
      '<div class="card note-card u-mt6">Run hours = the workbook TOTAL HR, or cases &divide; STANDARD/HR when blank. ' +
      'Scheduled hours = first run start to last run end each line-day, so changeovers and breaks count. ' +
      'Utilization = scheduled hours &divide; (' +
      H +
      " h &times; lines with a run). Made vs scheduled = CASES MFG. " +
      "&divide; CASES NEEDED, using only runs where CASES MFG. " +
      "was filled in, so unfilled runs do not drag a day down. " +
      "Missing weekdays are Mon-Fri dates between the first and last loaded day with no schedule. " +
      "Capacity hours come from the box at the top (default 20).</div></details>";
    return h;
  }
  // Full schedule: the selected day in detail
  function fsDayDetail(st, ds, days, H, today, date, nL) {
    var h = "";
    var lines = ALL.filter(function (l) {
      return allRunsOf(l, date).length;
    });
    h += "\u0001day\u0001<h2>" + dayname(date) + " " + pretty(date) + "</h2>";
    if (!lines.length) return h + '<div class="sub">No schedule for this day. Pick a day in the calendar.</div>';
    var now = date === opDay() ? nowRel(date) : null,
      dt = days[date];
    if (dt) {
      var c1 =
        dt.madeNeed > 0
          ? " &middot; made " +
            fmt(rnd(dt.made)) +
            " of " +
            fmt(rnd(dt.madeNeed)) +
            " (" +
            ((100 * dt.made) / dt.madeNeed).toFixed(1) +
            "%)"
          : "";
      h +=
        '<div class="sub u-mb8">' +
        dt.runs +
        " runs on " +
        dt.lines +
        " lines &middot; " +
        fmt(rnd(dt.need)) +
        " cases &middot; " +
        dt.hrs.toFixed(1) +
        " h = " +
        Math.round((100 * dt.hrs) / (H * dt.lines)) +
        "% of capacity" +
        c1 +
        "</div>";
    }
    lines.forEach(function (l) {
      var runs = allRunsOf(l, date).sort(function (a, b) {
          return (a.s == null ? 1e9 : a.s) - (b.s == null ? 1e9 : b.s);
        }),
        sum = 0;
      runs.forEach(function (r) {
        sum += rnd(r.need);
      });
      var lh = lineHrs(l, date);
      h +=
        '<div class="card fs tw"><div class="h">' +
        l +
        "<small>" +
        runs.length +
        " run" +
        (runs.length === 1 ? "" : "s") +
        " &middot; " +
        fmt(sum) +
        " cases &middot; " +
        lh.toFixed(1) +
        " h scheduled = " +
        Math.round((100 * lh) / H) +
        "% of " +
        H +
        " h capacity</small></div>" +
        runTable(runs, now, true) +
        "</div>";
    });
    return h;
  }

  // ---------- dialogs
  function closeModal() {
    $("modal").innerHTML = "";
  }
  function modal(html) {
    $("modal").innerHTML =
      '<div class="modal" id="mbg" role="dialog" aria-modal="true"><div class="box">' + html + "</div></div>";
    try {
      a11yFix($("modal"));
      var f = $("modal").querySelector("input,textarea,select,button");
      if (f && f.dataset.close == null) f.focus();
    } catch (e) {}
  }
  function upcDialog() {
    var d = curDate(),
      codes = {};
    if (d)
      TRACKED.forEach(function (l) {
        runsSorted(l, d).forEach(function (r) {
          if (k6(r.item)) codes[k6(r.item)] = r.name;
        });
      });
    Object.keys(MISSING[d] || {})
      .concat(Object.keys(TRMISS))
      .forEach(function (m) {
        if (/^\d+$/.test(m) && !(m in codes)) {
          codes[m] = "";
          allDates().some(function (dd) {
            return TRACKED.some(function (l) {
              return allRunsOf(l, dd).some(function (r) {
                if (k6(r.item) === m) {
                  codes[m] = r.name;
                  return true;
                }
              });
            });
          });
        }
      });
    var h =
      '<h3>Units per case</h3>' +
      '<div class="sub">How many units are in one case, per product (last 6 digits of the item code). ' +
      'Red = still needed. Shared with every device. ' +
      'It converts L2L units into cases and also sets the target cases/hour (units/hour ÷ units per case).</div>' +
      '<table class="upc u-mt8">';
    Object.keys(codes)
      .sort()
      .forEach(function (k) {
        var u = upcOf(k);
        h +=
          "<tr><td><b>" +
          k +
          '</b></td><td class="sub">' +
          esc(codes[k].slice(0, 50)) +
          '</td><td><input data-upc="' +
          k +
          '" value="' +
          (u || "") +
          '" class="' +
          (u ? "" : "need") +
          '"></td></tr>';
      });
    h +=
      '</table><div style="margin-top:12px;display:flex;gap:8px"><button class="btn pri" id="saveUpc">Save</button><button class="btn" data-close="1">Cancel</button></div>';
    modal(h);
  }

  // ---------- events
  var WANTD = (/[?&]d=(\d{4}-\d{2}-\d{2})/.exec(location.search) || [])[1] || null; // a date handed over when switching between the full and lite views
  function fillDates(keep) {
    var ds = allDates().reverse(),
      sel = $("date");
    if (WANTD && ds.indexOf(WANTD) >= 0) {
      keep = WANTD;
      WANTD = null;
    }
    var key = ds.join(",");
    if (sel.dataset.k !== key) {
      // rebuild the list only when the set of days changed
      sel.dataset.k = key;
      sel.innerHTML = ds
        .map(function (d) {
          return '<option value="' + d + '">' + dayname(d) + " " + pretty(d).slice(0, 6) + d.slice(2, 4) + "</option>";
        })
        .join("");
    }
    if (ds.length) {
      var od = opDay(),
        pick = keep && ds.indexOf(keep) >= 0 ? keep : ds.indexOf(od) >= 0 ? od : ds[0];
      sel.value = pick;
    }
  }
  function onRates(f) {
    var fr = new FileReader();
    fr.onload = async function () {
      try {
        await needXlsx();
        var wb = XLSX.read(new Uint8Array(fr.result), { type: "array" }),
          R = parseRates(wb);
        R.src = f.name;
        if (!R.rows.length) throw new Error("No products with a run rate were found.");
        S.rates = R;
        syncPush("q", "table", R);
        save();
        render();
        toast("Loaded " + R.rows.length + " target speeds" + (SYNC.on ? " and shared to every device" : ""));
      } catch (e) {
        alert("Could not read the run rates file:\n\n" + e.message);
      }
    };
    fr.readAsArrayBuffer(f);
  }
  function onFile(f) {
    var fr = new FileReader();
    fr.onload = async function () {
      try {
        await needXlsx();
        var parsed = parseSchedule(readRows(new Uint8Array(fr.result)), weekOfName(f.name)),
          n = 0;
        Object.keys(parsed).forEach(function (k) {
          var p = k.split("|");
          (S.plans[p[1]] = S.plans[p[1]] || {})[p[0]] = parsed[k];
          syncPush("p", p[1] + "|" + p[0], parsed[k]);
          n++;
        });
        save();
        fillDates(curDate());
        applyAll();
        render();
        alert(
          "Loaded " +
            n +
            " line-days from " +
            f.name +
            " " +
            (SYNC.on
              ? "and shared to all your devices (they update within about 15 seconds)."
              : "(this device only; shared entries are not set up).") +
            "\nEntries already made are kept." +
            ((parsed.warn || []).length
              ? "\n\nCheck these rows in the workbook (not loaded):\n- " + parsed.warn.join("\n- ")
              : "")
        );
      } catch (e) {
        alert("Could not read the schedule:\n\n" + e.message);
      }
    };
    fr.readAsArrayBuffer(f);
  }
  onClick(function (e) {
    var t = e.target.closest(
      "[data-usel2l],[data-usel2lrun],[data-mcline],[data-mcclear],[data-fday],[data-fsec],[data-trsec],[data-dmsec]," +
      "[data-sx],[data-sline],[data-spl],#bRates,[data-lbw],[data-lbd],[data-mnote],[data-mnsave],[data-lwk]," +
      "[data-lins],[data-lln],[data-lbuild],[data-txm],[data-txx],[data-hcall],[data-lbsave],[data-lbclr]," +
      "[data-shreset],[data-dmp],[data-dmt],[data-dmrk],[data-dmgall],[data-cmsave],[data-cmdel],[data-cmedit]," +
      "[data-cmnew],[data-csv],[data-print],[data-hsel],[data-hnav],[data-hnow],[data-shsel],[data-gline],[data-tab]," +
      "[data-run],[data-chips],[data-close]," +
      "#bLoad,#bShare,#bPull,#bUpc,#saveUpc,#bTr,#bExp,#bSet,#l2lpill,#dPrev,#dNext"
    );
    if (!t) return;
    if (t.dataset.mcl) MC.line = t.dataset.mcl;
    if (t.dataset.dmp) {
      dmOpenProd(t.dataset.dmp);
      return;
    }
    if (t.dataset.dmt) {
      DM.view = t.dataset.dmt;
      if (DM.view !== "build") DM.bl = DM.view;
      render();
      return;
    }
    if (t.dataset.dmrk) {
      DM.rk = t.dataset.dmrk;
      render();
      return;
    }
    if (t.dataset.dmgall) {
      DM.gall = !DM.gall;
      render();
      return;
    }
    if (t.dataset.print) {
      window.print();
      return;
    }
    if (t.dataset.cmnew) {
      DM.b = null;
      render();
      return;
    }
    if (t.dataset.cmsave) {
      var bb = JSON.parse(JSON.stringify(DM.b)),
        id = bb.id || "m" + Date.now();
      delete bb.id;
      S.cm[id] = bb;
      syncPush("c", id, bb);
      save();
      DM.b.id = id;
      toast("Saved to My metrics");
      render();
      return;
    }
    if (t.dataset.cmdel) {
      var did = t.dataset.cmdel;
      if (!confirm('Remove the metric "' + ((S.cm[did] || {}).name || "") + '" from every device?')) return;
      delete S.cm[did];
      syncPush("c", did, null);
      save();
      render();
      return;
    }
    if (t.dataset.cmedit) {
      DM.b = Object.assign({ id: t.dataset.cmedit }, S.cm[t.dataset.cmedit]);
      DM.view = "build";
      render();
      window.scrollTo(0, 0);
      return;
    }
    if (t.dataset.csv) {
      var R = evalMetric(DM.b, dmFacts(), DM.bl || "ALL"),
        csv =
          "period," +
          R.ser
            .map(function (s) {
              return '"' + s.name.replace(/"/g, "'") + '"';
            })
            .join(",") +
          "\n" +
          R.per
            .map(function (p, i) {
              return (
                perLab(p, R.by, true) +
                "," +
                R.ser
                  .map(function (s) {
                    return s.vals[i] == null ? "" : +s.vals[i].toFixed(3);
                  })
                  .join(",")
              );
            })
            .join("\n");
      var a = document.createElement("a");
      a.href = URL.createObjectURL(new Blob([csv], { type: "text/csv" }));
      a.download = (DM.b.name || "metric").replace(/[^\w -]/g, "") + ".csv";
      document.body.appendChild(a);
      a.click();
      a.remove();
      return;
    }
    if (t.dataset.shreset) {
      var sp = t.dataset.shreset.split("|");
      resetShift(curDate(), sp[0], sp[1] === "all" ? "all" : +sp[1]);
      applyAll();
      render();
      return;
    }
    if (t.dataset.hcall) {
      var hl = t.dataset.hcall,
        hi = document.querySelector('[data-hcl="' + hl + '"]'),
        hn = parseFloat(hi && (hi.value || hi.placeholder));
      if (!(hn > 0)) {
        alert("Type the number of people in the " + hl + " line standard box first.");
        return;
      }
      S.hc = JSON.parse(JSON.stringify(S.hc || { std: {}, prod: {} }));
      S.hc.std = S.hc.std || {};
      S.hc.prod = S.hc.prod || {};
      S.hc.std[hl] = hn;
      var hcnt = 0;
      rateRows().forEach(function (r) {
        if (r.line === hl) {
          S.hc.prod[hl + "|" + r.k] = hn;
          hcnt++;
        }
      });
      syncPush("y", "hc", S.hc);
      save();
      LB.std = true;
      render();
      toast("Set " + hcnt + " " + hl + " products to " + hn + " people");
      return;
    }
    if (t.dataset.txm) {
      TX.m = t.dataset.txm;
      render();
      var dt = document.getElementById("txDetail");
      if (dt) dt.scrollIntoView({ behavior: RM ? "auto" : "smooth", block: "nearest" });
      return;
    }
    if (t.dataset.txx) {
      exportAll();
      return;
    }
    if (t.dataset.lwk) {
      LT.wk = t.dataset.lwk;
      render();
      return;
    }
    if (t.dataset.lins) {
      LT.ins = t.dataset.lins;
      LT.build = 0;
      if (DM.view === "build") DM.view = LT.line;
      render();
      window.scrollTo(0, 0);
      return;
    }
    if (t.dataset.lln) {
      liteLine(t.dataset.lln);
      render();
      return;
    }
    if (t.dataset.lbuild) {
      LT.build = 1;
      render();
      return;
    }
    if (t.dataset.mnote) {
      var mp = t.dataset.mnote.split("|");
      noteDialog(mp[0], mp[1]);
      return;
    }
    if (t.dataset.mnsave) {
      var mk = t.dataset.mnsave,
        mv = { sug: $("mnSug").value.trim(), why: $("mnWhy").value.trim(), at: Date.now() };
      S.rnote = S.rnote || {};
      if (!mv.sug && !mv.why) {
        delete S.rnote[mk];
        syncPush("w", mk, null);
      } else {
        S.rnote[mk] = mv;
        syncPush("w", mk, mv);
      }
      save();
      closeModal();
      render();
      toast("Note saved for every device");
      return;
    }
    if (t.dataset.lbw) {
      LB.wk = addDays(LB.wk, +t.dataset.lbw);
      render();
      return;
    }
    if (t.dataset.lbd) {
      var lp = t.dataset.lbd.split("|");
      labDialog(lp[0], lp[1]);
      return;
    }
    if (t.dataset.lbsave) {
      var sk = t.dataset.lbsave,
        o = {};
      document.querySelectorAll("#modal [data-lba]").forEach(function (i) {
        var v = i.value.trim();
        if (v === "") return;
        o[i.dataset.lba] = i.dataset.lba === "note" ? v : +v;
      });
      S.lab = S.lab || {};
      if (Object.keys(o).length) {
        S.lab[sk] = o;
        syncPush("j", sk, o);
      } else {
        delete S.lab[sk];
        syncPush("j", sk, null);
      }
      save();
      closeModal();
      render();
      toast("Saved for every device");
      return;
    }
    if (t.dataset.lbclr) {
      var ck = t.dataset.lbclr;
      if (S.lab && S.lab[ck]) {
        delete S.lab[ck];
        syncPush("j", ck, null);
        save();
      }
      closeModal();
      render();
      return;
    }
    if (t.dataset.spl) {
      SP.line = t.dataset.spl;
      render();
      return;
    }
    if (t.id === "bRates") {
      $("rfile").click();
      return;
    }
    if (t.dataset.sx) {
      SX[t.dataset.sx] = !SX[t.dataset.sx];
      render();
      return;
    }
    if (t.dataset.sline) {
      var se = document.getElementById("ln-" + t.dataset.sline);
      if (se) {
        se.scrollIntoView({ behavior: RM ? "auto" : "smooth", block: "nearest", inline: "start" });
        se.classList.remove("flash");
        void se.offsetWidth;
        se.classList.add("flash");
      }
      return;
    }
    if (t.dataset.usel2l) {
      var uk = t.dataset.usel2l;
      if (uk in AUTO) {
        S.acts[uk] = Math.round(AUTO[uk]);
        syncPush("a", uk, S.acts[uk]);
        save();
        applyAll();
        render();
      }
      return;
    }
    if (t.dataset.usel2lrun != null) {
      var ur = +t.dataset.usel2lrun,
        ud = curDate(),
        ut = 0;
      for (var uh = 0; uh < NH; uh++) {
        var uk2 = akey(ud, MC.line, uh, ur);
        if (uk2 in AUTO) ut += AUTO[uk2];
      }
      mcSetRun(ud, MC.line, ur, String(Math.round(ut)));
      applyAll();
      render();
      return;
    }
    if (t.dataset.mcline) {
      MC.line = t.dataset.mcline;
      render();
      return;
    }
    if (t.dataset.mcclear) {
      var dd = curDate(),
        kind = t.dataset.mcclear;
      if (kind === "all") {
        if (!confirm("Clear EVERY manual count on every day? L2L numbers will be used again.")) return;
        Object.keys(S.acts).forEach(function (k) {
          delete S.acts[k];
          syncPush("a", k, null);
        });
        Object.keys(S.mrun).forEach(function (k) {
          delete S.mrun[k];
          syncPush("m", k, null);
        });
        save();
        applyAll();
        render();
        return;
      }
      if (
        !confirm(
          "Clear the manual counts for " +
            (kind === "line" ? MC.line + " on " : "all lines on ") +
            pretty(dd) +
            "? L2L numbers will be used again."
        )
      )
        return;
      mcClear(dd, kind === "line" ? MC.line : null);
      save();
      applyAll();
      render();
      return;
    }
    if (t.dataset.fsec) {
      FS.sec = t.dataset.fsec;
      render();
      window.scrollTo(0, 0);
      return;
    }
    if (t.dataset.trsec) {
      TR.sec = t.dataset.trsec;
      render();
      return;
    }
    if (t.dataset.dmsec) {
      DM.sec = t.dataset.dmsec;
      render();
      return;
    }
    if (t.dataset.fday && LITE) {
      $("date").value = t.dataset.fday;
      tab = "Today";
      applyAll();
      render();
      window.scrollTo(0, 0);
      return;
    }
    if (t.dataset.fday) {
      $("date").value = t.dataset.fday;
      FS.sec = "day";
      applyAll();
      render();
      window.scrollTo(0, 0);
      return;
    }
    if (t.dataset.hsel != null) {
      SEL[CURSEL.k] = +t.dataset.hsel;
      render();
      return;
    }
    if (t.dataset.hnav) {
      SEL[CURSEL.k] = Math.max(0, Math.min(NH - 1, CURSEL.h + +t.dataset.hnav));
      render();
      return;
    }
    if (t.dataset.hnow) {
      delete SEL[CURSEL.k];
      render();
      return;
    }
    if (t.dataset.shsel != null) {
      var tg = +t.dataset.shsel;
      SEL[CURSEL.k] = (CURSEL.h < 12 ? 0 : 1) === tg ? CURSEL.h : tg * 12;
      render();
      return;
    }
    if (t.dataset.gline) {
      tab = LITE ? "Today" : "Schedule";
      var gl = t.dataset.gline;
      render();
      var ge = document.getElementById("ln-" + gl);
      if (ge) ge.scrollIntoView({ block: "start" });
      return;
    }
    if (t.dataset.tab) {
      tab = t.dataset.tab;
      render();
      if ((tab === "Trends" || tab === "Insights" || tab === "Week") && !TR.once) {
        TR.once = true;
        var tf = TR.from;
        TR.from = addDays(opDay(), -1090);
        loadHistory(true).then(function () {
          TR.from = tf;
          render();
        });
      } else if (tab === "Demand" && !DM.once) {
        DM.once = true;
        var of = TR.from;
        TR.from = addDays(opDay(), -1090);
        loadHistory(true).then(function () {
          TR.from = of;
          render();
        });
      }
      return;
    }
    if (t.dataset.run != null) {
      var d = curDate(),
        k = d + "|" + (t.dataset.runl || tab),
        m = (S.running[k] = S.running[k] || {}),
        i = t.dataset.run;
      if (m[i] != null) {
        delete m[i];
        syncPush("r", k + "|" + i, null);
      } else {
        m[i] = Date.now();
        syncPush("r", k + "|" + i, m[i]);
      }
      save();
      render();
      return;
    }
    if (t.dataset.chips) {
      showAllChips = !showAllChips;
      render();
      return;
    }
    if (t.dataset.close) {
      closeModal();
      return;
    }
    if (t.id === "bSet" || t.id === "l2lpill") {
      var pn = $("panel");
      pn.hidden = !pn.hidden;
      return;
    }
    if (t.id === "dPrev" || t.id === "dNext") {
      var sel = $("date"),
        i = sel.selectedIndex + (t.id === "dPrev" ? 1 : -1);
      if (i >= 0 && i < sel.options.length) {
        sel.selectedIndex = i;
        applyAll();
        render();
      }
      return;
    }
    if (t.id === "bLoad") $("file").click();
    else if (t.id === "bPull") pullAll(true);
    else if (t.id === "bShare") {
      if (!SYNC.on) alert("Shared entries are not set up, so schedules cannot be shared.");
      else {
        var n = sharePlans();
        alert("Sent " + n + " line-day(s) of schedule to your other devices. They update within about 15 seconds.");
      }
    } else if (t.id === "bUpc") upcDialog();
    else if (t.id === "bTr") loadHistory();
    else if (t.id === "bExp") exportXlsx();
    else if (t.id === "saveUpc") {
      document.querySelectorAll("[data-upc]").forEach(function (i) {
        var x = parseFloat(i.value);
        if (x > 0) {
          S.upc[i.dataset.upc] = x;
          syncPush("u", i.dataset.upc, x);
        }
      });
      save();
      applyAll();
      closeModal();
      render();
    }
  });
  document.addEventListener("input", function (e) {
    var t = e.target;
    if (t.dataset.act) {
      var v = t.value.replace(/[^0-9.]/g, "");
      if (v !== t.value) t.value = v;
      var f = parseFloat(v);
      if (v === "") delete S.acts[t.dataset.act];
      else if (!isNaN(f)) S.acts[t.dataset.act] = f;
      else return;
      var ap = t.dataset.act.split("|"),
        mk2 = ap[0] + "|" + ap[1] + "|" + ap[3];
      if (S.mrun && mk2 in S.mrun) {
        delete S.mrun[mk2];
        syncPush("m", mk2, null);
      }
      syncPush("a", t.dataset.act, v === "" ? null : f);
      save();
      later(600);
    } else if (t.dataset.note) {
      if (t.value.trim()) S.notes[t.dataset.note] = t.value;
      else delete S.notes[t.dataset.note];
      syncPush("n", t.dataset.note, t.value.trim() ? t.value : null);
      save();
    } else if (t.dataset.mcrun != null) {
      var mt = t;
      clearTimeout(MCT);
      MCT = setTimeout(function () {
        if (mcSame(mt)) return;
        MC.line = mt.dataset.mcl || MC.line;
        mcSetRun(curDate(), MC.line, +mt.dataset.mcrun, mt.value);
        applyAll();
        render();
      }, 500);
    } else if (t.dataset.k === "dmq") {
      DM.q = t.value;
      later(300);
    } else if (t.dataset.k === "spq") {
      SP.q = t.value;
      later(300);
    } else if (t.dataset.spdin) {
      var spk = t.dataset.spdin,
        spv = parseFloat(t.value);
      S.spd = S.spd || {};
      if (t.value.trim() === "" || !(spv > 0)) {
        delete S.spd[spk];
        syncPush("v", spk, null);
      } else {
        S.spd[spk] = Math.round(spv * 10) / 10;
        syncPush("v", spk, S.spd[spk]);
      }
      save(); // saved as you type, like the notes; CI sees it on Line speeds
    } else if (t.dataset.rn) {
      var rp = t.dataset.rn.split("|"),
        rk = rp[0] + "|" + rp[1],
        nv = Object.assign({}, (S.rnote || {})[rk] || {});
      nv[rp[2]] = t.value;
      nv.at = Date.now();
      S.rnote = S.rnote || {};
      if (!nv.sug && !nv.why) {
        delete S.rnote[rk];
        syncPush("w", rk, null);
      } else {
        S.rnote[rk] = nv;
        syncPush("w", rk, nv);
      }
      save();
    } else if (t.dataset.b === "name" || t.dataset.b === "prod") {
      DM.b[t.dataset.b] = t.value;
      later(400);
    } else if (t.id === "thr") later(900);
    else if (t.id === "cap") {
      var cv = parseFloat(t.value);
      if (cv > 0) {
        S.capH = cv;
        save();
      }
      later(900);
    }
  });
  document.addEventListener("change", function (e) {
    var t = e.target;
    if (t.dataset.done) {
      var p = t.dataset.done.split("|"),
        line = p[0],
        ri = +p[1],
        h = +p[2],
        d = curDate(),
        key = d + "|" + line + "|" + ri;
      if (t.checked) {
        var res = engine(line, d),
          r = res.runs[ri],
          sh = rnd(r.need - res.hours[h].A[ri]);
        var msg =
          "Mark " +
          r.item +
          " as finished?\n\n" +
          (sh > 0
            ? "It still needs " +
              fmt(sh) +
              " of " +
              fmt(rnd(r.need)) +
              " cases. It will be recorded as SHORT by " +
              fmt(sh) +
              " and removed from every later hour."
            : "All " + fmt(rnd(r.need)) + " cases are made.") +
          "\n\nOnly tick this if the order is really done or being shorted.";
        if (!confirm(msg)) {
          t.checked = false;
          return;
        }
        S.dones[key] = h;
        syncPush("d", key, h);
      } else {
        delete S.dones[key];
        syncPush("d", key, null);
      }
      save();
      render();
      return;
    }
    if (t.id === "useL2L") {
      S.useL2L = t.checked ? 1 : 0;
      syncPush("s", "useL2L", S.useL2L);
      save();
      applyAll();
      render();
      return;
    }
    if (t.dataset.shl) {
      var sm2 = shiftMin(t.value);
      if (sm2 == null) return;
      setShift(curDate(), t.dataset.shl, +t.dataset.shri, sm2, !!t.dataset.shall);
      applyAll();
      render();
      return;
    }
    if (t.dataset.mcl) MC.line = t.dataset.mcl;
    if (t.dataset.mcrun != null) {
      clearTimeout(MCT);
      if (mcSame(t)) return;
      mcSetRun(curDate(), MC.line, +t.dataset.mcrun, t.value);
      applyAll();
      render();
      return;
    }
    if (t.dataset.mcdone != null) {
      var md = curDate(),
        mri = +t.dataset.mcdone,
        mkey = md + "|" + MC.line + "|" + mri;
      if (t.checked) {
        var mres = engine(MC.line, md),
          mr = mres.runs[mri],
          mnow = nowRel(md),
          mh =
            mnow < NH * 60 + DAY0
              ? Math.min(NH - 1, Math.max(0, Math.floor((mnow - DAY0) / 60)))
              : Math.min(NH - 1, Math.max(0, Math.floor((mr.e - DAY0) / 60))),
          msh = Math.round(mr.need - mres.hours[NH - 1].A[mri]);
        if (
          msh > 0 &&
          !confirm(
            "Mark this run as completed? It is " +
              fmt(msh) +
              " cases short of " +
              fmt(rnd(mr.need)) +
              " and will be recorded as SHORT."
          )
        ) {
          t.checked = false;
          return;
        }
        S.dones[mkey] = mh;
        syncPush("d", mkey, mh);
      } else {
        delete S.dones[mkey];
        syncPush("d", mkey, null);
      }
      save();
      applyAll();
      render();
      return;
    }
    if (t.id === "rfile" && t.files[0]) {
      onRates(t.files[0]);
      t.value = "";
      return;
    }
    if (t.dataset.lbs) {
      LB.set = true;
      S.labs = Object.assign({}, S.labs || {});
      var lv = parseFloat(t.value);
      if (t.value === "" || isNaN(lv)) delete S.labs[t.dataset.lbs];
      else S.labs[t.dataset.lbs] = lv;
      syncPush("x", "labor", S.labs);
      save();
      render();
      return;
    }
    if (t.dataset.hcl || t.dataset.hcp) {
      S.hc = JSON.parse(JSON.stringify(S.hc || { std: {}, prod: {} }));
      S.hc.std = S.hc.std || {};
      S.hc.prod = S.hc.prod || {};
      var hv = parseFloat(t.value),
        hs = t.dataset.hcl ? S.hc.std : S.hc.prod,
        hk = t.dataset.hcl || t.dataset.hcp;
      if (t.value === "" || isNaN(hv) || hv <= 0) delete hs[hk];
      else hs[hk] = hv;
      syncPush("y", "hc", S.hc);
      save();
      LB.std = true;
      render();
      return;
    }
    if (t.id === "txLine") {
      TX.line = t.value;
      render();
      return;
    }
    if (t.id === "txBy") {
      TX.by = t.value;
      render();
      return;
    }
    if (t.id === "txRange") {
      TX.range = t.value;
      render();
      return;
    }
    if (t.id === "txSplit") {
      TX.split = t.checked ? 1 : 0;
      render();
      return;
    }
    if (t.id === "spNotes") {
      SP.notes = t.checked;
      render();
      return;
    }
    if (t.id === "spDiff") {
      SP.diff = t.checked;
      render();
      return;
    }
    if (t.id === "file" && t.files[0]) {
      onFile(t.files[0]);
      t.value = "";
    } else if (t.id === "date") {
      applyAll();
      render();
    } else if (t.id === "view") {
      view = t.value;
      render();
    } else if (t.id === "trFrom" || t.id === "trTo") {
      if (t.value) {
        TR[t.id === "trFrom" ? "from" : "to"] = t.value;
        loadHistory();
      }
    } else if (t.id === "trGroup") {
      TR.group = t.value;
      render();
    } else if (t.id === "fsPer") {
      FS.per = t.value;
      render();
    } else if (t.id === "fsLine") {
      FS.line = t.value;
      render();
    } else if (t.id === "fsMetric") {
      FS.metric = t.value;
      render();
    } else if (t.id === "trMetric") {
      TR.metric = t.value;
      render();
    } else if (t.id === "dmLine") {
      DM.line = t.value;
      render();
    } else if (t.id === "dmWks") {
      DM.wks = +t.value;
      render();
    } else if (t.id === "dmSort") {
      DM.sort = t.value;
      render();
    } else if (t.id === "dmProd") {
      dmOpenProd(t.value);
    } else if (t.dataset.bpre != null && t.value !== "") {
      var pz = PRESETS[+t.value];
      DM.b = Object.assign({}, DM.b, { name: pz[0], num: pz[1], den: pz[2], pct: pz[3] });
      render();
    } else if (t.dataset.bl) {
      DM.bl = t.value;
      render();
    } else if (t.dataset.b && t.dataset.b !== "name" && t.dataset.b !== "prod") {
      DM.b[t.dataset.b] = t.type === "checkbox" ? (t.checked ? 1 : 0) : t.value;
      render();
    }
  });
  document.addEventListener("mousedown", function (e) {
    if (e.target.id === "mbg") closeModal();
  });
  document.addEventListener("keydown", function (e) {
    if (e.key === "Escape") closeModal();
  });

  /* ===== polish: motion, undo, search, shortcuts, swipe, install/offline ===== */
  var RM = window.matchMedia && matchMedia("(prefers-reduced-motion:reduce)").matches,
    PREV = {},
    lastSig = "",
    toastT = null,
    undoFn = null;
  function polish() {
    var m = $("main"),
      sig = sigNow(),
      fresh = sig !== lastSig;
    lastSig = sig;
    if (RM) return;
    if (!fresh) {
      PREV = {};
      return;
    }
    if (fresh) {
      m.classList.remove("swap");
      requestAnimationFrame(function () {
        m.classList.add("swap");
      });
    }
    m.querySelectorAll(".kp b,.kpi .big").forEach(function (el, i) {
      var tx = el.textContent.trim(),
        mm = /^(-?)([\d,]*\.?\d+)(.*)$/.exec(tx);
      if (!mm) return;
      var to = parseFloat(mm[2].replace(/,/g, "")),
        dec = (mm[2].split(".")[1] || "").length;
      var from = 0;
      if (mm[1]) to = -to;
      if (from === to || el.children.length) return;
      var t0 = performance.now(),
        D = 600,
        sg = mm[1],
        suf = mm[3];
      (function step(t) {
        var p = Math.min(1, (t - t0) / D),
          e = 1 - Math.pow(1 - p, 3),
          v = Math.abs(from) + (Math.abs(to) - Math.abs(from)) * e;
        el.textContent = sg + v.toLocaleString("en-US", { minimumFractionDigits: dec, maximumFractionDigits: dec }) + suf;
        if (p < 1) requestAnimationFrame(step);
        else el.textContent = tx;
      })(t0);
    });
    m.querySelectorAll(".bar2 i,.cbar i").forEach(function (el) {
      var w = el.style.width;
      if (!w) return;
      el.style.width = "0";
      void el.offsetWidth;
      requestAnimationFrame(function () {
        el.style.width = w;
      });
    });
  }
  function toast(msg, undo) {
    var t = $("toast");
    t.innerHTML = "";
    var s = document.createElement("span");
    s.textContent = msg;
    t.appendChild(s);
    undoFn = undo || null;
    if (undo) {
      var b = document.createElement("button");
      b.textContent = "Undo";
      b.setAttribute("data-undo", "1");
      t.appendChild(b);
    }
    t.classList.add("on");
    clearTimeout(toastT);
    toastT = setTimeout(
      function () {
        t.classList.remove("on");
        undoFn = null;
      },
      undo ? 7000 : 2600
    );
  }
  function snap() {
    return JSON.stringify({ a: S.acts, m: S.mrun, d: S.dones, o: S.off });
  }
  function restore(js) {
    var o = JSON.parse(js);
    [
      ["a", "acts"],
      ["m", "mrun"],
      ["d", "dones"],
      ["o", "off"]
    ].forEach(function (x) {
      var cur = (S[x[1]] = S[x[1]] || {}),
        old = o[x[0]] || {},
        k;
      for (k in cur)
        if (!(k in old)) {
          delete cur[k];
          syncPush(x[0], k, null);
        }
      for (k in old)
        if (JSON.stringify(cur[k]) !== JSON.stringify(old[k])) {
          cur[k] = old[k];
          syncPush(x[0], k, old[k]);
        }
    });
    save();
    applyAll();
    render();
  }
  var preSnap = null,
    MCSNAP = null;
  document.addEventListener("focusin", function (e) {
    if (e.target.dataset && e.target.dataset.mcrun != null && !MCSNAP) MCSNAP = snap();
  });
  function undoWatch(e) {
    var t = e.target,
      ds = t && t.dataset;
    if (!ds) return;
    var lbl =
      ds.mcrun != null
        ? "Count saved"
        : ds.mcdone != null || ds.done
          ? "Run status changed"
          : ds.mcclear
            ? "Manual counts cleared"
            : ds.shl != null || ds.shreset != null
              ? "Start time changed"
              : ds.usel2l != null || ds.usel2lrun != null
                ? "L2L number used"
                : null;
    if (!lbl) return;
    var before = ds.mcrun != null && MCSNAP ? MCSNAP : snap();
    MCSNAP = null; // a run total is applied while typing, so undo goes back to before the box was touched
    setTimeout(function () {
      if (snap() !== before)
        toast(lbl, function () {
          restore(before);
        });
    }, 60);
  }
  document.addEventListener("change", undoWatch, true);
  document.addEventListener(
    "click",
    function (e) {
      var c = e.target.closest && e.target.closest("[data-mcclear],[data-usel2l],[data-usel2lrun],[data-shreset]");
      if (c) undoWatch({ target: c });
    },
    true
  );
  onClick(function (e) {
    if (e.target.closest && e.target.closest("[data-undo]")) {
      var f = undoFn;
      undoFn = null;
      $("toast").classList.remove("on");
      if (f) {
        f();
        toast("Undone");
      }
    }
  });
  /* find a product */
  var QI = -1;
  function qList(v) {
    v = v.trim().toLowerCase();
    if (!v) return [];
    var d = curDate(),
      o = [];
    if (!d) return o;
    TRACKED.forEach(function (l) {
      runsSorted(l, d).forEach(function (r, ri) {
        var s = ((r.item || "") + " " + (r.name || "")).toLowerCase();
        if (s.indexOf(v) >= 0) o.push({ l: l, r: r, ri: ri });
      });
    });
    return o.slice(0, 30);
  }
  function qShow() {
    var box = $("qres"),
      L = qList($("q").value);
    QI = L.length ? 0 : -1;
    box.hidden = !L.length && !$("q").value.trim();
    box.innerHTML = L.length ? "" : '<div class="sub" style="padding:12px 14px">No product found on this day.</div>';
    L.forEach(function (x, i) {
      var b = document.createElement("button");
      b.className = i === 0 ? "hi" : "";
      b.dataset.ql = x.l;
      b.dataset.qs = x.r.s;
      b.dataset.qi = x.ri;
      b.innerHTML = "<b></b><span class='sub'></span><small></small>";
      b.children[0].textContent = x.r.item;
      b.children[1].textContent = x.r.name || "";
      b.children[2].textContent = x.l;
      box.appendChild(b);
    });
  }
  function qGo(l, s, ri) {
    if (window.trainEv) trainEv("search", l);
    $("qres").hidden = true;
    $("q").value = "";
    $("q").blur();
    tab = LITE ? "Today" : "Schedule";
    SX[curDate() + "|" + l + "|" + ri] = true;
    render();
    var el = document.getElementById("run-" + l + "-" + ri);
    if (el) {
      el.classList.add("flash");
      el.scrollIntoView({ behavior: RM ? "auto" : "smooth", block: "center" });
    }
  }
  document.addEventListener("input", function (e) {
    if (e.target.id === "q") qShow();
  });
  document.addEventListener("focusin", function (e) {
    if (e.target.id === "q" && e.target.value) qShow();
  });
  onClick(function (e) {
    var b = e.target.closest && e.target.closest("[data-ql]");
    if (b) {
      qGo(b.dataset.ql, b.dataset.qs, b.dataset.qi);
      return;
    }
    if (!e.target.closest(".qs")) $("qres").hidden = true;
  });
  /* keyboard */
  document.addEventListener("keydown", function (e) {
    var a = document.activeElement,
      typing = a && (a.tagName === "INPUT" || a.tagName === "TEXTAREA" || a.tagName === "SELECT");
    if (a && a.id === "q") {
      var bs = [].slice.call($("qres").querySelectorAll("button"));
      if (e.key === "ArrowDown" || e.key === "ArrowUp") {
        e.preventDefault();
        if (!bs.length) return;
        QI = (QI + (e.key === "ArrowDown" ? 1 : -1) + bs.length) % bs.length;
        bs.forEach(function (b, i) {
          b.className = i === QI ? "hi" : "";
        });
        bs[QI].scrollIntoView({ block: "nearest" });
      } else if (e.key === "Enter" && bs[QI]) {
        e.preventDefault();
        qGo(bs[QI].dataset.ql, bs[QI].dataset.qs, bs[QI].dataset.qi);
      } else if (e.key === "Escape") {
        $("qres").hidden = true;
        a.value = "";
        a.blur();
      }
      return;
    }
    if (typing || (e.ctrlKey && e.key !== "z") || (e.metaKey && e.key !== "z") || e.altKey || $("modal").innerHTML) return;
    var k = e.key,
      go = function (t) {
        tab = t;
        render();
        window.scrollTo(0, 0);
      };
    if ((e.ctrlKey || e.metaKey) && k === "z") {
      if (undoFn) {
        e.preventDefault();
        var f = undoFn;
        undoFn = null;
        $("toast").classList.remove("on");
        f();
        toast("Undone");
      }
      return;
    }
    if (k === "/") {
      e.preventDefault();
      $("q").focus();
      return;
    }
    if (k === "[" || k === "]") {
      $(k === "[" ? "dPrev" : "dNext").click();
      return;
    }
    if (/^[1-9]$/.test(k) && TRACKED[+k - 1]) {
      if (tab !== (LITE ? "Today" : "Schedule")) go(LITE ? "Today" : "Schedule");
      var le = document.getElementById("ln-" + TRACKED[+k - 1]);
      if (le) le.scrollIntoView({ behavior: RM ? "auto" : "smooth", block: "start" });
      return;
    }
    var map = LITE
      ? { t: "Today", w: "Week", s: "Today", p: "Plan" }
      : { b: "Board", t: "Trends", f: "Full schedule", d: "Demand", s: "Schedule", l: "Line speeds", c: "Labor" };
    if (map[k.toLowerCase()] && roleHas(map[k.toLowerCase()])) {
      go(map[k.toLowerCase()]);
      return;
    }
    if (k === "u" && undoFn) {
      var f2 = undoFn;
      undoFn = null;
      $("toast").classList.remove("on");
      f2();
      toast("Undone");
      return;
    }
    if (k === "?") {
      toast(
        "Keys:  / find   S schedule   1-" +
          TRACKED.length +
          " jump to line   B board   T trends   F full   D demand   [ ] day   U undo"
      );
    }
  });
  /* swipe on phones: hours on the entry card, lines elsewhere */
  (function () {
    var x0 = 0,
      y0 = 0,
      t0 = 0,
      tg = null;
    document.addEventListener(
      "touchstart",
      function (e) {
        var t = e.touches[0];
        x0 = t.clientX;
        y0 = t.clientY;
        t0 = Date.now();
        tg = e.target;
      },
      { passive: true }
    );
    document.addEventListener(
      "touchend",
      function (e) {
        var t = e.changedTouches[0],
          dx = t.clientX - x0,
          dy = t.clientY - y0;
        if (Math.abs(dx) < 80 || Math.abs(dy) > 45 || Date.now() - t0 > 600 || !tg || !tg.closest || !tg.closest("#main")) return;
        if (tg.closest("input,select,textarea,.tw,.tlt,.sgw,table,.gantt,.cols,.jump,.seg,.tabs,svg,.modal")) return; // anything that scrolls sideways keeps its own swipe
        var dir = dx < 0 ? 1 : -1,
          hn = tg.closest(".entry,.tlr") && document.querySelector('[data-hnav="' + dir + '"]');
        if (hn) {
          hn.click();
          return;
        }
        var order = roleTabs().map(function (x) {
            return x[0];
          }),
          i = order.indexOf(tab) + dir;
        if (i >= 0 && i < order.length) {
          tab = order[i];
          render();
          window.scrollTo(0, 0);
          var on = document.querySelector(".tab.on");
          if (on && on.scrollIntoView) on.scrollIntoView({ inline: "center", block: "nearest" });
        }
      },
      { passive: true }
    );
  })();
  /* install + offline */
  var installEv = null;
  window.addEventListener("beforeinstallprompt", function (e) {
    e.preventDefault();
    installEv = e;
    var b = $("bInst");
    if (b) b.hidden = false;
  });
  window.addEventListener("appinstalled", function () {
    installEv = null;
    var b = $("bInst");
    if (b) b.hidden = true;
    toast("Installed");
  });
  onClick(function (e) {
    var a = e.target.closest && e.target.closest("[data-su],[data-suclr]");
    if (!a) return;
    if (a.dataset.suclr) {
      e.preventDefault();
      var k0 = a.dataset.suclr,
        old = S.su[k0];
      delete S.su[k0];
      syncPush("t", k0, null);
      save();
      render();
      toast("Startup mark cleared", function () {
        S.su[k0] = old;
        syncPush("t", k0, old);
        save();
        render();
      });
      return;
    }
    if (window.TRAIN) e.preventDefault();
    var p = a.dataset.su.split("|"),
      k = p[0] + "|" + p[1],
      v = { at: Date.now(), ans: p[2] || "" };
    S.su = S.su || {};
    S.su[k] = v;
    syncPush("t", k, v);
    save();
    setTimeout(render, 50);
    toast(
      window.TRAIN
        ? "Practice: the real app opens the startups Form here, already filled in. Marked as reported."
        : "Opened the startup Form for " + p[1] + ". Submit it there to add the row to the workbook."
    );
  });
  onClick(function (e) {
    if (e.target.id === "bInst" && installEv) {
      installEv.prompt();
      installEv = null;
      e.target.hidden = true;
    }
  });
  function netState() {
    var f = $("foot");
    if (!f) return;
    f.dataset.base = f.dataset.base || f.textContent;
    f.textContent =
      f.dataset.base +
      (navigator.onLine ? "" : "  • Offline: showing the last saved schedule. Entries sync when you are back online.");
  }
  window.addEventListener("online", function () {
    netState();
    toast("Back online");
    try {
      pullAll();
    } catch (x) {}
  });
  window.addEventListener("offline", function () {
    netState();
    toast("You are offline - entries are kept on this device");
  });
  netState();
  if ("serviceWorker" in navigator && /^https?:$/.test(location.protocol)) {
    window.addEventListener("load", function () {
      navigator.serviceWorker.register("sw.js").catch(function () {});
    });
  }

  load();
  $("cap").value = S.capH || 20;
  $("useL2L").checked = !!S.useL2L;
  TR.to = opDay();
  TR.from = TR.to.slice(0, 4) + "-01-01";
  fillDates();
  applyAll();
  render();
  setTimeout(syncInit, 300);
  onClick(function (e) {
    var a = e.target.closest && e.target.closest("#vsw");
    if (!a) return;
    e.preventDefault();
    saveNow();
    try {
      localStorage.setItem("ht_view", LITE ? "full" : "lite");
    } catch (x) {}
    location.href = (LITE ? "full.html" : "lite.html") + (curDate() ? "?d=" + curDate() : "");
  });
  var lastWake = 0;
  function wake() {
    if (Date.now() - lastWake < 5000) return;
    lastWake = Date.now();
    try {
      tick();
    } catch (e) {}
    try {
      syncPull();
    } catch (e) {}
    pullAll();
    checkVersion();
  }
  document.addEventListener("visibilitychange", function () {
    if (document.hidden) saveNow();
    else wake();
  });
  window.addEventListener("focus", wake);
  window.addEventListener("pageshow", function () {
    lastWake = 0;
    wake();
    tick();
  });
  window.addEventListener("pagehide", saveNow);
  // new version check: the page compares its build stamp with the one on the server and offers a one-tap reload
  var BUILD = "20261218-090529",
    verT = 0;
  async function checkVersion() {
    if (window.TRAIN) return;
    if (Date.now() - verT < 60000) return;
    verT = Date.now();
    try {
      var r = await fetch("app.js?v=" + Date.now(), { cache: "no-store" });
      if (!r.ok) return;
      var t = await r.text(),
        m = /var BUILD\s*=\s*"([^"]+)"/.exec(t);
      if (m && m[1] !== BUILD && m[1] !== "20261216-092848") {
        var el = $("toast");
        el.innerHTML = '<span>A new version of the tracker is available.</span><button data-reload="1">Reload</button>';
        el.classList.add("on");
        clearTimeout(toastT);
      }
    } catch (e) {}
  }
  setInterval(function () {
    if (!document.hidden) checkVersion();
  }, 300000);
  setTimeout(checkVersion, 20000);
  onClick(function (e) {
    if (e.target.closest && e.target.closest("[data-reload]")) {
      saveNow();
      location.reload();
    }
  });
  getJson("run_rates.json")
    .then(function (j) {
      RATES = j;
      applyAll();
      softRender();
    })
    .catch(function () {});
  setTimeout(pullAll, 400);
  setTimeout(function () {
    var y = opDay();
    var f = TR.from,
      t = TR.to;
    TR.from = y.slice(0, 4) + "-01-01";
    TR.to = y;
    loadHistory(true).then(function () {
      TR.from = f;
      TR.to = t;
    });
  }, 1500);
  setInterval(function () {
    if (!document.hidden) pullAll();
  }, 60000); // L2L and schedule.json every minute while the page is on screen
  var LASTOD = opDay();
  function tick() {
    var od = opDay();
    if (od !== LASTOD) {
      if (curDate() === LASTOD || !curDate()) {
        fillDates(od);
        applyAll();
      }
      LASTOD = od;
    } // at 6am the page moves to the new plan day if you were looking at "today"
    if (!document.hidden) softRender();
  }
  setInterval(tick, 30000);
  window.__T = {
    firstUnits: firstUnits,
    getTab: function () {
      return tab;
    },
    TX: TX,
    SP: SP,
    DM: DM,
    FS: FS,
    AC: AC,
    fillDates: fillDates,
    LOSSN: LOSSN,
    engine: engine,
    attnItems: attnItems,
    huddleText: huddleText,
    handoffText: handoffText,
    paretoData: paretoData,
    lossMinutes: lossMinutes,
    actEffect: actEffect,
    mgrLine: mgrLine,
    suGuess: suGuess,
    suLink: suLink,
    oeeDay: oeeDay,
    rateOf: rateOf,
    schedH: schedH,
    runSum: runSum,
    fsStats: fsStats,
    dayCut: dayCut,
    dueAt: dueAt,
    mgrLine: mgrLine,
    softRender: softRender,
    saveNow: saveNow,
    tData: tData,
    tLineDays: tLineDays,
    tVal: tVal,
    exportAll: exportAll,
    laborDay: laborDay,
    parseRates: parseRates,
    lineDev: lineDev,
    mcSetRun: mcSetRun,
    mcClear: mcClear,
    runMin: runMin,
    S: S,
    TR: TR,
    REMOTE: REMOTE,
    loadHistory: loadHistory,
    dailyData: dailyData,
    getAuto: function () {
      return AUTO;
    },
    engine: engine,
    lineStatus: lineStatus,
    effHour: effHour,
    effTotal: effTotal,
    parseSchedule: parseSchedule,
    readRows: readRows,
    applyAll: applyAll,
    fillDates: fillDates,
    render: render,
    pullAll: pullAll,
    STATS: STATS,
    setView: function (v) {
      view = v;
      render();
    },
    setTab: function (t) {
      tab = t;
      render();
    }
  };
})();
