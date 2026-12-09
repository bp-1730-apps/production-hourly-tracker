(function () {
  var T = window.TRAIN,
    X = window.__T,
    $ = function (i) {
      return document.getElementById(i);
    };
  if (!T || !X) return;
  var D2 = "2026-11-17",
    D3 = "2026-11-18";
  function S() {
    return X.S;
  }
  function tm(d, h, m) {
    var p = d.split("-");
    return new Date(+p[0], +p[1] - 1, +p[2], h, m).getTime();
  }
  function acts() {
    var a = S().act || {};
    return Object.keys(a).map(function (k) {
      return Object.assign({ id: k }, a[k]);
    });
  }
  function tabBtn(n) {
    return function () {
      var b = document.querySelector('[data-tab="' + n + '"]');
      if (b) b.click();
    };
  }
  function seq() {
    var f = [].slice.call(arguments);
    return function () {
      f.forEach(function (x) {
        x();
      });
    };
  }
  var STEPS = {
    sup: [
      {
        d: D2,
        h: 5,
        m: 50,
        go: tabBtn("Board"),
        hl: '.attn [data-actedit="a3"]',
        title: "Open the overdue action",
        ctx: "Before start-up. Needs attention lists anything overdue.",
        task: "Tap <b>Open action</b> on the PL1 capper chuck item.",
        check: function () {
          return !!document.querySelector('#modal [data-actsave="a3"]');
        },
        ok: "Overdue actions stay on the Board for everyone until they're closed or re-dated. Close the dialog to continue."
      },
      {
        d: D2,
        h: 7,
        m: 40,
        go: tabBtn("Labor"),
        hl: '[data-lbd="2026-11-17|PXM6"]',
        title: "Record a short crew",
        ctx: "PXM6 is 2 operators short. 2 people move over from PL1, which isn't scheduled today.",
        task: "In <b>Labor</b>, tap PXM6's Tuesday cell, set <b>People on the line</b> to <b>8</b> and Save.",
        check: function () {
          var x = (S().lab || {})["2026-11-17|PXM6"];
          return !!x && +x.crew === 8;
        },
        ok: "Cost per pound now uses the crew that actually ran."
      },
      {
        d: D2,
        h: 8,
        m: 25,
        go: tabBtn("Board"),
        hl: '.su-go[data-su^="2026-11-17|MP4"]',
        title: "Report a startup",
        ctx: "MP4 started at 6:00 and counts came in its first hour, so the app suggests Yes.",
        task: "Tap <b>MP4 Report startup</b>.",
        check: function () {
          return !!(S().su || {})["2026-11-17|MP4"];
        },
        ok: "In the real app this opens the startups Form with date, line and answer filled in."
      },
      {
        d: D2,
        h: 9,
        m: 5,
        go: tabBtn("Board"),
        hl: '[data-loss="PXM6|2|2026-11-17"]',
        title: "Give a lost hour its reason",
        ctx: "PXM6's filler jammed 3 times in the 8am hour (the red cell).",
        task: "Tap PXM6's red <b>8am</b> cell, pick <b>Mechanical / breakdown</b>, tick <b>Also create an action</b>, give it an owner, and Save.",
        check: function () {
          var l = (S().loss || {})["2026-11-17|PXM6|2"];
          return (
            !!l &&
            acts().some(function (a) {
              return a.l === "PXM6" && a.cause === "MECH" && (a.own || "").trim() && a.d === "2026-11-17";
            })
          );
        },
        ok: "The loss is on the Pareto and the fix has an owner and a due date."
      },
      {
        d: D2,
        h: 10,
        m: 15,
        go: seq(tabBtn("Line speeds"), function () {
          setTimeout(function () {
            var b = document.querySelector('[data-spl="PXM6"]');
            if (b) b.click();
          }, 150);
        }),
        hl: 'textarea[data-rn="PXM6|008176|why"]',
        title: "Explain a speed gap",
        ctx: "Maintenance is holding PXM6's filler at 110 units/min until it's rebuilt.",
        task: "In <b>Line speeds</b> → PXM6 → 008176, write that under <b>Why we are not running at this speed</b>.",
        check: function () {
          var n = (S().rnote || {})["PXM6|008176"];
          return !!n && (n.why || "").length > 3;
        },
        ok: "The note shows on the manager's phone and in the weekly speed review."
      },
      {
        d: D2,
        h: 12,
        m: 30,
        go: tabBtn("Schedule"),
        hl: 'input[data-mcl="2E"][data-mcrun="0"]',
        title: "Override a wrong L2L count",
        ctx: "L2L is under-counting 2E's 001886. The line lead's count is 825.",
        task: "In <b>Schedule</b>, type <b>825</b> in 2E 001886's <b>Made</b> box.",
        check: function () {
          return +((S().mrun || {})["2026-11-17|2E|0"] || 0) > 0;
        },
        ok: "Your number replaces L2L for that product until you clear it."
      },
      {
        d: D2,
        h: 12,
        m: 35,
        go: tabBtn("Schedule"),
        hl: 'input[data-mcl="MP4"][data-mcdone="1"]',
        title: "Close a run short on purpose",
        ctx: "MP4 is ending 005307 early to hold the schedule.",
        task: "Tick <b>Done</b> on MP4 005307.",
        check: function () {
          return (S().dones || {})["2026-11-17|MP4|1"] != null;
        },
        ok: "The missing cases stop counting as time behind. They still show as short."
      },
      {
        d: D2,
        h: 13,
        m: 15,
        go: tabBtn("Schedule"),
        hl: '[data-sx="2026-11-17|PL2|1"]',
        title: "Move a run the scheduler moved",
        ctx: "The scheduler pushed PL2's 001853 from 4:00 to 4:30 PM on purpose.",
        task: "Open 001853's <b>▼</b> and set <b>This product started at</b> to <b>4:30 PM</b>.",
        check: function () {
          var o = (S().off || {})["2026-11-17|PL2"] || {};
          return o.v === 2
            ? (o.t || []).some(function (q) {
                return q[0] === 1 && q[1] >= 985;
              })
            : +(o[1] || 0) > 0;
        },
        ok: "Planned moves only. A late startup (like PXM6's) stays as time behind, with a reason."
      },
      {
        d: D2,
        h: 14,
        m: 0,
        go: tabBtn("Board"),
        hl: '.attn [data-actnew][data-actl="PXM6"]',
        title: "Act on the catch-up rate",
        ctx: "PXM6's alert says it can't recover in this run.",
        task: 'Use <b>+ Action</b> on PXM6\'s alert to record your decision, e.g. "Run PXM6 into 2nd shift; tell scheduler".',
        check: function () {
          return acts().some(function (a) {
            return a.src === "alert" && a.l === "PXM6";
          });
        },
        ok: "Decided at 2:00, with an owner, instead of explained at 5:30."
      },
      {
        d: D2,
        h: 15,
        m: 40,
        go: tabBtn("Schedule"),
        hl: 'input[data-mcl="2E"][data-mcrun="0"]',
        title: "Hand counting back to L2L",
        ctx: "L2L caught up on 2E.",
        task: "Empty 2E 001886's <b>Made</b> box.",
        check: function () {
          return !("2026-11-17|2E|0" in (S().mrun || {}));
        },
        ok: "Otherwise 2E would look stuck at 825 for the rest of the day."
      },
      {
        d: D2,
        h: 17,
        m: 45,
        go: tabBtn("Huddle"),
        hl: '[data-hcopy="s"]',
        title: "Hand off to 2nd shift",
        ctx: "End of 1st shift.",
        task: "In <b>Huddle</b>, tap <b>Copy shift handoff</b>.",
        check: function () {
          return !!T.ev["copy:Shift handoff"];
        },
        ok: "Paste it into the 2nd-shift chat: status, what's running, reasons from the last 4 hours."
      }
    ],
    mgr: [
      {
        d: D2,
        h: 9,
        m: 30,
        go: tabBtn("Huddle"),
        hl: '[data-hcopy="h"]',
        title: "Run the daily huddle",
        ctx: "Tier meeting. Huddle shows yesterday, this week's losses, right now and open actions.",
        task: "Open <b>Huddle</b> and tap <b>Copy huddle summary</b>.",
        check: function () {
          return !!T.ev["copy:Huddle summary"];
        },
        ok: "Paste it into Teams: that's the meeting record."
      },
      {
        d: D2,
        h: 9,
        m: 35,
        go: tabBtn("Actions"),
        hl: '[data-actedit="a3"]',
        title: "Re-date an overdue action",
        ctx: "Maintenance says the PL1 chuck part arrives Friday.",
        task: "In <b>Actions</b>, open the PL1 capper chuck action, set <b>Due</b> to <b>11/20/2026</b> and Save.",
        check: function () {
          return ((S().act || {}).a3 || {}).due === "2026-11-20";
        },
        ok: "It drops off the overdue list but stays open."
      },
      {
        d: D2,
        h: 11,
        m: 0,
        go: tabBtn("Today"),
        hl: '.attn [data-actnew][data-actl="PXM6"]',
        title: "Assign something from your phone",
        ctx: "PXM6 is still well behind.",
        task: 'On <b>Today</b>, tap <b>+ Action</b> on PXM6\'s alert (e.g. "Get rebuild date from maintenance") and Save.',
        check: function () {
          return acts().some(function (a) {
            return a.src === "alert" && a.l === "PXM6";
          });
        },
        ok: "No desk needed: it's on everyone's Actions list."
      },
      {
        d: D2,
        h: 11,
        m: 5,
        go: tabBtn("Today"),
        hl: '[data-mnote^="PXM6|"]',
        title: "Leave a speed note",
        ctx: "You heard the filler is limited to 110 units/min.",
        task: "On PXM6's card, tap <b>add note</b> and write why it isn't at target speed.",
        check: function () {
          var r = S().rnote || {};
          return Object.keys(r).some(function (k) {
            return k.indexOf("PXM6|") === 0 && ((r[k].why || "") + (r[k].sug || "")).length > 3;
          });
        },
        ok: "Supervisors and CI see the same note in Line speeds."
      },
      {
        d: D2,
        h: 11,
        m: 30,
        go: function () {},
        hl: ".qs",
        title: "Find a product",
        ctx: "Someone asks when 8176 runs.",
        task: "Tap the <b>magnifier</b>, type <b>8176</b> and pick the result.",
        check: function () {
          return !!T.ev.search;
        },
        ok: "Jumps straight to the line running it."
      },
      {
        d: D2,
        h: 15,
        m: 40,
        go: tabBtn("Today"),
        hl: '.su-go[data-su^="2026-11-17|2E"]',
        title: "Catch a missed startup",
        ctx: "2E's startup was never reported.",
        task: "On 2E's card, tap <b>Report startup</b>.",
        check: function () {
          return !!(S().su || {})["2026-11-17|2E"];
        },
        ok: "Needs attention clears it, and the startups workbook gets the row."
      },
      {
        d: D2,
        h: 15,
        m: 45,
        go: function () {},
        hl: '[data-tab="Week"]',
        title: "Check the week",
        ctx: "How is the week tracking?",
        task: "Open the <b>Week</b> tab.",
        check: function () {
          return X.getTab() === "Week";
        },
        ok: "Each line by day: % made, or what's still planned."
      },
      {
        d: D3,
        h: 6,
        m: 40,
        go: tabBtn("Actions"),
        hl: '[data-actst="a1|done"]',
        title: "Close the loop",
        ctx: "Wednesday. The film-roll kanban at PXM6 is in place.",
        task: "In <b>Actions</b>, tap <b>Mark done</b> on the film-roll action.",
        check: function () {
          return ((S().act || {}).a1 || {}).st === "done";
        },
        ok: "After a week its card compares Material-short minutes before vs since."
      }
    ],
    ci: [
      {
        d: D2,
        h: 5,
        m: 30,
        go: function () {},
        hl: "#bSet",
        title: "Check the settings",
        ctx: "Every utilization number uses the capacity setting.",
        task: "Open <b>Settings</b> (gear) and check <b>Capacity</b> is 20.",
        check: function () {
          var p = $("panel");
          return !!p && !p.hidden && p.offsetHeight > 40;
        },
        ok: "Load schedule file and Send schedules to all devices live here too."
      },
      {
        d: D3,
        h: 7,
        m: 0,
        go: tabBtn("Huddle"),
        hl: ".par",
        title: "Read the Pareto",
        ctx: "Wednesday morning. Huddle shows this week's loss Pareto.",
        task: "Which loss has the most minutes this week?",
        quiz: true,
        check: function () {
          return !!T.st.quizOk;
        },
        ok: "That's the next kaizen target."
      },
      {
        d: D3,
        h: 7,
        m: 5,
        go: tabBtn("Actions"),
        hl: '[data-actst="a2|doing"]',
        title: "Start your action",
        ctx: "The SMED review on MP4 is yours.",
        task: "In <b>Actions</b>, tap <b>Start</b> on the SMED review.",
        check: function () {
          return ((S().act || {}).a2 || {}).st === "doing";
        },
        ok: "Status shows in the huddle for everyone."
      },
      {
        d: D3,
        h: 7,
        m: 10,
        go: tabBtn("Actions"),
        hl: '[data-actst="a1|done"]',
        title: "Close a finished fix",
        ctx: "Film rolls are now staged at PXM6.",
        task: "Tap <b>Mark done</b> on the film-roll action, then look at its card under <b>Done</b>.",
        check: function () {
          return ((S().act || {}).a1 || {}).st === "done";
        },
        ok: "After a week the card shows loss minutes per week before vs since."
      },
      {
        d: D3,
        h: 10,
        m: 0,
        go: tabBtn("Trends"),
        hl: '[data-txm="oee"]',
        title: "OEE by line",
        ctx: "Friday weekly review.",
        task: "In <b>Trends</b>, tap the <b>OEE</b> card and tick <b>one line per production line</b>.",
        check: function () {
          return X.TX.m === "oee" && !!X.TX.split;
        },
        ok: "Lines over 100% mean their Line speeds target is too low."
      },
      {
        d: D3,
        h: 10,
        m: 10,
        go: tabBtn("Line speeds"),
        hl: "#spDiff",
        title: "Find speed mismatches",
        ctx: "The schedule sometimes uses a different rate than the target.",
        task: "In <b>Line speeds</b>, tick <b>only where the schedule uses a different speed</b>.",
        check: function () {
          return !!X.SP.diff;
        },
        ok: "Each one is a target to fix or a schedule to correct."
      },
      {
        d: D3,
        h: 10,
        m: 20,
        go: tabBtn("Demand"),
        hl: '[data-dmt="PXM6"]',
        title: "Demand by line",
        ctx: "Volume, mix and changeovers per line.",
        task: "In <b>Demand</b>, open the <b>PXM6</b> report.",
        check: function () {
          return X.DM.view === "PXM6";
        },
        ok: "Top/bottom products, changeover % and the all-time trend."
      },
      {
        d: D3,
        h: 10,
        m: 30,
        go: tabBtn("Demand"),
        hl: '[data-dmt="build"]',
        title: "Build your own metric",
        ctx: "Any ratio from the schedule data.",
        task: "Tap <b>+ Build a metric</b>, pick one (e.g. Cases per changeover) and <b>Save</b>.",
        check: function () {
          return Object.keys(S().cm || {}).length > 0;
        },
        ok: "Saved metrics show for every device under My metrics."
      },
      {
        d: D3,
        h: 10,
        m: 40,
        go: tabBtn("Full schedule"),
        hl: '[data-fsec="pb"]',
        title: "Check data problems",
        ctx: "Bad workbook rows make every number wrong.",
        task: "In <b>Full schedule</b>, open <b>Problems</b>.",
        check: function () {
          return X.FS.sec === "pb";
        },
        ok: "Missing counts, over-capacity days and hour mismatches."
      },
      {
        d: D3,
        h: 10,
        m: 50,
        go: tabBtn("Trends"),
        hl: "[data-txx]",
        title: "Send the data",
        ctx: "Your boss wants the numbers.",
        task: "In <b>Trends</b>, tap <b>Download everything (.xlsx)</b>.",
        check: function () {
          return !!T.ev.export;
        },
        ok: "Includes Losses and Actions sheets."
      }
    ]
  };
  var NAME = { sup: "Supervisor", mgr: "Manager", ci: "Albert (CI)" };
  var css = document.createElement("style");
  css.textContent =
    '#vsw,a[href*="hub.html"]{display:none!important}' +
    '#coach{position:fixed;right:16px;bottom:calc(16px + env(safe-area-inset-bottom,0px));width:360px;max-width:calc(100vw - 32px);z-index:200;background:#141414;color:#f4f1ec;border-radius:16px;box-shadow:0 18px 40px rgba(0,0,0,.35);font:15px/1.45 -apple-system,BlinkMacSystemFont,"Segoe UI",sans-serif;overflow:hidden}' +
    "#coach .ch{display:flex;align-items:center;gap:8px;padding:10px 14px;background:#232120;cursor:pointer}#coach .ch b{font-size:13px;letter-spacing:.02em}#coach .ck{margin-left:auto;font-weight:700;font-size:14px;color:#f0c35a}" +
    "#coach .pg{height:4px;background:#333}#coach .pg i{display:block;height:100%;background:#f0c35a}" +
    "#coach .cb{padding:12px 14px 14px}#coach h4{margin:0 0 4px;font-size:18px;line-height:1.2}#coach .cx{color:#bdb6ab;font-size:13.5px;margin-bottom:8px}#coach .ct{background:#2a2725;border-radius:10px;padding:10px 12px}#coach .ct b{color:#fff}" +
    '#coach .ok{margin-top:8px;color:#8fe0b0;font-size:13.5px}#coach .ok:before{content:"\\2713  ";font-weight:800}' +
    "#coach .cbt{display:flex;gap:8px;margin-top:10px;flex-wrap:wrap}#coach button{font:600 14px inherit;font-family:inherit;border:1px solid #555;background:#2a2725;color:#f4f1ec;border-radius:999px;padding:8px 14px;min-height:38px;cursor:pointer}#coach button.pri{background:#f0c35a;color:#141414;border-color:#f0c35a}#coach button:disabled{opacity:.35;cursor:default}" +
    "#coach .qz{display:grid;gap:6px;margin-top:8px}#coach .qz button{text-align:left;border-radius:10px}#coach .qz button.bad{border-color:#e07060;color:#f3a596}" +
    "#coach.min .cb,#coach.min .pg{display:none}#coach .lk2{background:none;border:0;color:#bdb6ab;text-decoration:underline;padding:4px 0;min-height:0}" +
    ".trhl{outline:3px solid #f0c35a!important;outline-offset:3px;border-radius:8px;animation:trp 1.2s ease-in-out 3}@keyframes trp{50%{outline-color:rgba(240,195,90,.2)}}" +
    '#trpick{position:fixed;inset:0;z-index:300;background:rgba(20,20,20,.86);display:flex;align-items:center;justify-content:center;padding:16px;font:15px/1.5 -apple-system,BlinkMacSystemFont,"Segoe UI",sans-serif}' +
    "#trpick .bx{background:#f6f3ee;color:#141414;border-radius:18px;max-width:760px;width:100%;padding:24px}#trpick h2{margin:0 0 6px;font-size:28px;line-height:1.1}#trpick p{margin:0 0 16px;color:#5d5a55}" +
    "#trpick .rl{display:grid;grid-template-columns:repeat(auto-fit,minmax(200px,1fr));gap:10px}#trpick a{display:block;text-decoration:none;color:#141414;background:#fff;border:1px solid #d6d0c6;border-radius:14px;padding:14px 16px}#trpick a b{display:block;font-size:18px}#trpick a span{color:#5d5a55;font-size:14px}#trpick a i{display:block;width:28px;height:5px;border-radius:3px;margin-bottom:8px}" +
    "@media(max-width:700px){#coach{left:8px;right:8px;width:auto;max-width:none;bottom:calc(8px + env(safe-area-inset-bottom,0px))}body{padding-bottom:280px}body.coachmin{padding-bottom:70px}}";
  document.head.appendChild(css);
  if (T.role === "pick") {
    var pk = document.createElement("div");
    pk.id = "trpick";
    pk.innerHTML =
      '<div class="bx"><h2>Practice day</h2><p>A simulated Tuesday on MP4, PXM6, PL2 and 2E. Pick a role and do that role\'s tasks as the clock moves through the day. Nothing you do here touches real data.</p><div class="rl">' +
      '<a href="practice.html?role=sup"><i style="background:#c8371e"></i><b>Supervisor</b><span>11 tasks · Full view · startups, lost-hour reasons, counts, handoff</span></a>' +
      '<a href="practice-lite.html?role=mgr"><i style="background:#2c5f93"></i><b>Manager</b><span>8 tasks · Lite view · huddle, actions, phone check-ins</span></a>' +
      '<a href="practice.html?role=ci"><i style="background:#2e7d4f"></i><b>Albert (CI)</b><span>10 tasks · Full view · Pareto, actions, trends, demand, export</span></a></div>' +
      '<p style="margin:14px 0 0;font-size:13px">About 10 minutes per role. Each role keeps its own progress on this device.</p></div>';
    document.body.appendChild(pk);
    return;
  }
  var L = STEPS[T.role],
    st = T.st;
  st.i = st.i || 0;
  st.done = st.done || {};
  var box = document.createElement("div");
  box.id = "coach";
  if (st.min) {
    box.classList.add("min");
    document.body.classList.add("coachmin");
  }
  document.body.appendChild(box);
  function clock(t) {
    var d = new Date(t),
      h = d.getHours(),
      m = d.getMinutes();
    return (
      ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"][d.getDay()] +
      " " +
      (h % 12 || 12) +
      ":" +
      (m < 10 ? "0" : "") +
      m +
      (h < 12 ? " AM" : " PM")
    );
  }
  function enter(i, first) {
    st.i = i;
    var s = L[i];
    if (!s) {
      st.t = T.t;
      T.saveSt();
      draw();
      return;
    }
    var t = tm(s.d, s.h, s.m),
      dchg = $("date") && $("date").value !== s.d;
    if (i >= 4 && T.role === "ci") t = tm("2026-11-20", s.h, s.m);
    T.t = t;
    st.t = t;
    T.saveSt();
    try {
      if (dchg) {
        X.fillDates(s.d);
        $("date").value = s.d;
      }
      X.applyAll();
      X.render();
    } catch (e) {
      console.error(e);
    }
    if (!first && s.go)
      try {
        s.go();
      } catch (e) {}
    draw();
  }
  function quizHtml() {
    var P = X.paretoData(monday(curD()), curD(), "");
    if (!P.length) return '<div class="cx">No losses logged this week.</div>';
    var opts = P.slice(0, 4)
      .map(function (x) {
        return x.c;
      })
      .sort();
    return (
      '<div class="qz">' +
      opts
        .map(function (c) {
          return '<button data-qz="' + c + '">' + X.LOSSN[c] + "</button>";
        })
        .join("") +
      "</div>"
    );
  }
  function curD() {
    return ($("date") || {}).value || D3;
  }
  function monday(d) {
    var x = new Date(d + "T12:00:00"),
      w = (x.getDay() + 6) % 7;
    x.setDate(x.getDate() - w);
    var y = x.getFullYear(),
      m = x.getMonth() + 1,
      dd = x.getDate();
    return y + "-" + (m < 10 ? "0" : "") + m + "-" + (dd < 10 ? "0" : "") + dd;
  }
  function draw() {
    var i = st.i,
      s = L[i],
      n = L.length,
      doneN = Object.keys(st.done).length;
    var head =
      '<div class="ch" data-cmin="1"><b>PRACTICE · ' +
      NAME[T.role].toUpperCase() +
      '</b><span class="ck">' +
      clock(T.t) +
      '</span></div><div class="pg"><i style="width:' +
      (100 * Math.min(i, n)) / n +
      '%"></i></div>';
    if (!s) {
      box.innerHTML =
        head +
        '<div class="cb"><h4>Day complete</h4><div class="cx">' +
        doneN +
        " of " +
        n +
        " tasks done as " +
        (T.role === "ci" ? "Albert (CI)" : "the " + NAME[T.role]) +
        '.</div><div class="ct">Try another role, or restart to practise again. Your real app and data were never touched.</div><div class="cbt"><button class="pri" data-cgo="pick">Pick a role</button><button data-crst="1">Restart</button><button data-cback="1">Back</button></div></div>';
      return;
    }
    var ok = !!st.done[i];
    box.innerHTML =
      head +
      '<div class="cb"><div class="cx">Task ' +
      (i + 1) +
      " of " +
      n +
      " · " +
      s.ctx +
      "</div><h4>" +
      s.title +
      '</h4><div class="ct">' +
      s.task +
      (s.quiz && !ok ? quizHtml() : "") +
      "</div>" +
      (ok ? '<div class="ok">' + s.ok + "</div>" : "") +
      '<div class="cbt">' +
      (ok
        ? '<button class="pri" data-cnext="1">Next →</button>'
        : '<button class="pri" data-cshow="1">Show me</button><button data-cnext="1">Skip</button>') +
      (i > 0 ? '<button data-cback="1">Back</button>' : "") +
      '<button class="lk2" data-cgo="pick">Roles</button><button class="lk2" data-crst="1">Restart</button></div></div>';
  }
  function show() {
    var s = L[st.i];
    if (!s) return;
    try {
      s.go && s.go();
    } catch (e) {}
    setTimeout(function () {
      var el = document.querySelector(s.hl);
      if (!el) {
        var c = box.querySelector(".ct");
        if (c && !c.querySelector(".nf"))
          c.insertAdjacentHTML(
            "beforeend",
            '<div class="nf" style="margin-top:6px;color:#f0c35a;font-size:13px">Not on screen yet. Scroll down, or open the tab named in the task.</div>'
          );
        return;
      }
      document.querySelectorAll(".trhl").forEach(function (e) {
        e.classList.remove("trhl");
      });
      el.classList.add("trhl");
      el.scrollIntoView({ behavior: "smooth", block: "center", inline: "center" });
      setTimeout(function () {
        el.classList.remove("trhl");
      }, 4000);
    }, 450);
  }
  box.addEventListener("click", function (e) {
    var b = e.target.closest("button,[data-cmin]");
    if (!b) return;
    var d = b.dataset;
    if (d.cmin) {
      st.min = !st.min;
      box.classList.toggle("min", !!st.min);
      document.body.classList.toggle("coachmin", !!st.min);
      T.saveSt();
      return;
    }
    if (d.cnext) {
      enter(st.i + 1);
      return;
    }
    if (d.cback) {
      enter(Math.max(0, st.i - 1));
      return;
    }
    if (d.cshow) {
      show();
      return;
    }
    if (d.qz) {
      var P = X.paretoData(monday(curD()), curD(), "");
      if (P.length && P[0].c === d.qz) {
        st.quizOk = 1;
        T.saveSt();
      } else {
        b.classList.add("bad");
        b.textContent += " — not the top one";
      }
      return;
    }
    if (d.cgo) {
      location.href = "practice.html";
      return;
    }
    if (d.crst) {
      try {
        localStorage.removeItem(T.key);
        localStorage.removeItem("ht_practice_" + T.role);
      } catch (x) {}
      location.reload();
      return;
    }
  });
  var mo = $("modal");
  if (mo) {
    new MutationObserver(function () {
      box.style.display = mo.innerHTML.trim() ? "none" : "";
    }).observe(mo, { childList: true, subtree: false });
  }
  setInterval(function () {
    var s = L[st.i];
    if (!s || st.done[st.i]) return;
    var r = false;
    try {
      r = s.check();
    } catch (e) {}
    if (r) {
      st.done[st.i] = 1;
      T.saveSt();
      draw();
    }
  }, 600);
  enter(st.i, true);
})();
