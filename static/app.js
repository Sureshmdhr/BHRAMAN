(function () {
  "use strict";

  const pad = (n) => String(n).padStart(2, "0");
  const todayPromise = fetch("/api/today")
    .then((r) => r.json())
    .catch(() => ({ year: 2083, month: 1, day: 1 }));

  function parseDate(value) {
    const parts = (value || "").trim().split("/");
    if (parts.length === 3 && parts.every((p) => /^\d+$/.test(p.trim()))) {
      return { year: +parts[0], month: +parts[1], day: +parts[2] };
    }
    return null;
  }

  function closeOverlay(overlay) {
    if (overlay && overlay.parentNode) overlay.parentNode.removeChild(overlay);
  }

  function openCalendar(input) {
    const initial = parseDate(input.value);
    todayPromise.then((today) => {
      const state = initial || { year: today.year, month: today.month, day: today.day };

      const overlay = document.createElement("div");
      overlay.className = "cal-overlay";
      const cal = document.createElement("div");
      cal.className = "cal";
      overlay.appendChild(cal);
      document.body.appendChild(overlay);

      const head = document.createElement("div");
      head.className = "cal-head";
      const prev = document.createElement("button");
      prev.className = "cal-nav";
      prev.textContent = "‹";
      const title = document.createElement("div");
      title.className = "cal-title";
      const yearInput = document.createElement("input");
      yearInput.type = "number";
      yearInput.className = "cal-year";
      yearInput.min = "2000";
      yearInput.max = "2100";
      yearInput.value = state.year;
      const next = document.createElement("button");
      next.className = "cal-nav";
      next.textContent = "›";
      head.appendChild(prev);
      head.appendChild(title);
      head.appendChild(yearInput);
      head.appendChild(next);
      cal.appendChild(head);

      const week = document.createElement("div");
      week.className = "cal-week";
      ["आइत", "सोम", "मंगल", "बुध", "बिहि", "शुक्र", "शनि"].forEach((d) => {
        const s = document.createElement("span");
        s.textContent = d;
        week.appendChild(s);
      });
      cal.appendChild(week);

      const grid = document.createElement("div");
      grid.className = "cal-grid";
      cal.appendChild(grid);

      const foot = document.createElement("div");
      foot.className = "cal-foot";
      const todayBtn = document.createElement("button");
      todayBtn.className = "btn small";
      todayBtn.textContent = "आज";
      const cancelBtn = document.createElement("button");
      cancelBtn.className = "btn small";
      cancelBtn.textContent = "रद्द";
      foot.appendChild(todayBtn);
      foot.appendChild(cancelBtn);
      cal.appendChild(foot);

      function choose(y, m, d) {
        input.value = `${y}/${pad(m)}/${pad(d)}`;
        input.dispatchEvent(new Event("change", { bubbles: true }));
        closeOverlay(overlay);
      }

      function shift(step) {
        let m = state.month + step;
        let y = state.year;
        if (m < 1) {
          m = 12;
          y -= 1;
        } else if (m > 12) {
          m = 1;
          y += 1;
        }
        if (y < 2000) y = 2000;
        if (y > 2100) y = 2100;
        state.year = y;
        state.month = m;
        yearInput.value = y;
        render();
      }

      function render() {
        grid.innerHTML = "";
        title.textContent = `${state.year} · ${monthName(state.month)}`;
        fetch(`/api/month/${state.year}/${state.month}`)
          .then((r) => r.json())
          .then((data) => {
            for (let i = 0; i < data.first; i++) {
              const blank = document.createElement("div");
              grid.appendChild(blank);
            }
            for (let d = 1; d <= data.length; d++) {
              const b = document.createElement("button");
              b.className = "cal-day";
              b.textContent = d;
              if (today.year === state.year && today.month === state.month && today.day === d) {
                b.classList.add("today");
              }
              if (initial && initial.year === state.year && initial.month === state.month && initial.day === d) {
                b.classList.add("selected");
              }
              b.addEventListener("click", () => choose(state.year, state.month, d));
              grid.appendChild(b);
            }
          });
      }

      prev.addEventListener("click", () => shift(-1));
      next.addEventListener("click", () => shift(1));
      yearInput.addEventListener("change", () => {
        const y = Math.min(2100, Math.max(2000, +yearInput.value || state.year));
        state.year = y;
        yearInput.value = y;
        render();
      });
      todayBtn.addEventListener("click", () =>
        choose(today.year, today.month, today.day)
      );
      cancelBtn.addEventListener("click", () => closeOverlay(overlay));
      overlay.addEventListener("click", (e) => {
        if (e.target === overlay) closeOverlay(overlay);
      });

      render();
    });
  }

  function monthName(month) {
    return [
      "बैशाख",
      "जेठ",
      "असार",
      "श्रावण",
      "भदौ",
      "असोज",
      "कात्तिक",
      "मंसिर",
      "पुस",
      "माघ",
      "फागुन",
      "चैत",
    ][month - 1];
  }

  function field(name) {
    return document.querySelector(`[name="${name}"]`);
  }

  function num(name) {
    const el = field(name);
    const value = parseFloat(el ? el.value : "");
    return isNaN(value) ? 0 : value;
  }

  function money(amount) {
    return (Math.round(amount * 100) / 100).toString() + "/-";
  }

  function setCalc(id, text) {
    const el = document.getElementById(id);
    if (el) el.textContent = text;
  }

  function recomputeBill() {
    if (!document.getElementById("calc-grand")) return;
    const rate = num("दर");
    const outAllow = num("दैनिक भत्‍ता दिन") * rate;
    const outFare = num("जाने भाडा");
    const incidental = num("फुटकर खर्च");
    const stayDaily = num("स्टे दिन") * rate;
    const retAllow = num("फर्किने जम्मा दिन") * rate;
    const retFare = num("फर्कने भाडा");
    const outTotal = outAllow + incidental + outFare;
    const retTotal = retAllow + retFare + incidental;
    const incidentalEls = document.querySelectorAll('.trip-form [name="फुटकर खर्च"]');
    let totalIncidental = 0;
    incidentalEls.forEach(el => { totalIncidental += parseFloat(el.value) || 0; });
    setCalc("calc-out-allow", money(outAllow));
    setCalc("calc-out-total", money(outTotal));
    setCalc("calc-stay-daily", money(stayDaily));
    setCalc("calc-stay-total", money(stayDaily));
    setCalc("calc-ret-allow", money(retAllow));
    setCalc("calc-ret-total", money(retTotal));
    setCalc("calc-total-fare", money(outFare + retFare));
    setCalc("calc-total-incidental", money(totalIncidental));
    setCalc("calc-total-allow", money(outAllow + stayDaily + retAllow));
    setCalc("calc-grand", money(outTotal + stayDaily + retTotal));
  }

  function updateBillSummary() {
    const rate = num("दर");
    const dailyDays = num("दैनिक भत्‍ता दिन");
    const outFare = num("जाने भाडा");
    const retFare = num("फर्कने भाडा");
    const stayDays = num("स्टे दिन");
    const hotelRate = num("होटल बास दर");
    const retDays = num("फर्किने जम्मा दिन");

    const totalFare = outFare + retFare;
    const totalAllowance = dailyDays * rate + stayDays * hotelRate + retDays * rate;

    const incidentalEls = document.querySelectorAll('.trip-form [name="फुटकर खर्च"]');
    let totalIncidental = 0;
    incidentalEls.forEach(el => { totalIncidental += parseFloat(el.value) || 0; });

    const grandTotal = totalFare + totalAllowance + totalIncidental;

    const bs1 = document.getElementById("bs-r1");
    const bs2 = document.getElementById("bs-r2");
    const bs4 = document.getElementById("bs-r4");
    const bs5 = document.getElementById("bs-r5");
    if (bs1) bs1.textContent = money(totalFare);
    if (bs2) bs2.textContent = money(totalAllowance);
    if (bs4) bs4.textContent = money(totalIncidental);
    if (bs5) bs5.textContent = money(grandTotal);
  }

  function applyRate(force = false) {
    const rank = field("दर्जा");
    if (!rank || !window.RATES) return;
    const value = window.RATES[rank.value];
    if (value != null && (force || !field("दर").value)) setValueEverywhere("दर", value);
  }

  function bsToDays(y, m, d) {
    return y * 365 + (m - 1) * 30 + d;
  }

  function addBsDays(y, m, d, n) {
  let yy = y, mm = m, dd = d + n;
  const lengths = window.BS_LENGTHS || {};
  while (dd > 0) {
    const len = (lengths[yy] && lengths[yy][mm - 1]) || 30;
    if (dd <= len) break;
    dd -= len;
    mm++;
    if (mm > 12) { mm = 1; yy++; }
  }
  while (dd < 1) {
    mm--;
    if (mm < 1) { mm = 12; yy--; }
    dd += (lengths[yy] && lengths[yy][mm - 1]) || 30;
  }
  return { year: yy, month: mm, day: dd };
}

function formatBs(y, m, d) {
  return y + "/" + pad(m) + "/" + pad(d);
}

function inclusiveDays(a, b) {
    const pa = parseDate(a);
    const pb = parseDate(b);
    if (!pa || !pb) return 1;
    const diff =
      bsToDays(pb.year, pb.month, pb.day) -
      bsToDays(pa.year, pa.month, pa.day);
    const n = diff + 1;
    return n > 0 ? n : 1;
  }

  function autoFillPage4(force = false) {
    const देखि = field("भ्रमण गर्ने अवधिः देखि");
    const सम्म = field("भ्रमण गर्ने अवधिः सम्म");
    const डे = देखि ? parseDate(देखि.value) : null;
    let सं = सम्म ? parseDate(सम्म.value) : null;

    // सम्म = देखि + 6 (BS) — only if सम्म empty or force
    if (डे && !सं) {
      const end = addBsDays(डे.year, डे.month, डे.day, 6);
      if (सम्म && (force || !सम्म.value)) {
        setValueEverywhere("भ्रमण गर्ने अवधिः सम्म", formatBs(end.year, end.month, end.day));
      }
      सं = { year: end.year, month: end.month, day: end.day };
    }

    const office = field("कार्यालय");
    if (office && office.value && (force || !field("प्रस्थान स्थान").value)) {
      setValueEverywhere("प्रस्थान स्थान", office.value);
    }

    const startVal = डे ? formatBs(डे.year, डे.month, डे.day) : "";
    if (डे) {
      if (force || !field("प्रस्थान मिति").value) setValueEverywhere("प्रस्थान मिति", startVal);
      if (force || !field("पहुँच मिति").value) setValueEverywhere("पहुँच मिति", startVal);
    }

    const साधन1 = field("भ्रमण गर्ने साधन");
    const साधन4 = field("भ्रमण साधन");
    if (साधन1 && साधन4 && (force || !साधन4.value)) साधन4.value = साधन1.value || "ट्याक्सी";

    document.querySelectorAll('.trip-form [name="फुटकर विवरण"]').forEach(function (el) {
        if (force || !el.value) el.value = "ट्याक्सी";
    });
    document.querySelectorAll('.trip-form [name="फुटकर खर्च"]').forEach(function (el) {
        if (force || !el.value) el.value = "500";
    });

    const dep = field("प्रस्थान मिति");
    const arr = field("पहुँच मिति");
    if (force || !field("दैनिक भत्‍ता दिन").value) {
      setValueEverywhere(
        "दैनिक भत्‍ता दिन",
        String(inclusiveDays(dep ? dep.value : "", arr ? arr.value : ""))
      );
    }

    if (सं) {
      const रिट4 = field("फर्कने पहुँच मिति");
      if (force || !रिट4.value) {
        setValueEverywhere("फर्कने पहुँच मिति", सम्म ? सम्म.value : formatBs(सं.year, सं.month, सं.day));
      }
    }
    if (force || !field("फर्किने जम्मा दिन").value) {
      setValueEverywhere(
        "फर्किने जम्मा दिन",
        String(inclusiveDays(डे ? startVal : "", सं ? formatBs(सं.year, सं.month, सं.day) : ""))
      );
    }

    // Stay date inputs: set from देखि+1 / सम्म-1 only if empty
    if (डे && सं) {
      const s1 = addBsDays(डे.year, डे.month, डे.day, 1);
      const e1 = addBsDays(सं.year, सं.month, सं.day, -1);
      const startInp = document.getElementById("stay-date-start");
      const endInp = document.getElementById("stay-date-end");
      if (startInp && (force || !startInp.value)) startInp.value = formatBs(s1.year, s1.month, s1.day);
      if (endInp && (force || !endInp.value)) endInp.value = formatBs(e1.year, e1.month, e1.day);
    }
    // col 7 stay row: calculate from stay date inputs — only if empty unless force
    const stayStart = document.getElementById("stay-date-start");
    const stayEnd = document.getElementById("stay-date-end");
    if (stayStart && stayEnd) {
      const stayDays = inclusiveDays(stayStart.value, stayEnd.value);
      if (force || !field("स्टे दिन").value) setValueEverywhere("स्टे दिन", String(stayDays));
    }

    const स्थान1 = field("भ्रमण गर्ने स्थान");
    const पं3 = field("पहुँच स्थान");
    if (स्थान1 && पं3 && (force || !पं3.value)) पं3.value = स्थान1.value;

    const रिट1 = field("फर्कने पहुँच स्थान");
    if (स्थान1 && रिट1 && (force || !रिट1.value)) रिट1.value = स्थान1.value;

    const रिट3 = field("कार्यालय");
    if (रिट3 && (force || !रिट3.value)) setValueEverywhere("कार्यालय", रिट3.value);

    const रिट7 = field("फर्किने जम्मा दिन");
    if (रिट7 && (force || !रिट7.value)) रिट7.value = "0.25";

    applyRate(force);
    recomputeBill();
  }

  function applyProfile(name) {
    const user = (window.USERS || []).find((u) => u.name === name);
    if (!user) return;
    const map = {
      Name: user.name,
      "संकेत नं": user.employee_code,
      दर्जा: user.designation,
      कार्यालय: user.office,
      ठेगाना: user.address,
    };
    Object.entries(map).forEach(([key, value]) => {
      const el = field(key);
      if (el) el.value = value || "";
    });
    applyRate();
    syncAll();
    autoFillPage4();
  }

  function escAttr(s) {
    return window.CSS && CSS.escape ? CSS.escape(s) : String(s).replace(/"/g, '\\"');
  }

  function setValueEverywhere(name, value) {
    document
      .querySelectorAll('.trip-form [name="' + escAttr(name) + '"]')
      .forEach(function (o) {
        if (o.value !== value) o.value = value;
      });
    document
      .querySelectorAll('[data-sync="' + escAttr(name) + '"]')
      .forEach(function (d) {
        if (d.textContent !== value) d.textContent = value;
      });
  }

  function syncAll() {
    document.querySelectorAll(".trip-form [name]").forEach(function (el) {
      if (el.name) setValueEverywhere(el.name, el.value);
    });
    recomputeBill();
  }

  function readPrintData() {
    const el = document.getElementById("print-data");
    if (!el) return {};
    try {
      return JSON.parse(el.textContent || "{}");
    } catch (e) {
      return {};
    }
  }

  function collectValues() {
    const data = Object.assign({}, readPrintData());
    document.querySelectorAll(".trip-form [name]").forEach(function (el) {
      if (el.name) data[el.name] = el.value;
    });
    return data;
  }

  function cssHref() {
    const links = document.querySelectorAll('link[rel="stylesheet"]');
    let href = "";
    links.forEach(function (l) {
      if (l.href && l.href.indexOf("style.css") !== -1) href = l.href;
    });
    if (href) return href;
    return links.length ? links[links.length - 1].href : "";
  }

  function buildPrintHtml(values, autoprint) {
    const papers = document.querySelectorAll(".tab-panel .paper");
    let body = "";
    papers.forEach(function (p) {
      const clone = p.cloneNode(true);
      clone.querySelectorAll("input,select,textarea").forEach(function (el) {
        const span = document.createElement("span");
        span.className = "fill";
        span.textContent = el.value || "";
        el.replaceWith(span);
      });
      clone.querySelectorAll(".date-btn").forEach(function (b) {
        b.remove();
      });
      const sheetClass = p.classList.contains("wide")
        ? "print-sheet landscape"
        : "print-sheet";
      body += '<section class="' + sheetClass + '">' + clone.outerHTML + "</section>";
    });
    return (
      '<!doctype html><html lang="ne"><head><meta charset="utf-8"><title>Print</title>' +
      '<link href="' +
      cssHref() +
      '" rel="stylesheet">' +
      '<script src="' +
      cssHref().replace("style.css", "table-resize.js") +
      '"></script>' +
      "<style>.tab-panel{display:block!important}.print-toolbar{display:none!important}</style>" +
      "</head><body class=\"print-body\">" +
      body +
      (autoprint
        ? '<script>window.addEventListener("load",function(){window.print();});<\/script>'
        : "") +
      "</body></html>"
    );
  }

  function openPrint(autoprint) {
    const html = buildPrintHtml(collectValues(), autoprint);
    const w = window.open("", "_blank");
    if (!w) return;
    w.document.open();
    w.document.write(html);
    w.document.close();
  }

  function wireSelection() {
    const checkAll = document.getElementById("check-all");
    const rowChecks = Array.prototype.slice.call(
      document.querySelectorAll(".row-check")
    );
    const selCount = document.getElementById("sel-count");
    const update = function () {
      if (selCount) {
        selCount.textContent =
          rowChecks.filter(function (c) {
            return c.checked;
          }).length + " selected";
      }
    };
    if (checkAll) {
      checkAll.addEventListener("change", function () {
        rowChecks.forEach(function (c) {
          c.checked = checkAll.checked;
        });
        update();
      });
    }
    rowChecks.forEach(function (c) {
      c.addEventListener("change", update);
    });
    const ps = document.getElementById("btn-print-selected");
    if (ps) {
      ps.addEventListener("click", function () {
        const rows = rowChecks
          .filter(function (c) {
            return c.checked;
          })
          .map(function (c) {
            return c.value;
          });
        if (!rows.length) {
          alert("Select at least one record.");
          return;
        }
        window.open("/print?autoprint=1&rows=" + rows.join(","), "_blank");
      });
    }
    update();
  }

  document.addEventListener("DOMContentLoaded", function () {
    const pv = document.getElementById("btn-preview");
    if (pv) pv.addEventListener("click", function () { openPrint(false); });
    const pr = document.getElementById("btn-print");
    if (pr) pr.addEventListener("click", function () { openPrint(true); });
    const af = document.getElementById("btn-autofill");
    if (af) af.addEventListener("click", function () { autoFillPage4(true); });
    wireSelection();

    document.querySelectorAll(".tab").forEach((tab) => {
      tab.addEventListener("click", () => {
        document.querySelectorAll(".tab").forEach((t) => t.classList.remove("active"));
        document.querySelectorAll(".tab-panel").forEach((p) => p.classList.remove("active"));
        tab.classList.add("active");
        const panel = document.getElementById("panel-" + tab.dataset.tab);
        if (panel) panel.classList.add("active");
      });
    });

    document.querySelectorAll(".date-btn").forEach((btn) => {
      btn.addEventListener("click", () => {
        const input = document.getElementById(btn.dataset.target);
        if (input) openCalendar(input);
      });
    });

    const userSelect = document.getElementById("user-select");
    if (userSelect) {
      userSelect.addEventListener("change", () => applyProfile(userSelect.value));
    }

    const designation = field("दर्जा");
    if (designation) {
      designation.addEventListener("change", function () {
        applyRate();
        syncAll();
      });
    }

    const form = document.querySelector(".trip-form");
    if (form) {
      const onEdit = function (e) {
        const t = e.target;
        if (t && t.name) {
          setValueEverywhere(t.name, t.value);
          recomputeBill();
        }
      };
      form.addEventListener("input", onEdit);
      form.addEventListener("change", onEdit);
    }

    [
      "दर",
      "जाने भाडा",
      "दैनिक भत्‍ता दिन",
      "फुटकर खर्च",
      "बस्ने दिन",
      "स्टे दिन",
      "होटल बास दर",
      "फर्कने भाडा",
      "फर्किने जम्मा दिन",
    ].forEach((name) => {
      const el = field(name);
      if (el) {
        el.addEventListener("input", recomputeBill);
        el.addEventListener("change", recomputeBill);
        el.addEventListener("input", updateBillSummary);
        el.addEventListener("change", updateBillSummary);
      }
    });

    // Also wire all फुटकर खर्च fields (outbound + return rows)
    document.querySelectorAll('.trip-form [name="फुटकर खर्च"]').forEach((el) => {
      el.addEventListener("input", updateBillSummary);
      el.addEventListener("change", updateBillSummary);
    });

    [
      "कार्यालय",
      "भ्रमण गर्ने स्थान",
      "भ्रमण गर्ने अवधिः देखि",
      "भ्रमण गर्ने अवधिः सम्म",
      "भ्रमण गर्ने साधन",
      "दर्जा",
      "प्रस्थान मिति",
      "पहुँच मिति",
      "फर्कने पहुँच मिति",
      "स्टे अवधि देखि",
      "स्टे अवधि सम्म",
    ].forEach((name) => {
      const el = field(name);
      if (el) {
        el.addEventListener("input", autoFillPage4);
        el.addEventListener("change", autoFillPage4);
      }
    });

    recomputeBill();
    autoFillPage4();
    updateBillSummary();
  });
})();