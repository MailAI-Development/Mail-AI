/* "Try it" box on the homepage: sends one pasted email to POST /v2/try (no sign-in, limited per day)
   and draws the vessels and cargoes it finds, in the same table style as the hero preview. */
(function () {
  var SAMPLES = {
    vessels: [
      "Subject: OPEN TONNAGE LIST - SUPRAMAX / ULTRAMAX",
      "",
      "Good morning,",
      "",
      "Please find our open tonnage below:",
      "",
      "MV OCEAN PEARL 58K DWT / BLT 2014 - OPEN SINGAPORE 02-05 DEC",
      "MV ATLANTIC DAWN 63K DWT / BLT 2017 - OPEN SANTOS 10 DEC",
      "MV KESTREL BAY 57K DWT / BLT 2011 - OPEN ISKENDERUN 05/08 DEC",
      "MV NORDIC TERN 61K DWT / BLT 2016 - OPEN QINGDAO PPT",
      "",
      "Pls revert with suitable cargoes.",
      "",
      "Best regards",
      "North Sea Chartering",
    ].join("\n"),
    cargoes: [
      "Subject: Cargo orders - various",
      "",
      "Pls offer:",
      "",
      "1) 55,000 MT 10PCT COAL",
      "RICHARDS BAY / KRISHNAPATNAM",
      "15-24 DEC",
      "30,000 SHINC / 25,000 SHINC",
      "3.75 PCT TTL",
      "",
      "2) 33,000 MT 10PCT SOYABEAN MEAL",
      "PARANAGUA / RAVENNA",
      "20-30 DEC",
      "6,000 SSHEX / 4,000 SSHEX",
      "5 PCT TTL",
      "",
      "3) ACCT STEELWAY",
      "35,000 MT 5PCT STEEL COILS",
      "TIANJIN / JEBEL ALI",
      "10-15 DEC",
      "3.75 PCT",
      "",
      "Baltic Desk",
    ].join("\n"),
  };

  var text = document.getElementById("try-text");
  var go = document.getElementById("try-go");
  var status = document.getElementById("try-status");
  var result = document.getElementById("try-result");
  if (!text || !go) return;

  function esc(v) {
    return String(v == null ? "" : v).replace(/[&<>"']/g, function (c) {
      return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c];
    });
  }
  function cell(v, cls) {
    return '<td' + (cls ? ' class="' + cls + '"' : "") + ">" + (v == null || v === "" ? "–" : esc(v)) + "</td>";
  }
  function place(loc, cc) {
    if (!loc) return "<td>–</td>";
    return "<td>" + esc(loc) + (cc ? '<span class="cc">' + esc(cc) + "</span>" : "") + "</td>";
  }
  function qty(c) {
    if (c.qty_min_k == null && c.qty_max_k == null) return null;
    var a = c.qty_min_k, b = c.qty_max_k;
    if (a == null || b == null || a === b) return (a != null ? a : b) + "K";
    return a + "-" + b + "K";
  }
  function table(head, rows) {
    // "in": already shown (reveal.js only fades in what was on the page at load, so it would stay invisible)
    return '<div class="preview in"><div class="scroll"><table class="positions"><thead><tr>' + head +
      "</tr></thead><tbody>" + rows + "</tbody></table></div></div>";
  }

  function render(data) {
    var v = data.vessels || [], c = data.cargoes || [], html = "";
    if (v.length) {
      html += '<h3>Vessels <span>' + v.length + "</span></h3>" + table(
        '<th>Vessel</th><th class="num">DWT</th><th class="num">Built</th><th>Open</th><th>Date</th>',
        v.map(function (x) {
          return "<tr>" + cell(x.name, "vessel") + cell(x.dwt_k != null ? x.dwt_k + "K" : null, "num") +
            cell(x.built, "num") + place(x.open_location, x.open_country) + cell(x.open_date, "tabular") + "</tr>";
        }).join(""));
    }
    if (c.length) {
      html += '<h3>Cargoes <span>' + c.length + "</span></h3>" + table(
        '<th>Cargo</th><th class="num">Qty</th><th>Load</th><th>Discharge</th><th>Laycan</th><th>Account</th>',
        c.map(function (x) {
          var name = (x.kind === "time_charter" ? '<span class="kind">TC</span>' : "") + esc(x.cargo || (x.kind === "time_charter" ? "TIME CHARTER" : "–"));
          return '<tr><td class="vessel">' + name + "</td>" + cell(qty(x), "num") + place(x.load_location, x.load_country) +
            place(x.discharge_location, x.discharge_country) + cell(x.laycan, "tabular") + cell(x.account) + "</tr>";
        }).join(""));
    }
    if (!html) {
      html = '<p class="empty">No open vessels or cargo orders found in that text. Try pasting a whole position list or cargo order, including the subject line.</p>';
    }
    html += '<div class="try-cta"><p>Want this for every list in your inbox, updated as they arrive?</p>' +
      '<a class="btn primary" href="/app/">Start free trial</a>' +
      '<a class="btn" href="/app/?try">Drop in more emails, no sign-in</a></div>';
    result.innerHTML = html;
    result.hidden = false;
  }

  function setStatus(msg, isError) {
    status.textContent = msg || "";
    status.className = "try-status" + (isError ? " error" : "");
  }

  document.querySelectorAll("[data-sample]").forEach(function (b) {
    b.addEventListener("click", function () {
      text.value = SAMPLES[b.getAttribute("data-sample")] || "";
      setStatus("");
      text.focus();
      text.setSelectionRange(0, 0);
      text.scrollTop = 0;
    });
  });

  go.addEventListener("click", function () {
    var t = text.value.trim();
    if (!t) { setStatus("Paste an email first, or load a sample.", true); text.focus(); return; }
    go.disabled = true;
    setStatus("Reading the email…");
    fetch("/v2/try", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ text: t }) })
      .then(function (r) {
        return r.json().catch(function () { return {}; }).then(function (d) { return { ok: r.ok, d: d }; });
      })
      .then(function (res) {
        if (!res.ok) { setStatus(res.d.detail || "Something went wrong. Please try again.", true); return; }
        var n = (res.d.vessels || []).length + (res.d.cargoes || []).length;
        setStatus(n ? "Done." : "");
        render(res.d);
        result.scrollIntoView({ behavior: "smooth", block: "nearest" });
      })
      .catch(function () { setStatus("Couldn't reach Mail AI. Check your connection and try again.", true); })
      .then(function () { go.disabled = false; });
  });
})();
