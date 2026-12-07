/* Laporan Daily: import Excel Laporan Daily, lalu buat ringkasan per hari.
   Semua proses di browser. Tidak ada data yang dikirim ke server. */
(function () {
  "use strict";

  var STORE_LAST = "ld.lastImport.v1";
  var STORE_MANUAL = "ld.manual.v1";
  var STORE_SOURCE = "ld.source";
  var STORE_PARAM = "ld.params.v1.";
  var STORE_FILE = "ld.lastFile.v1";
  var DEBUG = /[?&]debug=1/.test(location.search);
  function log() { if (DEBUG && window.console) console.log.apply(console, ["[LaporanDaily]"].concat([].slice.call(arguments))); }

  var BULAN = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli", "Agustus", "September", "Oktober", "November", "Desember"];
  var BLN = ["Jan", "Feb", "Mar", "Apr", "Mei", "Jun", "Jul", "Agu", "Sep", "Okt", "Nov", "Des"];
  var HARI = ["Minggu", "Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu"];

  /* Kolom yang dibaca dari Excel. Dicocokkan dengan teks judul kolom (baris 1 sampai 10).
     pol: "down" artinya turun = baik, "up" naik = baik, "flat" netral. */
  var FIELDS = [
    { key: "jual", match: ["PENJUALAN"], label: "Penjualan", unit: "rp" },
    { key: "terima", match: ["PENERIMAAN PIUTANG"], label: "Penerimaan piutang", unit: "rp" },
    { key: "piutang", match: ["SISA PIUTANG"], label: "Sisa piutang", unit: "rp", pol: "down" },
    { key: "dry", match: ["SISA STOCK DRY"], label: "Stock dry", unit: "rp", pol: "flat" },
    { key: "frozen", match: ["SISA STOCK FROZEN"], label: "Stock frozen", unit: "rp", pol: "flat" },
    { key: "rdry", match: ["SISA STOCK RETUR DRY"], label: "Stock retur dry", unit: "rp", pol: "down" },
    { key: "rfrozen", match: ["SISA STOCK RETUR FROZEN"], label: "Stock retur frozen", unit: "rp", pol: "down" },
    { key: "bs", match: ["SISA STOCK BS"], label: "Stock BS", unit: "rp", pol: "down" },
    { key: "sklaim", match: ["SISA STOCK KLAIM"], label: "Stock klaim", unit: "rp", pol: "down" },
    { key: "hutang", match: ["SISA HUTANG"], label: "Sisa hutang", unit: "rp", pol: "down" },
    { key: "rbeli", match: ["SISA RETUR PEMBELIAN"], label: "Sisa retur pembelian", unit: "rp", pol: "down" },
    { key: "klaiman", match: ["SISA KLAIMAN"], label: "Sisa klaiman", unit: "rp", pol: "down" },
    { key: "cair", match: ["PENCAIRAN KLAIMAN"], label: "Pencairan klaiman", unit: "rp", pol: "flat" },
    { key: "notaKirim", match: ["NOTA YANG BELUM TERKIRIM", "NOTA BELUM TERKIRIM"], label: "Nota belum terkirim", unit: "n", pol: "down" },
    { key: "notaBalik", match: ["NOTA YANG BELUM BALIK", "NOTA BELUM BALIK"], label: "Nota belum balik", unit: "n", pol: "down" }
  ];
  var FIELD = {}; FIELDS.forEach(function (f) { FIELD[f.key] = f; });
  var SECTIONS = {
    stock: ["dry", "frozen", "rdry", "rfrozen", "bs", "sklaim"],
    hutang: ["hutang", "rbeli"],
    klaim: ["klaiman", "cair"],
    nota: ["notaKirim", "notaBalik"]
  };
  var PARAMS = [
    { key: "targetJual", label: "Target penjualan sebulan", input: "pTJ", src: "sTJ" },
    { key: "targetTerima", label: "Target penerimaan piutang sebulan", input: "pTP", src: "sTP" },
    { key: "jualLalu", label: "Penjualan bulan lalu", input: "pJL", src: "sJL" },
    { key: "piutangLalu", label: "Sisa piutang bulan lalu", input: "pPL", src: "sPL" }
  ];

  var state = { data: null, sheetIdx: 0, dayIdx: 0, mode: "day" };
  var $ = function (id) { return document.getElementById(id); };

  /* ---------- Penyimpanan lokal (aman bila diblokir) ---------- */
  var memParams = {};
  function storeGet(k) { try { var v = localStorage.getItem(k); if (v) return JSON.parse(v); } catch (e) { log("localStorage tidak bisa dibaca", e); } return memParams[k] || null; }
  function storeSet(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); return true; } catch (e) { log("localStorage gagal", e); return false; } }

  /* ---------- Format angka ---------- */
  function fmtNum(n, dec) {
    return Number(n).toLocaleString("id-ID", { minimumFractionDigits: dec || 0, maximumFractionDigits: dec || 0 });
  }
  function fmtShort(n) {
    if (n === null || n === undefined || isNaN(n)) return "–";
    var a = Math.abs(n), s = n < 0 ? "-" : "";
    if (a >= 1e12) return s + trim(a / 1e12) + " T";
    if (a >= 1e9) return s + trim(a / 1e9) + " M";
    if (a >= 1e6) return s + trim(a / 1e6) + " jt";
    if (a >= 1e3) return s + trim(a / 1e3) + " rb";
    return s + fmtNum(a);
  }
  function trim(x) { return fmtNum(x, x >= 100 ? 0 : x >= 10 ? 1 : 2).replace(/,0+$/, "").replace(/(,\d*?)0+$/, "$1"); }
  function rp(n) { return n === null || n === undefined || isNaN(n) ? "–" : "Rp " + fmtShort(n); }
  function rpFull(n) { return n === null || n === undefined || isNaN(n) ? "" : "Rp " + fmtNum(Math.round(n)); }
  function val(f, n) { return f.unit === "n" ? (n === null || n === undefined ? "–" : fmtNum(n)) : rp(n); }
  function pct(x) { return x === null || isNaN(x) || !isFinite(x) ? "–" : fmtNum(x * 100, x * 100 < 10 ? 1 : 0) + "%"; }
  function parseInput(s) {
    if (s === null || s === undefined) return null;
    var t = String(s).trim().toLowerCase().replace(/^rp\.?\s*/, "");
    if (!t) return null;
    var mult = 1;
    var m = t.match(/\s*(t|m|jt|rb)$/);
    if (m) { mult = { t: 1e12, m: 1e9, jt: 1e6, rb: 1e3 }[m[1]]; t = t.slice(0, -m[0].length); t = t.replace(/\./g, "").replace(",", "."); }
    else t = t.replace(/[.\s]/g, "").replace(",", ".");
    var n = Number(t);
    return isFinite(n) ? n * mult : NaN;
  }
  function esc(s) { return String(s).replace(/[&<>"']/g, function (c) { return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]; }); }
  function norm(s) { return String(s || "").toUpperCase().replace(/\(.*?\)/g, " ").replace(/[^A-Z0-9 ]/g, " ").replace(/\s+/g, " ").trim(); }

  /* ---------- Baca Excel ---------- */
  function cellAt(ws, r, c) { return ws[XLSX.utils.encode_cell({ r: r, c: c })]; }
  function numAt(ws, r, c) {
    var cell = cellAt(ws, r, c);
    if (!cell || cell.v === null || cell.v === undefined || cell.v === "") return null;
    if (cell.t === "n") return cell.v;
    if (cell.t === "s") { var n = parseInput(cell.v); return n === null || isNaN(n) ? null : n; }
    return null;
  }
  function dateAt(ws, r, c) {
    var cell = cellAt(ws, r, c);
    if (!cell) return null;
    if (cell.t === "d" && cell.v instanceof Date) return { y: cell.v.getFullYear(), m: cell.v.getMonth() + 1, d: cell.v.getDate() };
    if (cell.t === "n" && cell.v > 20000 && cell.v < 80000) {
      var p = XLSX.SSF.parse_date_code(cell.v);
      return p ? { y: p.y, m: p.m, d: p.d } : null;
    }
    if (cell.t === "s") {
      var m = String(cell.v).trim().match(/^(\d{1,2})[\/\-. ](\d{1,2})[\/\-. ](\d{2,4})$/);
      if (m) { var y = +m[3]; if (y < 100) y += 2000; return { y: y, m: +m[2], d: +m[1] }; }
    }
    return null;
  }

  function parseSheet(ws, name) {
    if (!ws || !ws["!ref"]) return null;
    var range = XLSX.utils.decode_range(ws["!ref"]);
    var maxHdr = Math.min(range.e.r, 9);
    var cols = {}, dateCol = -1, hdrRow = -1, tJualCol = -1, tTerimaCol = -1;
    for (var r = range.s.r; r <= maxHdr; r++) {
      for (var c = range.s.c; c <= range.e.c; c++) {
        var cell = cellAt(ws, r, c);
        if (!cell || cell.t !== "s") continue;
        var t = norm(cell.v);
        if (t === "TANGGAL" && dateCol < 0) dateCol = c;
        if (t.indexOf("TARGET PENJUALAN") === 0) tJualCol = c;
        if (t.indexOf("TARGET PENERIMAAN") === 0) tTerimaCol = c;
        FIELDS.forEach(function (f) {
          if (cols[f.key] === undefined && f.match.indexOf(t) >= 0) { cols[f.key] = c; hdrRow = Math.max(hdrRow, r); }
        });
      }
    }
    if (cols.jual === undefined || cols.terima === undefined) { log("sheet dilewati", name, cols); return null; }
    if (dateCol < 0) dateCol = cols.jual - 1;

    var days = [], params = { targetJual: null, targetTerima: null, jualLalu: null, piutangLalu: null }, pcells = {};
    var A = function (r, c) { return XLSX.utils.encode_cell({ r: r, c: c }); };
    for (r = hdrRow + 1; r <= range.e.r; r++) {
      var dt = dateAt(ws, r, dateCol);
      if (dt) {
        var v = {}, any = false;
        FIELDS.forEach(function (f) { var n = numAt(ws, r, cols[f.key]); v[f.key] = n; if (n !== null) any = true; });
        days.push({ y: dt.y, m: dt.m, d: dt.d, v: v, filled: any, row: r + 1 });
        continue;
      }
      var lblCell = cellAt(ws, r, dateCol), lbl = lblCell && lblCell.t === "s" ? norm(lblCell.v) : "";
      /* Baris target: berlabel "Target ..." atau tanpa label tepat di bawah judul kolom (angka di kolom TARGET). */
      var tgtRow = lbl.indexOf("TARGET") === 0 ||
        (!lbl && !days.length && ((tJualCol >= 0 && numAt(ws, r, tJualCol) !== null) || (tTerimaCol >= 0 && numAt(ws, r, tTerimaCol) !== null)));
      if (tgtRow) {
        if (tJualCol >= 0) { params.targetJual = numAt(ws, r, tJualCol); pcells.targetJual = A(r, tJualCol); }
        if (tTerimaCol >= 0) { params.targetTerima = numAt(ws, r, tTerimaCol); pcells.targetTerima = A(r, tTerimaCol); }
      }
      if (!lbl) continue;
      if (lbl.indexOf("BULAN LALU") >= 0 || lbl.indexOf("BLN LALU") >= 0) {
        var isJual = lbl.indexOf("PENJUALAN") >= 0, isPiut = lbl.indexOf("PIUTANG") >= 0, both = !isJual && !isPiut;
        if (isJual || both) { var a = numAt(ws, r, cols.jual); pcells.jualLalu = A(r, cols.jual); if (a !== null) params.jualLalu = a; }
        if ((isPiut || both) && cols.piutang !== undefined) { var b = numAt(ws, r, cols.piutang); pcells.piutangLalu = A(r, cols.piutang); if (b !== null) params.piutangLalu = b; }
      }
    }
    if (!days.length) return null;
    var y = days[0].y, m = days[0].m;
    days = days.filter(function (d) { return d.y === y && d.m === m; }).sort(function (a, b) { return a.d - b.d; });
    var missing = FIELDS.filter(function (f) { return cols[f.key] === undefined; }).map(function (f) { return f.label; });
    return { name: name, y: y, m: m, dim: new Date(y, m, 0).getDate(), days: days, params: params, pcells: pcells, missing: missing };
  }

  function parseWorkbook(buf) {
    var wb = XLSX.read(buf, { type: "array", cellDates: false, cellFormula: false, cellHTML: false, cellStyles: false });
    var sheets = [];
    wb.SheetNames.forEach(function (n) {
      try { var s = parseSheet(wb.Sheets[n], n); if (s) sheets.push(s); }
      catch (e) { log("gagal baca sheet", n, e); }
    });
    sheets.sort(function (a, b) { return a.y * 12 + a.m - (b.y * 12 + b.m); });
    return sheets;
  }

  /* ---------- Parameter (Excel atau isian web) ---------- */
  function paramKey(s) { return STORE_PARAM + s.y + "-" + s.m; }
  function getParams(s) {
    var saved = storeGet(paramKey(s)) || {}, out = {};
    PARAMS.forEach(function (p) {
      var x = s.params[p.key];
      if (x !== null && x !== undefined) out[p.key] = { v: x, src: "excel" };
      else if (saved[p.key] !== null && saved[p.key] !== undefined) out[p.key] = { v: saved[p.key], src: "web" };
      else out[p.key] = { v: null, src: null };
    });
    return out;
  }

  /* ---------- Hitung ringkasan ---------- */
  function compute(s, idx) {
    var day = s.days[idx], P = getParams(s);
    var prev = null;
    for (var i = idx - 1; i >= 0; i--) { if (s.days[i].filled) { prev = s.days[i]; break; } }
    var cumJual = 0, cumTerima = 0;
    for (i = 0; i <= idx; i++) { cumJual += s.days[i].v.jual || 0; cumTerima += s.days[i].v.terima || 0; }
    function block(cum, today, target) {
      var tgtToDate = target ? target / s.dim * day.d : null;
      var daily = target ? target / s.dim : null;
      var left = s.dim - day.d;
      var remain = target !== null ? target - cum : null;
      return {
        today: today, cum: cum, target: target, tgtToDate: tgtToDate, daily: daily,
        ach: tgtToDate ? cum / tgtToDate : null,
        achMonth: target ? cum / target : null,
        achToday: daily && today !== null ? today / daily : null,
        remain: remain, left: left,
        needPerDay: remain !== null && left > 0 ? Math.max(remain, 0) / left : null,
        avg: cum / day.d
      };
    }
    var jl = P.jualLalu.v;
    function ar(piut) { return piut !== null && jl ? piut / jl * 30 : null; }
    return {
      s: s, day: day, prev: prev, P: P,
      jual: block(cumJual, day.v.jual, P.targetJual.v),
      terima: block(cumTerima, day.v.terima, P.targetTerima.v),
      arDays: ar(day.v.piutang),
      arPrev: prev ? ar(prev.v.piutang) : null
    };
  }

  /* ---------- Render ---------- */
  function longDate(d) { var dt = new Date(d.y, d.m - 1, d.d); return HARI[dt.getDay()] + ", " + d.d + " " + BULAN[d.m - 1] + " " + d.y; }
  function shortDate(d) { return d.d + " " + BLN[d.m - 1] + " " + d.y; }

  function deltaHtml(f, now, before, pol) {
    if (now === null || before === null || before === undefined) return "";
    var diff = now - before;
    if (Math.abs(diff) < 1e-9) return '<span class="delta">tetap</span>';
    var p = pol || f.pol || "flat", cls = "";
    if (p === "down") cls = diff < 0 ? "good" : "bad";
    if (p === "up") cls = diff > 0 ? "good" : "bad";
    var txt = (diff > 0 ? "▲ " : "▼ ") + (f.unit === "n" ? fmtNum(Math.abs(diff)) : fmtShort(Math.abs(diff)));
    return '<span class="delta ' + cls + '" title="Dibanding ' + esc(beforeDay ? (beforeDay.lbl || shortDate(beforeDay)) : "") + '">' + txt + "</span>";
  }
  var beforeDay = null;

  function pctBar(x) {
    if (x === null || !isFinite(x)) return '<div class="pct"><div class="meter"><i style="width:0"></i></div><b>–</b></div>';
    var cls = x >= 1 ? "good" : x >= 0.9 ? "mid" : "bad";
    return '<div class="pct ' + cls + '"><div class="meter"><i style="width:' + Math.min(100, Math.max(2, x * 100)).toFixed(1) + '%"></i></div><b>' + pct(x) + "</b></div>";
  }

  function row(label, value, full, delta) {
    return "<tr><td>" + label + '</td><td class="n"' + (full ? ' title="' + full + '"' : "") + ">" + value + '</td><td class="d">' + (delta || "") + "</td></tr>";
  }
  function noVal(t) { return '<span class="empty">' + (t || "–") + "</span>"; }

  /* Blok penjualan / penerimaan. mode "day" atau "month". */
  function salesSection(title, icon, b, mode, label, extraRows, tailRows) {
    var noTarget = b.target === null, rows = [];
    var big, cap, barTitle, bar;
    if (mode === "day") {
      big = b.today === null ? noVal("belum diisi") : rp(b.today);
      cap = label + (b.achToday !== null ? " · " + pct(b.achToday) + " dari target harian" : "");
      barTitle = "Realisasi vs target s.d. hari ini";
      bar = noTarget ? null : b.ach;
      rows.push(row("Total bulan ini", rp(b.cum), rpFull(b.cum)));
      rows.push(row("Target s.d. hari ini", noTarget ? noVal("target belum diisi") : rp(b.tgtToDate), rpFull(b.tgtToDate)));
      rows.push(row("Target sebulan", noTarget ? noVal() : rp(b.target) + " · " + pct(b.achMonth), rpFull(b.target)));
      rows.push(row("Rata-rata per hari", rp(b.avg), rpFull(b.avg)));
    } else {
      big = rp(b.cum);
      cap = label;
      barTitle = "Pencapaian dari target sebulan";
      bar = noTarget ? null : b.achMonth;
      rows.push(row("Target sebulan", noTarget ? noVal("target belum diisi") : rp(b.target), rpFull(b.target)));
      rows.push(row("Target s.d. tanggal data", noTarget ? noVal() : rp(b.tgtToDate) + " · " + pct(b.ach), rpFull(b.tgtToDate)));
      rows.push(row("Rata-rata per hari", rp(b.avg), rpFull(b.avg)));
      (extraRows || []).forEach(function (r) { rows.push(r); });
    }
    if (!noTarget) {
      rows.push(row("Sisa target", b.remain <= 0 ? '<span style="color:var(--ok)">Tercapai</span>' : rp(b.remain), b.remain > 0 ? rpFull(b.remain) : ""));
      if (b.remain > 0 && b.left > 0) rows.push(row("Perlu per hari (" + b.left + " hari lagi)", rp(b.needPerDay), rpFull(b.needPerDay)));
    }
    (tailRows || []).forEach(function (r) { rows.push(r); });
    return '<section class="sec"><h3>' + icon + esc(title) + "</h3>" +
      '<div class="big"><span class="val">' + big + '</span><span class="cap">' + cap + "</span></div>" +
      '<div class="bartitle">' + barTitle + "</div>" + pctBar(bar) +
      '<table class="kv">' + rows.join("") + "</table></section>";
  }

  function listSection(title, icon, keys, cur, base, labels) {
    var rows = keys.map(function (k) {
      var f = FIELD[k], now = cur[k], before = base ? base[k] : null;
      return row(esc((labels && labels[k]) || f.label), now === null || now === undefined ? noVal() : val(f, now), f.unit === "rp" ? rpFull(now) : "", deltaHtml(f, now, before));
    }).join("");
    return '<section class="sec"><h3>' + icon + esc(title) + '</h3><table class="kv">' + rows + "</table></section>";
  }

  function chartSvg(s, idx, key, target) {
    var W = 640, H = 220, L = 54, Rm = 12, T = 12, B = 26;
    var dim = s.dim, cum = 0, pts = [], bars = [], maxBar = 0;
    for (var i = 0; i < s.days.length && i <= idx; i++) {
      var v = s.days[i].v[key];
      cum += v || 0;
      pts.push([s.days[i].d, cum]);
      if (v) { bars.push([s.days[i].d, v]); maxBar = Math.max(maxBar, v); }
    }
    var maxY = Math.max(cum, target || 0, 1) * 1.08;
    var x = function (d) { return L + (d - 0.5) / dim * (W - L - Rm); };
    var y = function (v) { return T + (1 - v / maxY) * (H - T - B); };
    var g = "";
    for (var k = 0; k <= 4; k++) {
      var gv = maxY / 4 * k, gy = y(gv);
      g += '<line x1="' + L + '" x2="' + (W - Rm) + '" y1="' + gy.toFixed(1) + '" y2="' + gy.toFixed(1) + '" stroke="#E4ECF1"/>' +
        '<text x="' + (L - 6) + '" y="' + (gy + 4).toFixed(1) + '" text-anchor="end" font-size="11" fill="#56656F">' + fmtShort(gv) + "</text>";
    }
    [1, 5, 10, 15, 20, 25, dim].forEach(function (d) {
      if (d <= dim) g += '<text x="' + x(d).toFixed(1) + '" y="' + (H - 8) + '" text-anchor="middle" font-size="11" fill="#56656F">' + d + "</text>";
    });
    var bw = Math.max(3, (W - L - Rm) / dim * 0.6), barScale = maxY * 0.45;
    var barsSvg = bars.map(function (b) {
      var h = (b[1] / Math.max(maxBar, 1)) * (barScale / maxY) * (H - T - B);
      return '<rect x="' + (x(b[0]) - bw / 2).toFixed(1) + '" y="' + (H - B - h).toFixed(1) + '" width="' + bw.toFixed(1) + '" height="' + h.toFixed(1) + '" fill="#B9D3E3" rx="2"/>';
    }).join("");
    var tgt = target ? '<line x1="' + x(0.5).toFixed(1) + '" y1="' + y(0).toFixed(1) + '" x2="' + x(dim + 0.5).toFixed(1) + '" y2="' + y(target).toFixed(1) + '" stroke="#8A9AA5" stroke-width="2" stroke-dasharray="6 4"/>' : "";
    var line = pts.length ? '<polyline fill="none" stroke="#10638F" stroke-width="3" stroke-linejoin="round" stroke-linecap="round" points="' + pts.map(function (p) { return x(p[0]).toFixed(1) + "," + y(p[1]).toFixed(1); }).join(" ") + '"/>' : "";
    var last = pts[pts.length - 1];
    var dot = last ? '<circle cx="' + x(last[0]).toFixed(1) + '" cy="' + y(last[1]).toFixed(1) + '" r="5" fill="#10638F" stroke="#fff" stroke-width="2"/>' : "";
    return '<svg viewBox="0 0 ' + W + " " + H + '" role="img" aria-label="Grafik kumulatif">' + g + barsSvg + tgt + line + dot + "</svg>";
  }

  var IC = {
    jual: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="m3 17 6-6 4 4 8-8"/><path d="M14 7h7v7"/></svg>',
    terima: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="2" y="6" width="20" height="12" rx="2"/><circle cx="12" cy="12" r="2.5"/></svg>',
    piutang: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 8v4l3 3"/><circle cx="12" cy="12" r="9"/></svg>',
    stock: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M21 8 12 3 3 8v8l9 5 9-5z"/><path d="m3 8 9 5 9-5"/><path d="M12 13v8"/></svg>',
    hutang: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M4 4h16v16H4z"/><path d="M8 9h8M8 13h8M8 17h5"/></svg>',
    klaim: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M20.6 13.4 13.4 20.6a2 2 0 0 1-2.8 0L3 13V3h10l7.6 7.6a2 2 0 0 1 0 2.8z"/><circle cx="8" cy="8" r="1.5"/></svg>',
    nota: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M6 2h9l5 5v15H6z"/><path d="M14 2v6h6"/></svg>',
    chart: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M3 3v18h18"/><path d="m7 15 4-4 3 3 5-6"/></svg>'
  };

  function jualLaluRow(P) {
    return row("Penjualan bulan lalu", P.jualLalu.v === null ? noVal("belum diisi") : rp(P.jualLalu.v), rpFull(P.jualLalu.v));
  }
  function filledIdx(s) { var out = []; s.days.forEach(function (d, i) { if (d.filled) out.push(i); }); return out; }

  function arRow(P, now, before) {
    var jl = P.jualLalu.v;
    var a = now !== null && now !== undefined && jl ? now / jl * 30 : null;
    var b = before !== null && before !== undefined && jl ? before / jl * 30 : null;
    var d = a !== null && b !== null ? deltaHtml({ unit: "n" }, Math.round(a * 10) / 10, Math.round(b * 10) / 10, "down").replace(/(▲|▼) ([\d.,]+)/, "$1 $2 hr") : "";
    return row("AR Days", a === null ? noVal(jl ? "–" : "isi penjualan bln lalu") : fmtNum(a, 1) + " hari", "", d);
  }

  function chartBlock(title, s, idx, key, target) {
    return '<section class="sec chartsec"><h3>' + IC.chart + esc(title) + '</h3><div class="chart">' + chartSvg(s, idx, key, target) +
      '</div><div class="legend"><span><i></i>Realisasi kumulatif</span>' + (target ? '<span><svg viewBox="0 0 16 4" aria-hidden="true"><line x1="0" y1="2" x2="16" y2="2" stroke="#8A9AA5" stroke-width="2" stroke-dasharray="4 3"/></svg>Target</span>' : "") + '<span><i class="bar"></i>Harian</span></div></section>';
  }

  function renderReport() {
    var s = state.data.sheets[state.sheetIdx];
    var html, R, foot;
    if (state.mode === "month") {
      var fi = filledIdx(s), last = fi.length ? fi[fi.length - 1] : 0, first = fi.length ? fi[0] : 0;
      R = compute(s, last);
      var firstDay = s.days[first], cur = {}, base = s.days[first].v;
      FIELDS.forEach(function (f) { cur[f.key] = R.day.v[f.key]; });
      var cair = 0, anyCair = false;
      fi.forEach(function (i) { var v = s.days[i].v.cair; if (v !== null) { cair += v; anyCair = true; } });
      cur.cair = anyCair ? cair : null;
      var baseCmp = fi.length > 1 ? base : null;
      beforeDay = firstDay;
      function bestWorst(key) {
        var hi = null, lo = null;
        fi.forEach(function (i) { var d = s.days[i], v = d.v[key]; if (v === null) return; if (!hi || v > hi.v[key]) hi = d; if (!lo || v < lo.v[key]) lo = d; });
        return hi ? [row("Hari tertinggi (" + hi.d + " " + BLN[hi.m - 1] + ")", rp(hi.v[key]), rpFull(hi.v[key])), row("Hari terendah (" + lo.d + " " + BLN[lo.m - 1] + ")", rp(lo.v[key]), rpFull(lo.v[key]))] : [];
      }
      var piutBase = R.P.piutangLalu.v !== null ? R.P.piutangLalu.v : (baseCmp ? baseCmp.piutang : null);
      var piutBaseLbl = R.P.piutangLalu.v !== null ? "akhir bulan lalu" : shortDate(firstDay);
      var savedBefore = beforeDay;
      beforeDay = R.P.piutangLalu.v !== null ? { d: 0, m: s.m, y: s.y, lbl: "akhir bulan lalu" } : firstDay;
      var piutRow = row("Sisa piutang akhir", cur.piutang === null ? noVal() : rp(cur.piutang), rpFull(cur.piutang), deltaHtml(FIELD.piutang, cur.piutang, piutBase));
      beforeDay = savedBefore;
      html =
        '<header class="rhead"><img src="logo-mark.png" alt="" width="40" height="50"><div><h2>Laporan Bulanan · ' + esc(BULAN[s.m - 1] + " " + s.y) + '</h2><div class="sub">Data s.d. ' + esc(longDate(R.day)) + '</div></div><div class="day">Hari terisi<b>' + fi.length + "/" + s.dim + "</b></div></header>" +
        '<div class="rbody">' +
        salesSection("Penjualan", IC.jual, R.jual, "month", "total bulan ini", bestWorst("jual"), [jualLaluRow(R.P)]) +
        salesSection("Penerimaan piutang", IC.terima, R.terima, "month", "total diterima bulan ini", bestWorst("terima")) +
        '<div class="stack"><section class="sec"><h3>' + IC.piutang + 'Piutang</h3><table class="kv">' + piutRow + arRow(R.P, cur.piutang, null) +
        row("Sisa piutang bulan lalu", rp(R.P.piutangLalu.v), rpFull(R.P.piutangLalu.v)) + "</table></section>" +
        listSection("Nota (posisi akhir)", IC.nota, SECTIONS.nota, cur, baseCmp) +
        listSection("Klaim", IC.klaim, SECTIONS.klaim, cur, baseCmp, { klaiman: "Sisa klaiman (posisi akhir)", cair: "Pencairan klaiman (total bulan)" }) + "</div>" +
        '<div class="stack">' + listSection("Stock (posisi akhir)", IC.stock, SECTIONS.stock, cur, baseCmp) +
        listSection("Hutang (posisi akhir)", IC.hutang, SECTIONS.hutang, cur, baseCmp) + "</div>" +
        chartBlock("Penjualan kumulatif", s, last, "jual", R.jual.target) +
        chartBlock("Penerimaan piutang kumulatif", s, last, "terima", R.terima.target) +
        "</div>";
      foot = (baseCmp ? "Perubahan dibanding awal data " + shortDate(firstDay) + " (sisa piutang dibanding " + piutBaseLbl + ")" : "Baru satu hari terisi, belum ada pembanding") + ".";
    } else {
      R = compute(s, state.dayIdx);
      beforeDay = R.prev;
      var pv = R.prev ? R.prev.v : null;
      html =
        '<header class="rhead"><img src="logo-mark.png" alt="" width="40" height="50"><div><h2>Laporan Harian</h2><div class="sub">' + esc(longDate(R.day)) + '</div></div><div class="day">Hari ke<b>' + R.day.d + "/" + s.dim + "</b></div></header>" +
        '<div class="rbody">' +
        salesSection("Penjualan", IC.jual, R.jual, "day", "penjualan hari ini", null, [jualLaluRow(R.P)]) +
        salesSection("Penerimaan piutang", IC.terima, R.terima, "day", "diterima hari ini") +
        '<div class="stack"><section class="sec"><h3>' + IC.piutang + 'Piutang</h3><table class="kv">' +
        row("Sisa piutang", R.day.v.piutang === null ? noVal() : rp(R.day.v.piutang), rpFull(R.day.v.piutang), deltaHtml(FIELD.piutang, R.day.v.piutang, pv ? pv.piutang : null)) +
        arRow(R.P, R.day.v.piutang, pv ? pv.piutang : null) +
        row("Sisa piutang bulan lalu", rp(R.P.piutangLalu.v), rpFull(R.P.piutangLalu.v)) + "</table></section>" +
        listSection("Nota", IC.nota, SECTIONS.nota, R.day.v, pv) + listSection("Klaim", IC.klaim, SECTIONS.klaim, R.day.v, pv) + "</div>" +
        '<div class="stack">' + listSection("Stock", IC.stock, SECTIONS.stock, R.day.v, pv) + listSection("Hutang", IC.hutang, SECTIONS.hutang, R.day.v, pv) + "</div>" +
        chartBlock("Penjualan kumulatif", s, state.dayIdx, "jual", R.jual.target) +
        chartBlock("Penerimaan piutang kumulatif", s, state.dayIdx, "terima", R.terima.target) +
        "</div>";
      foot = (R.prev ? "Perubahan dibanding " + shortDate(R.prev) : "Belum ada hari sebelumnya untuk dibandingkan") + ".";
    }
    html += '<div class="rlegend"><b>Arti tanda:</b><span><span class="delta">▲ naik</span> <span class="delta">▼ turun</span> dibanding ' + (state.mode === "month" ? "awal bulan" : "hari sebelumnya") + '</span>' +
      '<span><span class="delta good">hijau</span> = membaik</span><span><span class="delta bad">merah</span> = memburuk, perlu dicek</span>' +
      '<span><span class="delta">abu-abu</span> = netral</span><span><span class="delta">tetap</span> = tidak berubah</span>' +
      '<span class="rl-note">Untuk sisa piutang, AR Days, hutang, klaim, stock retur/BS/klaim dan nota: turun = hijau, naik = merah.</span></div>';
    html += '<div class="rfoot"><span>' + esc(foot) + " Target harian = target sebulan ÷ " + s.dim + " hari. AR Days = sisa piutang ÷ penjualan bulan lalu × 30.</span><span>PT Prosperitas Nusatama Jaya</span></div>";
    $("report").innerHTML = html;
    fitReport();
    renderNotice(s, R);
  }

  /* Laporan selalu landscape 1600px, diperkecil agar muat di layar. */
  var REPORT_W = 1600;
  function fitReport() {
    var wrap = $("reportWrap"), rep = $("report");
    if (!wrap || wrap.offsetParent === null) return;
    var sc = Math.min(1, wrap.clientWidth / REPORT_W);
    rep.style.transform = "scale(" + sc + ")";
    wrap.style.height = Math.ceil(rep.offsetHeight * sc) + "px";
    wrap.classList.toggle("tiny", sc < 0.6);
  }
  window.addEventListener("resize", function () { if (state.data) fitReport(); });

  function renderNotice(s, R) {
    var msgs = [];
    if (state.mode !== "month" && !R.day.filled) msgs.push("Tanggal " + shortDate(R.day) + " belum diisi di Excel.");
    if (state.mode === "month" && !R.day.filled) msgs.push("Belum ada tanggal yang terisi di bulan ini.");
    var miss = PARAMS.filter(function (p) { return R.P[p.key].v === null; }).map(function (p) { return p.label.toLowerCase(); });
    if (miss.length) msgs.push("Belum ada " + miss.join(", ") + ". Pencapaian target dan AR Days belum bisa dihitung.");
    if (s.missing.length) msgs.push("Kolom tidak ditemukan di Excel: " + s.missing.join(", ") + ".");
    var n = $("notice");
    if (!msgs.length) { n.hidden = true; n.innerHTML = ""; return; }
    n.hidden = false;
    n.innerHTML = "<div>" + msgs.map(esc).join("<br>") + "</div>" + (miss.length ? '<button class="btn small" type="button" id="noticeFix">Isi sekarang</button>' : "");
    var b = $("noticeFix"); if (b) b.onclick = openSettings;
  }

  /* Tabel bulan: susunan dan warna sama dengan Excel LAPORAN DAILY (kolom B sampai V). */
  var XL_GROUPS = [
    { title: "PENJUALAN", cls: "g-jual", cols: [["jual", "PENJUALAN"], ["aj", "AKUMULASI"], ["tj", "TARGET PENJUALAN"], ["ej", "REALISASI VS TARGET"]] },
    { title: "PENERIMAAN PIUTANG", cls: "g-terima", cols: [["terima", "PENERIMAAN PIUTANG"], ["at", "AKUMULASI"], ["tt", "TARGET PENERIMAAN PIUTANG"], ["et", "REALISASI VS TARGET"]] },
    { title: "PIUTANG", cls: "g-piut", cols: [["piutang", "SISA PIUTANG"], ["ar", "AR Days"]] },
    { title: "STOCK", cls: "g-stock", cols: [["dry", "SISA STOCK DRY"], ["frozen", "SISA STOCK FROZEN"], ["rdry", "SISA STOCK RETUR DRY"], ["rfrozen", "SISA STOCK RETUR FROZEN"], ["bs", "SISA STOCK BS"], ["sklaim", "SISA STOCK KLAIM"]] },
    { title: "HUTANG", cls: "g-hutang", cols: [["hutang", "SISA HUTANG"], ["rbeli", "SISA RETUR PEMBELIAN"]] },
    { title: "KLAIMAN", cls: "g-klaim", cols: [["klaiman", "SISA KLAIMAN"], ["cair", "PENCAIRAN KLAIMAN"]] },
    { title: "TOTAL NOTA", cls: "g-nota", cols: [["notaKirim", "NOTA YANG BELUM TERKIRIM"], ["notaBalik", "NOTA YANG BELUM BALIK"]] }
  ];
  var MON_XL = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
  function xlDate(d) { return String(d.d).padStart(2, "0") + "-" + MON_XL[d.m - 1] + "-" + String(d.y).slice(2); }
  function applyZoom() {
    var t = $("monthTable"), sel = $("tblZoom"), v = sel.value;
    t.style.zoom = "";
    if (v === "fit") {
      var w = t.parentNode.clientWidth, full = t.scrollWidth;
      t.style.zoom = full > w ? String(Math.max(0.35, (w - 2) / full)) : "";
    } else t.style.zoom = v;
    try { localStorage.setItem("ld.zoom", v); } catch (e) { log(e); }
  }
  function renderTable() {
    var s = state.data.sheets[state.sheetIdx], P = getParams(s);
    var tj = P.targetJual.v, tt = P.targetTerima.v, jl = P.jualLalu.v, pl = P.piutangLalu.v;
    var num = function (v) { return v === null || v === undefined || !isFinite(v) ? "" : fmtNum(Math.round(v)); };
    var pc = function (v) { return v === null || !isFinite(v) ? "" : fmtNum(v * 100, 0) + "%"; };
    var head1 = '<tr><th class="c-no" rowspan="2"></th><th class="c-date" rowspan="2">Tanggal</th>' + XL_GROUPS.map(function (g) {
      return '<th class="' + g.cls + '" colspan="' + g.cols.length + '">' + g.title + "</th>";
    }).join("") + "</tr>";
    var head2 = "<tr>" + XL_GROUPS.map(function (g) { return g.cols.map(function (c) { return '<th class="' + (c[2] || g.cls) + '">' + c[1] + "</th>"; }).join(""); }).join("") + "</tr>";
    function paramRow(label, vals) {
      return '<tr class="param"><td class="c-no"></td><td class="c-date">' + label + "</td>" + XL_GROUPS.map(function (g) {
        return g.cols.map(function (c) { var v = vals[c[0]]; return '<td class="' + (/g-(jual|terima|piut|stock)/.test(g.cls) ? g.cls : "") + '">' + (v === undefined ? "" : (v === null ? '<span class="xl-empty">belum diisi</span>' : num(v))) + "</td>"; }).join("");
      }).join("") + "</tr>";
    }
    var cj = 0, ct = 0;
    var body = paramRow("Target Bulan Ini", { tj: tj, tt: tt }) + paramRow("Penjualan Bln Lalu", { jual: jl }) + paramRow("Sisa Piutang bln lalu", { piutang: pl }) + s.days.map(function (d, i) {
      var v = d.v; cj += v.jual || 0; ct += v.terima || 0;
      var tjd = v.jual !== null && tj !== null ? tj / s.dim * d.d : null, ttd = v.terima !== null && tt !== null ? tt / s.dim * d.d : null;
      var calc = { aj: v.jual !== null ? cj : null, at: v.terima !== null ? ct : null, tj: tjd, ej: tjd ? cj / tjd : null, tt: ttd, et: ttd ? ct / ttd : null, ar: v.piutang !== null && jl ? v.piutang / jl * 30 : null };
      var cells = XL_GROUPS.map(function (g) {
        return g.cols.map(function (c) {
          var k = c[0], out;
          if (k === "ej" || k === "et") out = pc(calc[k]);
          else if (k === "ar") out = calc.ar === null ? "" : fmtNum(calc.ar, 1);
          else if (k in calc) out = num(calc[k]);
          else out = num(v[k]);
          return '<td class="' + (k in calc ? "calc" : "") + '">' + out + "</td>";
        }).join("");
      }).join("");
      return '<tr data-i="' + i + '" class="day' + (i === state.dayIdx ? " sel" : "") + (d.filled ? "" : " blank") + '"><td class="c-no">' + d.d + '</td><td class="c-date">' + xlDate(d) + "</td>" + cells + "</tr>";
    }).join("");
    $("tableTitle").textContent = "LAPORAN DAILY · " + BULAN[s.m - 1].toUpperCase() + " " + s.y;
    var t = $("monthTable");
    t.innerHTML = "<thead>" + head1 + head2 + "</thead><tbody>" + body + "</tbody>";
    applyZoom();
    t.querySelectorAll("tbody tr.day").forEach(function (tr) {
      tr.onclick = function () { state.dayIdx = +tr.getAttribute("data-i"); syncDateSel(); showTab("sum"); renderReport(); };
    });
  }

  function syncDateSel() {
    var s = state.data.sheets[state.sheetIdx];
    var sel = $("dateSel");
    sel.innerHTML = s.days.map(function (d, i) { return '<option value="' + i + '">' + esc(longDate(d)) + (d.filled ? "" : " (kosong)") + "</option>"; }).join("");
    sel.value = String(state.dayIdx);
    $("prevDay").disabled = state.dayIdx <= 0;
    $("nextDay").disabled = state.dayIdx >= s.days.length - 1;
  }

  function lastFilled(s) {
    for (var i = s.days.length - 1; i >= 0; i--) if (s.days[i].filled) return i;
    return 0;
  }

  function showDashboard() {
    var D = state.data;
    $("viewImport").hidden = true;
    $("viewDash").hidden = false;
    var manual = D.source === "manual";
    $("viewManual").hidden = true;
    $("srcLbl").textContent = manual ? "Sumber" : "File";
    $("fileName").innerHTML = esc(D.fileName) + (D.sample ? ' <span class="sample-tag">CONTOH, bukan data asli</span>' : "");
    $("fileTime").textContent = (manual ? "Terakhir diubah " : "Diimport ") + new Date(D.importedAt).toLocaleString("id-ID", { dateStyle: "medium", timeStyle: "short" });
    $("btnManualEdit").hidden = !manual;
    var ss = $("sheetSel");
    ss.innerHTML = D.sheets.map(function (s, i) { return '<option value="' + i + '">' + esc(BULAN[s.m - 1] + " " + s.y) + " (" + esc(s.name) + ")</option>"; }).join("");
    ss.value = String(state.sheetIdx);
    $("sheetGrp").hidden = D.sheets.length < 2 && state.mode !== "month";
    $("dateGrp").hidden = state.mode === "month";
    $("modeDay").setAttribute("aria-pressed", String(state.mode !== "month"));
    $("modeMonth").setAttribute("aria-pressed", String(state.mode === "month"));
    syncDateSel();
    renderReport();
    if (!$("viewTable").hidden) renderTable();
  }

  function showTab(which) {
    var sum = which === "sum";
    $("tabSum").setAttribute("aria-selected", String(sum));
    $("tabTable").setAttribute("aria-selected", String(!sum));
    $("viewSum").hidden = !sum;
    $("viewTable").hidden = sum;
    if (!sum) renderTable(); else fitReport();
  }

  /* ---------- Pengaturan target ---------- */
  function openSettings() {
    var s = state.data.sheets[state.sheetIdx], P = getParams(s);
    $("setSheet").textContent = BULAN[s.m - 1] + " " + s.y;
    PARAMS.forEach(function (p) {
      var inp = $(p.input), x = P[p.key];
      inp.value = x.v === null ? "" : fmtNum(x.v);
      inp.disabled = x.src === "excel";
      $(p.src).textContent = x.src === "excel" ? "Dari Excel" : x.src === "web" ? "Diisi di web" : "Belum diisi";
    });
    $("settings").hidden = false;
    $("settings").scrollIntoView({ behavior: "smooth", block: "start" });
  }
  function saveSettings() {
    var s = state.data.sheets[state.sheetIdx], saved = storeGet(paramKey(s)) || {}, bad = [];
    PARAMS.forEach(function (p) {
      var inp = $(p.input); if (inp.disabled) return;
      var n = parseInput(inp.value);
      if (n !== null && (isNaN(n) || n < 0)) { bad.push(p.label); return; }
      saved[p.key] = n;
    });
    if (bad.length) { toast("Angka tidak valid: " + bad.join(", ")); return; }
    memParams[paramKey(s)] = saved;
    toast(storeSet(paramKey(s), saved) ? "Tersimpan" : "Browser menolak penyimpanan. Isian hanya berlaku sampai halaman ditutup.");
    $("settings").hidden = true;
    renderReport();
    if (!$("viewTable").hidden) renderTable();
  }

  /* ---------- Gambar ---------- */
  function fileBase() {
    var s = state.data.sheets[state.sheetIdx], p2 = function (n) { return String(n).padStart(2, "0"); };
    if (state.mode === "month") return "Laporan-Bulanan-" + s.y + "-" + p2(s.m);
    var d = s.days[state.dayIdx]; return "Laporan-Harian-" + d.y + "-" + p2(d.m) + "-" + p2(d.d);
  }
  function renderImage() {
    if (typeof html2canvas !== "function") return Promise.reject(new Error("Pustaka gambar gagal dimuat"));
    var holder = document.createElement("div");
    holder.style.cssText = "position:fixed;left:-30000px;top:0;width:" + REPORT_W + "px;background:#fff;z-index:-1";
    var clone = $("report").cloneNode(true);
    clone.removeAttribute("id"); clone.style.transform = "none";
    holder.appendChild(clone); document.body.appendChild(holder);
    var done = function () { holder.remove(); };
    return html2canvas(clone, { scale: 1.5, backgroundColor: "#FFFFFF", useCORS: true, width: REPORT_W, windowWidth: REPORT_W, logging: DEBUG })
      .then(function (canvas) { done(); return new Promise(function (res, rej) { canvas.toBlob(function (b) { b ? res(b) : rej(new Error("Gagal membuat gambar")); }, "image/png"); }); },
        function (e) { done(); throw e; });
  }
  function download(blob, name) {
    var a = document.createElement("a"); a.href = URL.createObjectURL(blob); a.download = name;
    document.body.appendChild(a); a.click(); setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 1500);
  }
  function busy(btn, on) { btn.disabled = on; }

  /* ---------- Excel ---------- */
  /* Sheet bulan diisi ke template LAPORAN DAILY (format accounting, rumus sudah diperbaiki) sehingga bisa di-import lagi.
     Sheet "Ringkasan" berisi angka laporan yang sedang tampil (harian atau bulanan). */
  /* Kolom template = format accounting 24 kolom (dengan AKUMULASI). Parameter: E3, I3, C4, K5. */
  var XCOL = { jual: "C", terima: "G", piutang: "K", dry: "M", frozen: "N", rdry: "O", rfrozen: "P", bs: "Q", sklaim: "R", hutang: "S", rbeli: "T", klaiman: "U", cair: "V", notaKirim: "W", notaBalik: "X" };
  var XPARAM = { targetJual: "E3", targetTerima: "I3", jualLalu: "C4", piutangLalu: "K5" };
  var FMT_RP = "#,##0", FMT_PCT = "0%", FMT_DAY = "0.0";

  function summaryData(s) {
    var rows = [], P = getParams(s), R, title, period, cur, base, baseLbl;
    var push = function (sec, label, v, delta, z) { rows.push([sec, label, v, delta, z || FMT_RP]); };
    if (state.mode === "month") {
      var fi = filledIdx(s), last = fi.length ? fi[fi.length - 1] : 0, first = fi.length ? fi[0] : 0;
      R = compute(s, last); title = "LAPORAN BULANAN"; period = BULAN[s.m - 1] + " " + s.y + " (data s.d. " + longDate(R.day) + ")";
      cur = {}; FIELDS.forEach(function (f) { cur[f.key] = R.day.v[f.key]; });
      cur.cair = fi.reduce(function (a, i) { return a + (s.days[i].v.cair || 0); }, 0);
      base = fi.length > 1 ? s.days[first].v : null; baseLbl = "vs " + shortDate(s.days[first]);
    } else {
      R = compute(s, state.dayIdx); title = "LAPORAN HARIAN"; period = longDate(R.day);
      cur = R.day.v; base = R.prev ? R.prev.v : null; baseLbl = R.prev ? "vs " + shortDate(R.prev) : "";
    }
    [["Penjualan", R.jual], ["Penerimaan piutang", R.terima]].forEach(function (x) {
      var b = x[1];
      if (state.mode !== "month") push(x[0], "Hari ini", b.today, null);
      push(x[0], "Total bulan ini", b.cum, null);
      push(x[0], "Target sebulan", b.target, null);
      push(x[0], "Target s.d. tanggal data", b.tgtToDate, null);
      push(x[0], "Realisasi vs target s.d. tanggal data", b.ach, null, FMT_PCT);
      push(x[0], "Pencapaian dari target sebulan", b.achMonth, null, FMT_PCT);
      push(x[0], "Rata-rata per hari", b.avg, null);
      push(x[0], "Sisa target", b.remain, null);
      push(x[0], "Perlu per hari (" + b.left + " hari lagi)", b.needPerDay, null);
    });
    push("Penjualan", "Penjualan bulan lalu", P.jualLalu.v, null);
    var jl = P.jualLalu.v;
    push("Piutang", "Sisa piutang", cur.piutang, base && cur.piutang !== null && base.piutang !== null ? cur.piutang - base.piutang : null);
    push("Piutang", "AR Days", cur.piutang !== null && jl ? cur.piutang / jl * 30 : null, null, FMT_DAY);
    push("Piutang", "Sisa piutang bulan lalu", P.piutangLalu.v, null);
    [["Nota", SECTIONS.nota], ["Klaim", SECTIONS.klaim], ["Stock", SECTIONS.stock], ["Hutang", SECTIONS.hutang]].forEach(function (g) {
      g[1].forEach(function (k) {
        var f = FIELD[k], now = cur[k], bf = base ? base[k] : null;
        var lbl = f.label + (state.mode === "month" && k === "cair" ? " (total bulan)" : "");
        push(g[0], lbl, now, now !== null && now !== undefined && bf !== null && bf !== undefined && !(state.mode === "month" && k === "cair") ? now - bf : null, f.unit === "n" ? "#,##0" : FMT_RP);
      });
    });
    return { title: title, period: period, baseLbl: baseLbl, rows: rows };
  }

  function sheetTitle(s) { return (BLN[s.m - 1] + " " + String(s.y).slice(2)).slice(0, 31); }
  function loadScript(src) {
    return new Promise(function (res, rej) {
      var el = document.createElement("script"); el.src = src; el.onload = res;
      el.onerror = function () { rej(new Error("Gagal memuat " + src)); };
      document.head.appendChild(el);
    });
  }
  var TEMPLATE_URL = "template/LAPORAN-DAILY-template.xlsx", TEMPLATE_SHEET = "Des 26";
  /* Isi template LAPORAN DAILY (format, warna, merge, rumus sama dengan file accounting, rumus sudah diperbaiki). */
  function fillMonthSheet(ws, s) {
    var P = getParams(s), first = 6, maxRow = 36;
    var tj = P.targetJual.v, tt = P.targetTerima.v, jl = P.jualLalu.v;
    PARAMS.forEach(function (p) { ws.getCell(XPARAM[p.key]).value = P[p.key].v; });
    var cj = 0, ct = 0, fv = function (f, v) { return { formula: f, result: v === null || v === undefined || !isFinite(v) ? "" : v }; };
    for (var r = first; r <= maxRow; r++) {
      var d = s.days[r - first], row = ws.getRow(r);
      if (!d) { for (var c = 1; c <= 24; c++) row.getCell(c).value = null; continue; }
      var v = d.v;
      row.getCell("B").value = new Date(Date.UTC(d.y, d.m - 1, d.d));
      FIELDS.forEach(function (f) { row.getCell(XCOL[f.key]).value = v[f.key]; });
      cj += v.jual || 0; ct += v.terima || 0;
      var tjd = v.jual !== null && tj !== null ? tj / s.dim * d.d : null, ttd = v.terima !== null && tt !== null ? tt / s.dim * d.d : null;
      row.getCell("A").value = fv('IF(B' + r + '="","",DAY(B' + r + '))', d.d);
      row.getCell("D").value = fv('IF(C' + r + '="","",SUM(C$' + first + ':C' + r + '))', v.jual !== null ? cj : null);
      row.getCell("E").value = fv('IF(OR(C' + r + '="",$E$3=""),"",$E$3/DAY(EOMONTH(B' + r + ',0))*A' + r + ')', tjd);
      row.getCell("F").value = fv('IF(OR(E' + r + '="",E' + r + '=0),"",D' + r + '/E' + r + ')', tjd ? cj / tjd : null);
      row.getCell("H").value = fv('IF(G' + r + '="","",SUM(G$' + first + ':G' + r + '))', v.terima !== null ? ct : null);
      row.getCell("I").value = fv('IF(OR(G' + r + '="",$I$3=""),"",$I$3/DAY(EOMONTH(B' + r + ',0))*A' + r + ')', ttd);
      row.getCell("J").value = fv('IF(OR(I' + r + '="",I' + r + '=0),"",H' + r + '/I' + r + ')', ttd ? ct / ttd : null);
      row.getCell("L").value = fv('IF(OR(K' + r + '="",$C$4="",$C$4=0),"",K' + r + '/$C$4*30)', v.piutang !== null && jl ? v.piutang / jl * 30 : null);
    }
    ws.name = sheetTitle(s);
  }
  /* File asli accounting: semua isi, rumus dan format dibiarkan. Hanya parameter yang diisi di web
     (dan kosong di file) yang ditulis ke selnya. */
  function fillOriginal(wb, s) {
    var ws = wb.getWorksheet(s.name);
    if (!ws) throw new Error("Sheet " + s.name + " tidak ada di file asli");
    var P = getParams(s);
    PARAMS.forEach(function (p) {
      var addr = s.pcells && s.pcells[p.key];
      if (addr && P[p.key].src === "web" && P[p.key].v !== null) ws.getCell(addr).value = P[p.key].v;
    });
    var old = wb.getWorksheet("Ringkasan");
    if (old) wb.removeWorksheet(old.id);
  }
  function addSummarySheet(wb, s) {
    var D = summaryData(s), ws = wb.addWorksheet("Ringkasan", { views: [{ showGridLines: false }] });
    ws.columns = [{ width: 22 }, { width: 42 }, { width: 22 }, { width: 24 }];
    ws.getCell("A1").value = D.title + " - PT Prosperitas Nusatama Jaya";
    ws.getCell("A1").font = { bold: true, size: 14, color: { argb: "FF10638F" } };
    ws.getCell("A2").value = D.period; ws.getCell("A2").font = { size: 11, color: { argb: "FF56656F" } };
    var hdr = ws.getRow(4);
    hdr.values = ["Bagian", "Keterangan", "Nilai", "Perubahan " + (D.baseLbl || "")];
    hdr.eachCell(function (c) { c.font = { bold: true, color: { argb: "FFFFFFFF" } }; c.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF10638F" } }; c.alignment = { vertical: "middle", horizontal: "center" }; });
    var prev = null;
    D.rows.forEach(function (r, i) {
      var row = ws.getRow(i + 5), ok = function (x) { return x !== null && x !== undefined && isFinite(x); };
      row.getCell(1).value = r[0] !== prev ? r[0] : null; prev = r[0];
      if (row.getCell(1).value) row.getCell(1).font = { bold: true, color: { argb: "FF10638F" } };
      row.getCell(2).value = r[1];
      row.getCell(3).value = ok(r[2]) ? r[2] : "–"; row.getCell(3).numFmt = r[4];
      row.getCell(4).value = ok(r[3]) ? r[3] : null; row.getCell(4).numFmt = r[4] === FMT_PCT ? FMT_PCT : "+#,##0;-#,##0;0";
      [3, 4].forEach(function (c) { row.getCell(c).alignment = { horizontal: "right" }; });
      [1, 2, 3, 4].forEach(function (c) { row.getCell(c).border = { bottom: { style: "hair", color: { argb: "FFD5E0E7" } } }; });
    });
  }
  function bytesToB64(u) { var out = "", step = 0x8000; for (var i = 0; i < u.length; i += step) out += String.fromCharCode.apply(null, u.subarray(i, i + step)); return btoa(out); }
  function b64ToBytes(b) { var bin = atob(b), u = new Uint8Array(bin.length); for (var i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i); return u; }
  function originalFile() {
    if (!state.data || state.data.source !== "excel" || state.data.sample) return null;
    if (state.origBuf) return state.origBuf;
    try { var b = localStorage.getItem(STORE_FILE); if (b) { state.origBuf = b64ToBytes(b); return state.origBuf; } } catch (e) { log("file asli tidak bisa dibaca", e); }
    return null;
  }
  function buildFromTemplate(s) {
    return fetch(TEMPLATE_URL)
      .then(function (r) { if (!r.ok) throw new Error("Template tidak ditemukan (HTTP " + r.status + ")"); return r.arrayBuffer(); })
      .then(function (buf) { var wb = new ExcelJS.Workbook(); return wb.xlsx.load(buf).then(function () { return wb; }); })
      .then(function (wb) {
        var ws = wb.getWorksheet(TEMPLATE_SHEET);
        if (!ws) throw new Error("Sheet template tidak ditemukan");
        wb.worksheets.slice().forEach(function (w) { if (w !== ws) wb.removeWorksheet(w.id); });
        fillMonthSheet(ws, s);
        return wb;
      });
  }
  function buildFromOriginal(buf, s) {
    var wb = new ExcelJS.Workbook();
    return wb.xlsx.load(buf).then(function () { fillOriginal(wb, s); return wb; });
  }
  function downloadExcel() {
    var s = state.data.sheets[state.sheetIdx], orig = originalFile();
    return (typeof ExcelJS === "undefined" ? loadScript("vendor/exceljs.min.js") : Promise.resolve())
      .then(function () {
        if (!orig) return buildFromTemplate(s);
        return buildFromOriginal(orig, s).catch(function (e) { log("file asli gagal dipakai, pakai template", e); return buildFromTemplate(s); });
      })
      .then(function (wb) {
        addSummarySheet(wb, s);
        wb.calcProperties = { fullCalcOnLoad: true };
        wb.views = [{ x: 0, y: 0, width: 20000, height: 12000, firstSheet: 0, activeTab: wb.worksheets.length - 1, visibility: "visible" }];
        return wb.xlsx.writeBuffer();
      })
      .then(function (out) { download(new Blob([out], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }), fileBase() + ".xlsx"); });
  }

  /* ---------- Toast ---------- */
  var toastTimer = null;
  function toast(msg) {
    var t = document.querySelector(".toast");
    if (!t) { t = document.createElement("div"); t.className = "toast"; t.setAttribute("role", "status"); document.body.appendChild(t); }
    t.textContent = msg; t.hidden = false;
    clearTimeout(toastTimer); toastTimer = setTimeout(function () { t.hidden = true; }, 2800);
  }

  /* ---------- Import ---------- */
  function showImportError(msg) { var e = $("importErr"); e.textContent = msg; e.hidden = false; }
  function handleFile(file) {
    $("importErr").hidden = true;
    if (!file) return;
    if (!/\.(xlsx|xlsm|xls)$/i.test(file.name)) { showImportError("File harus Excel (.xlsx). File yang dipilih: " + file.name); return; }
    if (file.size > 25 * 1024 * 1024) { showImportError("File terlalu besar (maksimal 25 MB)."); return; }
    var fr = new FileReader();
    fr.onerror = function () { showImportError("File tidak bisa dibaca. Pastikan file tidak sedang dikunci."); };
    fr.onload = function () { processBuffer(new Uint8Array(fr.result), file.name, false); };
    fr.readAsArrayBuffer(file);
  }
  function processBuffer(buf, name, sample) {
    if (typeof XLSX === "undefined") { showImportError("Pustaka pembaca Excel gagal dimuat. Periksa koneksi internet lalu muat ulang halaman."); return; }
    var sheets;
    try { sheets = parseWorkbook(buf); }
    catch (e) { log(e); showImportError("File tidak bisa dibuka sebagai Excel. Kalau file diberi password, buka di Excel lalu simpan tanpa password."); return; }
    if (!sheets.length) { showImportError("Tidak ada sheet berformat Laporan Daily. Pastikan ada kolom Tanggal, PENJUALAN, dan PENERIMAAN PIUTANG."); return; }
    state.data = { fileName: name, importedAt: Date.now(), sheets: sheets, sample: !!sample, source: "excel" };
    state.origBuf = sample ? null : buf;
    if (!sample) {
      try { localStorage.setItem(STORE_FILE, bytesToB64(buf)); }
      catch (e) { log("file asli tidak disimpan (terlalu besar?)", e); try { localStorage.removeItem(STORE_FILE); } catch (e2) { log(e2); } }
    }
    if (!sample) { try { localStorage.setItem(STORE_SOURCE, "excel"); } catch (e) { log(e); } }
    state.sheetIdx = sheets.length - 1;
    for (var i = sheets.length - 1; i >= 0; i--) { if (sheets[i].days.some(function (d) { return d.filled; })) { state.sheetIdx = i; break; } }
    state.dayIdx = lastFilled(sheets[state.sheetIdx]);
    if (!sample && !storeSet(STORE_LAST, state.data)) log("data import tidak disimpan");
    $("file").value = "";
    showDashboard();
    toast(sample ? "Data contoh dimuat" : "File terbaca: " + sheets.length + " bulan");
  }
  function loadSample() {
    $("importErr").hidden = true;
    if (window.LD_SAMPLE_B64) {
      var bin = atob(window.LD_SAMPLE_B64), u = new Uint8Array(bin.length);
      for (var i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i);
      processBuffer(u, "Data contoh", true);
      return;
    }
    fetch("contoh/contoh-laporan-daily.xlsx").then(function (r) { if (!r.ok) throw new Error("HTTP " + r.status); return r.arrayBuffer(); })
      .then(function (b) { processBuffer(new Uint8Array(b), "Data contoh", true); })
      .catch(function (e) { log(e); showImportError("Data contoh tidak bisa dimuat."); });
  }

  /* ---------- Input manual ---------- */
  /* Disimpan per bulan: { "2026-12": { "3": { jual: 120000000, ... } } }, waktu ubah di "_t". */
  var MANUAL_GROUPS = [
    { title: "Penjualan & piutang", keys: ["jual", "terima", "piutang"] },
    { title: "Stock", keys: SECTIONS.stock },
    { title: "Hutang", keys: SECTIONS.hutang },
    { title: "Klaim", keys: SECTIONS.klaim },
    { title: "Nota", keys: SECTIONS.nota }
  ];
  function manualLoad() { var m = storeGet(STORE_MANUAL); return m && typeof m === "object" ? m : {}; }
  function manualSave(m) { memParams[STORE_MANUAL] = m; return storeSet(STORE_MANUAL, m); }
  function monthKey(y, m) { return y + "-" + String(m).padStart(2, "0"); }
  function manualHasData() { var m = manualLoad(); return Object.keys(m).some(function (k) { return k !== "_t"; }); }

  function buildManualData() {
    var store = manualLoad(), keys = Object.keys(store).filter(function (k) { return /^\d{4}-\d{2}$/.test(k); }).sort();
    var sheets = keys.map(function (k) {
      var y = +k.slice(0, 4), m = +k.slice(5, 7), dim = new Date(y, m, 0).getDate(), days = [];
      for (var d = 1; d <= dim; d++) {
        var rec = store[k][d] || {}, v = {}, any = false;
        FIELDS.forEach(function (f) { var n = typeof rec[f.key] === "number" && isFinite(rec[f.key]) ? rec[f.key] : null; v[f.key] = n; if (n !== null) any = true; });
        days.push({ y: y, m: m, d: d, v: v, filled: any, row: null });
      }
      return { name: "Manual", y: y, m: m, dim: dim, days: days, params: { targetJual: null, targetTerima: null, jualLalu: null, piutangLalu: null }, missing: [] };
    }).filter(function (s) { return s.days.some(function (d) { return d.filled; }); });
    return sheets.length ? { fileName: "Input manual", importedAt: store._t || Date.now(), sheets: sheets, source: "manual" } : null;
  }

  function showManualData(focus) {
    var D = buildManualData();
    if (!D) { state.data = null; $("viewDash").hidden = true; $("viewManual").hidden = true; $("viewImport").hidden = false; refreshManualInfo(); return; }
    state.data = D;
    var idx = D.sheets.length - 1, day = null;
    if (focus) D.sheets.forEach(function (s, i) { if (s.y === focus.y && s.m === focus.m) { idx = i; day = focus.d - 1; } });
    state.sheetIdx = idx;
    state.dayIdx = day !== null ? day : lastFilled(D.sheets[idx]);
    try { localStorage.setItem(STORE_SOURCE, "manual"); } catch (e) { log(e); }
    showDashboard();
  }

  function refreshManualInfo() {
    var info = $("manualInfo"), m = manualLoad(), n = 0;
    Object.keys(m).forEach(function (k) { if (k !== "_t") n += Object.keys(m[k]).length; });
    info.hidden = !n;
    info.innerHTML = n ? 'Sudah ada ' + n + ' tanggal yang diisi manual. <a href="#" id="manualOpen">Lihat laporannya</a>' : "";
    var a = $("manualOpen"); if (a) a.onclick = function (e) { e.preventDefault(); showManualData(); };
  }

  function buildManualFields() {
    $("mFields").innerHTML = MANUAL_GROUPS.map(function (g) {
      return '<fieldset class="mset"><legend>' + esc(g.title) + '</legend><div class="mgrid">' + g.keys.map(function (k) {
        var f = FIELD[k];
        return '<div class="mfield"><label class="lbl" for="mf_' + k + '">' + esc(f.label) + (f.unit === "n" ? " (lembar)" : "") + '</label><input type="text" inputmode="decimal" id="mf_' + k + '" data-key="' + k + '" autocomplete="off"><div class="mprev"></div></div>';
      }).join("") + "</div></fieldset>";
    }).join("");
    document.querySelectorAll("#manualForm input[type=text]").forEach(function (inp) { inp.addEventListener("input", function () { previewInput(inp); }); });
  }
  function previewInput(inp) {
    var wrap = inp.parentNode, prev = wrap.querySelector(".mprev"), k = inp.getAttribute("data-key");
    var isCount = k && FIELD[k].unit === "n";
    var n = parseInput(inp.value);
    wrap.classList.remove("invalid");
    if (n === null) { prev.textContent = ""; return true; }
    if (isNaN(n) || n < 0) { wrap.classList.add("invalid"); prev.textContent = "Angka tidak valid"; return false; }
    prev.textContent = isCount ? "= " + fmtNum(n) + " lembar" : "= " + rpFull(n) + (n >= 1e6 ? " (" + rp(n) + ")" : "");
    return true;
  }
  function todayIso() { var d = new Date(); return d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0") + "-" + String(d.getDate()).padStart(2, "0"); }
  function parseIso(v) { var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(v || ""); return m ? { y: +m[1], m: +m[2], d: +m[3] } : null; }
  function fillManualForm() {
    var dt = parseIso($("mDate").value), store = manualLoad();
    $("manualErr").hidden = true;
    if (!dt) return;
    var rec = (store[monthKey(dt.y, dt.m)] || {})[dt.d] || null;
    FIELDS.forEach(function (f) { var inp = $("mf_" + f.key); inp.value = rec && typeof rec[f.key] === "number" ? fmtNum(rec[f.key]) : ""; previewInput(inp); });
    var saved = storeGet(STORE_PARAM + dt.y + "-" + dt.m) || {};
    document.querySelectorAll("#manualForm [data-param]").forEach(function (inp) { var v = saved[inp.getAttribute("data-param")]; inp.value = typeof v === "number" ? fmtNum(v) : ""; previewInput(inp); });
    $("mMonthLbl").textContent = "(" + BULAN[dt.m - 1] + " " + dt.y + ")";
    $("mDelete").hidden = !rec;
  }
  function openManual(dt) {
    if (!$("mFields").children.length) buildManualFields();
    $("viewImport").hidden = true; $("viewDash").hidden = true; $("settings").hidden = true;
    $("viewManual").hidden = false;
    $("mDate").value = dt ? dt.y + "-" + String(dt.m).padStart(2, "0") + "-" + String(dt.d).padStart(2, "0") : todayIso();
    fillManualForm();
    window.scrollTo(0, 0);
  }
  function manualErr(msg) { var e = $("manualErr"); e.textContent = msg; e.hidden = false; e.scrollIntoView({ behavior: "smooth", block: "center" }); }
  function saveManual(ev) {
    ev.preventDefault();
    var dt = parseIso($("mDate").value);
    if (!dt) { manualErr("Pilih tanggal dulu."); return; }
    var rec = {}, bad = [], any = false;
    FIELDS.forEach(function (f) {
      var inp = $("mf_" + f.key);
      if (!previewInput(inp)) { bad.push(f.label); return; }
      var n = parseInput(inp.value);
      if (n !== null) { rec[f.key] = n; any = true; }
    });
    var params = {}, badP = [];
    document.querySelectorAll("#manualForm [data-param]").forEach(function (inp) {
      if (!previewInput(inp)) { badP.push(inp.previousElementSibling.textContent); return; }
      params[inp.getAttribute("data-param")] = parseInput(inp.value);
    });
    if (bad.length || badP.length) { manualErr("Angka tidak valid: " + bad.concat(badP).join(", ") + "."); return; }
    if (!any) { manualErr("Isi minimal satu angka untuk tanggal ini."); return; }
    var store = manualLoad(), mk = monthKey(dt.y, dt.m);
    store[mk] = store[mk] || {};
    store[mk][dt.d] = rec;
    store._t = Date.now();
    var ok = manualSave(store);
    var pk = STORE_PARAM + dt.y + "-" + dt.m;
    memParams[pk] = params; storeSet(pk, params);
    showManualData(dt);
    toast(ok ? "Data " + dt.d + " " + BLN[dt.m - 1] + " tersimpan" : "Browser menolak penyimpanan. Data hanya berlaku sampai halaman ditutup.");
  }
  function deleteManual() {
    var dt = parseIso($("mDate").value); if (!dt) return;
    var b = $("mDelete");
    if (b.getAttribute("data-confirm") !== "1") { b.setAttribute("data-confirm", "1"); b.textContent = "Yakin hapus? Klik lagi"; setTimeout(function () { b.removeAttribute("data-confirm"); b.textContent = "Hapus data tanggal ini"; }, 4000); return; }
    b.removeAttribute("data-confirm"); b.textContent = "Hapus data tanggal ini";
    var store = manualLoad(), mk = monthKey(dt.y, dt.m);
    if (store[mk]) { delete store[mk][dt.d]; if (!Object.keys(store[mk]).length) delete store[mk]; }
    store._t = Date.now();
    manualSave(store);
    toast("Data " + dt.d + " " + BLN[dt.m - 1] + " dihapus");
    showManualData();
  }

  /* ---------- Event ---------- */
  $("file").addEventListener("change", function (e) { handleFile(e.target.files[0]); });
  var drop = $("drop");
  ["dragenter", "dragover"].forEach(function (ev) { drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.add("over"); }); });
  ["dragleave", "drop"].forEach(function (ev) { drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.remove("over"); }); });
  drop.addEventListener("drop", function (e) { if (e.dataTransfer && e.dataTransfer.files[0]) handleFile(e.dataTransfer.files[0]); });

  $("sheetSel").onchange = function () { state.sheetIdx = +this.value; state.dayIdx = lastFilled(state.data.sheets[state.sheetIdx]); $("settings").hidden = true; showDashboard(); };
  $("dateSel").onchange = function () { state.dayIdx = +this.value; syncDateSel(); renderReport(); if (!$("viewTable").hidden) renderTable(); };
  $("prevDay").onclick = function () { if (state.dayIdx > 0) { state.dayIdx--; syncDateSel(); renderReport(); } };
  $("nextDay").onclick = function () { if (state.dayIdx < state.data.sheets[state.sheetIdx].days.length - 1) { state.dayIdx++; syncDateSel(); renderReport(); } };
  $("btnChange").onclick = function () { $("viewDash").hidden = true; $("viewImport").hidden = false; $("settings").hidden = true; refreshManualInfo(); window.scrollTo(0, 0); };
  $("btnManualStart").onclick = function () { openManual(null); };
  $("btnManualEdit").onclick = function () {
    var s = state.data.sheets[state.sheetIdx];
    openManual(state.mode === "month" ? null : s.days[state.dayIdx]);
  };
  $("mDate").addEventListener("change", fillManualForm);
  $("manualForm").addEventListener("submit", saveManual);
  $("mDelete").onclick = deleteManual;
  $("mCancel").onclick = function () {
    $("viewManual").hidden = true;
    if (state.data) { $("viewDash").hidden = false; fitReport(); } else { $("viewImport").hidden = false; refreshManualInfo(); }
  };
  $("btnTarget").onclick = function () { if ($("settings").hidden) openSettings(); else $("settings").hidden = true; };
  $("setCancel").onclick = function () { $("settings").hidden = true; };
  $("setSave").onclick = saveSettings;
  $("tabSum").onclick = function () { showTab("sum"); };
  $("tabTable").onclick = function () { showTab("table"); };

  if (window.innerWidth < 900) $("tblZoom").value = "1";
  try { var z = localStorage.getItem("ld.zoom"); if (z) $("tblZoom").value = z; } catch (e) { log(e); }
  $("tblZoom").onchange = applyZoom;
  window.addEventListener("resize", function () { if (state.data && !$("viewTable").hidden && $("tblZoom").value === "fit") applyZoom(); });
  $("btnXlsx").onclick = function () {
    var b = this; busy(b, true);
    downloadExcel().then(function () { toast("Excel diunduh"); })
      .catch(function (e) { log(e); toast("Gagal membuat Excel: " + e.message); })
      .then(function () { busy(b, false); });
  };
  $("btnImg").onclick = function () {
    var b = this; busy(b, true);
    renderImage().then(function (blob) { download(blob, fileBase() + ".png"); toast("Gambar diunduh"); })
      .catch(function (e) { log(e); toast("Gagal membuat gambar: " + e.message); })
      .then(function () { busy(b, false); });
  };
  $("btnSample").onclick = loadSample;
  function setMode(m) {
    state.mode = m;
    try { localStorage.setItem("ld.mode", m); } catch (e) { log("mode tidak tersimpan", e); }
    showDashboard();
  }
  $("modeDay").onclick = function () { setMode("day"); };
  $("modeMonth").onclick = function () { setMode("month"); };
  $("reportWrap").addEventListener("click", function () { if (this.classList.contains("tiny")) $("btnView").click(); });
  var lastImgUrl = null;
  $("btnView").onclick = function () {
    var b = this; busy(b, true);
    renderImage().then(function (blob) {
      if (lastImgUrl) URL.revokeObjectURL(lastImgUrl);
      lastImgUrl = URL.createObjectURL(blob);
      $("imgOut").src = lastImgUrl;
      $("imgModal").hidden = false;
      $("imgClose").focus();
    }).catch(function (e) { log(e); toast("Gagal membuat gambar: " + e.message); })
      .then(function () { busy(b, false); });
  };
  $("imgClose").onclick = function () { $("imgModal").hidden = true; };
  $("imgModal").addEventListener("click", function (e) { if (e.target === this) this.hidden = true; });
  document.addEventListener("keydown", function (e) { if (e.key === "Escape") $("imgModal").hidden = true; });
  if (window.LD_ARTIFACT) ["btnImg", "btnXlsx"].forEach(function (id) { $(id).hidden = true; });

  document.addEventListener("keydown", function (e) {
    if (!state.data || $("viewDash").hidden || /INPUT|SELECT|TEXTAREA/.test((e.target || {}).tagName || "")) return;
    if (e.key === "ArrowLeft") $("prevDay").click();
    if (e.key === "ArrowRight") $("nextDay").click();
  });

  /* ---------- Muat import terakhir ---------- */
  try { if (localStorage.getItem("ld.mode") === "month") state.mode = "month"; } catch (e) { log(e); }
  var lastSource = null;
  try { lastSource = localStorage.getItem(STORE_SOURCE); } catch (e) { log(e); }
  refreshManualInfo();
  var last = lastSource === "manual" ? null : storeGet(STORE_LAST);
  if (lastSource === "manual" && manualHasData()) {
    try { showManualData(); } catch (e) { log("data manual rusak", e); state.data = null; $("viewDash").hidden = true; $("viewImport").hidden = false; }
  } else if (last && last.sheets && last.sheets.length) {
    state.data = last;
    state.sheetIdx = last.sheets.length - 1;
    for (var i = last.sheets.length - 1; i >= 0; i--) { if (last.sheets[i].days.some(function (d) { return d.filled; })) { state.sheetIdx = i; break; } }
    state.dayIdx = lastFilled(last.sheets[state.sheetIdx]);
    try { showDashboard(); } catch (e) { log("data tersimpan rusak", e); state.data = null; $("viewDash").hidden = true; $("viewImport").hidden = false; }
  }
  window.LaporanDaily = { parseWorkbook: parseWorkbook, compute: compute, state: state };
})();
