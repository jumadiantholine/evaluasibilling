// ==UserScript==
// @name         AP2T Bulk Download – Monitoring Billing Detil
// @namespace    ap2t-billing-bulk
// @version      1.8
// @description  Unduh SEMUA baris Monitoring Billing Detil AP2T → Excel (.xlsx) format template (pecahan kota), paralel & cepat, token OTOMATIS. SEMUA filter berupa dropdown (bisa cari, multi-pilih, nilai kustom): unitup, kode proses (11 pilihan), tarif, daya, posting billing. v1.7: mode JEMBATAN aplikasi Evaluasi Billing (menu Login New AP2T) — ambil data langsung dari aplikasi. v1.8: kode proses tambahan 51BWGAI, 51BWGAR, 51BWGAM.
// @match        https://newap2t.pln.co.id/*
// @match        https://ap2t.pln.co.id/*
// @noframes
// @run-at       document-start
// @grant        none
// ==/UserScript==

/* ============ v1.6: SEMUA FILTER DROPDOWN ============
   - Dropdown kustom (bisa dicari, animasi, check biru):
     * Unitup      : multi-pilih — SEMUA, 51670, 51671, 51672, 51673, 51675
                     + riwayat + "Lainnya…" (ketik nilai baru)
     * Kode proses : multi-pilih — SEMUA, 51BWGBA, 51BWGBL, 51BWGP, 51BWGP1,
                     51BWGSK, 51BWGAP, 51BWGAI, 51BWGAR, 51BWGAM, 51BWGH, 51BWGXX + "Lainnya…"
                     (kombinasi dikirim sebagai array ke API)
     * Tarif       : SEMUA + R1, R1M, R2, R3, B1, B2, B3, I1, I2, I3, P1,
                     P2, P3, S1, T1, T2, T3, L, C + "Lainnya…"
     * Daya        : SEMUA + 450 ... 200000 (standar PLN) + "Lainnya…"
     * Posting bllg: SEMUA + 0,1,2,3 + "Lainnya…"
     * Unitupi/Unitap: dropdown + "Lainnya…"
   - Daftar diisi dari data asli AP2T + standar PLN; server AP2T di
     jaringan internal sehingga daftar resmi tidak bisa diambil otomatis —
     gunakan "Lainnya…" untuk nilai lain.
   ===================================================== */

(function () {
  "use strict";

  var API_PATH = "/external/api/monitoring/billing/monitoring-billing-detil";
  var LS_KEY = "AP2T_BULK_DL_V1";
  var BIG_SHOT = 1000000;
  var LADDER = 20000;
  var TRY_SIZE = 1000;
  var BIG_TIMEOUT = 90000;
  var REQ_TIMEOUT = 300000;
  var MAX_TRY = 4;
  var DEFAULT_CONCURRENCY = 6;
  var XLSX_MAX_ROWS = 1048575;

  /* ============ template kolom (dari "pecahan kota.xls") ============ */
  var TEMPLATE_COLS = ["BLTH","IDPEL","NOPEL","NAMA","UNITAP","UNITUP","KODEPOSTING","KDKELOMPOK","KDPROSES","KDDK","TARIF","DAYA","TG","FKMKWH","FKMKVARH","SLALWBP","LWBPCABUT","LWBPPASANG","SAHLWBP","LWBPPAKAI","SLAWBP","THBLMUT","WBPCABUT","WBPPASANG","SAHWBP","WBPPAKAI","SLAKVARH","KVARHCABUT","KVARHPASANG","SAHKVARH","KVARHPAKAI","KELBKVARH","KVAMAX_WBP","DAYAMAX","DAYAMAX_WBP","TGLBACA","TGLUPLOAD","TGLINISIALISASI","NAMAPNJ","KODERBM","DLPD","DLPD_LM","KDPEMBMETER","PTGENTRIMETER","KODE_BACA","KELAINAN_BC_METER","MSG","DLPD_FKM","DLPD_KVARH","DLPD_3BLN","DLPD_JNSMUTASI","DLPD_TGLBACA","ALASAN_ENTRI","ALASAN_KOREKSI","SAHLWBP_IMPORT","SAHWBP_IMPORT","SAHKVARH_IMPORT"];
  var TEMPLATE_WIDTHS = [7.29,13.01,10.44,31.31,8.58,8.58,15.01,15.01,11.29,15.73,7.15,7.15,4.14,10.29,12.44,10.44,13.3,14.58,10.72,12.72,9.29,10.87,12.15,13.3,9.58,11.58,12.01,14.87,16.01,12.15,14.15,13.3,15.3,11.58,16.59,10.58,13.01,17.01,36.46,11.15,25.59,25.59,16.01,17.3,13.15,22.45,5.72,36.03,15.16,23.3,27.73,37.46,15.87,18.59,18.87,17.73,20.45];

  /* ============ opsi dropdown ============ */
  var OPT_UNITS = ["SEMUA", "51670", "51671", "51672", "51673", "51675"];
  var OPT_KLPS = ["SEMUA", "51BWGBA", "51BWGBL", "51BWGP", "51BWGP1", "51BWGSK", "51BWGAP", "51BWGAI", "51BWGAR", "51BWGAM", "51BWGH", "51BWGXX"];
  var OPT_TARIF = ["SEMUA", "R1", "R1M", "R2", "R3", "B1", "B2", "B3", "I1", "I2", "I3", "P1", "P2", "P3", "S1", "T1", "T2", "T3", "L", "C"];
  var OPT_DAYA = ["SEMUA", "450", "900", "1300", "2200", "3300", "4400", "5500", "6600", "7700", "11000", "13200", "16500", "22000", "33000", "41500", "53000", "66000", "106000", "200000"];
  var OPT_POSTING = ["SEMUA", "0", "1", "2", "3"];
  var OPT_UPI = ["51"];
  var OPT_AP = ["51BWG"];

  /* ============ pemetaan baris API → kolom template ============ */
  function sTrim(v) {
    if (v === null || v === undefined) return null;
    var t = String(v).replace(/\s+$/g, "");
    return t === "" ? null : t;
  }
  function toNum(v) {
    if (v === null || v === undefined || v === "") return null;
    if (typeof v === "number") return isFinite(v) ? v : null;
    var n = Number(String(v).trim());
    return isFinite(n) ? n : null;
  }
  function mapRow(r) {
    var unitap = String(r.unitap || "");
    var klp = String(r.kdprosesklp || "");
    var extra = klp.indexOf(unitap) === 0 ? klp.slice(unitap.length) : "";
    var kddk = sTrim(r.kddk) || "";
    return [
      sTrim(r.thblrek), sTrim(r.idpel), null, sTrim(r.nama),
      sTrim(r.unitap), sTrim(r.unitup), sTrim(r.postingbilling),
      extra.length > 1 ? extra.charAt(1) : null,
      extra.length > 0 ? extra.charAt(0) : null,
      kddk, sTrim(r.tarif), toNum(r.daya), null,
      toNum(r.fakm), toNum(r.fakmkvarh), toNum(r.slalwbp),
      toNum(r.sahlwbp_cabut), toNum(r.slalwbp_pasang), toNum(r.sahlwbp),
      toNum(r.kwhlwbp), toNum(r.slawbp), sTrim(r.thblrek),
      toNum(r.sahwbp_cabut), toNum(r.slawbp_pasang), toNum(r.sahwbp),
      toNum(r.kwhwbp), toNum(r.slakvarh), toNum(r.sahkvarh_cabut),
      toNum(r.slakvarh_pasang), toNum(r.sahkvarh), null,
      toNum(r.kelbkvarh), null, toNum(r.dayamaks), toNum(r.dayamax_wbp),
      null, null, null, null, kddk ? kddk.slice(0, 7) : null,
      sTrim(r.dlpd), sTrim(r.dlpd_lm), null, null, null, null,
      sTrim(r.msg), sTrim(r.dlpd_fkm), sTrim(r.dlpd_kvarh),
      sTrim(r.dlpd_3bln), sTrim(r.dlpd_jnsmutasi), sTrim(r.dlpd_tglbaca),
      null, sTrim(r.alasan_koreksi),
      toNum(r.sahlwbp_exp), toNum(r.sahwbp_exp), toNum(r.sahkvarh_exp),
    ];
  }

  /* ============ generator XLSX murni (ZIP+XML, tanpa library) ============ */
  var TE = new TextEncoder();
  var CRC_TABLE = (function () {
    var t = new Uint32Array(256);
    for (var n = 0; n < 256; n++) {
      var c = n;
      for (var k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
      t[n] = c >>> 0;
    }
    return t;
  })();
  function crc32(u8, seed) {
    var c = (seed | 0) ^ -1;
    for (var i = 0; i < u8.length; i++) c = CRC_TABLE[(c ^ u8[i]) & 0xFF] ^ (c >>> 8);
    return (c ^ -1) >>> 0;
  }
  function xmlEsc(s) {
    return String(s).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, "")
      .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  }
  var COL_LETTERS = (function () {
    var out = [];
    for (var i = 0; i < TEMPLATE_COLS.length; i++) {
      var n = i, s2 = "";
      n++;
      while (n > 0) { var m = (n - 1) % 26; s2 = String.fromCharCode(65 + m) + s2; n = (n - m - 1) / 26; }
      out.push(s2);
    }
    return out;
  })();

  async function deflateChunks(chunks) {
    var crc = 0, usize = 0;
    var parts = [];
    if (typeof CompressionStream === "function") {
      var cs = new CompressionStream("deflate-raw");
      var writer = cs.writable.getWriter();
      var collect = (async function () {
        var rd = cs.readable.getReader();
        for (;;) {
          var r = await rd.read();
          if (r.done) break;
          parts.push(r.value);
        }
      })();
      for (var i = 0; i < chunks.length; i++) {
        var u8 = TE.encode(chunks[i]);
        crc = crc32(u8, crc); usize += u8.length;
        await writer.write(u8);
      }
      await writer.close();
      await collect;
      var csize = 0;
      for (var j = 0; j < parts.length; j++) csize += parts[j].length;
      return { parts: parts, crc: crc, csize: csize, usize: usize, method: 8 };
    }
    for (var k2 = 0; k2 < chunks.length; k2++) {
      var b = TE.encode(chunks[k2]);
      crc = crc32(b, crc); usize += b.length;
      parts.push(b);
    }
    return { parts: parts, crc: crc, csize: usize, usize: usize, method: 0 };
  }

  function buildZip(entries) {
    var parts = [], centralParts = [], offset = 0, centralSize = 0;
    function mkLocalHeader(nameB, method, crc, csize, usize) {
      var out = new Uint8Array(30 + nameB.length);
      var dv = new DataView(out.buffer);
      dv.setUint32(0, 0x04034b50, true);
      dv.setUint16(4, 20, true);
      dv.setUint16(6, 0x0800, true);
      dv.setUint16(8, method, true);
      dv.setUint16(10, 0, true);
      dv.setUint16(12, 0, true);
      dv.setUint32(14, crc, true);
      dv.setUint32(18, csize, true);
      dv.setUint32(22, usize, true);
      dv.setUint16(26, nameB.length, true);
      dv.setUint16(28, 0, true);
      out.set(nameB, 30);
      return out;
    }
    function mkCentral(nameB, method, crc, csize, usize, offset_) {
      var out = new Uint8Array(46 + nameB.length);
      var dv = new DataView(out.buffer);
      dv.setUint32(0, 0x02014b50, true);
      dv.setUint16(4, 20, true); dv.setUint16(6, 20, true);
      dv.setUint16(8, 0x0800, true);
      dv.setUint16(10, method, true);
      dv.setUint16(12, 0, true); dv.setUint16(14, 0, true);
      dv.setUint32(16, crc, true);
      dv.setUint32(20, csize, true);
      dv.setUint32(24, usize, true);
      dv.setUint16(28, nameB.length, true);
      dv.setUint16(30, 0, true); dv.setUint16(32, 0, true);
      dv.setUint16(34, 0, true); dv.setUint16(36, 0, true);
      dv.setUint32(38, 0, true);
      dv.setUint32(42, offset_, true);
      out.set(nameB, 46);
      return out;
    }
    for (var i = 0; i < entries.length; i++) {
      var e = entries[i];
      var nameB = TE.encode(e.name);
      var hdr = mkLocalHeader(nameB, e.info.method, e.info.crc, e.info.csize, e.info.usize);
      var total = hdr.length + e.info.csize;
      var buf = new Uint8Array(total);
      buf.set(hdr, 0);
      var pos = hdr.length;
      for (var p = 0; p < e.info.parts.length; p++) { buf.set(e.info.parts[p], pos); pos += e.info.parts[p].length; }
      parts.push(buf);
      centralParts.push(mkCentral(nameB, e.info.method, e.info.crc, e.info.csize, e.info.usize, offset));
      centralSize += 46 + nameB.length;
      offset += total;
    }
    var eocd = new Uint8Array(22);
    var dv = new DataView(eocd.buffer);
    dv.setUint32(0, 0x06054b50, true);
    dv.setUint16(4, 0, true); dv.setUint16(6, 0, true);
    dv.setUint16(8, entries.length, true);
    dv.setUint16(10, entries.length, true);
    dv.setUint32(12, centralSize, true);
    dv.setUint32(16, offset, true);
    dv.setUint16(20, 0, true);
    var all = parts.concat(centralParts, [eocd]);
    var totalLen = 0;
    for (var a = 0; a < all.length; a++) totalLen += all[a].length;
    var out2 = new Uint8Array(totalLen);
    var pos2 = 0;
    for (var b2 = 0; b2 < all.length; b2++) { out2.set(all[b2], pos2); pos2 += all[b2].length; }
    return out2;
  }

  async function buildXLSX(rows, onLog) {
    var log = onLog || function () {};
    rows = rows.slice(0, XLSX_MAX_ROWS);
    var shared = { map: new Map(), list: [], count: 0 };
    function strIdx(s) {
      shared.count++;
      var idx = shared.map.get(s);
      if (idx === undefined) { idx = shared.list.length; shared.list.push(s); shared.map.set(s, idx); }
      return idx;
    }
    var chunks = [];
    var head = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cols>'];
    for (var c = 0; c < TEMPLATE_COLS.length; c++) {
      head.push('<col min="' + (c + 1) + '" max="' + (c + 1) + '" width="' + TEMPLATE_WIDTHS[c] + '" customWidth="1"/>');
    }
    head.push('</cols><sheetData><row r="1">');
    for (var h = 0; h < TEMPLATE_COLS.length; h++) {
      head.push('<c r="' + COL_LETTERS[h] + '1" s="1" t="s"><v>' + strIdx(TEMPLATE_COLS[h]) + '</v></c>');
    }
    head.push('</row>');
    chunks.push(head.join(""));
    var CH = 2000;
    for (var start = 0; start < rows.length; start += CH) {
      var part = [];
      var end = Math.min(start + CH, rows.length);
      for (var ri = start; ri < end; ri++) {
        var rowNo = ri + 2;
        var vals = rows[ri];
        var cells = [];
        for (var ci = 0; ci < vals.length; ci++) {
          var v = vals[ci];
          if (v === null || v === undefined || v === "") continue;
          var ref = COL_LETTERS[ci] + rowNo;
          if (typeof v === "number") cells.push('<c r="' + ref + '"><v>' + v + '</v></c>');
          else cells.push('<c r="' + ref + '" t="s"><v>' + strIdx(v) + '</v></c>');
        }
        part.push('<row r="' + rowNo + '">' + cells.join("") + '</row>');
      }
      chunks.push(part.join(""));
    }
    chunks.push('</sheetData></worksheet>');
    var ssChunks = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
      '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="' + Math.max(shared.count, shared.list.length) + '" uniqueCount="' + shared.list.length + '">'];
    for (var si = 0; si < shared.list.length; si++) {
      ssChunks.push('<si><t xml:space="preserve">' + xmlEsc(shared.list[si]) + '</t></si>');
    }
    ssChunks.push('</sst>');
    var stylesXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<fonts count="2"><font><sz val="9"/><name val="Times New Roman"/></font>' +
      '<font><sz val="9"/><color rgb="FFFFFFFF"/><name val="Times New Roman"/></font></fonts>' +
      '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>' +
      '<fill><patternFill patternType="solid"><fgColor rgb="FF808080"/><bgColor indexed="64"/></patternFill></fill></fills>' +
      '<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border>' +
      '<border><left style="thin"><color auto="1"/></left><right style="thin"><color auto="1"/></right><top style="thin"><color auto="1"/></top><bottom style="thin"><color auto="1"/></bottom><diagonal/></border></borders>' +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      '<cellXfs count="2">' +
      '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>' +
      '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>' +
      '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';
    var wbXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>';
    var wbRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
      '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>';
    var rootRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>';
    var contentTypes = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
      '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>';
    log("Menyusun Excel (" + rows.length + " baris)...");
    var t0 = Date.now();
    var entries = [];
    var names = ["[Content_Types].xml", "_rels/.rels", "xl/workbook.xml", "xl/_rels/workbook.xml.rels", "xl/styles.xml", "xl/sharedStrings.xml", "xl/worksheets/sheet1.xml"];
    var payloads = [contentTypes, rootRels, wbXml, wbRels, stylesXml, null, null];
    for (var i2 = 0; i2 < names.length; i2++) {
      var chunksFor = payloads[i2] === null ? (names[i2] === "xl/sharedStrings.xml" ? ssChunks : chunks) : [payloads[i2]];
      var info = await deflateChunks(chunksFor);
      entries.push({ name: names[i2], info: info });
    }
    var zip = buildZip(entries);
    log("Excel siap: " + (zip.length / 1048576).toFixed(1) + " MB dalam " + ((Date.now() - t0) / 1000).toFixed(1) + " detik.");
    return zip;
  }

  /* ================= state ================= */
  function defaultFilter() {
    return { thblrek: "", unitupi: "", unitap: "", unitup: "",
             tarif: "SEMUA", daya: "SEMUA", idpel: "",
             postingbilling: "SEMUA", kdProsesKlp: "SEMUA" };
  }
  var state = { token: "", tokenAt: 0, filter: defaultFilter(), unitupHistory: [] };
  var manualToken = "", manualTokenAt = 0;
  var onTokenCbs = [], onFilterCbs = [];

  function loadState() {
    try {
      var s2 = JSON.parse(localStorage.getItem(LS_KEY) || "{}");
      if (s2.token) { state.token = s2.token; state.tokenAt = s2.tokenAt || 0; }
      if (s2.filter) state.filter = Object.assign(defaultFilter(), s2.filter);
      if (Array.isArray(s2.unitupHistory)) state.unitupHistory = s2.unitupHistory.slice(0, 30);
    } catch (e) {}
  }
  function saveState() {
    try {
      localStorage.setItem(LS_KEY, JSON.stringify({
        token: state.token, tokenAt: state.tokenAt,
        filter: state.filter, unitupHistory: state.unitupHistory,
      }));
    } catch (e) {}
  }
  function bestToken() {
    return state.tokenAt >= manualTokenAt ? state.token : manualToken;
  }
  function notifyToken() { onTokenCbs.forEach(function (cb) { try { cb(); } catch (e) {} }); }
  function notifyFilter() { onFilterCbs.forEach(function (cb) { try { cb(); } catch (e) {} }); }

  /* ================= token otomatis ================= */
  var JWT_RE = /eyJ[A-Za-z0-9_-]{10,}\.[A-Za-z0-9_-]{5,}\.[A-Za-z0-9_-]{5,}/;

  function isPlnUrl(u) {
    if (!u) return false;
    if (String(u).indexOf("pln.co.id") !== -1) return true;
    return String(u).charAt(0) === "/" || String(u).indexOf(location.origin) === 0;
  }
  function captureToken(authHeader) {
    var token = String(authHeader || "").replace(/^\s*Bearer\s+/i, "").trim();
    if (!token || token === state.token) return;
    state.token = token;
    state.tokenAt = Date.now();
    saveState();
    notifyToken();
  }
  function captureFilter(bodyText) {
    try {
      var f = typeof bodyText === "string" ? JSON.parse(bodyText) : bodyText;
      if (!f || f.thblrek === undefined) return;
      state.filter = {
        thblrek: String(f.thblrek || ""),
        unitupi: String(f.unitupi || ""),
        unitap: String(f.unitap || ""),
        unitup: String(f.unitup || ""),
        tarif: f.tarif || "SEMUA",
        daya: f.daya || "SEMUA",
        idpel: f.idpel || "",
        postingbilling: f.postingbilling || "SEMUA",
        kdProsesKlp: (Array.isArray(f.kdProsesKlp) ? f.kdProsesKlp.join(",") : f.kdProsesKlp) || "SEMUA",
      };
      if (state.filter.unitup && state.unitupHistory.indexOf(state.filter.unitup) === -1) {
        state.unitupHistory.unshift(state.filter.unitup);
        state.unitupHistory = state.unitupHistory.slice(0, 30);
      }
      saveState();
      notifyFilter();
    } catch (e) {}
  }
  function scanStorages() {
    var found = null;
    function scanObj(st) {
      if (!st) return;
      try {
        for (var i = 0; i < st.length; i++) {
          var m = String(st.getItem(st.key(i)) || "").match(JWT_RE);
          if (m) found = m[0];
        }
      } catch (e) {}
    }
    try { scanObj(localStorage); } catch (e) {}
    try { scanObj(sessionStorage); } catch (e) {}
    try {
      var m = String(document.cookie || "").match(JWT_RE);
      if (m) found = m[0];
    } catch (e) {}
    if (found && found !== state.token) {
      state.token = found;
      state.tokenAt = Date.now();
      saveState();
      notifyToken();
    }
    return found;
  }
  function getHeader(headers, name) {
    if (!headers) return "";
    if (typeof headers.get === "function") { try { return headers.get(name) || ""; } catch (e) {} }
    if (Array.isArray(headers)) {
      for (var i = 0; i < headers.length; i++)
        if (String(headers[i][0]).toLowerCase() === name) return String(headers[i][1]);
      return "";
    }
    var out = "";
    Object.keys(headers).forEach(function (k) { if (k.toLowerCase() === name) out = headers[k]; });
    return String(out || "");
  }
  if (typeof window !== "undefined" && typeof window.fetch === "function" && !window.__AP2T_DL_HOOKED__) {
    window.__AP2T_DL_HOOKED__ = true;
    var _origFetch = window.fetch.bind(window);
    window.fetch = function (input, init) {
      try {
        var url = typeof input === "string" ? input : (input && input.url) || "";
        var headers = (init && init.headers) || (input && input.headers);
        var auth = getHeader(headers, "authorization");
        if (auth && isPlnUrl(url)) captureToken(auth);
        var method = String(((init && init.method) || (input && input.method) || "GET")).toUpperCase();
        if (method === "POST" && url.indexOf(API_PATH) !== -1 && init) captureFilter(init.body);
      } catch (e) {}
      return _origFetch(input, init);
    };
  }
  if (typeof XMLHttpRequest !== "undefined" && !XMLHttpRequest.prototype.__AP2T_DL_HOOKED__) {
    (function () {
      var XO = XMLHttpRequest.prototype;
      XO.__AP2T_DL_HOOKED__ = true;
      var oOpen = XO.open, oHdr = XO.setRequestHeader, oSend = XO.send;
      XO.open = function (m, u) {
        try { this.__ap2tdl = { method: String(m || ""), url: String(u || ""), headers: {} }; } catch (e) {}
        return oOpen.apply(this, arguments);
      };
      XO.setRequestHeader = function (k, v) {
        try { if (this.__ap2tdl) this.__ap2tdl.headers[String(k).toLowerCase()] = v; } catch (e) {}
        return oHdr.apply(this, arguments);
      };
      XO.send = function (body) {
        try {
          var d = this.__ap2tdl;
          if (d) {
            if (d.headers.authorization && isPlnUrl(d.url)) captureToken(d.headers.authorization);
            if (/post/i.test(d.method) && d.url.indexOf(API_PATH) !== -1) captureFilter(body);
          }
        } catch (e) {}
        return oSend.apply(this, arguments);
      };
    })();
  }

  /* ================= engine (paralel) ================= */
  function sleep(ms) { return new Promise(function (r) { setTimeout(r, ms); }); }

  function parseKlps(text) {
    var toks = String(text || "").split(/[\s,;]+/).map(function (t) { return t.trim().toUpperCase(); }).filter(Boolean);
    if (!toks.length) return ["SEMUA"];
    if (toks.indexOf("SEMUA") !== -1 || toks.indexOf("ALL") !== -1) return ["SEMUA"];
    var out = [];
    toks.forEach(function (t) { if (out.indexOf(t) === -1) out.push(t); });
    return out.length ? out : ["SEMUA"];
  }
  function parseUnitups(text, fallback) {
    var toks = String(text || "").split(/[\s,;]+/).filter(Boolean);
    var out = [];
    toks.forEach(function (t) {
      var u = normalizeUnitToken(t);
      if (out.indexOf(u) === -1) out.push(u);
    });
    if (!out.length && fallback !== undefined) out = [normalizeUnitToken(fallback)];
    return out;
  }
  function normalizeUnitToken(tok) {
    var t = String(tok || "").trim().toUpperCase();
    return t === "SEMUA" || t === "ALL" || t === "*" ? "" : String(tok || "").trim();
  }
  function unitLabel(u) { return (u === "" || u === null || u === undefined) ? "SEMUA" : String(u); }

  function buildBody(f, page, size) {
    return {
      page: page, size: size,
      thblrek: f.thblrek, unitap: f.unitap, unitup: f.unitup, unitupi: f.unitupi,
      tarif: f.tarif || "SEMUA", daya: f.daya || "SEMUA", idpel: f.idpel || "",
      postingbilling: f.postingbilling || "SEMUA",
      kdProsesKlp: parseKlps(f.kdProsesKlp),
    };
  }
  function makeErr(code, msg) { var e = new Error(msg); e.code = code; return e; }
  function flattenRs(rs) {
    var rows = [];
    for (var p = 0; p < (rs.totalPages || 0); p++)
      if (rs.buf[p]) rows.push.apply(rows, rs.buf[p]);
    return rows;
  }
  async function downloadAll(cfg) {
    var url = cfg.url || (location.origin + API_PATH);
    var fetchImpl = cfg.fetchImpl || window.fetch;
    var tokenFn = cfg.tokenFn || function () { return bestToken(); };
    var log = cfg.onLog || function () {};
    var C = Math.max(1, Math.min(16, cfg.concurrency || DEFAULT_CONCURRENCY));

    async function one(page, size, timeout) {
      var ctrl = (typeof AbortController === "function") ? new AbortController() : null;
      var timer = ctrl ? setTimeout(function () { try { ctrl.abort(); } catch (e) {} }, timeout || REQ_TIMEOUT) : null;
      try {
        var init = {
          method: "POST",
          headers: {
            accept: "application/json",
            "content-type": "application/json",
            authorization: "Bearer " + tokenFn(),
          },
          credentials: "include",
          body: JSON.stringify(buildBody(cfg.filter, page, size)),
        };
        if (ctrl) init.signal = ctrl.signal;
        var res = await fetchImpl(url, init);
        if (res.status === 401 || res.status === 403) throw makeErr("TOKEN_EXPIRED", "HTTP " + res.status);
        if (!res.ok) throw new Error("HTTP " + res.status);
        return await res.json();
      } finally {
        if (timer) clearTimeout(timer);
      }
    }
    async function oneRetry(page, size, timeout) {
      var last;
      for (var i = 0; i < MAX_TRY; i++) {
        try { return await one(page, size, timeout); }
        catch (e) {
          if (e && e.code === "TOKEN_EXPIRED") throw e;
          last = e;
          log("Hal " + page + " gagal (" + e.message + "), mengulang... (" + (i + 1) + "/" + MAX_TRY + ")");
          await sleep(400 * (i + 1));
        }
      }
      throw last;
    }

    var rs = cfg.resumeState || { buf: {}, got: 0, rowCount: 0, totalItems: 0, pageSize: 0, totalPages: 0, status: "" };
    function totalPagesCalc() { return rs.totalItems ? Math.ceil(rs.totalItems / rs.pageSize) : 1; }

    try {
      if (!rs.pageSize) {
        try {
          var big = await one(0, BIG_SHOT, BIG_TIMEOUT);
          var bd = big && big.data;
          if (bd && Array.isArray(bd.data)) {
            rs.totalItems = bd.totalItems || 0;
            if (rs.totalItems && bd.data.length >= rs.totalItems) {
              rs.buf[0] = bd.data; rs.got = 1; rs.rowCount = bd.data.length;
              rs.pageSize = rs.totalItems; rs.totalPages = 1; rs.status = "DONE";
              if (cfg.onProgress) cfg.onProgress(1, 1, rs.rowCount);
              log("Berhasil: semua " + rs.rowCount + " baris dalam 1 permintaan \u2714");
              return rs;
            }
            if (bd.data.length > 0) {
              rs.buf[0] = bd.data; rs.got = 1; rs.rowCount = bd.data.length; rs.pageSize = bd.data.length;
            }
          }
        } catch (e) {
          if (e && e.code === "TOKEN_EXPIRED") throw e;
          log("Permintaan \u201Csemua sekaligus\u201D ditolak/memotong \u2014 mode cepat paralel.");
        }
        if (!rs.totalItems) {
          var pr = await oneRetry(0, 1);
          var pd = pr && pr.data;
          rs.totalItems = (pd && pd.totalItems) || 0;
          if (!rs.totalItems) { rs.status = "DONE"; return rs; }
        }
        try {
          var ld = await one(0, LADDER, BIG_TIMEOUT);
          var ldd = ld && ld.data;
          if (ldd && Array.isArray(ldd.data) && ldd.data.length) {
            if (rs.totalItems && ldd.data.length >= rs.totalItems) {
              rs.buf[0] = ldd.data; rs.got = 1; rs.rowCount = ldd.data.length;
              rs.pageSize = rs.totalItems; rs.totalPages = 1; rs.status = "DONE";
              if (cfg.onProgress) cfg.onProgress(1, 1, rs.rowCount);
              log("Berhasil: semua " + rs.rowCount + " baris dalam 1 permintaan \u2714");
              return rs;
            }
            if (ldd.data.length > rs.pageSize) {
              rs.buf[0] = ldd.data; rs.got = 1; rs.rowCount = ldd.data.length; rs.pageSize = ldd.data.length;
            }
          }
        } catch (e) {
          if (e && e.code === "TOKEN_EXPIRED") throw e;
        }
        if (!rs.pageSize) {
          var first = await oneRetry(0, TRY_SIZE);
          var d = first && first.data;
          if (!d || !Array.isArray(d.data)) throw new Error("Respon tidak dikenal: " + JSON.stringify(first).slice(0, 200));
          if (d.data.length) { rs.buf[0] = d.data; rs.got = 1; rs.rowCount = d.data.length; rs.pageSize = d.data.length; }
          else rs.pageSize = (d.page && d.page.size) || TRY_SIZE;
          if (!rs.totalItems) rs.totalItems = d.totalItems || rs.rowCount;
        }
        rs.totalPages = totalPagesCalc();
        log("Total " + rs.totalItems + " baris \u2014 " + rs.totalPages + " halaman ukuran " + rs.pageSize + ", diunduh PARALEL \u00D7" + C);
      }

      var paused = false, stopNow = function () { return !!(cfg.shouldStop && cfg.shouldStop()); };
      var missing = [];
      for (var p0 = 0; p0 < rs.totalPages; p0++) if (!rs.buf[p0]) missing.push(p0);
      var cursor = 0;
      var startGot = rs.got;

      var worker = async function () {
        while (true) {
          if (paused || stopNow()) return;
          var idx = cursor++; if (idx >= missing.length) return;
          var page = missing[idx];
          try {
            var r = await oneRetry(page, rs.pageSize);
            var dd = r && r.data;
            if (!dd || !Array.isArray(dd.data)) throw new Error("Respon tidak dikenal hal " + page);
            rs.buf[page] = dd.data; rs.got++; rs.rowCount += dd.data.length;
            if (cfg.onProgress) cfg.onProgress(startGot + (rs.got - startGot), rs.totalPages, rs.rowCount);
          } catch (e) {
            if (e && e.code === "TOKEN_EXPIRED") { paused = true; return; }
          }
        }
      };
      await Promise.all(Array.from({ length: C }, function () { return worker(); }));

      if (paused) { rs.status = "PAUSED_TOKEN"; return rs; }
      if (stopNow()) { rs.status = "STOPPED"; return rs; }

      for (var round = 0; round < 2; round++) {
        var miss = [];
        for (var p1 = 0; p1 < rs.totalPages; p1++) if (!rs.buf[p1]) miss.push(p1);
        if (!miss.length) break;
        for (var q = 0; q < miss.length; q++) {
          if (stopNow()) { rs.status = "STOPPED"; return rs; }
          try {
            var rr = await oneRetry(miss[q], rs.pageSize);
            var rdd = rr && rr.data;
            if (!rdd || !Array.isArray(rdd.data)) throw new Error("Respon tidak dikenal hal " + miss[q]);
            rs.buf[miss[q]] = rdd.data; rs.got++; rs.rowCount += rdd.data.length;
            if (cfg.onProgress) cfg.onProgress(rs.got, rs.totalPages, rs.rowCount);
          } catch (e) {
            if (e && e.code === "TOKEN_EXPIRED") { rs.status = "PAUSED_TOKEN"; return rs; }
          }
        }
      }
      var missFinal = [];
      for (var p2 = 0; p2 < rs.totalPages; p2++) if (!rs.buf[p2]) missFinal.push(p2);
      if (missFinal.length) {
        rs.status = "ERROR";
        rs.error = new Error(missFinal.length + " halaman gagal (mis. " + missFinal.slice(0, 10).join(",") + ")");
        return rs;
      }
      rs.status = "DONE";
      return rs;
    } catch (e) {
      rs.status = e && e.code === "TOKEN_EXPIRED" ? "PAUSED_TOKEN" : "ERROR";
      rs.error = e;
      return rs;
    }
  }

  /* ================= CSV ================= */
  function buildCSV(rows) {
    var cols = [], seen = {};
    rows.forEach(function (row) {
      Object.keys(row).forEach(function (k) { if (!seen[k]) { seen[k] = 1; cols.push(k); } });
    });
    function esc(v) {
      if (v === null || v === undefined) return "";
      var s = typeof v === "object" ? JSON.stringify(v) : String(v);
      if (/[",\n\r]/.test(s)) s = '"' + s.replace(/"/g, '""') + '"';
      return s;
    }
    var lines = [cols.map(esc).join(",")];
    rows.forEach(function (row) {
      lines.push(cols.map(function (c) { return esc(row[c]); }).join(","));
    });
    return "\uFEFF" + lines.join("\r\n");
  }

  /* ================= UI ================= */
  function h(tag, attrs, kids) {
    var el = document.createElement(tag);
    if (attrs) Object.keys(attrs).forEach(function (k) {
      var v = attrs[k];
      if (k === "style") el.style.cssText = v;
      else if (k === "class") el.className = v;
      else if (k === "text") el.textContent = v;
      else if (k.indexOf("on") === 0 && typeof v === "function") el.addEventListener(k.slice(2), v);
      else el.setAttribute(k, v);
    });
    (kids || []).forEach(function (kid) { if (kid != null) el.append(kid); });
    return el;
  }

  var CSS = [
    ".ap2tdl-panel{position:fixed;top:70px;right:14px;width:344px;z-index:2147483000;color:#1e293b;",
    "background:#fff;border:1px solid #e2e8f0;border-radius:14px;overflow:visible;",
    "box-shadow:0 10px 40px rgba(2,6,23,.28);font:12px/1.45 system-ui,'Segoe UI',Arial,sans-serif;",
    "animation:ap2tdlIn .25s ease-out}",
    "@keyframes ap2tdlIn{from{opacity:0;transform:translateY(-8px)}to{opacity:1;transform:none}}",
    ".ap2tdl-hd{background:linear-gradient(135deg,#0f2e5c 0%,#0b5394 55%,#1273c4 100%);color:#fff;padding:9px 12px;",
    "display:flex;align-items:center;gap:8px;cursor:move;user-select:none;border-radius:13px 13px 0 0}",
    ".ap2tdl-hd .logo{font-size:15px;filter:drop-shadow(0 1px 2px rgba(0,0,0,.4))}",
    ".ap2tdl-hd b{flex:1;font-size:12.5px;letter-spacing:.2px}",
    ".ap2tdl-hd .ver{font-size:9.5px;background:rgba(255,255,255,.18);border-radius:999px;padding:1px 7px}",
    ".ap2tdl-min{background:rgba(255,255,255,.15);border:none;color:#fff;font-size:14px;cursor:pointer;",
    "width:22px;height:22px;border-radius:6px;line-height:1;transition:background .15s}",
    ".ap2tdl-min:hover{background:rgba(255,255,255,.3)}",
    ".ap2tdl-body{padding:10px 12px 12px;max-height:80vh;overflow:auto;background:#f8fafc;",
    "border-radius:0 0 13px 13px}",
    ".ap2tdl-body.ap2tdl-hidden{display:none}",
    ".ap2tdl-tok{display:flex;align-items:center;gap:6px;font-size:11px;margin-bottom:8px;",
    "background:#fff;border:1px solid #e2e8f0;border-radius:8px;padding:5px 8px}",
    ".ap2tdl-dot{width:8px;height:8px;border-radius:50%;flex:none}",
    ".ap2tdl-dot.ok{background:#22c55e;animation:ap2tdlPulse 1.6s infinite}",
    ".ap2tdl-dot.no{background:#ef4444}",
    "@keyframes ap2tdlPulse{0%{box-shadow:0 0 0 0 rgba(34,197,94,.45)}70%{box-shadow:0 0 0 7px rgba(34,197,94,0)}100%{box-shadow:0 0 0 0 rgba(34,197,94,0)}}",
    ".ap2tdl-sec{font-size:9.5px;font-weight:700;letter-spacing:.8px;text-transform:uppercase;color:#94a3b8;margin:10px 0 6px}",
    ".ap2tdl-grid{display:grid;grid-template-columns:1fr 1fr;gap:7px}",
    ".ap2tdl-lbl{font-size:10px;color:#64748b;margin-bottom:3px;display:flex;align-items:center;gap:4px}",
    ".ap2tdl-in{width:100%;padding:5px 8px;border:1px solid #d1d5db;border-radius:8px;background:#fff;",
    "font:12px system-ui,'Segoe UI',Arial,sans-serif;color:#1e293b;box-sizing:border-box;outline:none;",
    "transition:border-color .15s, box-shadow .15s}",
    ".ap2tdl-in:focus{border-color:#3b82f6;box-shadow:0 0 0 3px rgba(59,130,246,.18)}",
    ".ap2tdl-row{display:flex;gap:5px;align-items:center}",
    "/* ---- dropdown kustom ---- */",
    ".ap2tdl-dd{position:relative}",
    ".ap2tdl-ddbtn{width:100%;display:flex;align-items:center;gap:6px;padding:5px 9px;min-height:29px;",
    "border:1px solid #d1d5db;border-radius:8px;background:#fff;cursor:pointer;font-size:12px;color:#1e293b;",
    "box-sizing:border-box;transition:border-color .15s, box-shadow .15s;text-align:left}",
    ".ap2tdl-ddbtn:hover{border-color:#93c5fd}",
    ".ap2tdl-dd.open .ap2tdl-ddbtn{border-color:#3b82f6;box-shadow:0 0 0 3px rgba(59,130,246,.18)}",
    ".ap2tdl-ddbtn .txt{flex:1;overflow:hidden;display:flex;gap:4px;flex-wrap:wrap}",
    ".ap2tdl-ddchev{color:#94a3b8;font-size:10px;transition:transform .2s;flex:none}",
    ".ap2tdl-dd.open .ap2tdl-ddchev{transform:rotate(180deg)}",
    ".ap2tdl-selchip{background:#e0ecff;color:#1d4ed8;border-radius:999px;padding:1px 8px;font-size:10.5px;font-weight:600}",
    ".ap2tdl-selchip.all{background:linear-gradient(135deg,#2563eb,#1d4ed8);color:#fff}",
    ".ap2tdl-selchip.klp{background:#ede9fe;color:#6d28d9}",
    ".ap2tdl-selplus{color:#94a3b8;font-size:10.5px;align-self:center}",
    ".ap2tdl-ddpop{display:none;position:absolute;top:calc(100% + 5px);left:0;right:0;background:#fff;",
    "border:1px solid #e2e8f0;border-radius:11px;box-shadow:0 14px 38px rgba(2,6,23,.3);z-index:60;",
    "overflow:hidden;animation:ap2tdlIn .14s ease-out}",
    ".ap2tdl-dd.open .ap2tdl-ddpop{display:block}",
    ".ap2tdl-ddsearch{width:100%;padding:7px 10px;border:none;border-bottom:1px solid #eef2f7;outline:none;",
    "font-size:11.5px;box-sizing:border-box;color:#1e293b}",
    ".ap2tdl-ddsearch::placeholder{color:#94a3b8}",
    ".ap2tdl-ddlist{max-height:198px;overflow:auto;padding:4px}",
    ".ap2tdl-orow{display:flex;align-items:center;gap:8px;padding:5px 8px;border-radius:8px;cursor:pointer;",
    "font-size:11.5px;color:#334155;transition:background .12s}",
    ".ap2tdl-orow:hover{background:#eff6ff}",
    ".ap2tdl-orow.on{background:#e0ecff;color:#1d4ed8;font-weight:600}",
    ".ap2tdl-orow .chk{width:14px;height:14px;border:1.5px solid #cbd5e1;border-radius:4px;flex:none;position:relative}",
    ".ap2tdl-orow.on .chk{background:#2563eb;border-color:#2563eb}",
    ".ap2tdl-orow .chk::after{content:'';position:absolute;left:3.5px;top:.5px;width:4px;height:8px;",
    "border:solid #fff;border-width:0 2px 2px 0;transform:rotate(45deg);display:none}",
    ".ap2tdl-orow.on .chk::after{display:block}",
    ".ap2tdl-orow .rad{width:12px;height:12px;border:1.5px solid #cbd5e1;border-radius:50%;flex:none;position:relative}",
    ".ap2tdl-orow.on .rad{border-color:#2563eb}",
    ".ap2tdl-orow.on .rad::after{content:'';position:absolute;inset:2px;border-radius:50%;background:#2563eb}",
    ".ap2tdl-orow .otxt{flex:1;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}",
    ".ap2tdl-ocustom{padding:6px 8px 4px;border-top:1px solid #f1f5f9}",
    ".ap2tdl-ocustom .clbl{font-size:9.5px;color:#94a3b8;margin-bottom:4px;letter-spacing:.4px}",
    ".ap2tdl-crow{display:flex;gap:5px}",
    ".ap2tdl-crow input{flex:1;padding:4px 8px;border:1px solid #d1d5db;border-radius:7px;outline:none;",
    "font-size:11.5px;min-width:0}",
    ".ap2tdl-crow input:focus{border-color:#3b82f6}",
    ".ap2tdl-mini{padding:4px 10px;border-radius:7px;border:none;background:#2563eb;color:#fff;cursor:pointer;",
    "font-size:11px;font-weight:600;transition:filter .15s}",
    ".ap2tdl-mini:hover{filter:brightness(1.1)}",
    "/* ---- tombol dll ---- */",
    ".ap2tdl-btn{padding:6px 12px;border-radius:9px;border:1px solid #cbd5e1;background:#fff;cursor:pointer;",
    "font-size:11.5px;font-weight:600;color:#334155;transition:all .15s;box-shadow:0 1px 2px rgba(0,0,0,.06)}",
    ".ap2tdl-btn:hover{transform:translateY(-1px);box-shadow:0 3px 10px rgba(0,0,0,.12)}",
    ".ap2tdl-btn:active{transform:translateY(0)}",
    ".ap2tdl-primary{background:linear-gradient(135deg,#2563eb,#1d4ed8);border-color:#1d4ed8;color:#fff;",
    "box-shadow:0 3px 12px rgba(37,99,235,.4)}",
    ".ap2tdl-go{background:linear-gradient(135deg,#16a34a,#15803d);border-color:#15803d;color:#fff;",
    "box-shadow:0 3px 12px rgba(22,163,74,.4)}",
    ".ap2tdl-stop{background:linear-gradient(135deg,#dc2626,#b91c1c);border-color:#b91c1c;color:#fff;",
    "box-shadow:0 3px 12px rgba(220,38,38,.4)}",
    ".ap2tdl-barwrap{height:13px;background:#e2e8f0;border-radius:999px;overflow:hidden;margin:9px 0 4px;",
    "position:relative;box-shadow:inset 0 1px 3px rgba(0,0,0,.08)}",
    ".ap2tdl-bar{height:100%;width:0;border-radius:999px;transition:width .3s;",
    "background:linear-gradient(90deg,#34d399,#3b82f6);position:relative;overflow:hidden}",
    ".ap2tdl-bar::after{content:'';position:absolute;inset:0;",
    "background:repeating-linear-gradient(45deg,rgba(255,255,255,.22) 0 8px,transparent 8px 16px);",
    "animation:ap2tdlMove 1s linear infinite}",
    "@keyframes ap2tdlMove{to{transform:translateX(16px)}}",
    ".ap2tdl-ptext{font-size:10.5px;color:#64748b;text-align:center}",
    ".ap2tdl-log{max-height:120px;overflow:auto;background:#0f172a;color:#a7f3d0;border:1px solid #1e293b;",
    "border-radius:9px;padding:6px 8px;font:10.5px/1.5 ui-monospace,Consolas,monospace;white-space:pre-wrap;margin-top:7px}",
    ".ap2tdl-opt{display:flex;align-items:center;gap:7px;margin-top:8px;background:#fff;border:1px solid #e2e8f0;",
    "border-radius:8px;padding:6px 8px;font-size:11px;color:#475569}",
    ".ap2tdl-opt input.ap2tdl-in{width:54px;text-align:center;padding:3px 6px}",
    ".ap2tdl-opt select{padding:4px 6px;border:1px solid #d1d5db;border-radius:7px;background:#fff;font-size:11px;outline:none}",
    "details.ap2tdl-det{margin-top:8px;font-size:11px}",
    "details.ap2tdl-det summary{cursor:pointer;color:#64748b;font-size:10.5px}",
    "details.ap2tdl-det textarea{width:100%;height:50px;margin-top:5px;font:10.5px/1.3 monospace;",
    "border:1px solid #d1d5db;border-radius:8px;padding:5px;box-sizing:border-box;outline:none}",
    ".ap2tdl-note{font-size:9.5px;color:#94a3b8;margin-top:7px;text-align:center}",
  ].join("\n");

  /* ---- komponen dropdown kustom ----
     mode "single": satu nilai; mode "multi": banyak nilai ("SEMUA" = semua).
     nilai custom bisa ditambah lewat kotak di bawah daftar. */
  var allDropdowns = [];
  if (typeof document !== "undefined") {
    document.addEventListener("click", function () {
      allDropdowns.forEach(function (d) { d.close(); });
    });
  }

  function mkDropdown(cfg) {
    /* cfg: {mode, options[], value, values[], allowCustom, semuAll (bool: SEMUA berarti kosong), onChange} */
    var mode = cfg.mode === "multi" ? "multi" : "single";
    var semuAll = !!cfg.semuAll;   // true utk unitup: SEMUA -> nilai internal ""
    var opts = (cfg.options || []).slice();
    var api = {};

    var sel;   // string (single) atau array (multi)
    if (mode === "multi") sel = (cfg.values || []).slice();
    else sel = cfg.value !== undefined ? cfg.value : (opts[0] || "");

    var wrap = h("div", { class: "ap2tdl-dd" });
    var btn = h("button", { class: "ap2tdl-ddbtn", type: "button" });
    var txt = h("span", { class: "txt" });
    var chev = h("span", { class: "ap2tdl-ddchev", text: "\u25BE" });
    btn.append(txt, chev);

    var pop = h("div", { class: "ap2tdl-ddpop" });
    pop.addEventListener("click", function (e) { if (e.stopPropagation) e.stopPropagation(); });
    var search = h("input", { class: "ap2tdl-ddsearch", placeholder: "Cari\u2026" });
    var list = h("div", { class: "ap2tdl-ddlist" });
    search.addEventListener("input", function () { render(); });
    pop.append(search, list);

    if (cfg.allowCustom) {
      var cust = h("div", { class: "ap2tdl-ocustom" });
      var clbl = h("div", { class: "clbl", text: "NILAI LAIN (KETIK SENDIRI)" });
      var crow = h("div", { class: "ap2tdl-crow" });
      var cin = h("input", { placeholder: mode === "multi" ? "tambah nilai\u2026" : "nilai\u2026" });
      var cbtn = h("button", { class: "ap2tdl-mini", text: mode === "multi" ? "Tambah" : "Pakai" });
      crow.append(cin, cbtn);
      cust.append(clbl, crow);
      pop.append(cust);
      function applyCustom() {
        var v = String(cin.value || "").trim();
        if (!v) return;
        if (mode === "multi") {
          if (opts.indexOf(v) === -1) opts.push(v);
          if (sel.indexOf(v) === -1) sel.push(v);
        } else {
          if (opts.indexOf(v) === -1) opts.push(v);
          sel = v;
        }
        cin.value = "";
        render();
        renderBtn();
        if (cfg.onChange) cfg.onChange(api);
      }
      cbtn.addEventListener("click", applyCustom);
      cin.addEventListener("keydown", function (e) { if (e.key === "Enter") applyCustom(); });
    }

    function isOpen() { return wrap.className.indexOf(" open") !== -1; }
    api.close = function () { wrap.className = "ap2tdl-dd"; };
    api.open = function () {
      allDropdowns.forEach(function (d) { d.close(); });
      wrap.className = "ap2tdl-dd open";
      search.value = "";
      render();
      if (search.focus) search.focus();
    };
    api.toggle = function () { if (isOpen()) api.close(); else api.open(); };

    btn.addEventListener("click", function (e) {
      if (e.stopPropagation) e.stopPropagation();
      api.toggle();
    });

    function matchFilter(o) {
      var q = String(search.value || "").trim().toUpperCase();
      return !q || String(o).toUpperCase().indexOf(q) !== -1;
    }
    function render() {
      while (list.firstChild) list.removeChild(list.firstChild);
      opts.forEach(function (o) {
        if (!matchFilter(o)) return;
        var on = mode === "multi" ? sel.indexOf(o) !== -1 : sel === o;
        var row = h("div", { class: "ap2tdl-orow" + (on ? " on" : "") });
        var mark = h("span", { class: mode === "multi" ? "chk" : "rad" });
        var t = h("span", { class: "otxt", text: o });
        row.append(mark, t);
        row.addEventListener("click", function (e) {
          if (e.stopPropagation) e.stopPropagation();
          if (mode === "multi") {
            if (o === "SEMUA") { sel = ["SEMUA"]; }
            else {
              var ix = sel.indexOf("SEMUA");
              if (ix !== -1) sel.splice(ix, 1);
              var i2 = sel.indexOf(o);
              if (i2 === -1) sel.push(o); else sel.splice(i2, 1);
              if (!sel.length) sel = ["SEMUA"];
            }
            render(); renderBtn();
          } else {
            sel = o;
            render(); renderBtn();
            api.close();
          }
          if (cfg.onChange) cfg.onChange(api);
        });
        list.append(row);
      });
    }

    function renderBtn() {
      while (txt.firstChild) txt.removeChild(txt.firstChild);
      function chip(v, cls) { return h("span", { class: "ap2tdl-selchip" + (cls ? " " + cls : ""), text: v }); }
      if (mode === "multi") {
        var show = sel.slice(0, 3);
        for (var i = 0; i < show.length; i++) {
          var v = show[i];
          txt.append(chip(v === "SEMUA" ? "\u2605 SEMUA" : v, v === "SEMUA" ? "all" : (cfg.chipClass || "")));
        }
        if (sel.length > 3) txt.append(h("span", { class: "ap2tdl-selplus", text: "+" + (sel.length - 3) }));
        if (!sel.length) txt.append(h("span", { class: "ap2tdl-selplus", text: "\u2014" }));
      } else {
        txt.append(h("span", { text: sel === "SEMUA" ? "\u2605 SEMUA" : (sel === "" ? "(semua)" : String(sel)) }));
      }
    }

    api.getValue = function () { return mode === "multi" ? sel.join(",") : sel; };
    /* unitup: kembalikan bentuk teks dgn SEMUA utk nilai kosong */
    api.getText = function () {
      if (mode !== "multi") return sel;
      return sel.map(function (v) { return v === "" ? "SEMUA" : v; }).join(",");
    };
    api.setValue = function (v) {
      if (mode === "multi") {
        sel = String(v || "").split(/[\s,;]+/).filter(Boolean);
        if (!sel.length) sel = ["SEMUA"];
        sel.forEach(function (x) { if (opts.indexOf(x) === -1) opts.push(x); });
      } else {
        sel = String(v === undefined || v === null ? "" : v);
        if (sel !== "" && opts.indexOf(sel) === -1) opts.push(sel);
      }
      renderBtn();
    };
    api.addOptions = function (arr) {
      (arr || []).forEach(function (v) { if (v && opts.indexOf(v) === -1) opts.push(v); });
    };
    api.el = wrap;
    wrap.append(btn, pop);

    allDropdowns.push(api);
    renderBtn();
    return api;
  }

  function buildUI() {
    var F = {};
    var running = false, stopFlag = false, resumeResolve = null, lastLog = [];
    var t0 = 0;

    function log(msg) {
      lastLog.push("[" + new Date().toLocaleTimeString("id-ID") + "] " + msg);
      if (lastLog.length > 150) lastLog.shift();
      if (F.log) { F.log.textContent = lastLog.slice(-60).join("\n"); F.log.scrollTop = 1e6; }
    }
    function setBar(frac, text) {
      if (F.bar) F.bar.style.width = Math.max(0, Math.min(100, frac * 100)).toFixed(1) + "%";
      if (F.ptext) F.ptext.textContent = text || "";
    }
    function setTokenLine() {
      if (!F.tokline) return;
      if (bestToken()) {
        F.tokdot.className = "ap2tdl-dot ok";
        F.toktext.textContent = "Token OTOMATIS aktif (aktivitas halaman / penyimpanan)";
        F.toktext.style.color = "#166534";
      } else {
        F.tokdot.className = "ap2tdl-dot no";
        F.toktext.textContent = "Token belum ketemu \u2013 login / lakukan 1 pencarian di AP2T";
        F.toktext.style.color = "#991b1b";
      }
    }
    function syncUI() {
      if (running || !F.thblrek) return;
      var f = state.filter;
      F.thblrek.value = f.thblrek || nextMonthStr();
      F.unitupiDD.setValue(f.unitupi || OPT_UPI[0]);
      F.unitapDD.setValue(f.unitap || OPT_AP[0]);
      F.unitupDD.setValue(f.unitup || "SEMUA");
      F.klpDD.setValue(f.kdProsesKlp || "SEMUA");
      F.tarifDD.setValue(f.tarif || "SEMUA");
      F.dayaDD.setValue(f.daya || "SEMUA");
      F.postingDD.setValue(f.postingbilling || "SEMUA");
      F.idpel.value = f.idpel || "";
      F.unitupDD.addOptions(state.unitupHistory);
      setTokenLine();
    }
    function readForm() {
      function val(el) { return String(el.value || "").trim(); }
      return {
        thblrek: val(F.thblrek),
        unitupi: String(F.unitupiDD.getValue() || "").trim(),
        unitap: String(F.unitapDD.getValue() || "").trim(),
        unitup: F.unitupDD.getText(),
        tarif: String(F.tarifDD.getValue() || "SEMUA"),
        daya: String(F.dayaDD.getValue() || "SEMUA"),
        idpel: val(F.idpel),
        postingbilling: String(F.postingDD.getValue() || "SEMUA"),
        kdProsesKlp: F.klpDD.getText() || "SEMUA",
      };
    }
    function getConcurrency() {
      var v = parseInt(F.par.value, 10);
      if (!isFinite(v)) v = DEFAULT_CONCURRENCY;
      return Math.max(1, Math.min(16, v || DEFAULT_CONCURRENCY));
    }

    var panel = h("div", { class: "ap2tdl-panel" });
    var style = h("style", { text: CSS });
    panel.append(style);

    var body = h("div", { class: "ap2tdl-body" });
    var header = h("div", { class: "ap2tdl-hd" }, [
      h("span", { class: "logo", text: "\u26A1" }),
      h("b", { text: "AP2T Bulk Download" }),
      h("span", { class: "ver", text: "v1.6" }),
      h("button", { class: "ap2tdl-min", text: "\u2013", onclick: function () {
        var hidden = body.className.indexOf("ap2tdl-hidden") !== -1;
        body.className = "ap2tdl-body" + (hidden ? "" : " ap2tdl-hidden");
      } }),
    ]);

    /* token line */
    F.tokline = h("div", { class: "ap2tdl-tok" });
    F.tokdot = h("span", { class: "ap2tdl-dot no" });
    F.toktext = h("span", { text: "" });
    F.tokline.append(F.tokdot, F.toktext);

    /* bulan rekening */
    var thIn = h("input", { class: "ap2tdl-in", style: "text-align:center;font-weight:600", value: nextMonthStr() });
    F.thblrek = thIn;
    var thRow = h("div", {}, [
      h("div", { class: "ap2tdl-lbl", text: "\uD83D\uDCC5 Bulan rekening (thblrek)" }),
      h("div", { class: "ap2tdl-row" }, [
        h("button", { class: "ap2tdl-btn", text: "\u2039", onclick: function () { F.thblrek.value = shiftMonth(F.thblrek.value, -1); } }),
        thIn,
        h("button", { class: "ap2tdl-btn", text: "\u203A", onclick: function () { F.thblrek.value = shiftMonth(F.thblrek.value, +1); } }),
      ]),
    ]);

    /* unitupi / unitap */
    F.unitupiDD = mkDropdown({ mode: "single", options: OPT_UPI.slice(), value: OPT_UPI[0], allowCustom: true });
    F.unitapDD = mkDropdown({ mode: "single", options: OPT_AP.slice(), value: OPT_AP[0], allowCustom: true });
    var unitRow = h("div", { class: "ap2tdl-grid" }, [
      h("div", {}, [h("div", { class: "ap2tdl-lbl", text: "Unitupi" }), F.unitupiDD.el]),
      h("div", {}, [h("div", { class: "ap2tdl-lbl", text: "Unitap" }), F.unitapDD.el]),
    ]);

    /* unitup multi */
    F.unitupDD = mkDropdown({
      mode: "multi", options: OPT_UNITS.slice(), values: ["SEMUA"],
      allowCustom: true, chipClass: "",
    });
    var unitupBlock = h("div", {}, [
      h("div", { class: "ap2tdl-lbl", text: "\uD83C\uDFE2 Unitup \u2014 multi-pilih" }),
      F.unitupDD.el,
    ]);

    /* kode proses multi */
    F.klpDD = mkDropdown({
      mode: "multi", options: OPT_KLPS.slice(), values: ["SEMUA"],
      allowCustom: true, chipClass: "klp",
    });
    var klpBlock = h("div", {}, [
      h("div", { class: "ap2tdl-lbl", text: "\uD83D\uDD27 Kode proses \u2014 multi-pilih" }),
      F.klpDD.el,
    ]);

    /* tarif / daya / posting / idpel */
    F.tarifDD = mkDropdown({ mode: "single", options: OPT_TARIF.slice(), value: "SEMUA", allowCustom: true });
    F.dayaDD = mkDropdown({ mode: "single", options: OPT_DAYA.slice(), value: "SEMUA", allowCustom: true });
    F.postingDD = mkDropdown({ mode: "single", options: OPT_POSTING.slice(), value: "SEMUA", allowCustom: true });
    F.idpel = h("input", { class: "ap2tdl-in", placeholder: "kosongkan utk semua" });
    var grid2 = h("div", { class: "ap2tdl-grid" }, [
      h("div", {}, [h("div", { class: "ap2tdl-lbl", text: "Tarif" }), F.tarifDD.el]),
      h("div", {}, [h("div", { class: "ap2tdl-lbl", text: "Daya (VA)" }), F.dayaDD.el]),
      h("div", {}, [h("div", { class: "ap2tdl-lbl", text: "Posting billing" }), F.postingDD.el]),
      h("div", {}, [h("div", { class: "ap2tdl-lbl", text: "Idpel (ops.)" }), F.idpel]),
    ]);

    /* pengaturan */
    var parIn = h("input", { class: "ap2tdl-in", type: "number", min: "1", max: "16", value: String(DEFAULT_CONCURRENCY) });
    F.par = parIn;
    var fmtSel = h("select", {});
    fmtSel.append(h("option", { value: "xlsx", text: "\u25B6 Excel (.xlsx) template" }));
    fmtSel.append(h("option", { value: "csv", text: "CSV (semua kolom)" }));
    F.fmt = fmtSel;
    var optRow = h("div", { class: "ap2tdl-opt" }, [
      h("span", { text: "\u2699 Paralel" }), parIn,
      h("span", { text: "Format" }), fmtSel,
    ]);

    /* tombol */
    var startBtn = h("button", { class: "ap2tdl-btn ap2tdl-primary", text: "\u25B6 Mulai unduh" });
    var stopBtn = h("button", { class: "ap2tdl-btn ap2tdl-stop", text: "\u25A0 Stop", style: "display:none;" });
    var resumeBtn = h("button", { class: "ap2tdl-btn ap2tdl-go", text: "\u21BB Lanjutkan", style: "display:none;" });
    var checkBtn = h("button", { class: "ap2tdl-btn", text: "\u2139 Cek jumlah" });
    var btnRow = h("div", { class: "ap2tdl-row", style: "flex-wrap:wrap;margin-top:9px" }, [checkBtn, startBtn, stopBtn, resumeBtn]);

    /* progress + log */
    F.barwrap = h("div", { class: "ap2tdl-barwrap" });
    F.bar = h("div", { class: "ap2tdl-bar" });
    F.barwrap.append(F.bar);
    F.ptext = h("div", { class: "ap2tdl-ptext", text: "" });
    F.log = h("div", { class: "ap2tdl-log", text: "Siap. Token & filter terisi otomatis dari aktivitas halaman.\nAtur filter (semuanya dropdown), lalu klik \u201CMulai unduh\u201D." });

    /* token manual */
    var tokenArea = h("textarea", { placeholder: "Cadangan: tempel token bila otomatis gagal..." });
    var tokenBtn = h("button", { class: "ap2tdl-btn", text: "Pakai token ini", style: "margin-top:5px" });
    tokenBtn.addEventListener("click", function () {
      manualToken = tokenArea.value.trim();
      manualTokenAt = manualToken ? Date.now() : 0;
      log(manualToken ? "Token manual disimpan." : "Token manual dikosongkan.");
      setTokenLine();
    });
    var details = h("details", { class: "ap2tdl-det" }, [
      h("summary", { text: "Token manual (cadangan)" }),
      h("div", {}, [tokenArea, tokenBtn]),
    ]);

    body.append(
      F.tokline,
      h("div", { class: "ap2tdl-sec", text: "\uD83D\uDCC2 Filter data" }),
      thRow, unitRow, unitupBlock, klpBlock, grid2,
      h("div", { class: "ap2tdl-sec", text: "\u2699 Pengaturan & unduhan" }),
      optRow, btnRow, F.barwrap, F.ptext, F.log, details,
      h("div", { class: "ap2tdl-note", text: "Hasil: 1 file Excel (format \u201Cpecahan kota\u201D) per unitup" })
    );
    panel.append(header, body);
    document.body.append(panel);

    /* --- drag panel --- */
    (function () {
      var sx = 0, sy = 0, ox = 0, oy = 0, down = false;
      header.addEventListener("mousedown", function (e) {
        if (e.target.tagName === "BUTTON" || e.target.tagName === "SPAN") return;
        down = true; sx = e.clientX; sy = e.clientY;
        var r = panel.getBoundingClientRect(); ox = r.left; oy = r.top;
        e.preventDefault();
      });
      document.addEventListener("mousemove", function (e) {
        if (!down) return;
        var x = Math.max(0, Math.min(window.innerWidth - 60, ox + e.clientX - sx));
        var y = Math.max(0, Math.min(window.innerHeight - 40, oy + e.clientY - sy));
        panel.style.left = x + "px"; panel.style.top = y + "px"; panel.style.right = "auto";
      });
      document.addEventListener("mouseup", function () { down = false; });
    })();

    onTokenCbs.push(setTokenLine);
    onFilterCbs.push(syncUI);

    /* --- cek jumlah --- */
    checkBtn.addEventListener("click", async function () {
      scanStorages();
      var filter = readForm();
      var units = parseUnitups(filter.unitup, filter.unitup);
      if (!units.length) units = [""];
      if (!bestToken()) { log("Belum ada token \u2013 login / lakukan 1 pencarian di halaman AP2T dulu."); return; }
      for (var i = 0; i < units.length; i++) {
        var f = Object.assign({}, filter, { unitup: units[i] });
        try {
          var res = await window.fetch(location.origin + API_PATH, {
            method: "POST",
            headers: { accept: "application/json", "content-type": "application/json", authorization: "Bearer " + bestToken() },
            credentials: "include",
            body: JSON.stringify(buildBody(f, 0, 1)),
          });
          if (res.status === 401 || res.status === 403) { log("Token kedaluwarsa \u2013 login ulang / cari apa pun di halaman AP2T lalu ulangi."); return; }
          var j = await res.json();
          var d = j && j.data;
          log("unitup " + unitLabel(units[i]) + " (klp " + parseKlps(filter.kdProsesKlp).join("+") + ", tarif " + filter.tarif + ", daya " + filter.daya + "): " + ((d && d.totalItems) || 0) + " baris");
        } catch (e) { log("Cek gagal: " + e.message); }
      }
    });

    /* --- unduh --- */
    startBtn.addEventListener("click", async function () {
      if (running) return;
      scanStorages();
      if (!bestToken()) { log("Belum ada token \u2013 login di AP2T / lakukan 1 pencarian (token diambil otomatis)."); return; }
      running = true; stopFlag = false; t0 = Date.now(); lastLog = [];
      startBtn.style.display = "none"; stopBtn.style.display = ""; resumeBtn.style.display = "none";
      var filter = readForm();
      var units = parseUnitups(filter.unitup, filter.unitup);
      if (!units.length) units = [""];
      var CONC = getConcurrency();
      var FMT = F.fmt.value === "csv" ? "csv" : "xlsx";
      var klps = parseKlps(filter.kdProsesKlp);
      log("Mulai: unitup [" + units.map(unitLabel).join(", ") + "] \u2022 klp " + klps.join("+") +
          " \u2022 thblrek " + filter.thblrek + " \u2022 tarif " + filter.tarif + " \u2022 daya " + filter.daya +
          " \u2022 posting " + filter.postingbilling + " \u2022 " + (FMT === "xlsx" ? "Excel template" : "CSV") + " \u2022 paralel \u00D7" + CONC);

      for (var i = 0; i < units.length && !stopFlag; i++) {
        var unitup = units[i];
        var f = Object.assign({}, filter, { unitup: unitup });
        var rs = null;
        while (true) {
          rs = await downloadAll({
            filter: f,
            concurrency: CONC,
            onLog: log,
            onProgress: function (gotPages, total, rowCount) {
              var frac = (i + gotPages / total) / units.length;
              var secs = (Date.now() - t0) / 1000;
              var eta = frac > 0.005 ? Math.round(secs / frac * (1 - frac)) : NaN;
              setBar(frac,
                "unitup " + unitLabel(unitup) + " [" + (i + 1) + "/" + units.length + "] \u2014 hal " + gotPages + "/" + total +
                " \u2022 " + rowCount + " baris" + (isFinite(eta) ? " \u2022 sisa \u00B1" + (eta >= 60 ? Math.round(eta / 60) + " mnt" : eta + " dtk") : ""));
            },
            shouldStop: function () { return stopFlag; },
            resumeState: rs,
          });
          if (rs.status === "DONE") {
            var rows = flattenRs(rs);
            if (rows.length) {
              var fname = "billing-" + (f.thblrek || "data") + "-unitup" + (unitup || "semua") + "-" + rows.length + "baris";
              if (FMT === "xlsx") {
                var mapped = rows.map(mapRow);
                if (rows.length > XLSX_MAX_ROWS) log("\u26A0 Baris melebihi batas Excel (1.048.575) \u2014 hanya " + XLSX_MAX_ROWS + " baris pertama disimpan.");
                var bytes = await buildXLSX(mapped, log);
                saveBlob(bytes, fname + ".xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
              } else {
                saveBlob(buildCSV(rows), fname + ".csv", "text/csv;charset=utf-8");
              }
              log("SELESAI unitup " + unitLabel(unitup) + ": " + rows.length + " baris \u2192 " + (FMT === "xlsx" ? "Excel" : "CSV") + " terunduh.");
            } else {
              log("unitup " + unitLabel(unitup) + ": 0 baris (filter kosong?) \u2014 file tidak dibuat.");
            }
            break;
          } else if (rs.status === "PAUSED_TOKEN") {
            log("Token kedaluwarsa. Login ulang / lakukan 1 pencarian di halaman AP2T (token baru tertangkap otomatis), lalu klik \u201CLanjutkan\u201D.");
            resumeBtn.style.display = "";
            await new Promise(function (resolve) { resumeResolve = resolve; });
            resumeResolve = null; resumeBtn.style.display = "none";
            scanStorages();
            continue;
          } else if (rs.status === "STOPPED") {
            log("Dihentikan. Terkumpul " + rs.rowCount + " baris (belum disimpan).");
            break;
          } else {
            log("GAGAL unitup " + unitLabel(unitup) + ": " + (rs.error && rs.error.message) + " \u2014 klik \u201CMulai unduh\u201D lagi untuk melanjutkan.");
            break;
          }
        }
      }
      setBar(1, units.length + " unitup selesai");
      running = false; stopFlag = false;
      startBtn.style.display = ""; stopBtn.style.display = "none"; resumeBtn.style.display = "none";
    });

    stopBtn.addEventListener("click", function () {
      stopFlag = true;
      if (resumeResolve) { var r = resumeResolve; resumeResolve = null; r(); }
    });
    resumeBtn.addEventListener("click", function () {
      if (resumeResolve) { var r = resumeResolve; resumeResolve = null; r(); }
      resumeBtn.style.display = "none";
    });

    syncUI();
  }

  function saveBlob(data, filename, mime) {
    var blob = new Blob([data], { type: mime });
    var a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    setTimeout(function () { a.remove(); URL.revokeObjectURL(a.href); }, 8000);
  }

  function shiftMonth(yyyymm, delta) {
    var v = String(yyyymm || "").replace(/\D/g, "") || nextMonthStr();
    var y = +v.slice(0, 4), m = +v.slice(4, 6) - 1 + delta;
    y += Math.floor(m / 12); m = ((m % 12) + 12) % 12;
    return String(y * 100 + m + 1).padStart(6, "0");
  }
  function nextMonthStr() {
    var d = new Date();
    return shiftMonth(d.getFullYear() * 100 + (d.getMonth() + 1), 1);
  }

  /* ================= v1.7: BRIDGE APLIKASI EVALUASI BILLING =================
     Bila halaman AP2T dibuka dari aplikasi Evaluasi Billing (menu
     "Login New AP2T"), tab ini menjadi JEMBATAN: aplikasi kirim
     perintah EB-REQ (count/page) via postMessage -> skrip memanggil
     API AP2T (same-origin, token otomatis) -> hasil dibalas EB-RES.
     Origin aplikasi di-whitelist; username/password TIDAK pernah
     melewati aplikasi. */
  var EB_ORIGINS = ["https://evaluasibilling.vercel.app", "http://localhost:3000"];

  function ebAllowed(o) { return EB_ORIGINS.indexOf(String(o)) !== -1; }

  function ebHello() {
    try {
      if (!window.opener) return;
      var expTxt = null;
      var tok = bestToken() || "";
      if (/^eyJ/.test(tok)) {
        try {
          var pad = tok.split(".")[1].replace(/-/g, "+").replace(/_/g, "/");
          while (pad.length % 4) pad += "=";
          var p = JSON.parse(atob(pad));
          if (p && p.exp) expTxt = new Date(p.exp * 1000).toLocaleString("id-ID");
        } catch (e) {}
      }
      window.opener.postMessage({
        type: "EB-HELLO", versi: "1.8", adaToken: !!bestToken(),
        tokenExp: expTxt, url: location.origin + location.pathname,
      }, "*");
    } catch (e) {}
  }

  async function ebHandle(ev) {
    if (!ebAllowed(ev.origin)) return;
    var d = ev.data;
    if (!d || d.type !== "EB-REQ" || !d.id) return;
    var reply = { type: "EB-RES", id: d.id, ok: false };
    try {
      scanStorages();
      if (!bestToken()) {
        reply.error = "TOKEN_KOSONG";
        reply.pesan = "Belum login di tab AP2T (atau token belum tertangkap — lakukan 1 pencarian apa pun).";
      } else if (d.cmd === "count" || d.cmd === "page") {
        var page = d.cmd === "count" ? 0 : (d.page || 0);
        var size = d.cmd === "count" ? 1 : (d.size || 1000);
        var res = await fetch(location.origin + API_PATH, {
          method: "POST",
          headers: {
            accept: "application/json",
            "content-type": "application/json",
            authorization: "Bearer " + bestToken(),
          },
          credentials: "include",
          body: JSON.stringify(buildBody(d.filter, page, size)),
        });
        if (res.status === 401 || res.status === 403) {
          reply.error = "TOKEN_EXPIRED";
          reply.pesan = "Token AP2T kedaluwarsa — login ulang di tab AP2T, lalu jalankan lagi di aplikasi.";
        } else if (!res.ok) {
          reply.error = "HTTP " + res.status;
          reply.pesan = "Server AP2T menjawab HTTP " + res.status + ".";
        } else {
          var j = await res.json();
          var dd = j && j.data;
          reply.ok = true;
          reply.totalItems = (dd && dd.totalItems) || 0;
          if (d.cmd === "page") reply.rows = (dd && Array.isArray(dd.data)) ? dd.data : [];
        }
      } else {
        reply.error = "PERINTAH_TAK_DIKENAL";
      }
    } catch (e) {
      reply.error = "GAGAL";
      reply.pesan = String((e && e.message) || e).slice(0, 200);
    }
    try { window.opener.postMessage(reply, ev.origin); } catch (e) {}
  }

  if (typeof window !== "undefined" && typeof location !== "undefined" &&
      /(^|\.)pln\.co\.id$/i.test(location.hostname || "") &&
      (window.opener || /eb-bridge/i.test(String(location.hash || "")))) {
    window.addEventListener("message", ebHandle);
    onTokenCbs.push(function () { try { ebHello(); } catch (e) {} });
    setInterval(ebHello, 3000);
    window.addEventListener("beforeunload", function () {
      try { window.opener.postMessage({ type: "EB-BYE" }, "*"); } catch (e) {}
    });
  }

  /* ================= init ================= */
  if (typeof location !== "undefined" && /(^|\.)pln\.co\.id$/i.test(location.hostname || "")) {
    if (typeof localStorage !== "undefined") loadState();
    scanStorages();
    var scanTimer = setInterval(function () {
      var found = scanStorages();
      if (found || bestToken()) clearInterval(scanTimer);
    }, 4000);
    if (typeof document !== "undefined") {
      function safeBuildUI() {
        try {
          buildUI();
        } catch (e) {
          console.error("[AP2T Bulk Download] Gagal membangun panel:", e);
        }
      }
      if (document.readyState === "loading") {
        document.addEventListener("DOMContentLoaded", safeBuildUI);
      } else {
        safeBuildUI();
      }
    }
  }

  /* API internal (untuk pengujian) */
  if (typeof window !== "undefined") {
    window.__AP2T_DL__ = {
      version: "1.8",
      downloadAll: downloadAll,
      flattenRs: flattenRs,
      buildCSV: buildCSV,
      buildBody: buildBody,
      parseKlps: parseKlps,
      parseUnitups: parseUnitups,
      normalizeUnitToken: normalizeUnitToken,
      unitLabel: unitLabel,
      mapRow: mapRow,
      buildXLSX: buildXLSX,
      captureToken: captureToken,
      captureFilter: captureFilter,
      scanStorages: scanStorages,
      TEMPLATE_COLS: TEMPLATE_COLS,
      OPT_KLPS: OPT_KLPS,
      state: state,
    };
  }
})();
