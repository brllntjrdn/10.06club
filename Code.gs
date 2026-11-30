/**
 * 10.06 CLUB — Google Sheets order backend
 *
 * Setup:
 * 1. Buat Google Spreadsheet kosong.
 * 2. Extensions > Apps Script.
 * 3. Tempel seluruh kode ini ke Code.gs.
 * 4. Jalankan setupSheets() sekali dan izinkan akses.
 * 5. Untuk memperbarui tampilan admin, jalankan setupAdminDashboard().
 * 6. Jika sheet Orders sudah berisi data lama, jalankan migrateHeaders().
 * 7. Deploy > New deployment > Web app.
 *    Execute as: Me
 *    Who has access: Anyone (atau pilihan akses yang sesuai kebutuhan).
 * 8. Salin URL /exec ke GAS_URL di server.js.
 *
 * Catatan: Endpoint ini hanya mengembalikan data tracking yang aman untuk pelanggan.
 * Nomor WhatsApp dan alamat lengkap tidak pernah dikirim melalui endpoint tracking.
 */

const ORDERS_SHEET = "Orders";
const DASHBOARD_SHEET = "Dashboard";
const ORDER_STATUSES = [
  "Menunggu status",
  "1 - Antrean Desain",
  "2 - Proses Sablon",
  "3 - QC & Finishing",
  "4 - Dikirim",
  "5 - Selesai",
];
const HEADERS = [
  "created_at",
  "kode_order",
  "nama",
  "whatsapp",
  "kota",
  "alamat",
  "produk",
  "desain",
  "ukuran",
  "warna",
  "jumlah",
  "harga_satuan",
  "total_harga",
  "status_index",
  "status",
  "order_masuk_at",
  "desain_at",
  "sablon_at",
  "qc_at",
  "dikirim_at",
  "diterima_at",
  "estimasi_selesai",
  "ekspedisi",
  "nomor_resi",
  "estimasi_tiba",
  "foto_desain_url",
  "foto_sablon_url",
  "foto_qc_url",
  "catatan_seller",
  "maps_url",
  "metode_pembayaran",
];

function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss)
    throw new Error(
      "Buka Apps Script dari Google Spreadsheet terlebih dahulu.",
    );
  PropertiesService.getScriptProperties().setProperty(
    "SPREADSHEET_ID",
    ss.getId(),
  );

  let sh = ss.getSheetByName(ORDERS_SHEET);
  if (!sh) sh = ss.insertSheet(ORDERS_SHEET);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
  }
  migrateHeaders();
  formatOrdersSheet_(sh);
  setupAdminDashboard_(ss);
  return "Sheet Orders dan Dashboard admin siap digunakan.";
}

function getSheet_() {
  const id =
    PropertiesService.getScriptProperties().getProperty("SPREADSHEET_ID");
  if (!id)
    throw new Error("SPREADSHEET_ID belum disetel. Jalankan setupSheets().");
  const ss = SpreadsheetApp.openById(id);
  let sh = ss.getSheetByName(ORDERS_SHEET);
  if (!sh) {
    sh = ss.insertSheet(ORDERS_SHEET);
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
    sh.setFrozenRows(1);
  }
  return sh;
}

function migrateHeaders() {
  const sh = getSheet_();
  const lastColumn = sh.getLastColumn();
  const existing = lastColumn
    ? sh.getRange(1, 1, 1, lastColumn).getValues()[0].map(String)
    : [];
  if (!existing.length) {
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADERS.length)
      .setFontWeight("bold")
      .setBackground("#17365D")
      .setFontColor("#FFFFFF");
    sh.autoResizeColumns(1, HEADERS.length);
    return "Header Orders berhasil dibuat.";
  }

  const missing = HEADERS.filter((header) => !existing.includes(header));
  if (missing.length) {
    const startColumn = lastColumn + 1;
    sh.getRange(1, startColumn, 1, missing.length).setValues([missing]);
    sh.getRange(1, startColumn, 1, missing.length)
      .setFontWeight("bold")
      .setBackground("#17365D")
      .setFontColor("#FFFFFF");
    sh.autoResizeColumns(startColumn, missing.length);
  }
  sh.setFrozenRows(1);
  return missing.length
    ? "Header baru ditambahkan: " + missing.join(", ")
    : "Header Orders sudah lengkap.";
}

function setupAdminDashboard() {
  const sh = getSheet_();
  migrateHeaders();
  formatOrdersSheet_(sh);
  setupAdminDashboard_(sh.getParent());
  return "Dashboard admin berhasil diperbarui.";
}

function formatOrdersSheet_(sh) {
  const maxRows = sh.getMaxRows();
  sh.setFrozenRows(1);
  sh.setFrozenColumns(2);
  sh.setRowHeight(1, 42);

  const header = sh.getRange(1, 1, 1, HEADERS.length);
  header
    .setFontWeight("bold")
    .setFontColor("#FFFFFF")
    .setBackground("#17365D")
    .setHorizontalAlignment("center")
    .setVerticalAlignment("middle")
    .setWrap(true);

  const bandings = sh.getBandings();
  if (!bandings.length) {
    sh.getRange(1, 1, maxRows, HEADERS.length).applyRowBanding();
    header
      .setFontWeight("bold")
      .setFontColor("#FFFFFF")
      .setBackground("#17365D");
  }

  const currentFilter = sh.getFilter();
  if (currentFilter) {
    const filterRange = currentFilter.getRange();
    if (
      filterRange.getNumColumns() !== HEADERS.length ||
      filterRange.getNumRows() !== maxRows
    ) {
      currentFilter.remove();
      sh.getRange(1, 1, maxRows, HEADERS.length).createFilter();
    }
  } else {
    sh.getRange(1, 1, maxRows, HEADERS.length).createFilter();
  }

  const widths = {
    created_at: 165,
    kode_order: 190,
    nama: 160,
    whatsapp: 130,
    kota: 130,
    alamat: 250,
    produk: 190,
    desain: 140,
    ukuran: 80,
    warna: 100,
    jumlah: 75,
    harga_satuan: 130,
    total_harga: 140,
    status_index: 105,
    status: 180,
    order_masuk_at: 165,
    desain_at: 165,
    sablon_at: 165,
    qc_at: 165,
    dikirim_at: 165,
    diterima_at: 165,
    estimasi_selesai: 150,
    ekspedisi: 130,
    nomor_resi: 170,
    estimasi_tiba: 140,
    foto_desain_url: 220,
    foto_sablon_url: 220,
    foto_qc_url: 220,
    catatan_seller: 250,
    maps_url: 250,
    metode_pembayaran: 180,
  };
  HEADERS.forEach((name, index) =>
    sh.setColumnWidth(index + 1, widths[name] || 140),
  );

  if (maxRows > 1) {
    const body = sh.getRange(2, 1, maxRows - 1, HEADERS.length);
    body.setVerticalAlignment("top").setWrap(false);
    ["alamat", "catatan_seller"].forEach((name) => {
      const column = HEADERS.indexOf(name) + 1;
      sh.getRange(2, column, maxRows - 1, 1).setWrap(true);
    });
    ["created_at", "order_masuk_at", "desain_at", "sablon_at", "qc_at", "dikirim_at", "diterima_at", "estimasi_selesai", "estimasi_tiba"].forEach((name) => {
      const column = HEADERS.indexOf(name) + 1;
      sh.getRange(2, column, maxRows - 1, 1).setNumberFormat(
        "dd mmm yyyy hh:mm",
      );
    });
    ["harga_satuan", "total_harga"].forEach((name) => {
      const column = HEADERS.indexOf(name) + 1;
      sh.getRange(2, column, maxRows - 1, 1).setNumberFormat('"Rp" #,##0');
    });
  }
}

function setupAdminDashboard_(ss) {
  let sh = ss.getSheetByName(DASHBOARD_SHEET);
  if (!sh) sh = ss.insertSheet(DASHBOARD_SHEET);

  sh.getCharts().forEach((chart) => sh.removeChart(chart));
  sh.getBandings().forEach((banding) => banding.remove());
  sh.getRange("A1:J30").breakApart();
  sh.getRange("A1:J30").clear();
  sh.setHiddenGridlines(true);
  sh.setFrozenRows(2);
  sh.setColumnWidths(1, 10, 125);
  sh.setColumnWidth(1, 175);
  sh.setColumnWidth(2, 90);
  sh.setColumnWidth(3, 150);
  sh.setColumnWidth(4, 180);
  sh.setColumnWidth(5, 145);
  sh.setColumnWidth(6, 185);
  sh.setColumnWidth(10, 180);
  sh.setRowHeight(1, 42);
  sh.setRowHeight(2, 30);

  sh.getRange("A1:J1").merge();
  sh.getRange("A1")
    .setValue("10.06 CLUB  |  DASHBOARD ADMIN")
    .setFontSize(18)
    .setFontWeight("bold")
    .setFontColor("#FFFFFF")
    .setBackground("#17365D")
    .setVerticalAlignment("middle");
  sh.getRange("A2:J2").merge();
  sh.getRange("A2")
    .setValue("Ringkasan diperbarui otomatis dari tab Orders.")
    .setFontColor("#5C5C58")
    .setFontStyle("italic");

  const cards = [
    { columns: "A:B", label: "TOTAL PESANAN", formula: "=COUNTA(Orders!B2:B)" },
    {
      columns: "C:D",
      label: "MENUNGGU",
      formula: '=COUNTIFS(Orders!B2:B,"<>",Orders!N2:N,0)',
    },
    {
      columns: "E:F",
      label: "DALAM PROSES",
      formula: '=COUNTIFS(Orders!B2:B,"<>",Orders!N2:N,">=1",Orders!N2:N,"<=4")',
    },
    {
      columns: "G:H",
      label: "SELESAI",
      formula: '=COUNTIFS(Orders!B2:B,"<>",Orders!N2:N,5)',
    },
    {
      columns: "I:J",
      label: "TOTAL NILAI PESANAN",
      formula: "=SUM(Orders!M2:M)",
      currency: true,
    },
  ];
  cards.forEach((card) => {
    const [first, last] = card.columns.split(":");
    const labelRange = sh.getRange(`${first}4:${last}4`).merge();
    const valueRange = sh.getRange(`${first}5:${last}6`).merge();
    labelRange
      .setValue(card.label)
      .setFontWeight("bold")
      .setFontColor("#FFFFFF")
      .setBackground("#325B83")
      .setHorizontalAlignment("center")
      .setVerticalAlignment("middle");
    valueRange
      .setFormula(card.formula)
      .setFontSize(22)
      .setFontWeight("bold")
      .setBackground("#EAF0F6")
      .setHorizontalAlignment("center")
      .setVerticalAlignment("middle");
    if (card.currency) valueRange.setNumberFormat('"Rp" #,##0');
  });
  sh.setRowHeights(4, 3, 30);

  sh.getRange("A8:B8").merge();
  sh.getRange("A8")
    .setValue("PESANAN PER STATUS")
    .setFontWeight("bold")
    .setFontColor("#FFFFFF")
    .setBackground("#17365D");
  sh.getRange("A9:B9")
    .setValues([["Status", "Jumlah"]])
    .setFontWeight("bold")
    .setBackground("#DCE6F1");
  const statusRows = ORDER_STATUSES.map((status, index) => [
    status,
    `=COUNTIFS(Orders!B2:B,"<>",Orders!N2:N,${index})`,
  ]);
  sh.getRange(10, 1, statusRows.length, 2).setValues(statusRows);
  sh.getRange("A9:B15").applyRowBanding();
  sh.getRange("A9:B9")
    .setFontWeight("bold")
    .setBackground("#DCE6F1");

  sh.getRange("D8:J8").merge();
  sh.getRange("D8")
    .setValue("10 PESANAN TERBARU")
    .setFontWeight("bold")
    .setFontColor("#FFFFFF")
    .setBackground("#17365D");
  sh.getRange("D9:J9")
    .setValues([
      ["Waktu", "Kode Order", "Nama", "Produk", "Total", "Status", "Pembayaran"],
    ])
    .setFontWeight("bold")
    .setBackground("#DCE6F1")
    .setWrap(true);
  sh.getRange("D10").setFormula(
    '=IFERROR(QUERY(Orders!A2:AE,"select Col1,Col2,Col3,Col7,Col13,Col15,Col31 where Col2 is not null order by Col1 desc limit 10",0),"Belum ada pesanan")',
  );
  sh.getRange("D10:D19").setNumberFormat("dd mmm yyyy hh:mm");
  sh.getRange("H10:H19").setNumberFormat('"Rp" #,##0');
  sh.getRange("D9:J19").setWrap(true).setVerticalAlignment("top");

  const chart = sh
    .newChart()
    .setChartType(Charts.ChartType.BAR)
    .addRange(sh.getRange("A9:B15"))
    .setNumHeaders(1)
    .setPosition(22, 1, 0, 0)
    .setOption("title", "Pesanan per status")
    .setOption("legend", { position: "none" })
    .build();
  sh.insertChart(chart);
  ss.setActiveSheet(sh);
  ss.moveActiveSheet(1);
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(
    ContentService.MimeType.JSON,
  );
}

function doGet(e) {
  try {
    const kode = String((e && e.parameter && e.parameter.kode) || "")
      .trim()
      .toUpperCase();
    if (!kode) return json_({ ok: false, err: "Kode order wajib diisi." });
    const sh = getSheet_();
    const values = sh.getDataRange().getValues();
    if (values.length < 2) return json_({ ok: true, o: null });

    const headers = values[0].map(String);
    const idx = Object.fromEntries(headers.map((h, i) => [h, i]));
    const row = values
      .slice(1)
      .find((r) => String(r[idx.kode_order]).toUpperCase() === kode);
    if (!row) return json_({ ok: true, o: null });

    const dateValue = (v) => (v instanceof Date ? v : v ? new Date(v) : null);
    const iso = (v) => {
      const d = dateValue(v);
      return d && !isNaN(d.getTime())
        ? Utilities.formatDate(
            d,
            Session.getScriptTimeZone(),
            "yyyy-MM-dd'T'HH:mm",
          )
        : null;
    };
    const dateOnly = (v) => {
      const d = dateValue(v);
      return d && !isNaN(d.getTime())
        ? Utilities.formatDate(d, Session.getScriptTimeZone(), "yyyy-MM-dd")
        : null;
    };
    const val = (key) => row[idx[key]];
    const statusIndex = Math.max(
      0,
      Math.min(5, Number(val("status_index")) || 0),
    );
    const timeline = [
      iso(val("order_masuk_at")) || iso(val("created_at")),
      iso(val("desain_at")),
      iso(val("sablon_at")),
      iso(val("qc_at")),
      iso(val("dikirim_at")),
      iso(val("diterima_at")),
    ];
    const fullName = String(val("nama") || "");
    const city = String(val("kota") || "");
    const parts = fullName.trim().split(/\s+/).filter(Boolean);
    const masked = parts.length
      ? parts[0].charAt(0) +
        "***" +
        parts[0].slice(-1) +
        (parts.length > 1 ? " " + parts[parts.length - 1].charAt(0) + "." : "")
      : "Pelanggan";
    const qty = Number(val("jumlah")) || 1;
    const product = String(val("produk") || "Produk");
    const unitPrice = Number(val("harga_satuan")) || 0;
    const total = Number(val("total_harga")) || 0;
    const size = String(val("ukuran") || "-");
    const color = String(val("warna") || "-");
    const item = qty + "x " + product + " (" + size + ", " + color + ")";
    const courier = String(val("ekspedisi") || "").trim();
    const tracking = String(val("nomor_resi") || "").trim();
    const ship =
      courier || tracking
        ? [courier, tracking].filter(Boolean).join(" · ")
        : "";
    const photoFlags = [
      "foto_desain_url",
      "foto_sablon_url",
      "foto_qc_url",
    ].map((k) => Boolean(String(val(k) || "").trim()));

    return json_({
      ok: true,
      o: {
        nm: masked + (city ? " (" + city + ")" : ""),
        item: item,
        product: product,
        qty: qty,
        unitPrice: unitPrice,
        total: total,
        E: statusIndex,
        t: timeline,
        p: photoFlags,
        est: dateOnly(val("estimasi_selesai")),
        ship: ship,
        arr: dateOnly(val("estimasi_tiba")),
      },
    });
  } catch (err) {
    return json_({ ok: false, err: String(err.message || err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const data = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    if (data.action === "lookup") {
      const query = String(data.query || "").trim();
      if (!query)
        return json_({
          ok: false,
          err: "Nama, nomor HP, atau kode order wajib diisi.",
        });

      const values = getSheet_().getDataRange().getValues();
      if (values.length < 2) return json_({ ok: true, kodes: [] });
      const headers = values[0].map(String);
      const idx = Object.fromEntries(headers.map((h, i) => [h, i]));
      const codeQuery = query.toUpperCase();
      const isCode = /^PO-/i.test(query);
      const nameQuery = normalizeName_(query);
      const phoneQuery = normalizePhone_(query);
      const isPhone =
        /^[\d+\s().-]+$/.test(query) &&
        phoneQuery.length > 0 &&
        phoneQuery.length <= 15;
      const kodes = values
        .slice(1)
        .filter((row) => {
          if (isCode)
            return (
              String(row[idx.kode_order] || "")
                .trim()
                .toUpperCase() === codeQuery
            );
          return (
            normalizeName_(row[idx.nama]) === nameQuery ||
            (isPhone && normalizePhone_(row[idx.whatsapp]) === phoneQuery)
          );
        })
        .map((row) => String(row[idx.kode_order] || "").trim())
        .filter(Boolean);
      return json_({ ok: true, kodes: kodes });
    }

    const required = [
      "nama",
      "wa",
      "kota",
      "alamat",
      "produk",
      "ukuran",
      "jumlah",
    ];
    const missing = required.filter(
      (k) => !String(data[k] == null ? "" : data[k]).trim(),
    );
    if (missing.length)
      return json_({
        ok: false,
        err: "Data wajib belum lengkap: " + missing.join(", "),
      });
    const qty = Number(data.jumlah);
    if (!Number.isInteger(qty) || qty < 1 || qty > 100)
      return json_({ ok: false, err: "Jumlah pesanan harus 1–100." });
    const paymentMethod = String(
      data.metode_pembayaran || "Transfer Bank BCA",
    ).trim();
    if (!["Transfer Bank BCA", "QRIS Demo"].includes(paymentMethod))
      return json_({ ok: false, err: "Metode pembayaran tidak valid." });

    const prices = {
      "T-Shirt Vol II": 110000,
      "Tshirt 10.06 Ladsclub": 125000,
      "X.06CLUB": 0,
    };
    const product = String(data.produk).trim();
    const unitPrice = Object.prototype.hasOwnProperty.call(prices, product)
      ? prices[product]
      : 0;
    const total = unitPrice * qty;
    const sh = getSheet_();
    const columnCount = sh.getLastColumn();
    const currentHeaders = columnCount
      ? sh.getRange(1, 1, 1, columnCount).getValues()[0].map(String)
      : [];
    if (HEADERS.some((header) => !currentHeaders.includes(header)))
      migrateHeaders();
    const now = new Date();
    const timezone = Session.getScriptTimeZone();
    const datePart = Utilities.formatDate(now, timezone, "yyyyMMdd");
    const lastRow = sh.getLastRow();
    const todayCount =
      lastRow > 1
        ? sh
            .getRange(2, 1, lastRow - 1, 2)
            .getValues()
            .filter(
              (r) =>
                r[0] instanceof Date &&
                Utilities.formatDate(r[0], timezone, "yyyyMMdd") === datePart,
            ).length
        : 0;
    const kode =
      "PO-" + datePart + "-" + String(todayCount + 1).padStart(3, "0");
    const est = new Date(now.getTime() + 4 * 24 * 60 * 60 * 1000);
    const status = "Menunggu status";
    const sellerNote = sanitizeSellerNote_(data.catatan);
    const mapsUrl = isValidMapsUrl_(data.maps_url)
      ? String(data.maps_url).trim()
      : "";

    const rowData = {
      created_at: now,
      kode_order: kode,
      nama: String(data.nama).trim(),
      whatsapp: String(data.wa).trim(),
      kota: String(data.kota).trim(),
      alamat: String(data.alamat).trim(),
      produk: product,
      desain: String(data.desain || "").trim(),
      ukuran: String(data.ukuran).trim(),
      warna: String(data.warna || "").trim(),
      jumlah: qty,
      harga_satuan: unitPrice,
      total_harga: total,
      status_index: 0,
      status: status,
      order_masuk_at: now,
      desain_at: "",
      sablon_at: "",
      qc_at: "",
      dikirim_at: "",
      diterima_at: "",
      estimasi_selesai: est,
      ekspedisi: "",
      nomor_resi: "",
      estimasi_tiba: "",
      foto_desain_url: "",
      foto_sablon_url: "",
      foto_qc_url: "",
      catatan_seller: sellerNote,
      maps_url: mapsUrl,
      metode_pembayaran: paymentMethod,
    };
    const headers = sh
      .getRange(1, 1, 1, sh.getLastColumn())
      .getValues()[0]
      .map(String);
    const row = headers.map((header) =>
      Object.prototype.hasOwnProperty.call(rowData, header)
        ? rowData[header]
        : "",
    );
    sh.appendRow(row);
    return json_({ ok: true, kode: kode });
  } catch (err) {
    return json_({ ok: false, err: String(err.message || err) });
  } finally {
    try {
      lock.releaseLock();
    } catch (_) {}
  }
}

function normalizeName_(value) {
  return String(value || "")
    .trim()
    .toLowerCase()
    .replace(/\s+/g, " ");
}

function normalizePhone_(value) {
  let digits = String(value || "").replace(/\D/g, "");
  if (digits.startsWith("62")) digits = "0" + digits.slice(2);
  else if (digits.startsWith("8")) digits = "0" + digits;
  return digits;
}

function sanitizeSellerNote_(value) {
  let note = String(value || "")
    .replace(/[\u0000-\u001F\u007F-\u009F]/g, "")
    .trim()
    .slice(0, 300);
  if (/^[=+\-@]/.test(note)) note = "'" + note;
  return note.slice(0, 300);
}

function isValidMapsUrl_(value) {
  const input = String(value || "").trim();
  if (!input) return false;
  const match = input.match(
    /^https:\/\/([^/?#]+)(\/[^?#]*)?(?:[?#][\s\S]*)?$/i,
  );
  if (!match || match[1].includes("@")) return false;
  const authority = match[1].split(":");
  if (authority.length > 2 || (authority[1] && authority[1] !== "443"))
    return false;
  const host = authority[0].toLowerCase();
  const path = match[2] || "/";
  const googleHost = host === "google.com" || host === "www.google.com";
  if (host === "maps.app.goo.gl") return true;
  return (googleHost || host === "goo.gl") && /^\/maps(?:\/|$)/i.test(path);
}
