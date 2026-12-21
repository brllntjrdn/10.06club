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
 * 8. Salin URL /exec ke API di index.html (atau GAS_URL di server.js).
 *
 * Endpoint tracking publik hanya mengembalikan data tersamarkan. Daftar admin
 * memerlukan token sesi yang diterbitkan sesudah kredensial divalidasi di sini.
 */

const ORDERS_SHEET = "Orders";
const CATALOG_SHEET = "Catalog";
const DASHBOARD_SHEET = "Dashboard";
const ADMIN_USERNAME = "10.06club";
const ADMIN_PASSWORD = "12345678";
const ADMIN_SESSION_TTL_MS = 6 * 60 * 60 * 1000;
const CATALOG_HEADERS = [
  "id",
  "design",
  "n",
  "c",
  "price",
  "tag",
  "po",
  "sz",
  "img",
  "spec",
  "ex",
  "bk",
  "detail",
  "updated_at",
];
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
  "status_pembayaran",
  "catatan_admin",
  "updated_at",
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
  getCatalogSheet_();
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
  getCatalogSheet_();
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

function getCatalogSheet_() {
  const ss = SpreadsheetApp.openById(
    PropertiesService.getScriptProperties().getProperty("SPREADSHEET_ID"),
  );
  let sh = ss.getSheetByName(CATALOG_SHEET);
  if (!sh) sh = ss.insertSheet(CATALOG_SHEET);
  const current =
    sh.getLastColumn() > 0
      ? sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String)
      : [];
  const missing = CATALOG_HEADERS.filter((header) => !current.includes(header));
  if (!current.length) {
    sh.getRange(1, 1, 1, CATALOG_HEADERS.length).setValues([CATALOG_HEADERS]);
    sh.setFrozenRows(1);
  } else if (missing.length) {
    sh.getRange(1, sh.getLastColumn() + 1, 1, missing.length).setValues([missing]);
  }
  return sh;
}

function getCatalog_() {
  const sh = getCatalogSheet_();
  if (sh.getLastRow() < 2) return [];
  const values = sh.getDataRange().getValues();
  const headers = values[0].map(String);
  const idx = Object.fromEntries(headers.map((header, i) => [header, i]));
  return values.slice(1).filter((row) => row[idx.id]).map((row) => {
    let detail = {};
    try {
      detail = JSON.parse(String(row[idx.detail] || "{}"));
    } catch (err) {
      console.warn("Detail katalog tidak valid untuk " + row[idx.id], err);
    }
    let sizes = [];
    try {
      sizes = JSON.parse(String(row[idx.sz] || "[]"));
    } catch (err) {
      sizes = String(row[idx.sz] || "")
        .split(/[|,]/)
        .map((size) => size.trim())
        .filter(Boolean);
    }
    return {
      id: String(row[idx.id]),
      design: String(row[idx.design] || ""),
      n: String(row[idx.n] || ""),
      c: String(row[idx.c] || ""),
      price:
        row[idx.price] === "" || row[idx.price] == null
          ? null
          : Number(row[idx.price]),
      tag: String(row[idx.tag] || ""),
      po: Number(row[idx.po]) ? 1 : 0,
      sz: sizes,
      img: String(row[idx.img] || ""),
      spec: String(row[idx.spec] || ""),
      ex: String(row[idx.ex] || ""),
      bk: String(row[idx.bk] || ""),
      detail: detail,
    };
  });
}

function catalogManaged_() {
  return (
    PropertiesService.getScriptProperties().getProperty("CATALOG_MANAGED") ===
      "true" || getCatalogSheet_().getLastRow() > 1
  );
}

function seedCatalog_(items) {
  if (catalogManaged_() || !Array.isArray(items)) return;
  items.forEach((product) => upsertCatalog_({ product: product }));
  PropertiesService.getScriptProperties().setProperty(
    "CATALOG_MANAGED",
    "true",
  );
}

function adminSecret_() {
  const properties = PropertiesService.getScriptProperties();
  let secret = properties.getProperty("ADMIN_SESSION_SECRET");
  if (!secret) {
    secret = Utilities.getUuid() + Utilities.getUuid();
    properties.setProperty("ADMIN_SESSION_SECRET", secret);
  }
  return secret;
}

function adminToken_(issuedAt) {
  const value = String(issuedAt);
  const signature = Utilities.base64EncodeWebSafe(
    Utilities.computeHmacSha256Signature(value, adminSecret_()),
  );
  return value + "." + signature;
}

function validAdminToken_(token) {
  const parts = String(token || "").split(".");
  if (parts.length !== 2) return false;
  const issuedAt = Number(parts[0]);
  const now = Date.now();
  if (
    !Number.isFinite(issuedAt) ||
    issuedAt > now + 60 * 1000 ||
    now - issuedAt > ADMIN_SESSION_TTL_MS
  )
    return false;
  return parts[1] === adminToken_(issuedAt).split(".")[1];
}

function adminLogin_(data) {
  if (
    String(data.username || "") !== ADMIN_USERNAME ||
    String(data.password || "") !== ADMIN_PASSWORD
  )
    return json_({ ok: false, err: "Username atau password admin salah." });
  return json_({
    ok: true,
    token: adminToken_(Date.now()),
    expiresIn: ADMIN_SESSION_TTL_MS,
  });
}

function requireAdmin_(token) {
  if (!validAdminToken_(token))
    throw new Error("Sesi admin tidak valid atau kedaluwarsa. Silakan login kembali.");
}

function dateTimeText_(value) {
  const date = value instanceof Date ? value : value ? new Date(value) : null;
  return date && !isNaN(date.getTime())
    ? Utilities.formatDate(
        date,
        Session.getScriptTimeZone(),
        "yyyy-MM-dd'T'HH:mm",
      )
    : null;
}

function dateOnlyText_(value) {
  const date = value instanceof Date ? value : value ? new Date(value) : null;
  return date && !isNaN(date.getTime())
    ? Utilities.formatDate(date, Session.getScriptTimeZone(), "yyyy-MM-dd")
    : null;
}

function adminOrders_() {
  const sh = getSheet_();
  migrateHeaders();
  const values = sh.getDataRange().getValues();
  if (values.length < 2) return [];
  const headers = values[0].map(String);
  const idx = Object.fromEntries(headers.map((header, i) => [header, i]));
  return values
    .slice(1)
    .filter((row) => row[idx.kode_order])
    .map((row) => {
      const read = (key) => (idx[key] == null ? "" : row[idx[key]]);
      const qty = Number(read("jumlah")) || 1;
      const product = String(read("produk") || "Produk");
      const size = String(read("ukuran") || "-");
      const color = String(read("warna") || "-");
      const courier = String(read("ekspedisi") || "").trim();
      const tracking = String(read("nomor_resi") || "").trim();
      return {
        code: String(read("kode_order")),
        name: String(read("nama") || ""),
        whatsapp: String(read("whatsapp") || ""),
        city: String(read("kota") || ""),
        product: product,
        item: qty + "x " + product + " (" + size + ", " + color + ")",
        qty: qty,
        unitPrice: Number(read("harga_satuan")) || 0,
        total: Number(read("total_harga")) || 0,
        E: Math.max(0, Math.min(5, Number(read("status_index")) || 0)),
        t: [
          dateTimeText_(read("order_masuk_at")) || dateTimeText_(read("created_at")),
          dateTimeText_(read("desain_at")),
          dateTimeText_(read("sablon_at")),
          dateTimeText_(read("qc_at")),
          dateTimeText_(read("dikirim_at")),
          dateTimeText_(read("diterima_at")),
        ],
        p: [
          Boolean(String(read("foto_desain_url") || "").trim()),
          Boolean(String(read("foto_sablon_url") || "").trim()),
          Boolean(String(read("foto_qc_url") || "").trim()),
        ],
        est: dateOnlyText_(read("estimasi_selesai")),
        ship: [courier, tracking].filter(Boolean).join(" · "),
        courier: courier,
        tracking: tracking,
        arr: dateOnlyText_(read("estimasi_tiba")),
        paymentStatus: String(read("status_pembayaran") || "Menunggu Pembayaran"),
        note: String(read("catatan_admin") || ""),
        updatedAt: dateTimeText_(read("updated_at")),
      };
    })
    .reverse();
}

function sheetText_(value, maxLength) {
  let text = String(value == null ? "" : value)
    .replace(/[\u0000-\u001F\u007F-\u009F]/g, "")
    .trim()
    .slice(0, maxLength || 1000);
  if (/^[=+\-@]/.test(text)) text = "'" + text;
  return text;
}

function parseSheetDate_(value) {
  const text = String(value || "").trim();
  if (!text) return "";
  if (!/^\d{4}-\d{2}-\d{2}$/.test(text))
    throw new Error("Tanggal harus menggunakan format YYYY-MM-DD.");
  const date = new Date(text + "T12:00:00");
  if (isNaN(date.getTime())) throw new Error("Tanggal tidak valid.");
  return date;
}

function updateOrder_(data) {
  const code = String(data.kode || data.code || "").trim().toUpperCase();
  const stage = Number(data.E);
  if (!/^PO-[A-Z0-9-]+$/.test(code))
    throw new Error("Kode pesanan tidak valid.");
  if (!Number.isInteger(stage) || stage < 0 || stage > 5)
    throw new Error("Tahap pesanan harus berupa angka 0–5.");
  const sh = getSheet_();
  migrateHeaders();
  const values = sh.getDataRange().getValues();
  const headers = values[0].map(String);
  const idx = Object.fromEntries(headers.map((header, i) => [header, i]));
  const rowIndex = values.findIndex(
    (row, index) =>
      index > 0 && String(row[idx.kode_order] || "").trim().toUpperCase() === code,
  );
  if (rowIndex < 1) throw new Error("Pesanan " + code + " tidak ditemukan.");
  const rowNumber = rowIndex + 1;
  const read = (key) => (idx[key] == null ? "" : values[rowIndex][idx[key]]);
  const now = new Date();
  const ship = String(data.ship || "");
  const courier = String(data.courier || "").trim();
  const tracking = String(data.tracking || "").trim();
  const shipParts = ship.split(/\s*[·|]\s*/);
  const hasShippingPayload = ["ship", "courier", "tracking"].some((key) =>
    Object.prototype.hasOwnProperty.call(data, key),
  );
  const savedCourier = hasShippingPayload
    ? courier || shipParts[0] || ""
    : String(read("ekspedisi") || "").trim();
  const savedTracking = hasShippingPayload
    ? tracking || shipParts.slice(1).join(" · ")
    : String(read("nomor_resi") || "").trim();
  if (stage === 4 && (!savedCourier.trim() || !savedTracking.trim()))
    throw new Error("Tahap Dikirim mewajibkan nama ekspedisi dan nomor resi.");
  const requestedEst = data.est ? parseSheetDate_(data.est) : null;
  const requestedArr = data.arr ? parseSheetDate_(data.arr) : "";
  const allowedPaymentStatuses = [
    "Menunggu Pembayaran",
    "DP",
    "Lunas",
    "Pembayaran Ditolak",
  ];
  if (
    Object.prototype.hasOwnProperty.call(data, "paymentStatus") &&
    !allowedPaymentStatuses.includes(String(data.paymentStatus || ""))
  )
    throw new Error("Status pembayaran tidak valid.");
  const set = (key, value) => {
    if (idx[key] != null) sh.getRange(rowNumber, idx[key] + 1).setValue(value);
  };
  const previousStage = Number(read("status_index")) || 0;
  const stageNames = [
    "Menunggu status",
    "1 - Antrean Desain",
    "2 - Proses Sablon",
    "3 - QC & Finishing",
    "4 - Dikirim",
    "5 - Selesai",
  ];
  const timestampColumns = [
    "order_masuk_at",
    "desain_at",
    "sablon_at",
    "qc_at",
    "dikirim_at",
    "diterima_at",
  ];
  set("status_index", stage);
  set("status", stageNames[stage]);
  if (
    stage !== previousStage &&
    !read(timestampColumns[stage])
  )
    set(timestampColumns[stage], now);
  let estimatedCompletion = read("estimasi_selesai");
  if (!estimatedCompletion) {
    const orderDate =
      read("order_masuk_at") || read("created_at") || now;
    const start = orderDate instanceof Date ? orderDate : new Date(orderDate);
    if (!isNaN(start.getTime())) {
      estimatedCompletion = new Date(start.getTime() + 4 * 86400000);
      set("estimasi_selesai", estimatedCompletion);
    }
  }
  set("ekspedisi", sheetText_(savedCourier, 100));
  set("nomor_resi", sheetText_(savedTracking, 150));
  set(
    "estimasi_selesai",
    requestedEst || estimatedCompletion,
  );
  if (Object.prototype.hasOwnProperty.call(data, "arr"))
    set("estimasi_tiba", requestedArr);
  const photoColumns = ["foto_desain_url", "foto_sablon_url", "foto_qc_url"];
  if (Array.isArray(data.p)) {
    photoColumns.forEach((column, i) => {
      if (data.p[i] === false || data.p[i] === 0 || data.p[i] === "0") {
        set(column, "");
      } else if (
        (data.p[i] === true || data.p[i] === 1 || data.p[i] === "1") &&
        !read(column)
      ) {
        set(column, "1");
      }
    });
  }
  if (Object.prototype.hasOwnProperty.call(data, "paymentStatus"))
    set("status_pembayaran", sheetText_(data.paymentStatus || "", 80));
  if (Object.prototype.hasOwnProperty.call(data, "note"))
    set("catatan_admin", sheetText_(data.note || "", 1000));
  set("updated_at", now);
  const updated = adminOrders_().find((order) => order.code === code);
  if (!updated) throw new Error("Pesanan tersimpan, tetapi respons terbaru tidak dapat dibaca.");
  return updated;
}

function upsertCatalog_(data) {
  const product = data.product || data;
  const id = sheetText_(product.id, 100);
  const name = sheetText_(product.n, 160);
  if (!id || !name) throw new Error("ID dan nama produk wajib diisi.");
  const price =
    product.price === "" || product.price == null
      ? ""
      : Number(product.price);
  if (price !== "" && (!Number.isFinite(price) || price < 0))
    throw new Error("Harga harus kosong atau angka nol ke atas.");
  seedCatalog_(data.seed);
  const sh = getCatalogSheet_();
  const values = sh.getDataRange().getValues();
  const headers = values[0].map(String);
  const idx = Object.fromEntries(headers.map((header, i) => [header, i]));
  const rowIndex = values.findIndex(
    (row, index) => index > 0 && String(row[idx.id]) === id,
  );
  const item = {
    id: id,
    design: sheetText_(product.design, 160),
    n: name,
    c: sheetText_(product.c, 80),
    price: price,
    tag: sheetText_(product.tag, 100),
    po: Number(product.po) ? 1 : 0,
    sz: JSON.stringify(
      Array.isArray(product.sz)
        ? product.sz.map((size) => sheetText_(size, 20)).filter(Boolean)
        : String(product.sz || "")
            .split(/[|,]/)
            .map((size) => sheetText_(size, 20))
            .filter(Boolean),
    ),
    img: sheetText_(product.img, 500),
    spec: sheetText_(product.spec, 1000),
    ex: sheetText_(product.ex, 500),
    bk: sheetText_(product.bk, 500),
    detail: JSON.stringify(
      product.detail && typeof product.detail === "object"
        ? product.detail
        : {},
    ),
    updated_at: new Date(),
  };
  const row = headers.map((header) =>
    Object.prototype.hasOwnProperty.call(item, header) ? item[header] : "",
  );
  if (rowIndex > 0)
    sh.getRange(rowIndex + 1, 1, 1, row.length).setValues([row]);
  else sh.appendRow(row);
  SpreadsheetApp.flush();
  PropertiesService.getScriptProperties().setProperty(
    "CATALOG_MANAGED",
    "true",
  );
  const catalog = getCatalog_();
  if (!catalog.some((item) => item.id === id))
    throw new Error("Produk " + id + " tersimpan tetapi tidak terbaca kembali.");
  return catalog;
}

function deleteCatalog_(idValue, seed) {
  const id = String(idValue || "").trim();
  if (!id) throw new Error("ID produk wajib diisi.");
  seedCatalog_(seed);
  const sh = getCatalogSheet_();
  const values = sh.getDataRange().getValues();
  const headers = values[0].map(String);
  const idColumn = headers.indexOf("id");
  const rowIndex = values.findIndex(
    (row, index) => index > 0 && String(row[idColumn]) === id,
  );
  if (rowIndex < 1) throw new Error("Produk " + id + " tidak ditemukan.");
  sh.deleteRow(rowIndex + 1);
  SpreadsheetApp.flush();
  const catalog = getCatalog_();
  if (catalog.some((item) => item.id === id))
    throw new Error("Produk " + id + " belum terhapus dari katalog.");
  return catalog;
}

function doGet(e) {
  try {
    const action = String((e && e.parameter && e.parameter.action) || "");
    if (action === "catalog")
      return json_({
        ok: true,
        catalog: getCatalog_(),
        managed: catalogManaged_(),
      });
    if (action === "orders" || action === "listOrders") {
      requireAdmin_(e.parameter.token);
      return json_({ ok: true, orders: adminOrders_() });
    }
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
  let data;
  try {
    data = JSON.parse((e && e.postData && e.postData.contents) || "{}");
  } catch (err) {
    return json_({ ok: false, err: "Isi permintaan harus berupa JSON yang valid." });
  }
  if (data.action === "adminLogin") return adminLogin_(data);
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    if (data.action === "orders" || data.action === "listOrders") {
      requireAdmin_(data.token);
      return json_({ ok: true, orders: adminOrders_() });
    }
    if (data.action === "updateOrder") {
      requireAdmin_(data.token);
      const order = updateOrder_(data);
      return json_({ ok: true, o: order });
    }
    if (data.action === "upsertCatalog") {
      requireAdmin_(data.token);
      return json_({
        ok: true,
        catalog: upsertCatalog_(data),
        managed: true,
      });
    }
    if (data.action === "deleteCatalog") {
      requireAdmin_(data.token);
      return json_({
        ok: true,
        catalog: deleteCatalog_(data.id, data.seed),
        managed: true,
      });
    }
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
    const catalogPrice = getCatalog_().find((item) => item.n === product);
    const unitPrice =
      catalogPrice != null
        ? Number(catalogPrice.price) || 0
        : Object.prototype.hasOwnProperty.call(prices, product)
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
      status_pembayaran: "Menunggu Pembayaran",
      catatan_admin: "",
      updated_at: now,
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

function onEdit(e) {
  if (!e || !e.range) return;
  const sh = e.range.getSheet();
  if (sh.getName() !== ORDERS_SHEET || e.range.getRow() < 2) return;
  const headers = sh
    .getRange(1, 1, 1, sh.getLastColumn())
    .getValues()[0]
    .map(String);
  const editedColumns = [];
  for (
    let column = e.range.getColumn();
    column < e.range.getColumn() + e.range.getNumColumns();
    column++
  )
    editedColumns.push(column);
  const statusIndexColumn = headers.indexOf("status_index") + 1;
  const statusColumn = headers.indexOf("status") + 1;
  const touchedStatus =
    editedColumns.includes(statusIndexColumn) ||
    editedColumns.includes(statusColumn);
  const touchedShipping = ["ekspedisi", "nomor_resi"].some((name) =>
    editedColumns.includes(headers.indexOf(name) + 1),
  );
  if (!touchedStatus && !touchedShipping) return;
  if (touchedStatus && (!statusIndexColumn || !statusColumn)) return;

  const stageNames = [
    "Menunggu status",
    "1 - Antrean Desain",
    "2 - Proses Sablon",
    "3 - QC & Finishing",
    "4 - Dikirim",
    "5 - Selesai",
  ];
  const timestampColumns = [
    "order_masuk_at",
    "desain_at",
    "sablon_at",
    "qc_at",
    "dikirim_at",
    "diterima_at",
  ];
  const updatedAtColumn = headers.indexOf("updated_at") + 1;
  for (
    let row = e.range.getRow();
    row < e.range.getRow() + e.range.getNumRows();
    row++
  ) {
    const now = new Date();
    if (touchedStatus) {
      let stage = Number(sh.getRange(row, statusIndexColumn).getValue());
      if (editedColumns.includes(statusColumn)) {
        const label = String(sh.getRange(row, statusColumn).getValue());
        const labelIndex = stageNames.indexOf(label);
        if (labelIndex >= 0) stage = labelIndex;
        if (statusIndexColumn) sh.getRange(row, statusIndexColumn).setValue(stage);
      }
      if (!Number.isInteger(stage) || stage < 0 || stage > 5) continue;
      if (editedColumns.includes(statusIndexColumn))
        sh.getRange(row, statusColumn).setValue(stageNames[stage]);
      const timestampColumn = headers.indexOf(timestampColumns[stage]) + 1;
      if (timestampColumn) sh.getRange(row, timestampColumn).setValue(now);
    }
    if (updatedAtColumn) sh.getRange(row, updatedAtColumn).setValue(now);
  }
}
