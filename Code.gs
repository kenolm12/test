/**
 * OSIS MANAGEMENT - GOOGLE APPS SCRIPT
 * Backend untuk website OSIS Management.
 *
 * PENTING:
 * 1. Isi PIN_AKSES di Script Properties, bukan di HTML.
 * 2. Deploy sebagai Web App dengan akses Anyone.
 * 3. Setiap request dicek PIN-nya di server.
 */

const NAMA_SHEET_KEUANGAN = "Keuangan";
const NAMA_SHEET_PIKET = "Piket Gerbang";
const HEADER_KEUANGAN = ["Tanggal", "Jenis", "Kategori", "Keterangan", "Nominal", "Saldo"];
const HEADER_PIKET = ["No", "Tanggal", "Jam", "Nama", "Kelas", "Atribut yang Kurang", "Petugas"];

/** Dijalankan sekali untuk menyiapkan spreadsheet dan PIN. */
function setupAwal() {
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty("PIN_AKSES")) {
    // Ganti PIN awal ini sebelum digunakan bersama pengurus.
    props.setProperty("PIN_AKSES", "1412026");
  }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  siapkanSheet_(ss, NAMA_SHEET_KEUANGAN, HEADER_KEUANGAN);
  siapkanSheet_(ss, NAMA_SHEET_PIKET, HEADER_PIKET);
  SpreadsheetApp.flush();
}

/** Membuat sheet, header, format, dan banded rows jika belum tersedia. */
function siapkanSheet_(ss, nama, header) {
  let sh = ss.getSheetByName(nama);
  if (!sh) sh = ss.insertSheet(nama);

  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, header.length).setValues([header]);
  } else {
    const existing = sh.getRange(1, 1, 1, header.length).getDisplayValues()[0];
    if (existing.join("|") !== header.join("|")) {
      throw new Error('Header sheet "' + nama + '" tidak sesuai. Jangan ubah urutan header.');
    }
  }

  const head = sh.getRange(1, 1, 1, header.length);
  head.setFontWeight("bold")
    .setBackground("#5865e8")
    .setFontColor("#ffffff")
    .setHorizontalAlignment("center")
    .setVerticalAlignment("middle")
    .setWrap(true);
  sh.setFrozenRows(1);
  sh.setRowHeight(1, 34);

  if (sh.getMaxRows() > 0 && !sh.getBandings().length) {
    sh.getRange(1, 1, Math.max(sh.getMaxRows(), 2), header.length)
      .applyRowBanding(SpreadsheetApp.BandingTheme.LIGHT_GREY, true, false);
  }
  sh.autoResizeColumns(1, header.length);
  aturLebar_(sh, nama);
}

/** Lebar kolom agar mudah dibaca. */
function aturLebar_(sh, nama) {
  if (nama === NAMA_SHEET_KEUANGAN) {
    sh.setColumnWidth(1, 110); sh.setColumnWidth(2, 115);
    sh.setColumnWidth(3, 125); sh.setColumnWidth(4, 260);
    sh.setColumnWidth(5, 135); sh.setColumnWidth(6, 145);
  } else {
    sh.setColumnWidth(1, 55); sh.setColumnWidth(2, 110);
    sh.setColumnWidth(3, 90); sh.setColumnWidth(4, 190);
    sh.setColumnWidth(5, 80); sh.setColumnWidth(6, 230);
    sh.setColumnWidth(7, 180);
  }
}

/** Endpoint utama: semua request dari website masuk melalui doGet. */
function doGet(e) {
  let callback = (e && e.parameter && e.parameter.callback) || "";
  try {
    if (!/^[a-zA-Z_$][0-9a-zA-Z_$\.]*$/.test(callback)) {
      throw new Error("Callback tidak valid.");
    }
    const p = (e && e.parameter) || {};
    periksaPin_(p.pin);
    const action = p.action || "";
    let result;

    if (action === "getData") {
      result = ambilSemuaData_();
    } else if (action === "addFinance") {
      result = simpanKeuangan_(bacaPayload_(p.payload));
    } else if (action === "addPiketBatch") {
      result = simpanPiketBatch_(bacaPayload_(p.payload));
    } else {
      throw new Error("Aksi tidak dikenal.");
    }
    return keluaranJsonp_({ok: true, ...result}, callback);
  } catch (err) {
    return keluaranJsonp_({ok: false, message: err.message || "Terjadi kesalahan."}, callback);
  }
}

/** Validasi PIN dilakukan di server, bukan hanya di browser. */
function periksaPin_(pin) {
  const benar = PropertiesService.getScriptProperties().getProperty("PIN_AKSES");
  if (!benar) throw new Error("PIN belum diatur. Jalankan setupAwal() terlebih dahulu.");
  if (!pin || String(pin) !== benar) throw new Error("PIN salah atau sesi tidak valid.");
}

/** Membaca payload JSON yang dikirim dalam parameter URL. */
function bacaPayload_(encoded) {
  if (!encoded) throw new Error("Data kosong.");
  const bytes = Utilities.base64DecodeWebSafe(encoded);
  const raw = Utilities.newBlob(bytes).getDataAsString("UTF-8");
  return JSON.parse(raw);
}

/** Menghasilkan respons JSONP untuk hosting eksternal. */
function keluaranJsonp_(obj, callback) {
  const json = JSON.stringify(obj).replace(/</g, "\\u003c");
  return ContentService.createTextOutput(callback + "(" + json + ");")
    .setMimeType(ContentService.MimeType.JAVASCRIPT);
}

/** Memastikan kedua sheet sudah ada sebelum dipakai. */
function pastikanSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  siapkanSheet_(ss, NAMA_SHEET_KEUANGAN, HEADER_KEUANGAN);
  siapkanSheet_(ss, NAMA_SHEET_PIKET, HEADER_PIKET);
  return ss;
}

/** Mengambil data untuk dashboard. */
function ambilSemuaData_() {
  const ss = pastikanSheet_();
  const sk = ss.getSheetByName(NAMA_SHEET_KEUANGAN);
  const sp = ss.getSheetByName(NAMA_SHEET_PIKET);
  const finance = [];
  if (sk.getLastRow() > 1) {
    const values = sk.getRange(2, 1, sk.getLastRow() - 1, 6).getValues();
    values.forEach(r => {
      if (!r[0]) return;
      const d = r[0] instanceof Date ? r[0] : new Date(r[0]);
      finance.push({
        date: Utilities.formatDate(d, Session.getScriptTimeZone(), "dd/MM/yyyy"),
        dateISO: Utilities.formatDate(d, Session.getScriptTimeZone(), "yyyy-MM-dd"),
        type: String(r[1]), category: String(r[2]), note: String(r[3]),
        amount: Number(r[4]) || 0, balance: Number(r[5]) || 0
      });
    });
  }
  const gate = [];
  if (sp.getLastRow() > 1) {
    const values = sp.getRange(2, 1, sp.getLastRow() - 1, 7).getValues();
    values.forEach(r => {
      if (!r[0]) return;
      const d = r[1] instanceof Date ? r[1] : new Date(r[1]);
      gate.push({
        no: Number(r[0]), date: Utilities.formatDate(d, Session.getScriptTimeZone(), "dd/MM/yyyy"),
        dateISO: Utilities.formatDate(d, Session.getScriptTimeZone(), "yyyy-MM-dd"),
        time: String(r[2]), name: String(r[3]), className: String(r[4]),
        attributes: String(r[5]).split(", ").filter(Boolean), officer: String(r[6])
      });
    });
  }
  return {finance, gate};
}

/** Menyimpan satu transaksi keuangan dan menghitung saldo berjalan. */
function simpanKeuangan_(data) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = pastikanSheet_();
    const sh = ss.getSheetByName(NAMA_SHEET_KEUANGAN);
    const tanggal = validasiTanggal_(data.date);
    const jenis = String(data.type || "");
    const kategori = String(data.category || "").trim();
    const keterangan = String(data.note || "").trim();
    const nominal = Number(data.amount);

    if (!["Pemasukan", "Pengeluaran"].includes(jenis)) throw new Error("Jenis transaksi tidak valid.");
    if (!["Iuran", "Donasi", "Kegiatan", "Konsumsi", "Perlengkapan", "Lainnya"].includes(kategori)) throw new Error("Kategori tidak valid.");
    if (!keterangan) throw new Error("Keterangan wajib diisi.");
    if (!Number.isFinite(nominal) || nominal <= 0) throw new Error("Nominal harus angka positif.");

    const last = sh.getLastRow();
    let saldo = last > 1 ? Number(sh.getRange(last, 6).getValue()) || 0 : 0;
    saldo += jenis === "Pemasukan" ? nominal : -nominal;
    const row = last + 1;
    sh.getRange(row, 1, 1, 6).setValues([[tanggal, jenis, kategori, keterangan, nominal, saldo]]);
    formatBaru_(sh, row, 6, "keuangan");
    SpreadsheetApp.flush();
    return {message: "Transaksi tersimpan."};
  } finally {
    lock.releaseLock();
  }
}

/** Menyimpan beberapa catatan piket sekaligus, satu baris per siswa. */
function simpanPiketBatch_(data) {
  const items = data.items;
  if (!Array.isArray(items) || items.length < 1) throw new Error("Daftar siswa kosong.");
  if (items.length > 15) throw new Error("Maksimal 15 siswa per sekali submit agar alamat permintaan tidak terlalu panjang. Bagi menjadi beberapa pengiriman.");

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = pastikanSheet_();
    const sh = ss.getSheetByName(NAMA_SHEET_PIKET);
    const now = new Date();
    const tanggal = new Date(now.getFullYear(), now.getMonth(), now.getDate());
    const jam = Utilities.formatDate(now, Session.getScriptTimeZone(), "HH:mm:ss");
    const startRow = sh.getLastRow() + 1;
    const startNo = Math.max(0, sh.getLastRow() - 1) + 1;
    const rows = items.map((x, i) => {
      const nama = String(x.name || "").trim();
      const kelas = String(x.className || "").trim();
      const petugas = String(x.officer || "").trim();
      const attrs = Array.isArray(x.attributes) ? x.attributes.map(v => String(v).trim()).filter(Boolean) : [];
      if (!nama || !kelas || !petugas || !attrs.length) throw new Error("Ada data siswa yang belum lengkap.");
      if (nama.length > 100 || petugas.length > 100) throw new Error("Nama terlalu panjang.");
      return [startNo + i, tanggal, jam, nama, kelas, attrs.join(", "), petugas];
    });
    sh.getRange(startRow, 1, rows.length, 7).setValues(rows);
    for (let i = 0; i < rows.length; i++) formatBaru_(sh, startRow + i, 7, "piket");
    SpreadsheetApp.flush();
    return {message: rows.length + " catatan piket tersimpan.", count: rows.length};
  } finally {
    lock.releaseLock();
  }
}

/** Memvalidasi tanggal dari input HTML. */
function validasiTanggal_(iso) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(iso || ""))) throw new Error("Tanggal tidak valid.");
  const parts = iso.split("-").map(Number);
  const d = new Date(parts[0], parts[1] - 1, parts[2]);
  if (d.getFullYear() !== parts[0] || d.getMonth() !== parts[1] - 1 || d.getDate() !== parts[2]) {
    throw new Error("Tanggal tidak valid.");
  }
  return d;
}

/** Border, alignment, format tanggal/nominal untuk baris baru. */
function formatBaru_(sh, row, cols, tipe) {
  const range = sh.getRange(row, 1, 1, cols);
  range.setBorder(true, true, true, true, true, true, "#cbd5e1", SpreadsheetApp.BorderStyle.SOLID)
    .setVerticalAlignment("middle");
  if (tipe === "keuangan") {
    sh.getRange(row, 1).setNumberFormat("dd/MM/yyyy").setHorizontalAlignment("center");
    sh.getRange(row, 2, 1, 2).setHorizontalAlignment("center");
    sh.getRange(row, 4).setHorizontalAlignment("left").setWrap(true);
    sh.getRange(row, 5, 1, 2).setNumberFormat('"Rp" #,##0').setHorizontalAlignment("right");
  } else {
    sh.getRange(row, 1).setHorizontalAlignment("center");
    sh.getRange(row, 2).setNumberFormat("dd/MM/yyyy").setHorizontalAlignment("center");
    sh.getRange(row, 3).setHorizontalAlignment("center");
    sh.getRange(row, 4).setHorizontalAlignment("left");
    sh.getRange(row, 5).setHorizontalAlignment("center");
    sh.getRange(row, 6, 1, 2).setHorizontalAlignment("left").setWrap(true);
  }
  sh.autoResizeRows(row, 1);
  aturLebar_(sh, sh.getName());
}

/** Jalankan fungsi ini jika ingin mengganti PIN dari editor Apps Script. */
function gantiPinBaru() {
  const pinBaru = "GANTI_DENGAN_PIN_BARU";
  if (pinBaru === "GANTI_DENGAN_PIN_BARU" || pinBaru.length < 6) {
    throw new Error("Ubah nilai pinBaru menjadi PIN baru minimal 6 karakter.");
  }
  PropertiesService.getScriptProperties().setProperty("PIN_AKSES", pinBaru);
}

/** Tes sederhana: jalankan setupAwal(), lalu periksa dua sheet di spreadsheet. */
