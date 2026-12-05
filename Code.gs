/**
 * Kalkulator Paket Jajan — penghubung ke Google Spreadsheet
 *
 * Sheet "Barang" (dibuat lewat setupSheet):
 *   A: Nama barang | B: Harga per dus | C: Isi per dus | D: Harga per biji (otomatis, jangan diisi)
 *   E: ID otomatis (jangan diubah/dihapus)
 *
 * Kolom E dipakai supaya nama barang boleh diganti langsung di spreadsheet: aplikasi mengenali
 * barang yang sama lewat ID itu, lalu nama di paket ikut berubah.
 * Kalau mengurutkan (sort) baris barang, pilih SEMUA kolom A sampai E supaya ID ikut pindah bersama barangnya.
 *
 * Sheet "Paket" dibuat otomatis (database paket: isi, harga, potongan, dan gambar paket).
 * Yang boleh diedit langsung di sheet Paket hanya kolom B (Nama paket) dan C (Platform). Kolom lain jangan diubah.
 *
 * CARA PASANG:
 * 1. Tempel kode ini di Apps Script (Ekstensi → Apps Script).
 * 2. Pilih fungsi setupSheet lalu Jalankan (sekali saja), beri izin.
 * 3. Terapkan → Deployment baru → Aplikasi web → Akses: "Siapa saja" → salin URL /exec.
 *
 * KALAU KODE INI DIUBAH:
 * Terapkan → Kelola deployment → ikon pensil → Versi: Baru → Terapkan. (URL tetap sama.)
 */

const NAMA_SHEET = "Barang";

/* ---------- Setup ---------- */

function setupSheet() {
  const sh = ambilSheet_();
  sh.getRange("A1:F1").clearContent();
  sh.getRange("A1:C1").setValues([["Nama barang", "Harga per dus", "Isi per dus"]]);
  sh.getRange("D1").setFormula(
    '={"Harga per biji";ARRAYFORMULA(IF(A2:A="","",IFERROR(B2:B/C2:C,"")))}'
  );
  sh.getRange("E1").setValue(HEADER_ID);
  sh.getRange("B2:B").setNumberFormat('"Rp" #,##0');
  sh.getRange("D2:D").setNumberFormat('"Rp" #,##0');
  sh.getRange("C2:C").setNumberFormat("#,##0");
  sh.getRange("A1:E1").setFontWeight("bold").setBackground("#f3ecd9");
  sh.setFrozenRows(1);
  sh.setColumnWidth(1, 280);
  sh.setColumnWidth(2, 130);
  sh.setColumnWidth(3, 100);
  sh.setColumnWidth(4, 130);
  sh.setColumnWidth(5, 190);
  sheetPaket_();
  SpreadsheetApp.getActive().toast("Sheet siap. Sekarang buat Deployment aplikasi web.");
}

// Jalankan SEKALI dari editor Apps Script untuk memberi izin mengambil gambar dari link (dipakai impor file TikTok).
function izinGambar() {
  UrlFetchApp.fetch("https://www.google.com/generate_204");
}

// Hanya melayani link gambar dari server gambar TikTok.
function gambarLink_(url) {
  url = String(url || "");
  if (!/^https:\/\/[a-z0-9.-]+\.(ibyteimg\.com|tiktokcdn\.com)\//i.test(url)) return { ok: false, error: "Link gambar bukan dari TikTok." };
  const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) return { ok: false, error: "Server gambar menolak (" + res.getResponseCode() + ")." };
  const blob = res.getBlob(), tipe = String(blob.getContentType() || "");
  if (tipe.indexOf("image/") !== 0) return { ok: false, error: "Link bukan gambar." };
  const bytes = blob.getBytes();
  if (bytes.length > 8000000) return { ok: false, error: "Gambar terlalu besar." };
  return { ok: true, tipe: tipe, data: Utilities.base64Encode(bytes) };
}

/* ---------- Endpoint ---------- */

// Membuka link langsung di browser hanya menampilkan pesan ini, tanpa data.
function doGet() {
  return keluar_({ ok: true, pesan: "Apps Script Kalkulator Paket Jajan aktif." });
}

function doPost(e) {
  let d;
  try {
    d = JSON.parse(e.postData.contents);
  } catch (err) {
    return keluar_({ ok: false, error: "Data tidak valid." });
  }

  // Aksi database paket (sheet "Paket")
  if (String(d.aksi || "").indexOf("paket") === 0) {
    try { return keluar_(aksiPaket_(d)); }
    catch (err) { return keluar_({ ok: false, error: String(err.message || err) }); }
  }

  // "semua" dipakai sinkron otomatis aplikasi: barang + paket dalam satu permintaan.
  // Membaca daftar barang juga memberi ID otomatis ke barang baru (menulis kolom E), jadi pakai lock.
  if (d.aksi === "list" || d.aksi === "semua") {
    const lk = LockService.getScriptLock();
    try { lk.waitLock(20000); } catch (err) { return keluar_({ ok: false, error: "Server sibuk, coba lagi." }); }
    try {
      const hasil = { ok: true, items: bacaBarang_() };
      if (d.aksi === "semua") hasil.pakets = bacaPaket_();
      return keluar_(hasil);
    }
    catch (err) { return keluar_({ ok: false, error: String(err.message || err) }); }
    finally { lk.releaseLock(); }
  }

  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
  } catch (err) {
    return keluar_({ ok: false, error: "Server sibuk, coba lagi." });
  }
  try {
    const sh = ambilSheet_();
    if (d.aksi === "tambah") tambah_(sh, d);
    else if (d.aksi === "ubah") ubah_(sh, d);
    else if (d.aksi === "hapus") hapus_(sh, d);
    else return keluar_({ ok: false, error: "Aksi tidak dikenal." });
    SpreadsheetApp.flush();
    return keluar_({ ok: true, items: bacaBarang_() });
  } catch (err) {
    return keluar_({ ok: false, error: String(err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

/* ---------- Operasi data barang ---------- */

function tambah_(sh, d) {
  const b = periksa_(d);
  if (bacaBarang_().some(x => x.nama.toLowerCase() === b.nama.toLowerCase())) {
    throw new Error("Barang dengan nama itu sudah ada.");
  }
  const baris = barisBerikut_(sh);
  if (baris > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 10);
  tulisBaris_(sh, baris, b);
}

function ubah_(sh, d) {
  const b = periksa_(d);
  const row = Number(d.row);
  cocokkanBaris_(sh, row, d.namaLama);
  const sama = bacaBarang_().some(x => x.row !== row && x.nama.toLowerCase() === b.nama.toLowerCase());
  if (sama) throw new Error("Barang dengan nama itu sudah ada.");
  tulisBaris_(sh, row, b);
}

function hapus_(sh, d) {
  const row = Number(d.row);
  cocokkanBaris_(sh, row, d.namaLama);
  if (sh.getMaxRows() - sh.getFrozenRows() <= 1) {
    sh.getRange(row, 1, 1, 3).clearContent();
    sh.getRange(row, 5).clearContent();   // ID
  } else sh.deleteRow(row);
}

// Kolom A-C: nama, harga per dus, isi per dus. Kolom D berisi rumus (jangan disentuh). Kolom E: ID (diisi otomatis).
function tulisBaris_(sh, baris, b) {
  sh.getRange(baris, 1, 1, 3).setValues([[b.nama, b.dus, b.isi]]);
}

/* ---------- Bantuan ---------- */

const HEADER_ID = "ID (otomatis, jangan diubah)";

function ambilSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(NAMA_SHEET) || ss.insertSheet(NAMA_SHEET);
}

function keluar_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function angka_(v) {
  if (typeof v === "number") return v;
  const s = String(v == null ? "" : v).replace(/rp/ig, "").replace(/\s/g, "");
  if (!s) return 0;
  const n = Number(s.replace(/\./g, "").replace(",", "."));
  return isFinite(n) ? n : 0;
}

function idBaru_() {
  return "b" + Utilities.getUuid().replace(/-/g, "").slice(0, 10);
}

// Membaca semua barang. Barang yang belum punya ID (atau ID-nya kembar karena baris disalin) diberi ID baru di kolom E.
// ID tetap menempel pada barangnya walaupun namanya diganti, sehingga aplikasi tahu itu barang yang sama.
function bacaBarang_() {
  const sh = ambilSheet_();
  const jml = sh.getMaxRows() - 1;
  if (jml < 1) return [];
  if (sh.getMaxColumns() < 5) sh.insertColumnsAfter(sh.getMaxColumns(), 5 - sh.getMaxColumns());
  if (!String(sh.getRange(1, 5).getValue()).trim()) {
    sh.getRange(1, 5).setValue(HEADER_ID).setFontWeight("bold").setBackground("#f3ecd9");
  }
  const data = sh.getRange(2, 1, jml, 5).getValues();
  const dipakai = {}, kolomE = [], out = [];
  let berubah = false;
  data.forEach((r, i) => {
    const nama = String(r[0]).trim();
    if (!nama) { kolomE.push([r[4]]); return; }
    let uid = String(r[4] || "").trim();
    if (!uid || dipakai[uid]) { uid = idBaru_(); berubah = true; }
    dipakai[uid] = true;
    kolomE.push([uid]);
    out.push({ row: i + 2, uid: uid, nama: nama, dus: angka_(r[1]), isi: angka_(r[2]) });
  });
  if (berubah) { sh.getRange(2, 5, jml, 1).setValues(kolomE); SpreadsheetApp.flush(); }
  return out;
}

function barisBerikut_(sh) {
  const jml = Math.max(sh.getMaxRows() - 1, 1);
  const kolomA = sh.getRange(2, 1, jml, 1).getValues();
  let terakhir = 0;
  kolomA.forEach((r, i) => { if (String(r[0]).trim()) terakhir = i + 1; });
  return terakhir + 2;
}

function periksa_(d) {
  const nama = String(d.nama || "").trim().replace(/\s+/g, " ");
  const dus = Number(d.dus);
  const isi = Number(d.isi);
  if (!nama) throw new Error("Nama barang kosong.");
  if (!isFinite(dus) || dus < 0) throw new Error("Harga per dus tidak valid.");
  if (!isFinite(isi) || isi < 1) throw new Error("Isi per dus minimal 1.");
  return { nama: nama, dus: dus, isi: isi };
}

function cocokkanBaris_(sh, row, namaLama) {
  if (!row || row < 2) throw new Error("Baris tidak valid.");
  const nama = String(sh.getRange(row, 1).getValue()).trim();
  if (nama !== String(namaLama || "").trim()) {
    throw new Error("Data di spreadsheet sudah berubah. Muat ulang dulu lalu coba lagi.");
  }
}

/* ---------- Database paket ---------- */

const NAMA_SHEET_PAKET = "Paket";

function sheetPaket_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(NAMA_SHEET_PAKET);
  if (!sh) {
    sh = ss.insertSheet(NAMA_SHEET_PAKET);
    sh.getRange("A1:H1").setValues([["ID", "Nama paket", "Platform", "Diubah (ms)", "Isi paket", "Data (jangan diedit)", "Gambar paket (jangan diedit)", "Ada gambar"]])
      .setFontWeight("bold").setBackground("#f3ecd9");
    sh.setFrozenRows(1);
    sh.setColumnWidth(2, 260);
    sh.setColumnWidth(5, 380);
    sh.setColumnWidth(6, 200);
    sh.setColumnWidth(7, 160);
  }
  return sh;
}

// Teks yang diawali = + - @ dianggap rumus oleh Sheets, jadi diberi spasi di depan (hanya untuk tampilan).
function aman_(t) {
  t = String(t == null ? "" : t);
  return /^[=+\-@]/.test(t) ? " " + t : t;
}
function normNama_(t) {
  return String(t == null ? "" : t).replace(/\s+/g, " ").trim().toLowerCase();
}

function bacaPaket_() {
  const sh = sheetPaket_();
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  const rows = sh.getRange(2, 1, n, 6).getValues();
  const th = sh.getRange(2, 8, n, 1).getValues();      // hanya penanda, gambarnya (kolom G) tidak ikut dibaca
  const out = [];
  rows.forEach((r, i) => {
    const id = String(r[0]).trim();
    if (!id) return;
    let data = null;
    try { data = JSON.parse(r[5]); } catch (e) {}
    if (!data) return;
    // Nama di kolom B (yang bisa diedit langsung di spreadsheet) yang berlaku, bukan salinan nama di dalam data.
    const namaSheet = String(r[1]).trim();
    if (namaSheet) data.nama = namaSheet;
    out.push({ id: id, nama: namaSheet, plat: String(r[2]).trim().toLowerCase(), ts: Number(r[3]) || 0, th: th[i][0] ? 1 : 0, data: data });
  });
  return out;
}

function aksiPaket_(d) {
  if (d.aksi === "paketGambarLink") return gambarLink_(d.url);

  if (d.aksi === "paketList") return { ok: true, pakets: bacaPaket_() };

  if (d.aksi === "paketThumb") {                       // baca gambar paket
    const sh = sheetPaket_(), id = String(d.id || "").trim();
    const n = sh.getLastRow() - 1;
    if (n < 1 || !id) return { ok: true, data: "" };
    const idx = sh.getRange(2, 1, n, 1).getValues().map(r => String(r[0]).trim()).indexOf(id);
    if (idx < 0) return { ok: true, data: "" };
    return { ok: true, data: String(sh.getRange(idx + 2, 7).getValue() || "") };
  }

  const lock = LockService.getScriptLock();
  try { lock.waitLock(20000); } catch (err) { return { ok: false, error: "Server sibuk, coba lagi." }; }
  try {
    const sh = sheetPaket_();
    const n = sh.getLastRow() - 1;
    const ids = n > 0 ? sh.getRange(2, 1, n, 1).getValues().map(r => String(r[0]).trim()) : [];
    const id = String(d.id || "").trim();
    if (!id) return { ok: false, error: "ID paket kosong." };

    if (d.aksi === "paketSimpan") {
      const nama = String(d.nama || "").trim().replace(/\s+/g, " ");
      if (!nama) return { ok: false, error: "Nama paket kosong." };
      const data = d.data || {};
      const json = JSON.stringify(data);
      if (json.length > 45000) return { ok: false, error: "Data paket terlalu besar." };
      const ts = Date.now();
      const ringkas = (data.items || []).map(x => x.n).join(", ");

      // Nama yang sama (huruf besar/kecil dan spasi diabaikan) menimpa paket lama, bukan membuat paket baru.
      const names = n > 0 ? sh.getRange(2, 2, n, 1).getValues().map(r => normNama_(r[0])) : [];
      let idx = names.indexOf(normNama_(nama));
      if (idx < 0) idx = ids.indexOf(id);
      const idPakai = idx >= 0 ? ids[idx] : id;
      const row = idx >= 0 ? idx + 2 : Math.max(sh.getLastRow(), 1) + 1;

      sh.getRange(row, 1, 1, 6).setValues([[idPakai, aman_(nama), String(d.plat || ""), ts, aman_(ringkas), json]]);
      const thumb = String(d.thumb || "");
      if (thumb && thumb.length < 45000) {            // gambar paket baru dipilih
        sh.getRange(row, 7).setValue(thumb);
        sh.getRange(row, 8).setValue(1);
      } else if (d.thumbHapus) {                      // gambar paket sengaja dihapus
        sh.getRange(row, 7).clearContent();
        sh.getRange(row, 8).clearContent();
      }
      SpreadsheetApp.flush();
      return { ok: true, ts: ts, id: idPakai };
    }

    if (d.aksi === "paketHapus") {
      const idx = ids.indexOf(id);
      if (idx >= 0) sh.deleteRow(idx + 2);
      SpreadsheetApp.flush();
      return { ok: true };
    }
    return { ok: false, error: "Aksi paket tidak dikenal." };
  } finally {
    lock.releaseLock();
  }
}
