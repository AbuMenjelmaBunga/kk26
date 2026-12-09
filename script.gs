function myFunction() {
  /**
 * Sistem tiket QR - Kumpul Kekuatan 2026
 * Apps Script ini berfungsi sebagai API (bukan halaman web).
 * Script harus dibuat dari dalam Google Sheet: Extensions > Apps Script.
 *
 * Setup:
 * 1. Jalankan fungsi siapkanSheet() sekali (untuk memberi izin dan membuat header).
 * 2. Project Settings > Script properties > tambah SCAN_PIN = PIN untuk panitia.
 * 3. Deploy > New deployment > Web app
 *    Execute as: Me | Who has access: Anyone
 * 4. Setelah mengubah kode: Deploy > Manage deployments > edit > Version: New version
 *    (supaya URL /exec tidak berubah).
 */

const NAMA_ACARA = "Kumpul Kekuatan 2026";
const PREFIX_TIKET = "KK26";
const NAMA_SHEET = "Peserta";
const PENDAFTARAN_DIBUKA = true; // ubah ke false untuk menutup pendaftaran
const KUOTA = 0;                 // 0 = tanpa batas

const OPSI_SETUJU = [
  "Sangat setuju", "Setuju", "Agak setuju",
  "Agak tidak setuju", "Tidak setuju", "Sangat tidak setuju"
];
const OPSI_YA_TIDAK = ["Ya", "Tidak"];

const HEADERS = [
  "Timestamp", "Nama", "Email", "Kota/Kabupaten",
  "Q1", "Q2", "Q3", "Komunikasi Pasca-acara",
  "ID Tiket", "Status", "Timestamp QR"
];

const EMAIL_RE = /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/;

/* ---------- Pintu masuk API ---------- */

function doGet() {
  return json({ ok: true, message: "API " + NAMA_ACARA + " aktif." });
}

function doPost(e) {
  let out;
  try {
    const req = JSON.parse(e.postData.contents);
    switch (req.action) {
      case "register": out = daftar(req); break;
      case "ticket":   out = ambilTiket(req); break;
      case "recover":  out = cariTiket(req); break;
      case "cekpin":   out = cekPin(req); break;
      case "scan":     out = scan(req); break;
      default:         out = { ok: false, message: "Aksi tidak dikenal." };
    }
  } catch (err) {
    console.error(err);
    out = { ok: false, message: "Terjadi kesalahan di server. Coba lagi." };
  }
  return json(out);
}

function json(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ---------- Helper ---------- */

function siapkanSheet() {
  getSheet();
}

function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(NAMA_SHEET);
  if (!sh) sh = ss.insertSheet(NAMA_SHEET);
  if (sh.getLastRow() === 0) {
    // Format teks supaya isian yang diawali "=" tidak dibaca sebagai rumus
    sh.getRange(1, 1, sh.getMaxRows(), HEADERS.length).setNumberFormat("@");
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight("bold");
  }
  return sh;
}

function bersihkan(v) {
  return String(v == null ? "" : v).replace(/\s+/g, " ").trim();
}

function normal(v) {
  return bersihkan(v).toLowerCase();
}

function sekarang() {
  return Utilities.formatDate(new Date(), "Asia/Jakarta", "dd/MM/yyyy HH:mm:ss");
}

function kol(nama) {
  return HEADERS.indexOf(nama);
}

function hitungStat(data) {
  const iStatus = kol("Status");
  let hadir = 0;
  for (let i = 1; i < data.length; i++) {
    if (data[i][iStatus] === "Hadir") hadir++;
  }
  return { terdaftar: data.length - 1, hadir: hadir };
}

function pinBenar(pin) {
  const PIN = PropertiesService.getScriptProperties().getProperty("SCAN_PIN");
  return !!PIN && String(pin) === PIN;
}

/* ---------- Pendaftaran ---------- */

function daftar(r) {
  if (!PENDAFTARAN_DIBUKA) return { ok: false, message: "Pendaftaran sudah ditutup." };

  const nama = bersihkan(r.nama);
  const email = normal(r.email);
  const kota = bersihkan(r.kota);

  if (!nama || nama.length > 100) return { ok: false, message: "Nama wajib diisi (maksimal 100 karakter)." };
  if (!EMAIL_RE.test(email) || email.length > 120) return { ok: false, message: "Format email belum benar." };
  if (!kota || kota.length > 100) return { ok: false, message: "Kota/kabupaten wajib diisi." };
  if (OPSI_SETUJU.indexOf(r.q1) < 0 || OPSI_SETUJU.indexOf(r.q2) < 0 || OPSI_SETUJU.indexOf(r.q3) < 0) {
    return { ok: false, message: "Mohon jawab semua pertanyaan." };
  }
  if (OPSI_YA_TIDAK.indexOf(r.komunikasi) < 0) return { ok: false, message: "Mohon jawab pertanyaan komunikasi pasca-acara." };

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = getSheet();
    const data = sh.getDataRange().getValues();
    const iEmail = kol("Email"), iNama = kol("Nama"), iId = kol("ID Tiket");

    for (let i = 1; i < data.length; i++) {
      if (normal(data[i][iEmail]) === email) {
        if (normal(data[i][iNama]) === normal(nama)) {
          return {
            ok: true, existing: true,
            ticket: { id: String(data[i][iId]), nama: String(data[i][iNama]) }
          };
        }
        return { ok: false, message: "Email ini sudah terdaftar atas nama lain. Periksa kembali penulisan email." };
      }
    }

    if (KUOTA > 0 && data.length - 1 >= KUOTA) {
      return { ok: false, message: "Mohon maaf, kuota pendaftaran sudah penuh." };
    }

    const id = PREFIX_TIKET + "-" + Utilities.getUuid().replace(/-/g, "").slice(0, 10).toUpperCase();
    sh.appendRow([
      sekarang(), nama, email, kota,
      r.q1, r.q2, r.q3, r.komunikasi,
      id, "Belum Hadir", ""
    ]);
    return { ok: true, ticket: { id: id, nama: nama } };
  } finally {
    lock.releaseLock();
  }
}

/* ---------- Ambil / cari tiket ---------- */

function ambilTiket(r) {
  const id = bersihkan(r.id).toUpperCase();
  if (!id) return { ok: false, message: "Kode tiket kosong." };
  const data = getSheet().getDataRange().getValues();
  const iId = kol("ID Tiket"), iNama = kol("Nama");
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][iId]).trim().toUpperCase() === id) {
      return { ok: true, ticket: { id: String(data[i][iId]), nama: String(data[i][iNama]) } };
    }
  }
  return { ok: false, message: "Tiket tidak ditemukan." };
}

// Cari tiket yang terlupa: email DAN nama harus cocok
function cariTiket(r) {
  const email = normal(r.email);
  const nama = normal(r.nama);
  if (!email || !nama) return { ok: false, message: "Isi email dan nama." };
  const data = getSheet().getDataRange().getValues();
  const iEmail = kol("Email"), iNama = kol("Nama"), iId = kol("ID Tiket");
  for (let i = 1; i < data.length; i++) {
    if (normal(data[i][iEmail]) === email && normal(data[i][iNama]) === nama) {
      return { ok: true, ticket: { id: String(data[i][iId]), nama: String(data[i][iNama]) } };
    }
  }
  return { ok: false, message: "Data tidak cocok. Pastikan email dan nama sama seperti saat mendaftar." };
}

/* ---------- Scanner panitia ---------- */

function cekPin(r) {
  if (!pinBenar(r.pin)) return { ok: false, message: "PIN salah." };
  return { ok: true, stat: hitungStat(getSheet().getDataRange().getValues()) };
}

function scan(r) {
  if (!pinBenar(r.pin)) return { ok: false, message: "PIN salah." };

  const id = bersihkan(r.id).toUpperCase();
  if (!id) return { ok: true, valid: false, status: "notfound", message: "Kode QR tidak terbaca." };

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = getSheet();
    const data = sh.getDataRange().getValues();
    const iNama = kol("Nama"), iKota = kol("Kota/Kabupaten"), iId = kol("ID Tiket");
    const iStatus = kol("Status"), iWaktu = kol("Timestamp QR");

    for (let i = 1; i < data.length; i++) {
      if (String(data[i][iId]).trim().toUpperCase() !== id) continue;

      const nama = String(data[i][iNama]);
      const kota = String(data[i][iKota]);

      if (data[i][iStatus] === "Hadir") {
        return {
          ok: true, valid: false, status: "used",
          message: "TIKET SUDAH DIPAKAI",
          nama: nama, kota: kota, waktu: String(data[i][iWaktu]),
          stat: hitungStat(data)
        };
      }

      sh.getRange(i + 1, iStatus + 1).setValue("Hadir");
      sh.getRange(i + 1, iWaktu + 1).setValue(sekarang());
      SpreadsheetApp.flush();

      const stat = hitungStat(data);
      stat.hadir += 1; // baris ini baru saja ditandai
      return {
        ok: true, valid: true, status: "ok",
        message: "SILAKAN MASUK",
        nama: nama, kota: kota,
        stat: stat
      };
    }

    return { ok: true, valid: false, status: "notfound", message: "TIKET TIDAK TERDAFTAR" };
  } finally {
    lock.releaseLock();
  }
}
}
