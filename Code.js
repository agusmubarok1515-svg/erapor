/**
 * e-Rapor Tahfidz Digital - Backend Google Apps Script (Code.gs)
 * Kompatibel penuh dengan Index.html (SD Kelas 1–6) & siap di-embed ke Google Sites / Blogger
 */

const SPREADSHEET_ID = '';
const ADMIN_MASTER_KEY = 'TAHFIDZ2026';

function getDB() {
  if (SPREADSHEET_ID && SPREADSHEET_ID.trim() !== '') {
    return SpreadsheetApp.openById(SPREADSHEET_ID.trim());
  }
  return SpreadsheetApp.getActiveSpreadsheet();
}

function doGet(e) {
  initSheets();

  if (e && e.parameter && e.parameter.page === 'manifest') {
    const manifest = {
      name: "e-Rapor Tahfidz Digital",
      short_name: "e-Rapor Tahfidz",
      start_url: ScriptApp.getService().getUrl(),
      display: "standalone",
      background_color: "#0F172A",
      theme_color: "#059669",
      icons: [{
        src: "https://cdn-icons-png.flaticon.com/512/4358/4358666.png",
        sizes: "512x512",
        type: "image/png"
      }]
    };
    return ContentService.createTextOutput(JSON.stringify(manifest))
      .setMimeType(ContentService.MimeType.JSON);
  }

  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle("e-Rapor Tahfidz Digital | Sistem Penilaian Al-Qur'an")
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function initSheets() {
  const ss = getDB();
  if (!ss) {
    throw new Error("Spreadsheet tidak ditemukan. Pastikan script terikat pada Google Sheets atau isi SPREADSHEET_ID.");
  }

  // 1. Sheet Users (termasuk kolom NIP untuk guru/penguji halaqah)
  let sheetUsers = ss.getSheetByName('Users');
  if (!sheetUsers) {
    sheetUsers = ss.insertSheet('Users');
    sheetUsers.appendRow(['username', 'password', 'nama_lengkap', 'role', 'nip']);
    sheetUsers.appendRow(['admin', 'admin123', 'Administrator Tahfidz', 'admin', '-']);
    sheetUsers.appendRow(['guru', 'guru123', 'Ustadz Ahmad Fauzi, Lc.', 'guru', '19890415 201503 1 002']);
    sheetUsers.appendRow(['ustadzah_siti', 'guru123', 'Ustadzah Siti Aminah, S.Pd.I', 'guru', '19920810 201903 2 005']);
  }

  // 2. Sheet Profil Lembaga (termasuk nip_kepala)
  let sheetProfil = ss.getSheetByName('Profil');
  if (!sheetProfil) {
    sheetProfil = ss.insertSheet('Profil');
    sheetProfil.appendRow(['key', 'value']);
    const defaultProfil = [
      ['nama_sekolah', "SD Islam Terpadu Al-Ihsan"],
      ['alamat', 'Jl. Pesantren No. 45, Kota Tasikmalaya'],
      ['kepala_sekolah', 'H. Muhammad Ridwan, S.Pd.I., M.Pd.'],
      ['nip_kepala', '19780512 200501 1 004'],
      ['tahun_ajaran', '2026/2027 - Semester Ganjil'],
      ['visi', "Mencetak generasi Qur'ani sejak dini yang mutqin hafalannya, fasih bacaannya, dan berakhlak mulia."],
      ['misi', "1. Membimbing tahsinul qira'ah sesuai kaidah tajwid & makhroj untuk siswa SD Kelas 1–6.\n2. Menerapkan setoran ziyadah dan muraja'ah harian terukur.\n3. Membiasakan tilawah dengan lagam/irama tartil yang indah."],
      ['keunggulan', 'Kurikulum Tahfidz Berjenjang SD Kelas 1–6, Evaluasi Makhroj & Tajwid Terperinci, e-Rapor Digital.']
    ];
    defaultProfil.forEach(row => sheetProfil.appendRow(row));
  }

  // 3. Sheet Santri (Contoh Siswa SD Kelas 1 - 6)
  let sheetSantri = ss.getSheetByName('Santri');
  if (!sheetSantri) {
    sheetSantri = ss.insertSheet('Santri');
    sheetSantri.appendRow(['nis', 'nama', 'kelas', 'kelompok']);
    const defaultSiswa = [
      ['2026101', 'Muhammad Zayd Al-Fatih', 'Kelas 1', 'Halaqah Abu Bakar'],
      ['2026102', 'Aisyah Humaira Azzahra', 'Kelas 2', 'Halaqah Khadijah'],
      ['2026103', 'Abdullah Azam Syahputra', 'Kelas 3', 'Halaqah Umar bin Khattab'],
      ['2026104', 'Fatimah Az-Zahra Putri', 'Kelas 4', 'Halaqah Aisyah'],
      ['2026105', 'Umar Al-Faruq Pratama', 'Kelas 5', 'Halaqah Utsman'],
      ['2026106', 'Khadijah Nabila Rahma', 'Kelas 6', 'Halaqah Ali bin Abi Thalib']
    ];
    defaultSiswa.forEach(r => sheetSantri.appendRow(r));
  }

  // 4. Sheet NilaiTahfidz (Contoh Penilaian SD Kelas 1 - 6)
  let sheetNilai = ss.getSheetByName('NilaiTahfidz');
  if (!sheetNilai) {
    sheetNilai = ss.insertSheet('NilaiTahfidz');
    sheetNilai.appendRow([
      'id', 'tanggal', 'nis', 'nama_santri', 'kelas',
      'surat', 'ayat', 'makhroj', 'tajwid', 'lagam',
      'rata_rata', 'predikat', 'catatan', 'guru_penilai', 'nip_penguji'
    ]);
    const defaultNilai = [
      ['TRF-101', '2026-12-01', '2026101', 'Muhammad Zayd Al-Fatih', 'Kelas 1', 'An-Nas', '1 - 6', 91, 90, 90, 90.3, 'Istimewa', 'Pelafalan huruf sin dan syin pada surat An-Nas sudah sangat jelas dan lancar.', 'Ustadz Ahmad Fauzi, Lc.', '19890415 201503 1 002'],
      ['TRF-102', '2026-12-01', '2026102', 'Aisyah Humaira Azzahra', 'Kelas 2', 'Al-Humazah', '1 - 9', 87, 85, 86, 86.0, 'Sangat Baik', 'Bacaan ghunnah musyaddadah sudah tepat, pertahankan tempo tartil yang tenang.', 'Ustadz Ahmad Fauzi, Lc.', '19890415 201503 1 002'],
      ['TRF-103', '2026-12-02', '2026103', 'Abdullah Azam Syahputra', 'Kelas 3', 'Al-Qadr', '1 - 5', 84, 82, 83, 83.0, 'Sangat Baik', 'Hukum qalqalah sughra dan kubra sudah dilafalkan dengan mantap.', 'Ustadzah Siti Aminah, S.Pd.I', '19920810 201903 2 005'],
      ['TRF-104', '2026-12-02', '2026104', 'Fatimah Az-Zahra Putri', 'Kelas 4', 'Al-Alaq', '1 - 19', 93, 91, 92, 92.0, 'Istimewa', 'Sangat fasih pada huruf halqiyah (ain dan hamzah), irama tartil merdu.', 'Ustadzah Siti Aminah, S.Pd.I', '19920810 201903 2 005'],
      ['TRF-105', '2026-12-03', '2026105', 'Umar Al-Faruq Pratama', 'Kelas 5', 'Al-Fajr', '1 - 30', 79, 77, 78, 78.0, 'Baik', 'Hafalan 30 ayat tuntas, tingkatkan ketelitian pada bacaan ikhfa dan mad wajib muttashil.', 'Ustadz Ahmad Fauzi, Lc.', '19890415 201503 1 002'],
      ['TRF-106', '2026-12-03', '2026106', 'Khadijah Nabila Rahma', 'Kelas 6', 'An-Naba', '1 - 40', 94, 92, 93, 93.0, 'Istimewa', 'Mutqin dan sangat lancar seluruh ayat surat An-Naba, siap melanjutkan ke Juz 29.', 'Ustadzah Siti Aminah, S.Pd.I', '19920810 201903 2 005']
    ];
    defaultNilai.forEach(r => sheetNilai.appendRow(r));
  }
}

function loginUser(username, password) {
  try {
    initSheets();
    const sheet = getDB().getSheetByName('Users');
    const data = sheet.getDataRange().getValues();

    for (let i = 1; i < data.length; i++) {
      if (
        String(data[i][0]).trim().toLowerCase() === String(username).trim().toLowerCase() &&
        String(data[i][1]).trim() === String(password).trim()
      ) {
        return {
          success: true,
          user: {
            username: String(data[i][0]).trim(),
            nama: String(data[i][2]).trim(),
            role: String(data[i][3]).trim()
          }
        };
      }
    }
    return { success: false, message: 'Username atau kata sandi tidak sesuai.' };
  } catch (err) {
    return { success: false, message: 'Error login: ' + err.message };
  }
}

function registerOrResetAdmin(payload) {
  try {
    initSheets();
    if (String(payload.masterKey).trim() !== ADMIN_MASTER_KEY) {
      return { success: false, message: 'Kode Otorisasi Master tidak valid!' };
    }

    const sheet = getDB().getSheetByName('Users');
    const rows = sheet.getDataRange().getValues();
    const uname = String(payload.username).trim();
    const pass = String(payload.password).trim();
    const nama = String(payload.nama).trim();

    if (!uname || !pass || !nama) {
      return { success: false, message: 'Semua kolom wajib diisi.' };
    }

    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]).trim().toLowerCase() === uname.toLowerCase()) {
        sheet.getRange(i + 1, 1, 1, 5).setValues([[uname, pass, nama, 'admin', '-']]);
        return { success: true, message: 'Akun Admin berhasil diperbarui! Silakan masuk.' };
      }
    }

    sheet.appendRow([uname, pass, nama, 'admin', '-']);
    return { success: true, message: 'Akun Admin baru berhasil dibuat! Silakan masuk.' };
  } catch (err) {
    return { success: false, message: 'Gagal memproses akun Admin: ' + err.message };
  }
}

function getInitialData() {
  initSheets();
  const ss = getDB();

  const profilRows = ss.getSheetByName('Profil').getDataRange().getValues();
  const profil = {};
  for (let i = 1; i < profilRows.length; i++) {
    profil[String(profilRows[i][0])] = String(profilRows[i][1]);
  }

  const santriRows = ss.getSheetByName('Santri').getDataRange().getValues();
  const santri = santriRows.slice(1)
    .filter(r => r[0] !== '' && r[1] !== '')
    .map(r => ({
      nis: String(r[0]).trim(),
      nama: String(r[1]).trim(),
      kelas: String(r[2]).trim(),
      kelompok: String(r[3] || '-').trim()
    }));

  const userRows = ss.getSheetByName('Users').getDataRange().getValues();
  const users = userRows.slice(1)
    .filter(r => r[0] !== '')
    .map(r => ({
      username: String(r[0]).trim(),
      nama: String(r[2]).trim(),
      role: String(r[3]).trim(),
      nip: String(r[4] || '-').trim()
    }));

  const nilaiRows = ss.getSheetByName('NilaiTahfidz').getDataRange().getValues();
  const nilai = nilaiRows.slice(1)
    .filter(r => r[0] !== '')
    .map(r => ({
      id: String(r[0]),
      tanggal: r[1] instanceof Date
        ? Utilities.formatDate(r[1], Session.getScriptTimeZone(), 'yyyy-MM-dd')
        : String(r[1]),
      nis: String(r[2]),
      nama_santri: String(r[3]),
      kelas: String(r[4]),
      surat: String(r[5]),
      ayat: String(r[6]),
      makhroj: Number(r[7]),
      tajwid: Number(r[8]),
      lagam: Number(r[9]),
      rata_rata: Number(r[10]),
      predikat: String(r[11]),
      catatan: String(r[12] || '-'),
      guru_penilai: String(r[13] || '-'),
      nip_penguji: String(r[14] || '')
    }))
    .reverse();

  return { profil, santri, users, nilai };
}

function saveProfil(formObj) {
  const sheet = getDB().getSheetByName('Profil');
  const data = sheet.getDataRange().getValues();
  const keys = Object.keys(formObj);

  keys.forEach(k => {
    let found = false;
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === k) {
        sheet.getRange(i + 1, 2).setValue(formObj[k]);
        found = true;
        break;
      }
    }
    if (!found) {
      sheet.appendRow([k, formObj[k]]);
    }
  });
  return { success: true, message: 'Profil sekolah & kepala sekolah berhasil diperbarui.' };
}

function addSantri(data) {
  const sheet = getDB().getSheetByName('Santri');
  const rows = sheet.getDataRange().getValues();

  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === String(data.nis).trim()) {
      return { success: false, message: 'NIS sudah terdaftar! Gunakan tombol Edit untuk memperbarui.' };
    }
  }

  sheet.appendRow([
    String(data.nis).trim(),
    String(data.nama).trim(),
    String(data.kelas).trim(),
    String(data.kelompok || '-').trim()
  ]);
  return { success: true, message: 'Data siswa berhasil ditambahkan.' };
}

function updateSantri(originalNis, data) {
  const ss = getDB();
  const sheet = ss.getSheetByName('Santri');
  const rows = sheet.getDataRange().getValues();
  let updated = false;

  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === String(originalNis).trim()) {
      sheet.getRange(i + 1, 1, 1, 4).setValues([[
        String(data.nis).trim(),
        String(data.nama).trim(),
        String(data.kelas).trim(),
        String(data.kelompok || '-').trim()
      ]]);
      updated = true;
      break;
    }
  }

  if (!updated) {
    return { success: false, message: 'Data siswa asli tidak ditemukan.' };
  }

  const sheetNilai = ss.getSheetByName('NilaiTahfidz');
  const nilaiRows = sheetNilai.getDataRange().getValues();
  for (let j = 1; j < nilaiRows.length; j++) {
    if (String(nilaiRows[j][2]).trim() === String(originalNis).trim()) {
      sheetNilai.getRange(j + 1, 3, 1, 3).setValues([[
        String(data.nis).trim(),
        String(data.nama).trim(),
        String(data.kelas).trim()
      ]]);
    }
  }

  return { success: true, message: 'Perubahan data siswa berhasil disimpan.' };
}

function deleteSantri(nis) {
  const sheet = getDB().getSheetByName('Santri');
  const rows = sheet.getDataRange().getValues();

  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === String(nis).trim()) {
      sheet.deleteRow(i + 1);
      return { success: true, message: 'Data siswa berhasil dihapus.' };
    }
  }
  return { success: false, message: 'Data siswa tidak ditemukan.' };
}

function importSantriBatch(rows) {
  const sheet = getDB().getSheetByName('Santri');
  const existing = sheet.getDataRange().getValues();
  let added = 0;
  let updated = 0;

  rows.forEach(r => {
    const nis = String(r.nis || '').trim();
    const nama = String(r.nama || '').trim();
    const kelas = String(r.kelas || '-').trim();
    const kelompok = String(r.kelompok || '-').trim();

    if (!nis || !nama) return;

    let foundRowIndex = -1;
    for (let i = 1; i < existing.length; i++) {
      if (String(existing[i][0]).trim() === nis) {
        foundRowIndex = i + 1;
        break;
      }
    }

    if (foundRowIndex !== -1) {
      sheet.getRange(foundRowIndex, 1, 1, 4).setValues([[nis, nama, kelas, kelompok]]);
      updated++;
    } else {
      sheet.appendRow([nis, nama, kelas, kelompok]);
      existing.push([nis, nama, kelas, kelompok]);
      added++;
    }
  });

  return {
    success: true,
    message: `Upload selesai: ${added} siswa baru ditambahkan, ${updated} diperbarui.`
  };
}

function addUserAccount(data) {
  const sheet = getDB().getSheetByName('Users');
  const rows = sheet.getDataRange().getValues();

  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).trim().toLowerCase() === String(data.username).trim().toLowerCase()) {
      return { success: false, message: 'Username sudah digunakan, pilih username lain.' };
    }
  }

  sheet.appendRow([
    String(data.username).trim(),
    String(data.password).trim(),
    String(data.nama).trim(),
    String(data.role).trim(),
    String(data.nip || '-').trim()
  ]);
  return { success: true, message: 'Akun pengguna berhasil dibuat.' };
}

function importUserBatch(rows) {
  const sheet = getDB().getSheetByName('Users');
  const existing = sheet.getDataRange().getValues();
  let added = 0;
  let updated = 0;

  rows.forEach(r => {
    const uname = String(r.username || '').trim();
    const pass = String(r.password || 'guru123').trim();
    const nama = String(r.nama || '').trim();
    const nip = String(r.nip || '-').trim();
    const role = String(r.role || 'guru').trim().toLowerCase() === 'admin' ? 'admin' : 'guru';

    if (!uname || !nama) return;

    let foundRowIndex = -1;
    for (let i = 1; i < existing.length; i++) {
      if (String(existing[i][0]).trim().toLowerCase() === uname.toLowerCase()) {
        foundRowIndex = i + 1;
        break;
      }
    }

    if (foundRowIndex !== -1) {
      sheet.getRange(foundRowIndex, 1, 1, 5).setValues([[uname, pass, nama, role, nip]]);
      updated++;
    } else {
      sheet.appendRow([uname, pass, nama, role, nip]);
      existing.push([uname, pass, nama, role, nip]);
      added++;
    }
  });

  return {
    success: true,
    message: `Upload guru selesai: ${added} ditambahkan, ${updated} diperbarui.`
  };
}

function saveNilaiTahfidz(payload) {
  const sheet = getDB().getSheetByName('NilaiTahfidz');
  const makhroj = Number(payload.makhroj) || 0;
  const tajwid = Number(payload.tajwid) || 0;
  const lagam = Number(payload.lagam) || 0;
  const rata = Number(((makhroj + tajwid + lagam) / 3).toFixed(1));

  let predikat = 'Cukup';
  if (rata >= 90) predikat = 'Istimewa';
  else if (rata >= 80) predikat = 'Sangat Baik';
  else if (rata >= 70) predikat = 'Baik';

  const id = payload.id || ('TRF-' + new Date().getTime().toString().slice(-5));
  const tanggal = payload.tanggal || Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');

  sheet.appendRow([
    id,
    tanggal,
    String(payload.nis).trim(),
    String(payload.nama_santri).trim(),
    String(payload.kelas).trim(),
    String(payload.surat).trim(),
    String(payload.ayat).trim(),
    makhroj,
    tajwid,
    lagam,
    rata,
    predikat,
    String(payload.catatan || '-').trim(),
    String(payload.guru_penilai || '-').trim(),
    String(payload.nip_penguji || '').trim()
  ]);

  return { success: true, message: 'Penilaian e-Rapor Tahfidz berhasil disimpan!' };
}

function updateNilaiTahfidz(payload) {
  const sheet = getDB().getSheetByName('NilaiTahfidz');
  const data = sheet.getDataRange().getValues();
  const makhroj = Number(payload.makhroj) || 0;
  const tajwid = Number(payload.tajwid) || 0;
  const lagam = Number(payload.lagam) || 0;
  const rata = Number(((makhroj + tajwid + lagam) / 3).toFixed(1));

  let predikat = 'Cukup';
  if (rata >= 90) predikat = 'Istimewa';
  else if (rata >= 80) predikat = 'Sangat Baik';
  else if (rata >= 70) predikat = 'Baik';

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === String(payload.id).trim()) {
      sheet.getRange(i + 1, 1, 1, 15).setValues([[
        String(payload.id).trim(),
        payload.tanggal,
        String(payload.nis).trim(),
        String(payload.nama_santri).trim(),
        String(payload.kelas).trim(),
        String(payload.surat).trim(),
        String(payload.ayat).trim(),
        makhroj,
        tajwid,
        lagam,
        rata,
        predikat,
        String(payload.catatan || '-').trim(),
        String(payload.guru_penilai || '-').trim(),
        String(payload.nip_penguji || '').trim()
      ]]);
      return { success: true, message: 'Perubahan data e-Rapor berhasil disimpan!' };
    }
  }
  return { success: false, message: 'Data rapor yang akan diedit tidak ditemukan.' };
}

function deleteNilaiTahfidz(id) {
  const sheet = getDB().getSheetByName('NilaiTahfidz');
  const data = sheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === String(id).trim()) {
      sheet.deleteRow(i + 1);
      return { success: true, message: 'Data penilaian berhasil dihapus.' };
    }
  }
  return { success: false, message: 'Data penilaian tidak ditemukan.' };
}