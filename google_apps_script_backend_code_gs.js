/**
 * BACKEND API - SISTEM PERMOHONAN FOTO KOLEKSI LANGKA
 * Balai Layanan Perpustakaan DPAD DIY (Grhatama Pustaka)
 *
 * Cara Deployment:
 * 1. Buka Google Sheets Anda:
 *    https://docs.google.com/spreadsheets/d/1_DTcqlabziE8GDhRMbZk-c7x7ARXu5pUg2E9fzyREM0/edit
 * 2. Klik Extensions > Apps Script.
 * 3. Salin seluruh kode ini ke file Code.gs.
 * 4. Klik Deploy > New deployment > Type: Web app.
 * 5. Execute as: Me | Who has access: Anyone.
 * 6. Salin URL Web App yang dihasilkan ke variabel APPS_SCRIPT_URL pada file index.html.
 */

const CONFIG = {
  SPREADSHEET_ID: '1_DTcqlabziE8GDhRMbZk-c7x7ARXu5pUg2E9fzyREM0',
  SHEET_NAME: 'Permohonan', // Akan dibuat otomatis jika belum ada
  ROOT_DRIVE_FOLDER: 'PERMOHONAN FOTO KOLEKSI LANGKA',
  ADMIN_USER: 'petugas@jogjaprov.go.id',
  ADMIN_PASS: 'DPAD_DIY_2026' // Sebaiknya dipindahkan ke PropertiesService.getScriptProperties()
};

const HEADERS = [
  'No Registrasi',
  'Tanggal Pengajuan',
  'Nama Lengkap',
  'Nomor Identitas',
  'Instansi',
  'Pekerjaan',
  'Email',
  'Nomor HP',
  'Alamat',
  'Judul Koleksi Langka',
  'Kode Koleksi',
  'Tanggal Kebutuhan',
  'Tujuan Permohonan',
  'Bagian Halaman',
  'Keterangan',
  'URL Tanda Tangan Drive',
  'Status',
  'Catatan Petugas',
  'Terakhir Diperbarui'
];

function getOrCreateSheet_() {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  let sheet = ss.getSheetByName(CONFIG.SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.SHEET_NAME);
    sheet.appendRow(HEADERS);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
  }
  return sheet;
}

function getOrCreateSubfolder_(parent, name) {
  const folders = parent.getFoldersByName(name);
  if (folders.hasNext()) return folders.next();
  return parent.createFolder(name);
}

function saveSignatureToDrive_(base64Png, noRegistrasi) {
  const rootFolders = DriveApp.getFoldersByName(CONFIG.ROOT_DRIVE_FOLDER);
  const root = rootFolders.hasNext() ? rootFolders.next() : DriveApp.createFolder(CONFIG.ROOT_DRIVE_FOLDER);

  const year = String(new Date().getFullYear());
  const yearFolder = getOrCreateSubfolder_(root, year);
  const safeRegName = noRegistrasi.replace(/\//g, '-');
  const regFolder = getOrCreateSubfolder_(yearFolder, safeRegName);

  const encoded = base64Png.replace(/^data:image\/png;base64,/, '');
  const blob = Utilities.newBlob(Utilities.base64Decode(encoded), 'image/png', 'tanda_tangan.png');
  const file = regFolder.createFile(blob);
  // Folder & file tetap privat sesuai kewenangan petugas (tidak diset publik otomatis)
  return file.getUrl();
}

function generateNextNoReg_(sheet) {
  const now = new Date();
  const y = now.getFullYear();
  const m = String(now.getMonth() + 1).padStart(2, '0');
  const d = String(now.getDate()).padStart(2, '0');
  const prefix = `RKL/${y}${m}${d}/`;

  const lastRow = sheet.getLastRow();
  let maxSeq = 0;
  if (lastRow > 1) {
    const vals = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    vals.forEach(r => {
      const code = String(r[0] || '');
      if (code.startsWith(prefix)) {
        const seq = parseInt(code.split('/').pop(), 10);
        if (!isNaN(seq) && seq > maxSeq) maxSeq = seq;
      }
    });
  }
  return prefix + String(maxSeq + 1).padStart(4, '0');
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const body = JSON.parse(e.postData.contents);
    const action = body.action;

    if (action === 'submit') {
      const d = body.data;
      const sheet = getOrCreateSheet_();
      const noReg = generateNextNoReg_(sheet);
      const tglPengajuan = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'dd/MM/yyyy HH:mm:ss') + ' WIB';

      let sigUrl = '';
      if (d.tanda_tangan_png) {
        sigUrl = saveSignatureToDrive_(d.tanda_tangan_png, noReg);
      }

      sheet.appendRow([
        noReg,
        tglPengajuan,
        d.nama_lengkap,
        d.nomor_identitas,
        d.instansi,
        d.pekerjaan,
        d.email,
        d.nomor_hp,
        d.alamat,
        d.judul_koleksi,
        d.kode_koleksi,
        d.tanggal_kebutuhan,
        d.tujuan_permohonan,
        d.bagian_halaman,
        d.keterangan,
        sigUrl,
        'Menunggu Verifikasi',
        '',
        tglPengajuan
      ]);

      return jsonResponse_({
        success: true,
        no_registrasi: noReg,
        tanggal_pengajuan: tglPengajuan,
        tanda_tangan_url: sigUrl
      });
    }

    if (action === 'admin_login') {
      if (body.username === CONFIG.ADMIN_USER && body.password === CONFIG.ADMIN_PASS) {
        const token = Utilities.getUuid();
        CacheService.getScriptCache().put('admin_' + token, 'true', 21600);
        return jsonResponse_({ success: true, token: token });
      }
      return jsonResponse_({ success: false, message: 'Kredensial petugas tidak valid.' });
    }

    if (action === 'update_status') {
      const isValid = CacheService.getScriptCache().get('admin_' + body.token);
      if (!isValid) return jsonResponse_({ success: false, message: 'Sesi petugas berakhir.' });

      const sheet = getOrCreateSheet_();
      const data = sheet.getDataRange().getValues();
      const nowStr = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'dd/MM/yyyy HH:mm:ss') + ' WIB';

      for (let i = 1; i < data.length; i++) {
        if (String(data[i][0]) === String(body.no_registrasi)) {
          sheet.getRange(i + 1, 17).setValue(body.status);
          sheet.getRange(i + 1, 18).setValue(body.catatan_petugas || '');
          sheet.getRange(i + 1, 19).setValue(nowStr);
          return jsonResponse_({ success: true });
        }
      }
      return jsonResponse_({ success: false, message: 'Nomor registrasi tidak ditemukan.' });
    }

    return jsonResponse_({ success: false, message: 'Action tidak dikenali.' });
  } catch (err) {
    return jsonResponse_({ success: false, message: err.toString() });
  } finally {
    lock.releaseLock();
  }
}

function doGet(e) {
  const action = (e.parameter && e.parameter.action) || '';
  if (action === 'status') {
    const noReg = String(e.parameter.no_reg || '').trim().toUpperCase();
    const kontak = String(e.parameter.kontak || '').trim().toLowerCase();
    const sheet = getOrCreateSheet_();
    const data = sheet.getDataRange().getValues();

    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const matchReg = String(row[0]).toUpperCase() === noReg;
      const matchEmail = String(row[6]).toLowerCase() === kontak;
      const matchHp = String(row[7]).replace(/\s+/g, '') === kontak.replace(/\s+/g, '');
      if (matchReg && (matchEmail || matchHp)) {
        return jsonResponse_({
          success: true,
          data: {
            no_registrasi: row[0],
            tanggal_pengajuan: row[1],
            nama_lengkap: row[2],
            tujuan_permohonan: row[12],
            status: row[16],
            catatan_petugas: row[17]
          }
        });
      }
    }
    return jsonResponse_({ success: false, message: 'Data tidak ditemukan.' });
  }

  return jsonResponse_({ status: 'OK', service: 'Sistem Permohonan Foto Koleksi Langka DPAD DIY' });
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}