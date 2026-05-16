// ================================================================
// GOOGLE APPS SCRIPT — Kelompok Membaca Kitab Suci Santo Hieronimus
// Versi: 4.0 Sinkron Kitab — Kompatibel dengan KMKS_Hieronimus_SYNC_FINAL.xlsx
// ================================================================
// PERUBAHAN v3.4:
// + Fungsi arsipMonitoring() — menyalin data sheet "Monitoring Belum
//   Lunas" ke sheet arsip statis "Arsip [Bulan] [Tahun]" sebelum
//   data berubah di awal bulan baru. Data disimpan sebagai NILAI
//   (bukan formula) sehingga tidak hilang walaupun Rekap berubah.
// + Fungsi downloadArsipSebagaiPDF() — membuat link download PDF
//   langsung dari dalam spreadsheet tanpa perlu menu manual.
// + Trigger diperbarui: arsipMonitoring() berjalan SEBELUM
//   carryOverKekurangan() setiap tanggal 1.
// ================================================================
// CARA PASANG:
// 1. Upload KMKS_Hieronimus_Rekap_bulanan.xlsx ke Google Drive
// 2. Buka dengan Google Sheets → Extensions → Apps Script
// 3. Hapus kode lama, paste kode ini → Save
// 4. Jalankan setupTrigger() SEKALI: pilih fungsi → Run
// 5. Deploy → New deployment → Web app
//    Execute as: Me | Who has access: Anyone
// 6. Copy URL → paste ke index.html baris SPREADSHEET_URL
//
// CARA DOWNLOAD ARSIP (3 cara tersedia — lihat bagian bawah kode):
//   A. Otomatis: tersimpan sendiri setiap tanggal 1
//   B. Manual via menu: ⚙ KMKS Admin → Arsip & Download
//   C. Download PDF via menu: ⚙ KMKS Admin → Download PDF Monitoring
// ================================================================

// ── Konfigurasi Umum ───────────────────────────────────────────────────────
const SHEET_DATA        = 'Data Jurnal';
const SHEET_MONITORING  = 'Monitoring Belum Lunas'; // ← sesuaikan jika nama sheet berbeda
const HEADER_ROW        = 3;
const DATA_START        = 4;
const DATA_END          = 51;   // 48 peserta: baris 4–51
const DATA_RANGE_END    = 500;

const COL_NO       = 1;  // A
const COL_WAKTU    = 2;  // B
const COL_ID       = 3;  // C
const COL_NAMA     = 4;  // D
const COL_TANGGAL  = 5;  // E
const COL_BACAAN   = 6;  // F
const COL_REFLEKSI = 7;  // G

const REKAP_SHEETS = [
  'Rekap Kitab Kejadian',
  'Rekap Kitab Keluaran',
  'Rekap Kitab Imamat',
  'Rekap Kitab Bilangan',
  'Rekap Kitab Ulangan',
  'Rekap Kitab Yosua',
  'Rekap Kitab Hakim Hakim',
  'Rekap Kitab Rut',
  'Rekap Kitab 1 Samuel'
];

const TARGET_NORMAL = {
  'Rekap Kitab Kejadian'   : 50,
  'Rekap Kitab Keluaran'   : 40,
  'Rekap Kitab Imamat'     : 27,
  'Rekap Kitab Bilangan'   : 36,
  'Rekap Kitab Ulangan'    : 34,
  'Rekap Kitab Yosua'      : 24,
  'Rekap Kitab Hakim Hakim': 21,
  'Rekap Kitab Rut'        : 4,
  'Rekap Kitab 1 Samuel'   : 9
};

const REKAP_COL_TARGET     = 4;  // D — Target bulan ini
const REKAP_COL_KEKURANGAN = 7;  // G — Kekurangan

// Nama bulan dalam Bahasa Indonesia
const NAMA_BULAN = [
  '', 'Januari','Februari','Maret','April','Mei','Juni',
  'Juli','Agustus','September','Oktober','November','Desember'
];


// ══════════════════════════════════════════════════════════════════
// FUNGSI ARSIP — Simpan Monitoring Belum Lunas sebagai data statis
// ══════════════════════════════════════════════════════════════════

/**
 * arsipMonitoring()
 *
 * Menyalin seluruh isi sheet "Monitoring Belum Lunas" ke sheet baru
 * bernama "Arsip [Bulan] [Tahun]" (misal: "Arsip Mei 2026").
 * Data disimpan sebagai NILAI STATIS (bukan formula), sehingga
 * tidak berubah meskipun sheet Rekap diperbarui bulan berikutnya.
 *
 * Dipanggil otomatis setiap tanggal 1 SEBELUM carryOverKekurangan().
 * Bisa juga dijalankan manual via menu ⚙ KMKS Admin.
 */
function arsipMonitoring() {
  const ss      = SpreadsheetApp.getActiveSpreadsheet();
  const today   = new Date();

  // Ambil nama bulan yang BARU SAJA BERAKHIR (bulan sebelumnya)
  // Contoh: dipanggil tanggal 1 Juni → arsipkan data Mei
  const tglArsip  = new Date(today.getFullYear(), today.getMonth() - 1, 1);
  const namaBulan = NAMA_BULAN[tglArsip.getMonth() + 1];
  const tahun     = tglArsip.getFullYear();
  const namaArsip = 'Arsip ' + namaBulan + ' ' + tahun;

  // Cek sheet Monitoring ada
  const sheetMonitoring = ss.getSheetByName(SHEET_MONITORING);
  if (!sheetMonitoring) {
    tulisLog(ss, '⚠ Skip Arsip', 'Sheet "' + SHEET_MONITORING + '" tidak ditemukan.', today);
    return;
  }

  // Cek arsip bulan ini belum dibuat (hindari duplikat)
  if (ss.getSheetByName(namaArsip)) {
    tulisLog(ss, '⏭ Skip Arsip', namaArsip + ' sudah ada, tidak ditimpa.', today);
    return;
  }

  // Ambil semua data dari Monitoring (termasuk header & format)
  const lastRow = sheetMonitoring.getLastRow();
  const lastCol = sheetMonitoring.getLastColumn();
  if (lastRow < 1 || lastCol < 1) {
    tulisLog(ss, '⚠ Skip Arsip', 'Sheet Monitoring kosong.', today);
    return;
  }

  // Buat sheet arsip baru di posisi paling kanan
  const sheetArsip = ss.insertSheet(namaArsip, ss.getSheets().length);

  // ── Salin sebagai nilai statis (paste values only) ──────────────
  // Ini kunci utama: data tidak lagi bergantung pada formula Rekap
  const sourceRange = sheetMonitoring.getRange(1, 1, lastRow, lastCol);
  const nilaiData   = sourceRange.getValues();
  const formatAngka = sourceRange.getNumberFormats();
  const styleWarna  = sourceRange.getBackgrounds();
  const styleTeks   = sourceRange.getFontWeights();
  const styleColor  = sourceRange.getFontColors();

  const destRange = sheetArsip.getRange(1, 1, lastRow, lastCol);
  destRange.setValues(nilaiData);
  destRange.setNumberFormats(formatAngka);
  destRange.setBackgrounds(styleWarna);
  destRange.setFontWeights(styleTeks);
  destRange.setFontColors(styleColor);

  // Salin lebar kolom
  for (let c = 1; c <= lastCol; c++) {
    sheetArsip.setColumnWidth(c, sheetMonitoring.getColumnWidth(c));
  }

  // Tambahkan keterangan tanggal arsip di baris paling bawah
  sheetArsip.getRange(lastRow + 2, 1)
    .setValue('📁 Diarsipkan otomatis pada: ' +
      Utilities.formatDate(today, Session.getScriptTimeZone(), 'dd MMMM yyyy HH:mm'))
    .setFontStyle('italic')
    .setFontColor('#888888');

  // Freeze baris header (baris 1–3 sesuai format Rekap)
  sheetArsip.setFrozenRows(Math.min(3, lastRow));

  tulisLog(ss, '✅ Arsip OK', namaArsip + ' berhasil dibuat (' + (lastRow - 1) + ' baris data).', today);

  // Kirim notifikasi email dengan link spreadsheet
  kirimEmailArsip(namaArsip, lastRow - 1, ss.getUrl());
}


// ══════════════════════════════════════════════════════════════════
// FUNGSI DOWNLOAD — 3 Cara Download Arsip
// ══════════════════════════════════════════════════════════════════

/**
 * CARA A (Otomatis): Data sudah tersimpan di sheet "Arsip Mei 2026" dst.
 * Tidak perlu tindakan apapun — cukup buka sheet tersebut kapan saja.
 *
 * CARA B — downloadArsipSebagaiExcel()
 * Menampilkan URL download file Excel (.xlsx) seluruh spreadsheet
 * di dialog popup. Admin tinggal klik link tersebut.
 */
function downloadArsipSebagaiExcel() {
  const ss      = SpreadsheetApp.getActiveSpreadsheet();
  const fileId  = ss.getId();
  const urlXlsx = 'https://docs.google.com/spreadsheets/d/' + fileId + '/export?format=xlsx';

  SpreadsheetApp.getUi().showModalDialog(
    HtmlService.createHtmlOutput(
      '<div style="font-family:Arial;padding:16px">' +
      '<h3 style="color:#8B0000">📥 Download Arsip Excel</h3>' +
      '<p>Klik link di bawah untuk mendownload seluruh spreadsheet<br>' +
      '(termasuk semua sheet Arsip Mei, Juni, dst) sebagai file <b>.xlsx</b>:</p>' +
      '<p><a href="' + urlXlsx + '" target="_blank" ' +
      'style="background:#8B0000;color:#fff;padding:10px 20px;' +
      'border-radius:6px;text-decoration:none;font-weight:bold">' +
      '⬇ Download Excel Sekarang</a></p>' +
      '<p style="color:#888;font-size:11px;margin-top:16px">' +
      'File berisi semua sheet termasuk Data Jurnal, Rekap, dan Arsip.</p>' +
      '</div>'
    ),
    'Download Arsip Excel'
  );
}

/**
 * CARA C — downloadArsipSebagaiPDF()
 * Menampilkan link download PDF untuk sheet arsip bulan terakhir.
 * PDF hanya berisi sheet arsip yang dipilih (bukan seluruh file).
 */
function downloadArsipSebagaiPDF() {
  const ss     = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = ss.getSheets();
  const fileId = ss.getId();

  // Cari semua sheet yang namanya diawali "Arsip"
  const sheetArsip = sheets.filter(s => s.getName().startsWith('Arsip'));

  if (sheetArsip.length === 0) {
    SpreadsheetApp.getUi().alert(
      '⚠ Belum ada sheet arsip.\n\nJalankan "Arsip Monitoring Sekarang" terlebih dahulu.'
    );
    return;
  }

  // Buat daftar link PDF untuk setiap sheet arsip
  let linkHtml = '';
  sheetArsip.forEach(function(sh) {
    const gid = sh.getSheetId();
    const url = 'https://docs.google.com/spreadsheets/d/' + fileId +
      '/export?format=pdf&gid=' + gid +
      '&portrait=true&fitw=true&gridlines=false&top_margin=0.5&bottom_margin=0.5';
    linkHtml +=
      '<p><a href="' + url + '" target="_blank" ' +
      'style="display:block;background:#8B0000;color:#fff;padding:9px 16px;' +
      'border-radius:6px;text-decoration:none;margin-bottom:6px;font-weight:bold">' +
      '📄 ' + sh.getName() + '</a></p>';
  });

  SpreadsheetApp.getUi().showModalDialog(
    HtmlService.createHtmlOutput(
      '<div style="font-family:Arial;padding:16px;min-width:320px">' +
      '<h3 style="color:#8B0000">📄 Download Arsip PDF</h3>' +
      '<p>Pilih bulan yang ingin didownload sebagai PDF:</p>' +
      linkHtml +
      '<p style="color:#888;font-size:11px;margin-top:12px">' +
      'PDF hanya berisi data sheet arsip yang dipilih.</p>' +
      '</div>'
    ),
    'Download Arsip PDF'
  );
}

/**
 * arsipManual()
 * Jalankan arsip monitoring SEKARANG (tanpa menunggu tanggal 1).
 * Berguna untuk backup mendadak atau uji coba.
 * Dipanggil via menu ⚙ KMKS Admin → Arsip Monitoring Sekarang.
 */
function arsipManual() {
  // Override: arsipkan bulan SAAT INI (bukan bulan lalu)
  const ss      = SpreadsheetApp.getActiveSpreadsheet();
  const today   = new Date();
  const namaBulan = NAMA_BULAN[today.getMonth() + 1];
  const tahun     = today.getFullYear();
  const namaArsip = 'Arsip ' + namaBulan + ' ' + tahun;

  const sheetMonitoring = ss.getSheetByName(SHEET_MONITORING);
  if (!sheetMonitoring) {
    SpreadsheetApp.getUi().alert('❌ Sheet "' + SHEET_MONITORING + '" tidak ditemukan.\nPeriksa nama sheet di spreadsheet.');
    return;
  }

  // Hapus arsip lama bulan ini jika sudah ada (untuk refresh data)
  const existing = ss.getSheetByName(namaArsip);
  if (existing) {
    ss.deleteSheet(existing);
  }

  // Jalankan arsip dengan nama bulan saat ini
  const lastRow = sheetMonitoring.getLastRow();
  const lastCol = sheetMonitoring.getLastColumn();

  const sheetArsip  = ss.insertSheet(namaArsip, ss.getSheets().length);
  const sourceRange = sheetMonitoring.getRange(1, 1, lastRow, lastCol);
  const destRange   = sheetArsip.getRange(1, 1, lastRow, lastCol);

  destRange.setValues(sourceRange.getValues());
  destRange.setNumberFormats(sourceRange.getNumberFormats());
  destRange.setBackgrounds(sourceRange.getBackgrounds());
  destRange.setFontWeights(sourceRange.getFontWeights());
  destRange.setFontColors(sourceRange.getFontColors());

  for (let c = 1; c <= lastCol; c++) {
    sheetArsip.setColumnWidth(c, sheetMonitoring.getColumnWidth(c));
  }

  sheetArsip.getRange(lastRow + 2, 1)
    .setValue('📁 Diarsipkan manual pada: ' +
      Utilities.formatDate(today, Session.getScriptTimeZone(), 'dd MMMM yyyy HH:mm'))
    .setFontStyle('italic').setFontColor('#888888');

  sheetArsip.setFrozenRows(Math.min(3, lastRow));

  tulisLog(ss, '✅ Arsip Manual', namaArsip + ' berhasil dibuat.', today);

  SpreadsheetApp.getUi().alert(
    '✅ Arsip berhasil!\n\n' +
    'Sheet "' + namaArsip + '" sudah dibuat.\n' +
    'Data tersimpan permanen sebagai nilai statis.\n\n' +
    'Gunakan menu "Download PDF/Excel" untuk mengunduh.'
  );
}


// ══════════════════════════════════════════════════════════════════
// TRIGGER — Diperbarui: arsip dulu, baru carry-over
// ══════════════════════════════════════════════════════════════════

function setupTrigger() {
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === 'jalankanJikaTanggal1') {
      ScriptApp.deleteTrigger(t);
    }
  });

  ScriptApp.newTrigger('jalankanJikaTanggal1')
    .timeBased()
    .everyDays(1)
    .atHour(1)
    .create();

  SpreadsheetApp.getUi().alert(
    '✅ Trigger berhasil dipasang!\n\n' +
    'Setiap tanggal 1 bulan baru, secara otomatis:\n' +
    '1. Data Monitoring diarsipkan sebagai file statis\n' +
    '2. Kekurangan bulan lalu dipindahkan ke target bulan baru'
  );
}

/**
 * Urutan penting: arsip DULU → baru carry-over
 * Pastikan data Monitoring tersimpan sebelum Target (kolom D) berubah
 */
function jalankanJikaTanggal1() {
  const today = new Date();
  if (today.getDate() === 1) {
    arsipMonitoring();       // Langkah 1: Arsip dulu
    carryOverKekurangan();   // Langkah 2: Baru carry-over
  }
}


// ══════════════════════════════════════════════════════════════════
// MENU — Diperbarui dengan submenu Arsip & Download
// ══════════════════════════════════════════════════════════════════

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('⚙ KMKS Admin')
    .addItem('📥 Jalankan Carry-Over Sekarang', 'carryOverKekurangan')
    .addSeparator()
    .addSubMenu(
      SpreadsheetApp.getUi().createMenu('📁 Arsip & Download')
        .addItem('💾 Arsip Monitoring Sekarang (Manual)', 'arsipManual')
        .addSeparator()
        .addItem('⬇ Download Semua Arsip (.xlsx)', 'downloadArsipSebagaiExcel')
        .addItem('📄 Download Arsip Pilihan (.pdf)', 'downloadArsipSebagaiPDF')
    )
    .addSeparator()
    .addItem('🔔 Pasang Trigger Otomatis', 'setupTrigger')
    .addItem('📋 Lihat Log', 'bukaLogSheet')
    .addToUi();
}

function bukaLogSheet() {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Log Carry-Over');
  if (sheet) {
    ss.setActiveSheet(sheet);
  } else {
    SpreadsheetApp.getUi().alert('Sheet "Log Carry-Over" belum ada. Jalankan carry-over sekali dulu.');
  }
}


// ══════════════════════════════════════════════════════════════════
// CARRY-OVER (tidak berubah dari v3.3)
// ══════════════════════════════════════════════════════════════════

function carryOverKekurangan() {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const today = new Date();
  const bulanSekarang = today.getMonth() + 1;

  // REKAP_SHEETS punya 9 entri (indeks 0–8):
  //   idx 0=Kejadian, 1=Keluaran, 2=Imamat, 3=Bilangan, 4=Ulangan,
  //       5=Yosua, 6=Hakim-Hakim, 7=Rut, 8=1Samuel
  // Carry-over dari idx(n-1) ke idx(n), berjalan setiap tanggal 1 bulan baru.
  // Mapping bulanSekarang → idxBulanIni:
  //   Juni(6)→1, Juli(7)→2, Agustus(8)→3, September(9)→4,
  //   Oktober(10)→5, November(11)→6, Desember(12)→7,
  //   Januari(1)→8  (carry dari Rut ke 1Samuel)
  let idxBulanIni = bulanSekarang - 5;
  if (bulanSekarang === 1) idxBulanIni = 8;  // Januari: carry Rut→1Samuel
  if (idxBulanIni < 1 || idxBulanIni > 8) {
    tulisLog(ss, '⏭ Skip', 'Tidak ada carry-over untuk bulan ini (di luar Juni–Januari).', today);
    return;
  }

  const namaSheetLalu = REKAP_SHEETS[idxBulanIni - 1];
  const namaSheetIni  = REKAP_SHEETS[idxBulanIni];
  const targetNormal  = TARGET_NORMAL[namaSheetIni];

  const sheetLalu = ss.getSheetByName(namaSheetLalu);
  const sheetIni  = ss.getSheetByName(namaSheetIni);

  if (!sheetLalu) { tulisLog(ss, '❌ Error', 'Sheet tidak ditemukan: ' + namaSheetLalu, today); return; }
  if (!sheetIni)  { tulisLog(ss, '❌ Error', 'Sheet tidak ditemukan: ' + namaSheetIni,  today); return; }

  const jumlahBaris    = DATA_END - DATA_START + 1;
  const kekuranganLalu = sheetLalu
    .getRange(DATA_START, REKAP_COL_KEKURANGAN, jumlahBaris, 1)
    .getValues();

  const targetBaru = kekuranganLalu.map(function(row) {
    return [targetNormal + (Number(row[0]) || 0)];
  });

  sheetIni.getRange(DATA_START, REKAP_COL_TARGET, jumlahBaris, 1).setValues(targetBaru);

  const totalKekurangan = kekuranganLalu.reduce((s, r) => s + (Number(r[0]) || 0), 0);
  const pesertaHutang   = kekuranganLalu.filter(r => (Number(r[0]) || 0) > 0).length;

  tulisLog(
    ss, '✅ Sukses',
    namaSheetLalu + ' → ' + namaSheetIni +
    ' | ' + pesertaHutang + ' peserta berhutang' +
    ' | Total: ' + totalKekurangan + ' hari',
    today
  );

  kirimNotifikasiEmail(namaSheetLalu, namaSheetIni, pesertaHutang, totalKekurangan);
}


// ══════════════════════════════════════════════════════════════════
// ENTRY POINTS WEB APP (tidak berubah dari v3.2)
// ══════════════════════════════════════════════════════════════════

function doGet(e)  { return handleRequest(e); }
function doPost(e) { return handleRequest(e); }

function handleRequest(e) {
  try {
    const ss    = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = getOrCreateSheet(ss);

    let params = (e && e.parameter) ? e.parameter : {};
    if (e && e.postData && e.postData.contents) {
      try { Object.assign(params, JSON.parse(e.postData.contents)); } catch(ex) {}
    }

    // ── Routing: action=tarik → kembalikan jurnal milik idPeserta ──
    const action = trim(params.action);
    if (action === 'tarik') {
      return handleTarik(sheet, params);
    }

    const nama      = trim(params.nama);
    const idPeserta = trim(params.idPeserta);
    const tanggal   = trim(params.tanggal);
    const bacaan    = trim(params.bacaan);
    const refleksi  = trim(params.refleksi);
    const waktu     = trim(params.waktu) || new Date().toLocaleString('id-ID', {timeZone:'Asia/Jakarta'});

    if (!nama || !idPeserta || !bacaan)
      return json({ status:'error', pesan:'nama, idPeserta, dan bacaan wajib diisi.' });
    if (isNaN(Number(idPeserta)) || Number(idPeserta) <= 0)
      return json({ status:'error', pesan:'idPeserta harus berupa angka positif.' });

    const tglObj = parseTanggal(tanggal);
    if (!tglObj)
      return json({ status:'error', pesan:'Format tanggal tidak valid. Kirim: YYYY-MM-DD atau DD/MM/YYYY' });

    // Batas tanggal tidak boleh masa depan — gunakan WIB (UTC+7)
    const today = new Date();
    const todayWIB = new Date(today.getTime() + 7 * 60 * 60 * 1000);
    todayWIB.setUTCHours(23, 59, 59, 999);
    if (tglObj > todayWIB)
      return json({ status:'error', pesan:'Tanggal tidak boleh di masa depan.' });

    if (isDuplikat(sheet, idPeserta, tglObj, bacaan))
      return json({ status:'duplikat', pesan:'Jurnal ini sudah pernah dikirim sebelumnya.' });

    const lastRow = sheet.getLastRow();
    const noUrut  = Math.max(lastRow - HEADER_ROW, 0) + 1;
    const newRow  = lastRow < DATA_START ? DATA_START : lastRow + 1;

    if (newRow > DATA_RANGE_END)
      return json({ status:'error', pesan:'Sheet melebihi 500 baris. Hubungi admin.' });

    sheet.getRange(newRow, COL_NO     ).setValue(noUrut);
    sheet.getRange(newRow, COL_WAKTU  ).setValue(waktu);
    sheet.getRange(newRow, COL_ID     ).setValue(Number(idPeserta));
    sheet.getRange(newRow, COL_NAMA   ).setValue(nama);

    const tglCell = sheet.getRange(newRow, COL_TANGGAL);
    // Simpan sebagai string DD/MM/YYYY — menghindari Date object
    // yang bisa geser -1 hari akibat perbedaan timezone GAS server vs spreadsheet
    const tglStr = Utilities.formatDate(tglObj, 'Asia/Jakarta', 'dd/MM/yyyy');
    tglCell.setValue(tglStr);
    tglCell.setNumberFormat('@STRING@');

    sheet.getRange(newRow, COL_BACAAN   ).setValue(bacaan);
    sheet.getRange(newRow, COL_REFLEKSI ).setValue(refleksi);

    formatBaris(sheet, newRow, noUrut);
    sheet.autoResizeColumn(COL_BACAAN);
    sheet.autoResizeColumn(COL_REFLEKSI);

    return json({
      status : 'ok',
      pesan  : 'Jurnal berhasil disimpan. Berkah Dalem 🙏',
      baris  : newRow,
      noUrut : noUrut,
      bulan  : tglObj.getMonth() + 1,
      tahun  : tglObj.getFullYear()
    });

  } catch(err) {
    return json({ status:'error', pesan: err.toString() });
  }
}


// ══════════════════════════════════════════════════════════════════
// HANDLER TARIK — Pull jurnal milik satu peserta (untuk sync dua arah)
// Dipanggil dari HTML: ?action=tarik&idPeserta=019
// Mengembalikan: { status:'ok', data:[{nama,idPeserta,tanggal,bacaan,refleksi,waktu},...] }
// ══════════════════════════════════════════════════════════════════

function handleTarik(sheet, params) {
  try {
    const idPeserta = trim(params.idPeserta);
    if (!idPeserta || isNaN(Number(idPeserta)) || Number(idPeserta) <= 0)
      return json({ status: 'error', pesan: 'idPeserta tidak valid.' });

    const idNum  = Number(idPeserta);
    const lastRow = sheet.getLastRow();

    if (lastRow < DATA_START)
      return json({ status: 'ok', data: [] });

    const rows = sheet
      .getRange(DATA_START, 1, lastRow - DATA_START + 1, 7)
      .getValues();

    const data = [];
    rows.forEach(function(row) {
      if (Number(row[COL_ID - 1]) !== idNum) return;

      // Normalisasi tanggal → selalu kembalikan sebagai string YYYY-MM-DD
      // agar HTML bisa langsung pakai untuk sort & filter (j.tanggal.startsWith(bulanIni))
      let tglRaw = row[COL_TANGGAL - 1];
      let tglStr = '';
      if (tglRaw instanceof Date) {
        // Kolom lama: Date object tersimpan di GSheets
        tglStr = Utilities.formatDate(tglRaw, 'Asia/Jakarta', 'yyyy-MM-dd');
      } else {
        const s = tglRaw.toString().trim();
        // Format DD/MM/YYYY → ubah ke YYYY-MM-DD
        const m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
        if (m) {
          tglStr = m[3] + '-' + m[2].padStart(2,'0') + '-' + m[1].padStart(2,'0');
        } else {
          tglStr = s; // fallback: sudah YYYY-MM-DD atau string lain
        }
      }

      data.push({
        nama      : row[COL_NAMA     - 1].toString(),
        idPeserta : idPeserta,              // kembalikan sebagai string '019', bukan 19
        tanggal   : tglStr,
        bacaan    : row[COL_BACAAN   - 1].toString(),
        refleksi  : row[COL_REFLEKSI - 1].toString(),
        waktu     : row[COL_WAKTU    - 1].toString()
      });
    });

    return json({ status: 'ok', data: data });
  } catch(err) {
    return json({ status: 'error', pesan: err.toString() });
  }
}


// ══════════════════════════════════════════════════════════════════
// HELPER — Log, Email, Format
// ══════════════════════════════════════════════════════════════════

function tulisLog(ss, status, keterangan, tanggal) {
  let logSheet = ss.getSheetByName('Log Carry-Over');
  if (!logSheet) {
    logSheet = ss.insertSheet('Log Carry-Over');
    logSheet.getRange(1,1,1,3)
      .setValues([['Waktu', 'Status', 'Keterangan']])
      .setFontWeight('bold').setBackground('#8B0000').setFontColor('#FFFFFF');
  }
  logSheet.appendRow([
    Utilities.formatDate(tanggal, Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm:ss'),
    status,
    keterangan
  ]);
}

function kirimEmailArsip(namaArsip, jumlahBaris, urlSheet) {
  try {
    const email = Session.getActiveUser().getEmail();
    if (!email) return;
    MailApp.sendEmail({
      to      : email,
      subject : '📁 KMKS: Arsip ' + namaArsip + ' Berhasil Dibuat',
      body    : [
        'Sheet arsip telah dibuat secara otomatis.',
        '',
        'Nama arsip  : ' + namaArsip,
        'Jumlah baris: ' + jumlahBaris + ' baris data',
        'Status      : Data tersimpan sebagai nilai statis (aman)',
        '',
        'Buka spreadsheet: ' + urlSheet,
        '',
        'Untuk download:',
        '  Excel → menu ⚙ KMKS Admin → Arsip & Download → Download .xlsx',
        '  PDF   → menu ⚙ KMKS Admin → Arsip & Download → Download .pdf',
        '',
        'Berkah Dalem 🙏'
      ].join('\n')
    });
  } catch(e) {}
}

function kirimNotifikasiEmail(namaBulanLalu, namaBulanIni, jumlahPeserta, totalHari) {
  try {
    const email = Session.getActiveUser().getEmail();
    if (!email) return;
    MailApp.sendEmail({
      to      : email,
      subject : '✅ KMKS: Carry-Over Kekurangan Berhasil',
      body    : [
        'Carry-over kekurangan telah dijalankan.',
        '',
        'Dari  : ' + namaBulanLalu,
        'Ke    : ' + namaBulanIni,
        'Peserta berhutang : ' + jumlahPeserta + ' orang',
        'Total hari carry  : ' + totalHari + ' hari',
        '',
        'Berkah Dalem 🙏'
      ].join('\n')
    });
  } catch(e) {}
}

function getOrCreateSheet(ss) {
  let sheet = ss.getSheetByName(SHEET_DATA);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_DATA, 0);
    buatHeader(sheet);
  }
  return sheet;
}

function buatHeader(sheet) {
  sheet.getRange(1,1,1,7).merge()
       .setValue('📖  JURNAL BACAAN KITAB SUCI — KELOMPOK SANTO HIERONIMUS')
       .setFontWeight('bold').setFontSize(13).setFontColor('#FFFFFF')
       .setBackground('#8B0000').setHorizontalAlignment('center').setVerticalAlignment('middle');
  sheet.setRowHeight(1, 30);

  sheet.getRange(2,1,1,7).merge()
       .setValue('nitram6691  ✦  Data otomatis dari aplikasi jurnal')
       .setFontStyle('italic').setFontSize(9).setFontColor('#8B0000')
       .setBackground('#FDF6E3').setHorizontalAlignment('center');
  sheet.setRowHeight(2, 18);

  sheet.getRange(HEADER_ROW,1,1,7)
       .setValues([['No','Waktu Masuk','ID Peserta','Nama','Tanggal Baca','Bacaan Alkitab','Refleksi / Renungan']])
       .setFontWeight('bold').setFontSize(10).setFontColor('#FFFFFF')
       .setBackground('#8B0000').setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
  sheet.setRowHeight(HEADER_ROW, 26);

  [40,160,90,130,100,160,350].forEach((w,i) => sheet.setColumnWidth(i+1, w));
  sheet.getRange(DATA_START, COL_TANGGAL, DATA_RANGE_END - DATA_START + 1, 1).setNumberFormat('@STRING@');
  sheet.setFrozenRows(HEADER_ROW);
}

function formatBaris(sheet, row, noUrut) {
  const bg = (noUrut % 2 === 0) ? '#FFFFFF' : '#FDF6E3';
  sheet.getRange(row,1,1,7)
       .setBackground(bg).setFontSize(10).setFontFamily('Arial').setVerticalAlignment('middle')
       .setBorder(true,true,true,true,true,true,'#CCCCCC',SpreadsheetApp.BorderStyle.SOLID);
  sheet.getRange(row,COL_NO).setFontWeight('bold').setFontColor('#8B0000').setHorizontalAlignment('center');
  sheet.getRange(row,COL_ID).setHorizontalAlignment('center').setFontColor('#333333');
  sheet.getRange(row,COL_NAMA).setHorizontalAlignment('left').setFontWeight('bold');
  sheet.getRange(row,COL_TANGGAL).setHorizontalAlignment('center').setFontColor('#333333').setNumberFormat('@STRING@');
  sheet.getRange(row,COL_BACAAN).setHorizontalAlignment('left').setWrap(true);
  sheet.getRange(row,COL_REFLEKSI).setHorizontalAlignment('left').setWrap(true);
}

function parseTanggal(str) {
  if (!str) return null;
  // Format YYYY-MM-DD  →  konstruktor lokal (bukan UTC) agar tidak geser timezone
  let m = str.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) { const dt = new Date(+m[1],+m[2]-1,+m[3],12,0,0); if (dt.getMonth()===+m[2]-1) return dt; }
  // Format DD/MM/YYYY
  m = str.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (m) { const dt = new Date(+m[3],+m[2]-1,+m[1],12,0,0); if (dt.getMonth()===+m[2]-1) return dt; }
  // Fallback: hindari new Date(str) untuk string YYYY-MM-DD karena akan di-parse UTC
  // Coba paksa jam 12:00 agar tidak crossing midnight saat konversi timezone
  const dt = new Date(str);
  if (isNaN(dt.getTime())) return null;
  // Jika string murni tanggal (tanpa jam), set ke tengah hari agar aman
  if (/^\d{4}-\d{2}-\d{2}$/.test(str.trim())) {
    return new Date(dt.getFullYear(), dt.getMonth(), dt.getDate(), 12, 0, 0);
  }
  return dt;
}

function isDuplikat(sheet, idPeserta, tglObj, bacaan) {
  const last = sheet.getLastRow();
  if (last < DATA_START) return false;
  const data      = sheet.getRange(DATA_START,1,last-DATA_START+1,7).getValues();
  const pasalBaru = ambilPasal(bacaan);
  // Bandingkan tanggal sebagai string DD/MM/YYYY agar konsisten
  const tglCari   = Utilities.formatDate(tglObj, 'Asia/Jakarta', 'dd/MM/yyyy');
  const idNum = Number(idPeserta);
  return data.some(function(row) {
    const idRow  = Number(row[COL_ID-1]);
    const tglRow = row[COL_TANGGAL-1];
    // Normalisasi: bisa Date object (kolom lama) atau string (kolom baru)
    let tglRowStr;
    if (tglRow instanceof Date) {
      tglRowStr = Utilities.formatDate(tglRow, 'Asia/Jakarta', 'dd/MM/yyyy');
    } else {
      const p = parseTanggal(tglRow.toString());
      tglRowStr = p ? Utilities.formatDate(p, 'Asia/Jakarta', 'dd/MM/yyyy') : '';
    }
    return idRow === idNum
        && tglRowStr === tglCari
        && ambilPasal(row[COL_BACAAN-1].toString()) === pasalBaru;
  });
}

function ambilPasal(teks) {
  if (!teks) return '';
  const m = teks.trim().match(/^\S+\s+(\d+)/);
  return m ? m[1] : teks.trim().toLowerCase();
}

function trim(v) { return (v || '').toString().trim(); }
function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
         .setMimeType(ContentService.MimeType.JSON);
}