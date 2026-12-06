/**
 * Jakartans Barbershop – Backend Google Apps Script
 * Cara pakai:
 * 1. Buka Google Spreadsheet baru > Extensions (Ekstensi) > Apps Script.
 * 2. Hapus isi default, tempel seluruh kode ini, lalu Save.
 * 3. Deploy > New deployment > jenis "Web app".
 *    Execute as: Me | Who has access: Anyone > Deploy > izinkan akses.
 * 4. Salin URL Web App (berakhiran /exec) ke GOOGLE_SCRIPT_URL di index.html.
 * 5. Setiap kali kode diubah: Deploy > Manage deployments > edit > New version.
 * Sheet "Pesanan" dan header dibuat otomatis. Jika sheet lama sudah ada,
 * kolom baru (Tipe_Layanan, Koordinat) ditambahkan di akhir header.
 *
 * Nomor tiket: Di Lokasi = LOK-001, Di Rumah = RMH-001 (hitungan terpisah).
 */
// Kosongkan jika script dibuat lewat Spreadsheet > Extensions > Apps Script.
// Isi dengan ID spreadsheet (bagian antara /d/ dan /edit pada URL) jika script dibuat di script.google.com.
const SPREADSHEET_ID = '';
const SHEET_NAME = 'Pesanan';
const HEADERS = ['ID_Tiket','Timestamp','Nama','No_WA','Paket_Layanan','Gaya_Rambut','Tanggal_Jam','Alamat_Lengkap','Link_Maps','Catatan','Status','Harga','Waktu_Selesai','Tipe_Layanan','Koordinat'];
const VALID_STATUS = ['Menunggu', 'Diproses', 'Selesai'];
const PREFIX = { 'Di Lokasi': 'LOK', 'Di Rumah': 'RMH' };

function getSheet_() {
  const ss = SPREADSHEET_ID ? SpreadsheetApp.openById(SPREADSHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Script belum terhubung ke Spreadsheet. Buka script lewat Spreadsheet > Extensions > Apps Script, atau isi SPREADSHEET_ID di bagian atas kode.');
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  const hr = sh.getRange(1, 1, 1, HEADERS.length);
  const cur = hr.getValues()[0];
  if (cur.join('|') !== HEADERS.join('|')) {
    hr.setValues([HEADERS]).setFontWeight('bold').setBackground('#1A1A1A').setFontColor('#D4AF37');
    sh.setFrozenRows(1);
    // Kolom teks agar nomor WA, jadwal, dan koordinat tidak diubah format
    ['B','D','G','M','O'].forEach(c => sh.getRange(c + ':' + c).setNumberFormat('@'));
  }
  return sh;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function rows_(sh) {
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, HEADERS.length).getValues().map(r => {
    const o = {};
    HEADERS.forEach((h, i) => o[h] = r[i] instanceof Date ? r[i].toISOString() : r[i]);
    return o;
  });
}

// GET ?action=list  |  GET ?action=update&id=LOK-001&status=Diproses|Selesai
function doGet(e) {
  try {
    const p = (e && e.parameter) || {};
    const action = p.action || 'list';
    const sh = getSheet_();
    if (action === 'list') return json_({ ok: true, orders: rows_(sh) });
    if (action === 'update') {
      if (VALID_STATUS.indexOf(p.status) < 0) return json_({ ok: false, error: 'Status tidak valid' });
      const lock = LockService.getScriptLock(); lock.waitLock(10000);
      try {
        const n = sh.getLastRow() - 1;
        if (n < 1) return json_({ ok: false, error: 'Tiket tidak ditemukan' });
        const ids = sh.getRange(2, 1, n, 1).getValues().map(r => r[0]);
        const idx = ids.indexOf(p.id);
        if (idx < 0) return json_({ ok: false, error: 'Tiket tidak ditemukan' });
        const row = idx + 2;
        sh.getRange(row, HEADERS.indexOf('Status') + 1).setValue(p.status);
        sh.getRange(row, HEADERS.indexOf('Waktu_Selesai') + 1).setValue(p.status === 'Selesai' ? new Date().toISOString() : '');
        return json_({ ok: true });
      } finally { lock.releaseLock(); }
    }
    return json_({ ok: false, error: 'Aksi tidak dikenal' });
  } catch (err) { return json_({ ok: false, error: String(err) }); }
}

// POST body JSON: { action: 'add', data: {...} }
function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    if (body.action !== 'add') return json_({ ok: false, error: 'Aksi tidak dikenal' });
    const d = body.data || {};
    const tipe = PREFIX[d.Tipe_Layanan] ? d.Tipe_Layanan : 'Di Lokasi';
    if (!d.Nama || !d.No_WA) return json_({ ok: false, error: 'Data tidak lengkap' });
    if (tipe === 'Di Rumah' && !d.Alamat_Lengkap) return json_({ ok: false, error: 'Alamat wajib untuk layanan Di Rumah' });
    const lock = LockService.getScriptLock(); lock.waitLock(10000);
    try {
      const sh = getSheet_();
      const pre = PREFIX[tipe];
      const n = sh.getLastRow() - 1;
      const ids = n > 0 ? sh.getRange(2, 1, n, 1).getValues().map(r => String(r[0])) : [];
      const max = ids.filter(x => x.indexOf(pre + '-') === 0).reduce((m, x) => Math.max(m, parseInt(x.split('-')[1], 10) || 0), 0);
      const id = pre + '-' + String(max + 1).padStart(3, '0');
      const home = tipe === 'Di Rumah';
      const order = {
        ID_Tiket: id, Timestamp: new Date().toISOString(), Nama: d.Nama, No_WA: String(d.No_WA),
        Paket_Layanan: d.Paket_Layanan || '', Gaya_Rambut: d.Gaya_Rambut || '', Tanggal_Jam: d.Tanggal_Jam || '',
        Alamat_Lengkap: home ? d.Alamat_Lengkap : '', Link_Maps: home ? (d.Link_Maps || '') : '', Catatan: d.Catatan || '',
        Status: 'Menunggu', Harga: Number(d.Harga) || 0, Waktu_Selesai: '',
        Tipe_Layanan: tipe, Koordinat: home ? (d.Koordinat || '') : ''
      };
      sh.appendRow(HEADERS.map(h => order[h]));
      return json_({ ok: true, order: order });
    } finally { lock.releaseLock(); }
  } catch (err) { return json_({ ok: false, error: String(err) }); }
}
