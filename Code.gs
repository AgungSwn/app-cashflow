// ===== APLIKASI CASHFLOW HARIAN =====
const SH_TRX = 'Transaksi';
const SH_SET = 'Pengaturan';
const TABUNGAN = ['Haji', 'Pendidikan', 'Umum'];
const SODAQOH_PERSEN = 0.10;
const HEAD_SET = ['Pendapatan', 'Kelompok Pendapatan', 'Pengeluaran', 'Kelompok Pengeluaran'];

function doGet() {
  setup_();
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Cashflow Harian')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL); // agar bisa dibungkus GitHub Pages
}

function setup_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let t = ss.getSheetByName(SH_TRX);
  if (!t) {
    t = ss.insertSheet(SH_TRX);
    t.appendRow(['ID', 'Tanggal', 'Jenis', 'Kategori', 'Keterangan', 'Jumlah']);
    t.getRange('B:B').setNumberFormat('@');
    t.getRange('1:1').setFontWeight('bold').setBackground('#3f8fa6').setFontColor('#fff');
    t.setFrozenRows(1);
  }
  let s = ss.getSheetByName(SH_SET);
  if (!s) {
    s = ss.insertSheet(SH_SET);
    s.appendRow(HEAD_SET);
    const p = [['Gaji', 'Pendapatan Tetap'], ['Usaha', 'Usaha'], ['Lainnya', 'Lainnya']];
    const k = [['Makan', 'Kebutuhan Pokok'], ['Listrik & Air', 'Kebutuhan Pokok'], ['Transport', 'Transportasi'], ['Pulsa & Internet', 'Komunikasi'], ['Lainnya', 'Lainnya']];
    for (let i = 0; i < 5; i++) s.appendRow([(p[i] || ['', ''])[0], (p[i] || ['', ''])[1], k[i][0], k[i][1]]);
    s.getRange('1:1').setFontWeight('bold').setBackground('#3f8fa6').setFontColor('#fff');
  }
}

// Tata letak baru: A Pendapatan | B Kelompok Pendapatan | C Pengeluaran | D Kelompok Pengeluaran
// Tata letak lama (2 kolom: Pendapatan | Pengeluaran) tetap terbaca, kelompoknya kosong.
function getSettings_() {
  const v = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_SET).getDataRange().getValues();
  const baru = String(v[0][1] || '').indexOf('Kelompok') === 0;
  const pend = [], peng = [];
  for (let i = 1; i < v.length; i++) {
    const r = v[i];
    if (baru) {
      if (r[0]) pend.push({ n: String(r[0]), g: String(r[1] || '') });
      if (r[2]) peng.push({ n: String(r[2]), g: String(r[3] || '') });
    } else {
      if (r[0]) pend.push({ n: String(r[0]), g: '' });
      if (r[1]) peng.push({ n: String(r[1]), g: '' });
    }
  }
  const az = (a, b) => a.n.localeCompare(b.n, 'id', { sensitivity: 'base' });
  return { pendapatan: pend.sort(az), pengeluaran: peng.sort(az) };
}

function tgl_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return String(v);
}

// bulan format 'yyyy-MM'
function getData(bulan) {
  setup_();
  const v = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_TRX).getDataRange().getValues();
  const list = [];
  const tab = { Haji: 0, Pendidikan: 0, Umum: 0 };
  let pend = 0, peng = 0, tabBulan = 0;
  for (let i = 1; i < v.length; i++) {
    const r = v[i];
    if (!r[0]) continue;
    const tgl = tgl_(r[1]), jenis = String(r[2]), jml = Number(r[5]) || 0;
    if (jenis === 'Tabungan') tab[r[3]] = (tab[r[3]] || 0) + jml; // saldo sepanjang waktu
    if (tgl.substring(0, 7) !== bulan) continue;
    list.push({ id: String(r[0]), tanggal: tgl, jenis: jenis, kategori: String(r[3]), ket: String(r[4]), jumlah: jml });
    if (jenis === 'Pendapatan') pend += jml;
    else if (jenis === 'Pengeluaran') peng += jml;
    else if (jenis === 'Tabungan') tabBulan += jml;
  }
  // urut abjad kategori, lalu tanggal terbaru
  list.sort((a, b) => String(a.kategori).localeCompare(String(b.kategori), 'id', { sensitivity: 'base' }) || b.tanggal.localeCompare(a.tanggal));
  const sodaqoh = Math.round(pend * SODAQOH_PERSEN);
  return {
    settings: getSettings_(),
    list: list,
    ringkas: {
      pendapatan: pend, sodaqoh: sodaqoh, bersih: pend - sodaqoh,
      pengeluaran: peng, tabunganBulan: tabBulan,
      saldo: pend - sodaqoh - peng - tabBulan
    },
    tabungan: tab
  };
}

function tambah(o) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_TRX);
  const jml = Number(o.jumlah);
  if (!o.tanggal || !o.jenis || !o.kategori || !(jml > 0)) throw new Error('Data belum lengkap');
  const baris = sh.getLastRow() + 1;
  sh.getRange(baris, 2).setNumberFormat('@'); // tanggal tetap teks
  sh.getRange(baris, 1, 1, 6).setValues([[Utilities.getUuid(), String(o.tanggal), String(o.jenis), String(o.kategori), String(o.ket || ''), jml]]);
  return true;
}

function hapus(id) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_TRX);
  const v = sh.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) if (v[i][0] === id) { sh.deleteRow(i + 1); return true; }
  return false;
}

// pend & peng: array objek {n: nama, g: kelompok}
function simpanPengaturan(pend, peng) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SH_SET);
  const az = (a, b) => a.n.localeCompare(b.n, 'id', { sensitivity: 'base' });
  pend = pend.slice().sort(az); peng = peng.slice().sort(az);
  sh.clear();
  const n = Math.max(pend.length, peng.length, 1);
  const rows = [HEAD_SET];
  for (let i = 0; i < n; i++) {
    const a = pend[i] || { n: '', g: '' }, b = peng[i] || { n: '', g: '' };
    rows.push([a.n, a.g, b.n, b.g]);
  }
  sh.getRange(1, 1, rows.length, 4).setValues(rows);
  sh.getRange('1:1').setFontWeight('bold').setBackground('#3f8fa6').setFontColor('#fff');
  return true;
}
