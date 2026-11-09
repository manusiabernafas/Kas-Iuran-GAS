/**
 * Kas & Iuran Warga — transparansi kas, cek iuran, dan panel bendahara.
 * Google Apps Script + Google Sheets. Dibuat oleh Papicode (papicode.id).
 *
 *   <url web app>             halaman publik: saldo kas, laporan, cek iuran
 *   <url web app>?page=admin  panel bendahara (password)
 */

var SH = { cfg: 'Pengaturan', warga: 'Warga', iuran: 'Iuran', kas: 'Kas' };
var KOL_WARGA = ['Kode', 'Nama', 'Blok/No', 'No WA', 'Iuran Khusus', 'Aktif'];
var KOL_IURAN = ['ID', 'Tanggal', 'Kode Warga', 'Periode', 'Jumlah', 'Metode', 'Catatan', 'Petugas'];
var KOL_KAS = ['ID', 'Tanggal', 'Jenis', 'Kategori', 'Keterangan', 'Jumlah', 'Petugas'];
var TZ = 'Asia/Jakarta';
var KATEGORI_KELUAR = ['Kebersihan', 'Keamanan', 'Listrik & Air', 'Perbaikan', 'Kegiatan', 'Sosial', 'Administrasi', 'Lainnya'];
var KATEGORI_MASUK = ['Donasi', 'Sewa Fasilitas', 'Kas Awal', 'Lainnya'];

// ========================= Web app =========================

function doGet(e) {
  var p = (e && e.parameter) || {};
  var page = p.page === 'admin' ? 'Admin' : 'Index';
  var t = HtmlService.createTemplateFromFile(page);
  t.urlApp = ScriptApp.getService().getUrl();
  var cfg = bacaPengaturan_();
  return t.evaluate()
    .setTitle((page === 'Admin' ? 'Bendahara · ' : 'Kas · ') + (cfg.nama_komunitas || 'Komunitas'))
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(nama) {
  return HtmlService.createHtmlOutputFromFile(nama).getContent();
}

// ========================= Setup =========================

function setup() {
  var ss = SpreadsheetApp.getActive();
  var cfg = ss.getSheetByName(SH.cfg) || ss.insertSheet(SH.cfg);
  if (cfg.getLastRow() === 0) {
    var isi = [
      ['Kunci', 'Nilai', 'Keterangan'],
      ['nama_komunitas', 'RT 05 / RW 03 Griya Asri', 'Nama RT, perumahan, masjid, atau komunitas'],
      ['alamat', 'Jl. Kenanga Raya, Sleman', 'Ditampilkan di halaman publik'],
      ['nama_bendahara', 'Bu Ratna', 'Nama bendahara'],
      ['wa_bendahara', '6281234567890', 'Nomor WA bendahara (format 62...)'],
      ['iuran_bulanan', '50000', 'Iuran default per bulan (angka)'],
      ['bulan_mulai', Utilities.formatDate(new Date(), TZ, 'yyyy') + '-01', 'Periode iuran pertama (yyyy-mm)'],
      ['info_pembayaran', 'Transfer BSI 7123456789 a.n. Ratna Sari, atau tunai ke bendahara.', 'Cara bayar iuran'],
      ['tampilkan_nama_publik', 'YA', 'YA = nama warga tampil di cek iuran publik'],
      ['password_admin', 'bendahara123', 'WAJIB DIGANTI. Untuk ?page=admin'],
    ];
    cfg.getRange(1, 1, isi.length, 3).setNumberFormat('@').setValues(isi);
    cfg.getRange('A1:C1').setFontWeight('bold').setBackground('#2b1d14').setFontColor('#ffffff');
    cfg.setFrozenRows(1);
  }
  [[SH.warga, KOL_WARGA, 'A:D'], [SH.iuran, KOL_IURAN, 'A:D'], [SH.kas, KOL_KAS, 'A:E']].forEach(function (s) {
    var sh = ss.getSheetByName(s[0]) || ss.insertSheet(s[0]);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, s[1].length).setValues([s[1]]).setFontWeight('bold').setBackground('#2b1d14').setFontColor('#ffffff');
      sh.setFrozenRows(1);
    }
    sh.getRange(s[2]).setNumberFormat('@'); // kode, tanggal, periode, no WA tetap teks
  });
  rahasia_();
  return 'Setup selesai. Isi sheet Pengaturan & Warga, lalu Deploy sebagai Web app.';
}

// ========================= Data dasar =========================

function bacaPengaturan_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.cfg);
  var cfg = {};
  if (!sh || sh.getLastRow() < 2) return cfg;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) {
    if (r[0]) cfg[String(r[0]).trim()] = r[1] instanceof Date ? Utilities.formatDate(r[1], TZ, 'yyyy-MM') : String(r[1]).trim();
  });
  return cfg;
}

function baris_(nama, kolom) {
  var sh = SpreadsheetApp.getActive().getSheetByName(nama);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, kolom).getValues();
}

function iuranDefault_() { return Math.max(0, Number(bacaPengaturan_().iuran_bulanan) || 0); }

function bacaWarga_() {
  var def = iuranDefault_();
  return baris_(SH.warga, KOL_WARGA.length).filter(function (r) { return r[0] && r[1]; }).map(function (r) {
    return {
      kode: String(r[0]).trim().toUpperCase(), nama: String(r[1]).trim(), blok: String(r[2] || ''),
      wa: String(r[3] || '').replace(/\D/g, ''), iuran: Number(r[4]) > 0 ? Number(r[4]) : def,
      aktif: String(r[5] || 'YA').toUpperCase() !== 'TIDAK',
    };
  });
}

function bacaIuran_() {
  return baris_(SH.iuran, KOL_IURAN.length).filter(function (r) { return r[0]; }).map(function (r) {
    return { id: String(r[0]), tanggal: String(r[1]), kode: String(r[2]).toUpperCase(), periode: String(r[3]), jumlah: Number(r[4]) || 0, metode: String(r[5] || ''), catatan: String(r[6] || ''), petugas: String(r[7] || '') };
  });
}

function bacaKas_() {
  return baris_(SH.kas, KOL_KAS.length).filter(function (r) { return r[0]; }).map(function (r) {
    return { id: String(r[0]), tanggal: String(r[1]), jenis: String(r[2]).toUpperCase(), kategori: String(r[3] || ''), keterangan: String(r[4] || ''), jumlah: Number(r[5]) || 0, petugas: String(r[6] || '') };
  });
}

function hari_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function bulanIni_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM'); }

/** Daftar periode yyyy-MM dari bulan_mulai sampai bulan ini. */
function daftarPeriode_() {
  var mulai = String(bacaPengaturan_().bulan_mulai || bulanIni_()).slice(0, 7);
  var akhir = bulanIni_(), out = [];
  var y = +mulai.slice(0, 4), m = +mulai.slice(5, 7);
  if (!y || !m) return [akhir];
  while (out.length < 120) {
    var p = y + '-' + ('0' + m).slice(-2);
    if (p > akhir) break;
    out.push(p);
    m++; if (m > 12) { m = 1; y++; }
  }
  return out.length ? out : [akhir];
}

function idBaru_(awalan) {
  return awalan + '-' + Utilities.formatDate(new Date(), TZ, 'yyMMddHHmmss') + '-' + Math.floor(Math.random() * 900 + 100);
}

// ========================= Publik =========================

/** Ringkasan kas yang boleh dilihat semua warga. */
function getPublik() {
  var cfg = bacaPengaturan_();
  var iuran = bacaIuran_(), kas = bacaKas_();
  var masuk = 0, keluar = 0, bulan = {}, bi = bulanIni_();
  var periode = daftarPeriode_().slice(-6);
  periode.forEach(function (p) { bulan[p] = { masuk: 0, keluar: 0 }; });

  iuran.forEach(function (x) {
    masuk += x.jumlah;
    var b = x.tanggal.slice(0, 7); if (bulan[b]) bulan[b].masuk += x.jumlah;
  });
  kas.forEach(function (x) {
    var b = x.tanggal.slice(0, 7);
    if (x.jenis === 'KELUAR') { keluar += x.jumlah; if (bulan[b]) bulan[b].keluar += x.jumlah; }
    else { masuk += x.jumlah; if (bulan[b]) bulan[b].masuk += x.jumlah; }
  });

  // Riwayat gabungan: pengeluaran detail, iuran diringkas per hari (privasi)
  var iuranHarian = {};
  iuran.forEach(function (x) { iuranHarian[x.tanggal] = (iuranHarian[x.tanggal] || 0) + x.jumlah; });
  var riwayat = kas.map(function (x) { return { tanggal: x.tanggal, jenis: x.jenis, judul: x.keterangan || x.kategori, kategori: x.kategori, jumlah: x.jumlah }; })
    .concat(Object.keys(iuranHarian).map(function (t) { return { tanggal: t, jenis: 'MASUK', judul: 'Iuran warga', kategori: 'Iuran', jumlah: iuranHarian[t] }; }))
    .sort(function (a, b) { return a.tanggal < b.tanggal ? 1 : -1; }).slice(0, 12);

  var warga = bacaWarga_().filter(function (w) { return w.aktif; });
  var lunasBulanIni = {};
  iuran.forEach(function (x) { if (x.periode === bi) lunasBulanIni[x.kode] = true; });
  var perKategori = {};
  kas.forEach(function (x) { if (x.jenis === 'KELUAR') perKategori[x.kategori || 'Lainnya'] = (perKategori[x.kategori || 'Lainnya'] || 0) + x.jumlah; });

  return {
    nama: cfg.nama_komunitas || 'Komunitas', alamat: cfg.alamat || '', bendahara: cfg.nama_bendahara || '',
    waBendahara: String(cfg.wa_bendahara || '').replace(/\D/g, ''), infoBayar: cfg.info_pembayaran || '',
    iuranBulanan: iuranDefault_(), saldo: masuk - keluar, masuk: masuk, keluar: keluar,
    bulanIni: bi, grafik: periode.map(function (p) { return { periode: p, masuk: bulan[p].masuk, keluar: bulan[p].keluar }; }),
    riwayat: riwayat, jumlahWarga: warga.length,
    lunasBulanIni: warga.filter(function (w) { return lunasBulanIni[w.kode]; }).length,
    pengeluaranKategori: Object.keys(perKategori).map(function (k) { return { kategori: k, jumlah: perKategori[k] }; }).sort(function (a, b) { return b.jumlah - a.jumlah; }),
    tampilNama: String(cfg.tampilkan_nama_publik || 'YA').toUpperCase() === 'YA',
    daftarWarga: String(cfg.tampilkan_nama_publik || 'YA').toUpperCase() === 'YA'
      ? warga.map(function (w) { return { kode: w.kode, label: w.nama + (w.blok ? ' · ' + w.blok : '') }; }) : [],
  };
}

/** Warga mengecek status iurannya: kode warga + 4 digit terakhir WA. */
function cekIuran(kode, wa4) {
  kode = String(kode || '').trim().toUpperCase();
  wa4 = String(wa4 || '').replace(/\D/g, '');
  if (!kode || wa4.length !== 4) throw new Error('Pilih nama/kode warga dan isi 4 digit terakhir nomor WA.');
  var cache = CacheService.getScriptCache(), kunci = 'cek_' + kode, coba = Number(cache.get(kunci) || 0);
  if (coba >= 6) throw new Error('Terlalu banyak percobaan. Coba lagi 15 menit lagi.');
  var w = bacaWarga_().filter(function (x) { return x.kode === kode; })[0];
  if (!w || w.wa.slice(-4) !== wa4) {
    cache.put(kunci, String(coba + 1), 900);
    throw new Error('Data tidak cocok. Periksa pilihan nama dan nomor WA.');
  }
  return statusWarga_(w, bacaIuran_());
}

function statusWarga_(w, iuran) {
  var bayar = {};
  iuran.forEach(function (x) { if (x.kode === w.kode) bayar[x.periode] = { tanggal: x.tanggal, jumlah: x.jumlah, metode: x.metode }; });
  var periode = daftarPeriode_();
  var tunggak = periode.filter(function (p) { return !bayar[p]; });
  return {
    kode: w.kode, nama: w.nama, blok: w.blok, iuran: w.iuran,
    bulan: periode.map(function (p) { return { periode: p, lunas: !!bayar[p], tanggal: bayar[p] ? bayar[p].tanggal : '', jumlah: bayar[p] ? bayar[p].jumlah : 0 }; }),
    tunggakan: tunggak.length, totalTunggakan: tunggak.length * w.iuran,
  };
}

// ========================= Token admin =========================

function rahasia_() {
  var props = PropertiesService.getScriptProperties();
  var r = props.getProperty('RAHASIA');
  if (!r) { r = Utilities.getUuid() + Utilities.getUuid(); props.setProperty('RAHASIA', r); }
  return r;
}

function tanda_(isi) {
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(isi + '|' + bacaPengaturan_().password_admin, rahasia_()));
}

function masukAdmin(password) {
  var cache = CacheService.getScriptCache(), gagal = Number(cache.get('gagal_admin') || 0);
  if (gagal >= 8) throw new Error('Terlalu banyak percobaan salah. Tunggu 15 menit.');
  var benar = bacaPengaturan_().password_admin;
  if (!benar || String(password || '') !== benar) { cache.put('gagal_admin', String(gagal + 1), 900); throw new Error('Password salah.'); }
  cache.remove('gagal_admin');
  var isi = 'admin.' + (Date.now() + 12 * 3600000);
  return isi + '.' + tanda_(isi);
}

// Password ikut ditandatangani: ganti password di sheet = semua sesi lama batal
function cek_(token) {
  var b = String(token || '').split('.');
  if (b.length !== 3 || b[0] !== 'admin') throw new Error('Sesi tidak valid. Silakan masuk lagi.');
  if (Number(b[1]) < Date.now()) throw new Error('Sesi berakhir. Silakan masuk lagi.');
  if (tanda_(b[0] + '.' + b[1]) !== b[2]) throw new Error('Sesi tidak valid. Silakan masuk lagi.');
}

// ========================= Panel bendahara =========================

function getAdmin(token) {
  cek_(token);
  var pub = getPublik(), iuran = bacaIuran_(), periode = daftarPeriode_();
  var warga = bacaWarga_().filter(function (w) { return w.aktif; });
  var rekap = warga.map(function (w) {
    var s = statusWarga_(w, iuran);
    return { kode: w.kode, nama: w.nama, blok: w.blok, wa: w.wa, iuran: w.iuran, lunas: s.bulan.map(function (b) { return b.lunas; }), tunggakan: s.tunggakan, totalTunggakan: s.totalTunggakan };
  });
  var kas = bacaKas_().sort(function (a, b) { return a.tanggal < b.tanggal ? 1 : -1; });
  var iuranTerbaru = iuran.slice().sort(function (a, b) { return (a.tanggal + a.id) < (b.tanggal + b.id) ? 1 : -1; }).slice(0, 15).map(function (x) {
    var w = warga.filter(function (y) { return y.kode === x.kode; })[0];
    return { id: x.id, tanggal: x.tanggal, nama: w ? w.nama : x.kode, periode: x.periode, jumlah: x.jumlah, metode: x.metode };
  });
  return {
    publik: pub, periode: periode, rekap: rekap, kas: kas.slice(0, 50), iuranTerbaru: iuranTerbaru,
    kategoriKeluar: KATEGORI_KELUAR, kategoriMasuk: KATEGORI_MASUK,
    totalTunggakan: rekap.reduce(function (s, r) { return s + r.totalTunggakan; }, 0),
    wargaMenunggak: rekap.filter(function (r) { return r.tunggakan > 0; }).length,
  };
}

/** Catat iuran beberapa bulan sekaligus untuk satu warga. */
function catatIuran(token, data) {
  cek_(token);
  var kode = String(data.kode || '').toUpperCase();
  var w = bacaWarga_().filter(function (x) { return x.kode === kode; })[0];
  if (!w) throw new Error('Warga tidak ditemukan.');
  var valid = daftarPeriode_();
  var bulan = (data.periode || []).map(String).filter(function (p) { return /^\d{4}-\d{2}$/.test(p); });
  if (!bulan.length) throw new Error('Pilih minimal satu bulan.');
  var jumlah = Number(data.jumlah) > 0 ? Math.round(Number(data.jumlah)) : w.iuran;
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sudah = {};
    bacaIuran_().forEach(function (x) { if (x.kode === kode) sudah[x.periode] = true; });
    var baru = bulan.filter(function (p) { return !sudah[p]; });
    if (!baru.length) throw new Error('Semua bulan yang dipilih sudah lunas.');
    var sh = SpreadsheetApp.getActive().getSheetByName(SH.iuran);
    var rows = baru.map(function (p, i) {
      return [idBaru_('IU') + i, hari_(), kode, p, jumlah, String(data.metode || 'Tunai').slice(0, 20), String(data.catatan || '').slice(0, 100), 'Bendahara'];
    });
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, KOL_IURAN.length).setValues(rows);
    SpreadsheetApp.flush();
    return { tercatat: baru.length, dilewati: bulan.length - baru.length, total: baru.length * jumlah, luarPeriode: baru.filter(function (p) { return valid.indexOf(p) < 0; }).length };
  } finally {
    lock.releaseLock();
  }
}

function catatKas(token, data) {
  cek_(token);
  var jenis = String(data.jenis || '').toUpperCase();
  if (jenis !== 'MASUK' && jenis !== 'KELUAR') throw new Error('Jenis transaksi tidak valid.');
  var jumlah = Math.round(Number(data.jumlah));
  if (!(jumlah > 0) || jumlah > 1e10) throw new Error('Jumlah harus lebih dari 0.');
  var ket = String(data.keterangan || '').trim().slice(0, 120);
  if (ket.length < 3) throw new Error('Isi keterangan transaksi.');
  var tgl = /^\d{4}-\d{2}-\d{2}$/.test(String(data.tanggal)) ? String(data.tanggal) : hari_();
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    SpreadsheetApp.getActive().getSheetByName(SH.kas).appendRow([idBaru_('KS'), tgl, jenis, String(data.kategori || 'Lainnya').slice(0, 40), ket, jumlah, 'Bendahara']);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return true;
}

function hapusTransaksi(token, id) {
  cek_(token);
  id = String(id || '');
  var nama = /^IU-/.test(id) ? SH.iuran : /^KS-/.test(id) ? SH.kas : null;
  if (!nama) throw new Error('ID tidak valid.');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = SpreadsheetApp.getActive().getSheetByName(nama);
    var ids = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues() : [];
    for (var i = 0; i < ids.length; i++) {
      if (String(ids[i][0]) === id) { sh.deleteRow(i + 2); SpreadsheetApp.flush(); return true; }
    }
    throw new Error('Transaksi tidak ditemukan.');
  } finally {
    lock.releaseLock();
  }
}

/** CSV laporan kas (aman dibuka di Excel). */
function eksporKas(token) {
  cek_(token);
  var sel = function (v) { var s = String(v == null ? '' : v); if (/^[=+\-@]/.test(s)) s = "'" + s; return '"' + s.replace(/"/g, '""') + '"'; };
  var warga = {}; bacaWarga_().forEach(function (w) { warga[w.kode] = w.nama; });
  var out = [['Tanggal', 'Jenis', 'Kategori', 'Keterangan', 'Jumlah'].map(sel).join(';')];
  var semua = bacaKas_().map(function (x) { return [x.tanggal, x.jenis, x.kategori, x.keterangan, x.jumlah]; })
    .concat(bacaIuran_().map(function (x) { return [x.tanggal, 'MASUK', 'Iuran', 'Iuran ' + x.periode + ' - ' + (warga[x.kode] || x.kode), x.jumlah]; }));
  semua.sort(function (a, b) { return a[0] < b[0] ? -1 : 1; }).forEach(function (r) { out.push(r.map(sel).join(';')); });
  return out.join('\r\n');
}

// ========================= Data contoh =========================

function buatDataContoh() {
  setup();
  var ss = SpreadsheetApp.getActive();
  var nama = ['Pak Budi', 'Bu Sari', 'Pak Joko', 'Bu Wati', 'Pak Andi', 'Bu Lina', 'Pak Rahmat', 'Bu Dewi', 'Pak Agus', 'Bu Yuni', 'Pak Hendra', 'Bu Rina', 'Pak Teguh', 'Bu Maya', 'Pak Fajar', 'Bu Nisa', 'Pak Dimas', 'Bu Tika', 'Pak Wahyu', 'Bu Ani', 'Pak Rudi', 'Bu Eka', 'Pak Yoga', 'Bu Fitri'];
  var warga = nama.map(function (n, i) {
    return ['W' + ('0' + (i + 1)).slice(-2), n, 'Blok ' + 'ABC'.charAt(i % 3) + '-' + (i + 1), '6281' + (200000000 + i * 3571), i === 4 ? 75000 : '', 'YA'];
  });
  ss.getSheetByName(SH.warga).getRange(2, 1, warga.length, KOL_WARGA.length).setValues(warga);
  var cfgSh = ss.getSheetByName(SH.cfg);
  var y = +bulanIni_().slice(0, 4), m = +bulanIni_().slice(5, 7) - 5; if (m < 1) { m += 12; y--; }
  cfgSh.getRange(7, 2).setValue(y + '-' + ('0' + m).slice(-2));
  var periode = daftarPeriode_(), rows = [], n = 0;
  warga.forEach(function (w, i) {
    var lunasSampai = periode.length - (i % 5 === 0 ? 3 : i % 3 === 0 ? 1 : 0);
    periode.slice(0, lunasSampai).forEach(function (p) {
      rows.push(['IU-CONTOH-' + (n++), p + '-' + ('0' + (3 + (i % 20))).slice(-2), w[0], p, w[4] || 50000, i % 2 ? 'Transfer' : 'Tunai', '', 'Bendahara']);
    });
  });
  ss.getSheetByName(SH.iuran).getRange(2, 1, rows.length, KOL_IURAN.length).setValues(rows);
  var kas = [], k = 0;
  periode.forEach(function (p, i) {
    kas.push(['KS-CONTOH-' + (k++), p + '-05', 'KELUAR', 'Kebersihan', 'Gaji petugas sampah', 400000, 'Bendahara']);
    kas.push(['KS-CONTOH-' + (k++), p + '-10', 'KELUAR', 'Keamanan', 'Honor ronda malam', 300000, 'Bendahara']);
    kas.push(['KS-CONTOH-' + (k++), p + '-20', 'KELUAR', 'Listrik & Air', 'Listrik lampu jalan & pos', 85000 + i * 4000, 'Bendahara']);
    if (i % 2 === 0) kas.push(['KS-CONTOH-' + (k++), p + '-24', 'KELUAR', 'Kegiatan', i === 4 ? 'Lomba 17-an' : 'Kerja bakti & konsumsi', 250000 + i * 30000, 'Bendahara']);
    if (i === 1) kas.push(['KS-CONTOH-' + (k++), p + '-15', 'MASUK', 'Donasi', 'Donasi warga untuk perbaikan pos', 750000, 'Bendahara']);
    if (i === 3) kas.push(['KS-CONTOH-' + (k++), p + '-18', 'KELUAR', 'Perbaikan', 'Cat ulang pos ronda', 520000, 'Bendahara']);
  });
  kas.unshift(['KS-CONTOH-AWAL', periode[0] + '-01', 'MASUK', 'Kas Awal', 'Saldo kas dari kepengurusan lama', 2500000, 'Bendahara']);
  ss.getSheetByName(SH.kas).getRange(2, 1, kas.length, KOL_KAS.length).setValues(kas);
  return warga.length + ' warga, ' + rows.length + ' iuran, ' + kas.length + ' transaksi kas contoh ditambahkan.';
}
