/**
 * Donasi Transparan — program galang dana, donasi dengan kode unik, verifikasi, laporan penyaluran terbuka.
 * Google Apps Script + Google Sheets. Dibuat oleh Papicode (papicode.id).
 *
 *   <url web app>               halaman publik: program, donasi, laporan keuangan, cek donasi
 *   <url web app>?p=KODE        langsung membuka satu program
 *   <url web app>?page=admin    panel pengurus (password)
 */

var SH = { cfg: 'Pengaturan', prog: 'Program', don: 'Donasi', salur: 'Penyaluran' };
var KOL_PROG = ['Kode', 'Judul', 'Kategori', 'Target', 'Mulai', 'Deadline', 'Lokasi', 'Ringkasan', 'Cerita', 'Status'];
var KOL_DON = ['ID', 'Waktu', 'Program', 'Nama', 'Anonim', 'No HP', 'Nominal', 'Kode Unik', 'Total Transfer', 'Metode', 'Pesan', 'Status', 'Diverifikasi'];
var KOL_SAL = ['ID', 'Tanggal', 'Program', 'Judul', 'Jumlah', 'Keterangan', 'Bukti'];
var TZ = 'Asia/Jakarta';
var HURUF = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';

function doGet(e) {
  var p = (e && e.parameter) || {};
  var page = p.page === 'admin' ? 'Admin' : 'Index';
  var t = HtmlService.createTemplateFromFile(page);
  t.urlApp = ScriptApp.getService().getUrl();
  t.progAwal = String(p.p || '').replace(/[^A-Za-z0-9-]/g, '').slice(0, 20);
  var cfg = bacaPengaturan_();
  return t.evaluate()
    .setTitle((page === 'Admin' ? 'Pengurus · ' : 'Donasi · ') + (cfg.nama_lembaga || 'Lembaga'))
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(nama) { return HtmlService.createHtmlOutputFromFile(nama).getContent(); }

// ========================= Setup =========================

function setup() {
  var ss = SpreadsheetApp.getActive();
  var cfg = ss.getSheetByName(SH.cfg) || ss.insertSheet(SH.cfg);
  if (cfg.getLastRow() === 0) {
    var isi = [
      ['Kunci', 'Nilai', 'Keterangan'],
      ['nama_lembaga', 'Rumah Peduli Ciliwung', 'Nama lembaga / komunitas / masjid'],
      ['tagline', 'Bantu tetangga, laporkan setiap rupiah.', 'Kalimat pendek di halaman depan'],
      ['kota', 'Jakarta Timur', 'Kota'],
      ['wa_admin', '6281234567890', 'Nomor WA pengurus (format 62...)'],
      ['rekening', 'BSI 7123456789 a.n. Rumah Peduli Ciliwung; BCA 5260123456 a.n. Rumah Peduli Ciliwung', 'Rekening tujuan, pisahkan titik koma'],
      ['minimal_donasi', '10000', 'Minimal donasi (Rp)'],
      ['batas_bayar_jam', '48', 'Donasi yang belum ditransfer kedaluwarsa setelah sekian jam'],
      ['password_admin', 'admin123', 'WAJIB DIGANTI. Untuk ?page=admin'],
    ];
    cfg.getRange(1, 1, isi.length, 3).setNumberFormat('@').setValues(isi);
    cfg.getRange('A1:C1').setFontWeight('bold').setBackground('#111111').setFontColor('#ff5a1f');
    cfg.setFrozenRows(1);
  }
  [[SH.prog, KOL_PROG], [SH.don, KOL_DON], [SH.salur, KOL_SAL]].forEach(function (h) {
    var sh = ss.getSheetByName(h[0]) || ss.insertSheet(h[0]);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, h[1].length).setValues([h[1]]).setFontWeight('bold').setBackground('#111111').setFontColor('#ff5a1f');
      sh.setFrozenRows(1);
    }
  });
  ss.getSheetByName(SH.prog).getRange('A:C').setNumberFormat('@');
  ss.getSheetByName(SH.prog).getRange('E:J').setNumberFormat('@');
  ss.getSheetByName(SH.don).getRange('A:F').setNumberFormat('@');
  ss.getSheetByName(SH.don).getRange('J:M').setNumberFormat('@');
  ss.getSheetByName(SH.salur).getRange('A:D').setNumberFormat('@');
  ss.getSheetByName(SH.salur).getRange('F:G').setNumberFormat('@');
  rahasia_();
  return 'Setup selesai. Isi Pengaturan dan Program, lalu Deploy sebagai Web app.';
}

// ========================= Data =========================

function bacaPengaturan_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.cfg), cfg = {};
  if (!sh || sh.getLastRow() < 2) return cfg;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) { if (r[0]) cfg[String(r[0]).trim()] = teks_(r[1]); });
  return cfg;
}

function teks_(v) {
  if (v instanceof Date) return v.getFullYear() < 1901 ? Utilities.formatDate(v, TZ, 'HH:mm') : Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  return String(v == null ? '' : v).trim();
}

function bacaProgram_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.prog);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, KOL_PROG.length).getValues().map(function (r, i) {
    var st = teks_(r[9]);
    return { baris: i + 2, kode: teks_(r[0]).toUpperCase(), judul: teks_(r[1]), kategori: teks_(r[2]) || 'Umum', target: Number(r[3]) || 0, mulai: teks_(r[4]), deadline: teks_(r[5]),
      lokasi: teks_(r[6]), ringkasan: teks_(r[7]), cerita: teks_(r[8]), status: ['Aktif', 'Selesai', 'Ditutup'].indexOf(st) >= 0 ? st : 'Aktif' };
  }).filter(function (p) { return p.kode && p.judul; });
}

function bacaDonasi_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.don);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, KOL_DON.length).getValues().map(function (r, i) {
    return { baris: i + 2, id: teks_(r[0]), waktu: teks_(r[1]), prog: teks_(r[2]), nama: teks_(r[3]), anonim: String(r[4]).toUpperCase() === 'YA', hp: teks_(r[5]), nominal: Number(r[6]) || 0,
      unik: Number(r[7]) || 0, total: Number(r[8]) || 0, metode: teks_(r[9]), pesan: teks_(r[10]), status: teks_(r[11]) || 'Menunggu', verif: teks_(r[12]) };
  }).filter(function (d) { return d.id; });
}

function bacaSalur_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.salur);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, KOL_SAL.length).getValues().map(function (r, i) {
    return { baris: i + 2, id: teks_(r[0]), tanggal: teks_(r[1]), prog: teks_(r[2]), judul: teks_(r[3]), jumlah: Number(r[4]) || 0, ket: teks_(r[5]), bukti: teks_(r[6]) };
  }).filter(function (s) { return s.id; });
}

function hariIni_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function sekarang_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'); }
function tambahHari_(tgl, n) { return Utilities.formatDate(new Date(new Date(tgl + 'T12:00:00+07:00').getTime() + n * 86400000), TZ, 'yyyy-MM-dd'); }
function selisihHari_(a, b) { return Math.round((new Date(b + 'T12:00:00+07:00') - new Date(a + 'T12:00:00+07:00')) / 86400000); }
function waktuMs_(s) { return new Date(String(s).replace(' ', 'T') + ':00+07:00').getTime(); }
function bersih_(v, maks) { return String(v == null ? '' : v).replace(/[\u0000-\u001f<>]/g, '').replace(/\s+/g, ' ').trim().slice(0, maks); }
function acakKode_(n) { var s = ''; for (var i = 0; i < n; i++) s += HURUF.charAt(Math.floor(Math.random() * HURUF.length)); return s; }
function rp_(n) { return 'Rp' + String(Math.round(n)).replace(/\B(?=(\d{3})+(?!\d))/g, '.'); }
function urlAman_(u) { u = String(u || '').trim(); return /^https:\/\/[^\s"'<>]{4,300}$/.test(u) ? u : ''; }

/** Donasi menunggu dianggap kedaluwarsa setelah batas jam; tidak ikut memblok kode unik. */
function kedaluwarsa_(d, cfg) { return d.status === 'Menunggu' && Date.now() - waktuMs_(d.waktu) > Math.max(1, Number(cfg.batas_bayar_jam) || 48) * 3600000; }

function rekapProgram_(p, don, sal, hari) {
  var masuk = don.filter(function (d) { return d.prog === p.kode && d.status === 'Diterima'; });
  var keluar = sal.filter(function (s) { return s.prog === p.kode; });
  var terkumpul = masuk.reduce(function (a, d) { return a + d.total; }, 0), salur = keluar.reduce(function (a, s) { return a + s.jumlah; }, 0);
  var aktif = p.status === 'Aktif' && (!p.deadline || p.deadline >= hari);
  return {
    kode: p.kode, judul: p.judul, kategori: p.kategori, target: p.target, mulai: p.mulai, deadline: p.deadline, lokasi: p.lokasi, ringkasan: p.ringkasan,
    status: aktif ? 'Aktif' : (p.status === 'Aktif' ? 'Selesai' : p.status), bukaDonasi: aktif,
    terkumpul: terkumpul, tersalur: salur, saldo: terkumpul - salur, donatur: masuk.length,
    persen: p.target ? Math.min(100, Math.round(terkumpul / p.target * 100)) : null, sisaHari: p.deadline ? selisihHari_(hari, p.deadline) : null,
  };
}

// ========================= Publik =========================

function getBeranda() {
  var cfg = bacaPengaturan_(), hari = hariIni_(), don = bacaDonasi_(), sal = bacaSalur_();
  var prog = bacaProgram_().filter(function (p) { return p.status !== 'Ditutup'; }).map(function (p) { return rekapProgram_(p, don, sal, hari); })
    .sort(function (a, b) { return (b.bukaDonasi - a.bukaDonasi) || ((a.sisaHari == null ? 9999 : a.sisaHari) - (b.sisaHari == null ? 9999 : b.sisaHari)); });
  var terima = don.filter(function (d) { return d.status === 'Diterima'; });
  var nmProg = {}; prog.forEach(function (p) { nmProg[p.kode] = p.judul; });
  return {
    nama: cfg.nama_lembaga || 'Lembaga', tagline: cfg.tagline || '', kota: cfg.kota || '', wa: String(cfg.wa_admin || '').replace(/\D/g, ''), minimal: Math.max(1000, Number(cfg.minimal_donasi) || 10000),
    rekening: String(cfg.rekening || '').split(';').map(function (s) { return s.trim(); }).filter(String), hariIni: hari,
    angka: {
      terkumpul: terima.reduce(function (a, d) { return a + d.total; }, 0), tersalur: sal.filter(function (s) { return nmProg[s.prog]; }).reduce(function (a, s) { return a + s.jumlah; }, 0),
      donatur: terima.map(function (d) { return d.hp; }).filter(function (h, i, a) { return a.indexOf(h) === i; }).length, program: prog.filter(function (p) { return p.bukaDonasi; }).length,
    },
    program: prog,
    terbaru: terima.filter(function (d) { return nmProg[d.prog]; }).sort(function (a, b) { return a.verif < b.verif ? 1 : -1; }).slice(0, 10).map(function (d) { return donaturPublik_(d, nmProg); }),
    salurTerbaru: sal.filter(function (s) { return nmProg[s.prog]; }).sort(function (a, b) { return a.tanggal < b.tanggal ? 1 : -1; }).slice(0, 6).map(function (s) { return { tanggal: s.tanggal, program: nmProg[s.prog], judul: s.judul, jumlah: s.jumlah }; }),
  };
}

/** Data donatur publik: tanpa nomor HP; nama disembunyikan jika memilih anonim. */
function donaturPublik_(d, nmProg) {
  return { nama: d.anonim ? 'Hamba Allah' : d.nama, nominal: d.nominal, pesan: d.pesan, waktu: d.verif || d.waktu, program: nmProg ? nmProg[d.prog] : undefined };
}

function getProgram(kode) {
  var p = bacaProgram_().filter(function (x) { return x.kode === String(kode || '').toUpperCase() && x.status !== 'Ditutup'; })[0];
  if (!p) throw new Error('Program tidak ditemukan.');
  var don = bacaDonasi_(), sal = bacaSalur_(), r = rekapProgram_(p, don, sal, hariIni_());
  r.cerita = p.cerita;
  r.donaturList = don.filter(function (d) { return d.prog === p.kode && d.status === 'Diterima'; }).sort(function (a, b) { return a.verif < b.verif ? 1 : -1; }).slice(0, 40).map(function (d) { return donaturPublik_(d); });
  r.penyaluran = sal.filter(function (s) { return s.prog === p.kode; }).sort(function (a, b) { return a.tanggal < b.tanggal ? 1 : -1; }).map(function (s) { return { tanggal: s.tanggal, judul: s.judul, jumlah: s.jumlah, ket: s.ket, bukti: s.bukti }; });
  return r;
}

function donasi(data) {
  data = data || {};
  if (data.situs) throw new Error('Permintaan ditolak.'); // honeypot
  var cfg = bacaPengaturan_(), hari = hariIni_();
  var p = bacaProgram_().filter(function (x) { return x.kode === String(data.program || '').toUpperCase(); })[0];
  if (!p) throw new Error('Program tidak ditemukan.');
  if (!rekapProgram_(p, [], [], hari).bukaDonasi) throw new Error('Program ini sudah tidak menerima donasi.');
  var nominal = Math.round(Number(String(data.nominal || '').replace(/\D/g, '')) || 0), minimal = Math.max(1000, Number(cfg.minimal_donasi) || 10000);
  var nama = bersih_(data.nama, 60), hp = String(data.hp || '').replace(/\D/g, '').replace(/^0/, '62'), pesan = bersih_(data.pesan, 200);
  var metode = ['Transfer', 'QRIS'].indexOf(data.metode) >= 0 ? data.metode : 'Transfer';
  if (nominal < minimal) throw new Error('Donasi minimal ' + rp_(minimal) + '.');
  if (nominal > 1000000000) throw new Error('Nominal terlalu besar. Hubungi pengurus untuk donasi besar.');
  if (nominal % 1000) throw new Error('Nominal dibulatkan ke ribuan, kode unik akan ditambahkan otomatis.');
  if (nama.length < 2) throw new Error('Isi nama (boleh disembunyikan di halaman publik).');
  if (!/^62\d{8,13}$/.test(hp)) throw new Error('Nomor WhatsApp tidak valid.');
  var cache = CacheService.getScriptCache(), kc = 'don_' + hp, n = Number(cache.get(kc) || 0);
  if (n >= 5) throw new Error('Terlalu banyak donasi tertunda dari nomor ini. Selesaikan transfer sebelumnya atau hubungi pengurus.');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var semua = bacaDonasi_();
    // Kode unik 1-999 yang belum dipakai donasi menunggu dengan nominal sama, agar mutasi rekening mudah dicocokkan
    var dipakai = {};
    semua.forEach(function (d) { if (d.status === 'Menunggu' && !kedaluwarsa_(d, cfg) && d.nominal === nominal) dipakai[d.unik] = 1; });
    var unik = 0, coba = 0;
    do { unik = 1 + Math.floor(Math.random() * 999); } while (dipakai[unik] && ++coba < 3000);
    if (dipakai[unik]) throw new Error('Sedang banyak donasi dengan nominal yang sama. Coba ubah nominal sedikit.');
    var ada = {}, id; semua.forEach(function (d) { ada[d.id] = 1; });
    do { id = 'DN-' + acakKode_(5); } while (ada[id]);
    var sh = SpreadsheetApp.getActive().getSheetByName(SH.don);
    sh.getRange(sh.getLastRow() + 1, 1, 1, KOL_DON.length).setNumberFormat('@').setValues([[
      id, sekarang_(), p.kode, nama, data.anonim ? 'YA' : 'TIDAK', hp, String(nominal), String(unik), String(nominal + unik), metode, pesan, 'Menunggu', '',
    ]]);
    SpreadsheetApp.flush();
    cache.put(kc, String(n + 1), 21600);
    return { id: id, program: p.judul, nominal: nominal, unik: unik, total: nominal + unik, metode: metode, rekening: String(cfg.rekening || '').split(';').map(function (s) { return s.trim(); }).filter(String),
      batasJam: Math.max(1, Number(cfg.batas_bayar_jam) || 48), wa: String(cfg.wa_admin || '').replace(/\D/g, '') };
  } finally {
    lock.releaseLock();
  }
}

function cekDonasi(id, empat) {
  id = String(id || '').trim().toUpperCase(); empat = String(empat || '').replace(/\D/g, '');
  var cache = CacheService.getScriptCache(), kc = 'cek_' + id.slice(0, 20), n = Number(cache.get(kc) || 0);
  if (n >= 6) throw new Error('Terlalu banyak percobaan. Coba lagi 15 menit lagi.');
  var d = bacaDonasi_().filter(function (x) { return x.id === id; })[0];
  if (!d || empat.length !== 4 || d.hp.slice(-4) !== empat) { cache.put(kc, String(n + 1), 900); throw new Error('Kode donasi atau 4 digit HP tidak cocok.'); }
  var p = bacaProgram_().filter(function (x) { return x.kode === d.prog; })[0];
  return { id: d.id, program: p ? p.judul : d.prog, waktu: d.waktu, nominal: d.nominal, total: d.total, metode: d.metode, status: kedaluwarsa_(d, bacaPengaturan_()) ? 'Kedaluwarsa' : d.status, verif: d.verif, anonim: d.anonim };
}

/** Laporan keuangan publik per program dan per bulan. Tanpa data pribadi donatur. */
function getLaporanPublik() {
  var hari = hariIni_(), don = bacaDonasi_().filter(function (d) { return d.status === 'Diterima'; }), sal = bacaSalur_();
  var prog = bacaProgram_().filter(function (p) { return p.status !== 'Ditutup'; }), kode = {}; prog.forEach(function (p) { kode[p.kode] = 1; });
  don = don.filter(function (d) { return kode[d.prog]; }); sal = sal.filter(function (s) { return kode[s.prog]; });
  var bulan = [], ym = hari.slice(0, 7);
  for (var i = 5; i >= 0; i--) {
    var y = +ym.slice(0, 4), m = +ym.slice(5, 7) - i; while (m < 1) { m += 12; y--; }
    var k = y + '-' + ('0' + m).slice(-2);
    bulan.push({ bulan: k, masuk: don.filter(function (d) { return (d.verif || d.waktu).slice(0, 7) === k; }).reduce(function (a, d) { return a + d.total; }, 0), keluar: sal.filter(function (s) { return s.tanggal.slice(0, 7) === k; }).reduce(function (a, s) { return a + s.jumlah; }, 0) });
  }
  return { program: prog.map(function (p) { return rekapProgram_(p, don, sal, hari); }), bulan: bulan };
}

// ========================= Token admin =========================

function rahasia_() {
  var props = PropertiesService.getScriptProperties(), r = props.getProperty('RAHASIA');
  if (!r) { r = Utilities.getUuid() + Utilities.getUuid(); props.setProperty('RAHASIA', r); }
  return r;
}
function tanda_(isi, extra) { return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(isi + '|' + extra, rahasia_())); }

function masukAdmin(password) {
  var cache = CacheService.getScriptCache(), gagal = Number(cache.get('gagal_admin') || 0);
  if (gagal >= 8) throw new Error('Terlalu banyak percobaan. Tunggu 15 menit.');
  if (String(password || '') !== String(bacaPengaturan_().password_admin || '')) { cache.put('gagal_admin', String(gagal + 1), 900); throw new Error('Password salah.'); }
  cache.remove('gagal_admin');
  var isi = 'admin.' + (Date.now() + 12 * 3600000);
  return isi + '.' + tanda_(isi, bacaPengaturan_().password_admin);
}

/** Password ikut ditandatangani: mengganti password di sheet langsung membatalkan sesi lama. */
function cek_(token) {
  var b = String(token || '').split('.');
  if (b.length !== 3 || b[0] !== 'admin' || tanda_(b[0] + '.' + b[1], bacaPengaturan_().password_admin) !== b[2]) throw new Error('Sesi tidak valid. Silakan masuk lagi.');
  if (Number(b[1]) < Date.now()) throw new Error('Sesi berakhir. Silakan masuk lagi.');
}

// ========================= Pengurus =========================

function getAdmin(token) {
  cek_(token);
  var cfg = bacaPengaturan_(), hari = hariIni_(), don = bacaDonasi_(), sal = bacaSalur_(), prog = bacaProgram_();
  var nm = {}; prog.forEach(function (p) { nm[p.kode] = p.judul; });
  var menunggu = don.filter(function (d) { return d.status === 'Menunggu'; }).sort(function (a, b) { return a.waktu < b.waktu ? 1 : -1; });
  return {
    nama: cfg.nama_lembaga || 'Lembaga', hariIni: hari,
    angka: {
      menunggu: menunggu.filter(function (d) { return !kedaluwarsa_(d, cfg); }).length,
      hariIni: don.filter(function (d) { return d.status === 'Diterima' && d.verif.slice(0, 10) === hari; }).reduce(function (a, d) { return a + d.total; }, 0),
      terkumpul: don.filter(function (d) { return d.status === 'Diterima'; }).reduce(function (a, d) { return a + d.total; }, 0),
      saldo: don.filter(function (d) { return d.status === 'Diterima'; }).reduce(function (a, d) { return a + d.total; }, 0) - sal.reduce(function (a, s) { return a + s.jumlah; }, 0),
    },
    program: prog.map(function (p) { var r = rekapProgram_(p, don, sal, hari); r.statusSheet = p.status; return r; }),
    menunggu: menunggu.map(function (d) { return { id: d.id, waktu: d.waktu, program: nm[d.prog] || d.prog, prog: d.prog, nama: d.nama, anonim: d.anonim, hp: d.hp, nominal: d.nominal, unik: d.unik, total: d.total, metode: d.metode, pesan: d.pesan, kedaluwarsa: kedaluwarsa_(d, cfg) }; }),
    terima: don.filter(function (d) { return d.status === 'Diterima'; }).sort(function (a, b) { return a.verif < b.verif ? 1 : -1; }).slice(0, 30)
      .map(function (d) { return { id: d.id, verif: d.verif, program: nm[d.prog] || d.prog, nama: d.nama, anonim: d.anonim, hp: d.hp, total: d.total, metode: d.metode }; }),
    penyaluran: sal.sort(function (a, b) { return a.tanggal < b.tanggal ? 1 : -1; }).slice(0, 30).map(function (s) { return { id: s.id, tanggal: s.tanggal, program: nm[s.prog] || s.prog, judul: s.judul, jumlah: s.jumlah, ket: s.ket, bukti: s.bukti }; }),
  };
}

/** Cari donasi menunggu berdasarkan nominal transfer persis (dari mutasi rekening). */
function cariTransfer(token, total) {
  cek_(token);
  var t = Math.round(Number(String(total || '').replace(/\D/g, '')) || 0);
  return bacaDonasi_().filter(function (d) { return d.status === 'Menunggu' && d.total === t; }).map(function (d) { return { id: d.id, waktu: d.waktu, nama: d.nama, total: d.total, prog: d.prog }; });
}

function verifikasi(token, id, terima) {
  cek_(token);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var d = bacaDonasi_().filter(function (x) { return x.id === id; })[0];
    if (!d) throw new Error('Donasi tidak ditemukan.');
    if (d.status !== 'Menunggu') throw new Error('Donasi ini sudah ' + d.status.toLowerCase() + '.');
    SpreadsheetApp.getActive().getSheetByName(SH.don).getRange(d.baris, 12, 1, 2).setValues([[terima ? 'Diterima' : 'Ditolak', sekarang_()]]);
    SpreadsheetApp.flush();
    return { id: id, status: terima ? 'Diterima' : 'Ditolak', nama: d.nama, hp: d.hp, total: d.total };
  } finally {
    lock.releaseLock();
  }
}

/** Donasi tunai / langsung yang diterima pengurus (tanpa kode unik), langsung berstatus Diterima. */
function catatDonasiTunai(token, data) {
  cek_(token);
  data = data || {};
  var p = bacaProgram_().filter(function (x) { return x.kode === data.program; })[0];
  if (!p) throw new Error('Program tidak ditemukan.');
  var nominal = Math.round(Number(data.nominal) || 0), nama = bersih_(data.nama, 60) || 'Hamba Allah';
  if (nominal <= 0) throw new Error('Isi nominal.');
  var sh = SpreadsheetApp.getActive().getSheetByName(SH.don), id = 'DN-' + acakKode_(5), kini = sekarang_();
  sh.getRange(sh.getLastRow() + 1, 1, 1, KOL_DON.length).setNumberFormat('@').setValues([[id, kini, p.kode, nama, data.anonim ? 'YA' : 'TIDAK', '-', String(nominal), '0', String(nominal), 'Tunai', bersih_(data.pesan, 200), 'Diterima', kini]]);
  return { id: id, total: nominal };
}

/** Catat penyaluran. Tidak boleh melebihi saldo program. */
function catatPenyaluran(token, data) {
  cek_(token);
  data = data || {};
  var tgl = String(data.tanggal || ''), judul = bersih_(data.judul, 100), ket = bersih_(data.ket, 400), jumlah = Math.round(Number(data.jumlah) || 0), bukti = String(data.bukti || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(tgl) || tambahHari_(tgl, 0) !== tgl || tgl > hariIni_()) throw new Error('Tanggal penyaluran tidak valid.');
  if (judul.length < 4) throw new Error('Isi judul penyaluran, misal "Paket sembako untuk 40 KK".');
  if (jumlah <= 0) throw new Error('Isi jumlah yang disalurkan.');
  if (bukti && !urlAman_(bukti)) throw new Error('Link bukti wajib diawali https://.');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var p = bacaProgram_().filter(function (x) { return x.kode === data.program; })[0];
    if (!p) throw new Error('Program tidak ditemukan.');
    var r = rekapProgram_(p, bacaDonasi_(), bacaSalur_(), hariIni_());
    if (jumlah > r.saldo) throw new Error('Melebihi saldo program (' + rp_(r.saldo) + ').');
    var sh = SpreadsheetApp.getActive().getSheetByName(SH.salur), id = 'SL-' + acakKode_(5);
    sh.getRange(sh.getLastRow() + 1, 1, 1, KOL_SAL.length).setNumberFormat('@').setValues([[id, tgl, p.kode, judul, String(jumlah), ket, urlAman_(bukti)]]);
    SpreadsheetApp.flush();
    return { id: id, saldo: r.saldo - jumlah };
  } finally {
    lock.releaseLock();
  }
}

function setStatusProgram(token, kode, status) {
  cek_(token);
  if (['Aktif', 'Selesai', 'Ditutup'].indexOf(status) < 0) throw new Error('Status tidak valid.');
  var p = bacaProgram_().filter(function (x) { return x.kode === kode; })[0];
  if (!p) throw new Error('Program tidak ditemukan.');
  SpreadsheetApp.getActive().getSheetByName(SH.prog).getRange(p.baris, 10).setValue(status);
  return { kode: kode, status: status };
}

function eksporDonasi(token, kode) {
  cek_(token);
  var sel = function (v) { var s = String(v == null ? '' : v); if (/^[=+\-@]/.test(s)) s = "'" + s; return '"' + s.replace(/"/g, '""') + '"'; };
  var out = [['ID', 'Waktu', 'Program', 'Nama', 'Anonim', 'No HP', 'Nominal', 'Kode Unik', 'Total Transfer', 'Metode', 'Pesan', 'Status', 'Diverifikasi'].map(sel).join(';')];
  bacaDonasi_().filter(function (d) { return !kode || d.prog === kode; }).forEach(function (d) { out.push([d.id, d.waktu, d.prog, d.nama, d.anonim ? 'YA' : 'TIDAK', d.hp, d.nominal, d.unik, d.total, d.metode, d.pesan, d.status, d.verif].map(sel).join(';')); });
  out.push('');
  out.push(['ID', 'Tanggal', 'Program', 'Penyaluran', 'Jumlah', 'Keterangan', 'Bukti'].map(sel).join(';'));
  bacaSalur_().filter(function (s) { return !kode || s.prog === kode; }).forEach(function (s) { out.push([s.id, s.tanggal, s.prog, s.judul, s.jumlah, s.ket, s.bukti].map(sel).join(';')); });
  return out.join('\r\n');
}

// ========================= Data contoh =========================

function buatDataContoh() {
  setup();
  var ss = SpreadsheetApp.getActive(), hari = hariIni_(), s = 17;
  var rnd = function (n) { s = (Math.imul(s, 1103515245) + 12345) >>> 0; return (s >>> 8) % n; };
  var shP = ss.getSheetByName(SH.prog), shD = ss.getSheetByName(SH.don), shS = ss.getSheetByName(SH.salur);
  if (shP.getLastRow() < 2) shP.getRange(2, 1, 5, KOL_PROG.length).setNumberFormat('@').setValues([
    ['BANJIR', 'Tanggap Darurat Banjir Kampung Melayu', 'Bencana', '75000000', tambahHari_(hari, -20), tambahHari_(hari, 10), 'Kampung Melayu, Jakarta Timur',
      'Lebih dari 300 KK terdampak banjir setinggi 1,5 meter. Dana untuk makanan siap saji, air bersih, dan perlengkapan bayi.',
      'Hujan deras semalaman membuat Kali Ciliwung meluap. Air masuk ke rumah warga di RW 04, 05, dan 08 sejak dini hari.\n\nRelawan kami sudah membuka dapur umum di masjid Al-Ikhlas dan memasak 900 porsi per hari. Kebutuhan paling mendesak saat ini: air minum, popok bayi, selimut, dan obat-obatan ringan.\n\nSetiap donasi akan kami laporkan di halaman ini lengkap dengan bukti belanja.', 'Aktif'],
    ['BEASISWA', 'Beasiswa Anak Bantaran Ciliwung 2026', 'Pendidikan', '48000000', tambahHari_(hari, -60), tambahHari_(hari, 45), 'Kelurahan Bidara Cina',
      'Biaya sekolah, seragam, dan buku untuk 40 anak SD-SMP dari keluarga pra-sejahtera di bantaran sungai.',
      'Banyak anak di bantaran Ciliwung terancam putus sekolah karena orang tuanya bekerja serabutan.\n\nProgram ini menanggung biaya buku, seragam, dan uang saku transport selama satu tahun ajaran untuk 40 anak. Penerima dipilih bersama ketua RT dan wali kelas.', 'Aktif'],
    ['AMBULANS', 'Ambulans Gratis untuk Warga', 'Kesehatan', '180000000', tambahHari_(hari, -90), tambahHari_(hari, 75), 'Jakarta Timur',
      'Pengadaan satu unit ambulans bekas layak pakai untuk mengantar warga sakit dan jenazah tanpa biaya.',
      'Selama ini warga harus menyewa mobil atau taksi online saat ada keluarga yang sakit di malam hari. Dengan ambulans sendiri, relawan kami bisa siaga 24 jam.', 'Aktif'],
    ['JUMAT', 'Jumat Berkah: Nasi Bungkus untuk Pekerja Harian', 'Sosial', '6000000', tambahHari_(hari, -30), '', 'Pasar Jatinegara',
      'Setiap Jumat kami membagikan 300 nasi bungkus untuk tukang ojek, pemulung, dan pedagang kecil.', 'Program rutin tanpa batas waktu. Rp20.000 cukup untuk satu nasi bungkus lengkap dengan lauk dan air mineral.', 'Aktif'],
    ['RENOVASI', 'Renovasi Mushola Nurul Huda', 'Rumah Ibadah', '35000000', tambahHari_(hari, -120), tambahHari_(hari, -10), 'RT 03/RW 05 Kampung Melayu',
      'Perbaikan atap bocor dan lantai mushola yang rusak akibat banjir tahun lalu.', 'Alhamdulillah target tercapai. Renovasi sudah selesai dan mushola kembali dipakai warga.', 'Aktif'],
  ]);
  var nama = ['Ahmad Fauzi', 'Siti Aminah', 'Budi Santoso', 'Dewi Kartika', 'Rizal Hakim', 'Nur Aini', 'Hendra Wijaya', 'Fitri Yani', 'Agus Salim', 'Maya Sari', 'Yusuf Maulana', 'Rina Melati', 'Teguh Prakoso',
    'Lestari Wulan', 'Andi Pratama', 'Sari Indah', 'Komunitas Lari Jaktim', 'Keluarga Bpk. Darmawan', 'Ibu-ibu Majelis Taklim Al-Hidayah', 'PT Cahaya Abadi', 'Wahyu Hidayat', 'Ratna Dewi', 'Irfan Bachtiar', 'Laila Fitriani'];
  var doa = ['Semoga cepat surut dan warga diberi kekuatan.', 'Semoga bermanfaat.', 'Untuk almarhum ayah saya.', 'Semangat terus relawan!', '', '', 'Bismillah, sedikit dari kami.', 'Semoga adik-adik semangat sekolah.', '', 'Lillahi taala.'];
  var nominal = [25000, 50000, 50000, 100000, 100000, 150000, 200000, 250000, 500000, 1000000];
  var prog = bacaProgram_(), rowsD = [], target = { BANJIR: 0.62, BEASISWA: 0.48, AMBULANS: 0.31, JUMAT: 0.9, RENOVASI: 1.04 };
  prog.forEach(function (p) {
    var sum = 0, lama = Math.max(5, selisihHari_(p.mulai, hari < p.deadline || !p.deadline ? hari : p.deadline)), goal = p.target * target[p.kode];
    while (sum < goal) {
      var i = rnd(nama.length), nom = nominal[rnd(nominal.length)] * (nama[i].indexOf('PT') === 0 || nama[i].indexOf('Komunitas') === 0 ? 10 : 1), unik = 1 + rnd(999);
      var d0 = tambahHari_(p.mulai, rnd(lama + 1)), jam = ('0' + (6 + rnd(16))).slice(-2) + ':' + ('0' + rnd(60)).slice(-2), w = d0 + ' ' + jam;
      if (w > Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm')) w = hari + ' 06:' + ('0' + rnd(60)).slice(-2);
      var vMs = Math.min(waktuMs_(w) + (1 + rnd(8)) * 3600000, Date.now() - 600000);
      rowsD.push(['DN-' + acakKode_(5), w, p.kode, nama[i], rnd(4) === 0 ? 'YA' : 'TIDAK', '62857' + (1200000 + i * 31337), String(nom), String(unik), String(nom + unik), rnd(3) ? 'Transfer' : 'QRIS', doa[rnd(doa.length)], 'Diterima', Utilities.formatDate(new Date(vMs), TZ, 'yyyy-MM-dd HH:mm')]);
      sum += nom + unik;
    }
  });
  // Beberapa donasi menunggu verifikasi hari ini
  [['BANJIR', 100000], ['BANJIR', 50000], ['BEASISWA', 250000], ['JUMAT', 20000]].forEach(function (x, k) {
    rowsD.push(['DN-' + acakKode_(5), hari + ' ' + ('0' + (7 + k)).slice(-2) + ':1' + k, x[0], nama[k + 3], 'TIDAK', '62857' + (1200000 + (k + 3) * 31337), String(x[1]), String(101 + k * 37), String(x[1] + 101 + k * 37), 'Transfer', '', 'Menunggu', '']);
  });
  shD.getRange(shD.getLastRow() + 1, 1, rowsD.length, KOL_DON.length).setNumberFormat('@').setValues(rowsD);
  SpreadsheetApp.flush();
  var sal = [
    ['BANJIR', -15, 'Dapur umum hari 1-3: 2.700 porsi', 8500000, 'Beras 150 kg, lauk, sayur, gas elpiji, kotak makan'],
    ['BANJIR', -11, 'Air mineral 400 dus dan popok bayi', 11200000, 'Dibagikan di posko RW 04 dan RW 08'],
    ['BANJIR', -6, 'Selimut dan obat-obatan', 9750000, '350 selimut, obat flu, salep kulit, minyak kayu putih'],
    ['BANJIR', -2, 'Pembersihan rumah pascabanjir', 6400000, 'Sewa pompa air, disinfektan, sarung tangan, sepatu boot relawan'],
    ['BEASISWA', -40, 'Pembelian seragam 40 anak', 7800000, 'Seragam merah putih dan biru putih, masing-masing 2 stel'],
    ['BEASISWA', -21, 'Buku pelajaran semester ganjil', 6200000, 'Buku paket kurikulum merdeka dan alat tulis'],
    ['JUMAT', -28, 'Jumat Berkah pekan 1', 1200000, '300 nasi bungkus'], ['JUMAT', -21, 'Jumat Berkah pekan 2', 1200000, '300 nasi bungkus'], ['JUMAT', -14, 'Jumat Berkah pekan 3', 1200000, '300 nasi bungkus'], ['JUMAT', -7, 'Jumat Berkah pekan 4', 1200000, '300 nasi bungkus'],
    ['RENOVASI', -60, 'Pembelian material atap', 18500000, 'Rangka baja ringan, genteng metal, upah tukang'], ['RENOVASI', -25, 'Lantai keramik dan cat', 14900000, 'Keramik 80 m2, semen, cat tembok'],
  ];
  shS.getRange(shS.getLastRow() + 1, 1, sal.length, KOL_SAL.length).setNumberFormat('@').setValues(sal.map(function (x) { return ['SL-' + acakKode_(5), tambahHari_(hari, x[1]), x[0], x[2], String(x[3]), x[4], 'https://drive.google.com/drive/folders/' + acakKode_(14)]; }));
  SpreadsheetApp.flush();
  return prog.length + ' program, ' + rowsD.length + ' donasi, dan ' + sal.length + ' penyaluran contoh dibuat.';
}
