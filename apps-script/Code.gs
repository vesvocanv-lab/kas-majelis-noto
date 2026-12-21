/**
 * Kas Majelis NOTO - Google Apps Script
 * @OnlyCurrentDoc
 *
 * Pertama kali: pilih fungsi "siapkan" di atas, lalu tekan Run.
 * Setelah itu: Deploy > New deployment > Web app.
 * Tab lama (Data Maulid, Data Sahur, dst.) hanya dibaca, tidak pernah diubah.
 */
var KOLOM = {
  acara: ['id', 'jenis', 'tahun', 'ikon', 'pengumpul', 'selesai', 'paket', 'barang', 'total_sheet', 'nama'],
  pengurus: ['id', 'nama', 'jabatan', 'bank', 'rekening', 'foto', 'aktif', 'dihapus', 'akun'],
  donasi: ['id', 'acara_id', 'urut', 'nama', 'nominal', 'cara', 'lewat', 'posisi', 'foto', 'bukti', 'catatan', 'dihapus', 'dibuat', 'dibuat_oleh', 'diubah', 'diubah_oleh'],
  kas: ['id', 'arah', 'nama', 'nominal', 'cara', 'posisi', 'ke', 'acara_id', 'bukti', 'catatan', 'dihapus', 'dibuat', 'dibuat_oleh', 'diubah', 'diubah_oleh'],
  riwayat: ['id', 'waktu', 'tabel', 'baris', 'acara_id', 'aksi', 'nama', 'nominal', 'lama', 'baru', 'oleh'],
  foto: ['id', 'd1', 'd2', 'd3', 'd4', 'd5']
};
var TAB = { acara: 'App_Acara', pengurus: 'App_Pengurus', donasi: 'App_Donasi', kas: 'App_Kas', riwayat: 'App_Riwayat', foto: 'App_Foto' };
var ANGKA = { tahun: 1, paket: 1, total_sheet: 1, urut: 1, nominal: 1 }, BENAR = { selesai: 1, aktif: 1, dihapus: 1 }, JSONK = { barang: 1, lama: 1, baru: 1 };
var BOLEH = {
  acara: ['jenis', 'tahun', 'ikon', 'pengumpul', 'selesai', 'paket', 'barang', 'nama'],
  pengurus: ['nama', 'jabatan', 'bank', 'rekening', 'foto', 'aktif', 'dihapus', 'akun'],
  donasi: ['nama', 'nominal', 'cara', 'lewat', 'posisi', 'foto', 'bukti', 'catatan', 'dihapus'],
  kas: ['arah', 'nama', 'nominal', 'cara', 'posisi', 'ke', 'acara_id', 'bukti', 'catatan', 'dihapus']
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index').setTitle('Kas Majelis NOTO')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}

/* pintu untuk halaman di Vercel: isi dan pemeriksaan aksesnya sama persis dengan api() */
function doPost(e) {
  return ContentService.createTextOutput(api(e && e.postData ? e.postData.contents : '')).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- pintu utama dari halaman ---------- */
function api(teks) {
  try {
    var d = JSON.parse(teks), aksi = String(d.aksi || '');
    if (aksi === 'daftar') return kirim_(daftar_(d));
    if (aksi === 'masuk') return kirim_(masuk_(d));
    var aku = sesi_(d.token);
    if (aksi === 'keluar') { PropertiesService.getScriptProperties().deleteProperty('s_' + hash_(d.token)); return kirim_({}); }
    if (aksi === 'pin') return kirim_(gantiPin_(aku, d));
    if (aku.peran === 'menunggu' || aku.peran === 'ditolak') return kirim_({ aku: umum_(aku) });
    if (aksi === 'muat') return kirim_(muat_(aku));
    if (aksi === 'versi') return kirim_({ versi: versi_() });
    if (aksi === 'foto') return kirim_({ foto: bacaFoto_(d.ids) });
    if (aku.peran !== 'admin' && aku.peran !== 'pengurus') throw galat_('Akunmu tidak punya izin untuk ini', 'izin');
    if (aksi === 'simpan') return kirim_(simpan_(aku, d.ubah));
    if (aksi === 'unggah') return kirim_(unggah_(d.data));
    if (aku.peran !== 'admin') throw galat_('Hanya admin yang bisa melakukan ini', 'izin');
    if (aksi === 'peran') return kirim_(aturPeran_(aku, d));
    if (aksi === 'resetpin') return kirim_(resetPin_(aku, d));
    throw galat_('Aksi tidak dikenal');
  } catch (e) {
    if (!e.pesan) console.error(e && e.stack || e);
    return JSON.stringify({ error: e.pesan || 'Ada gangguan di server, coba lagi', kode: e.kode || 'server' });
  }
}
function kirim_(o) { return JSON.stringify(o); }
function galat_(pesan, kode) { var e = new Error(pesan); e.pesan = pesan; e.kode = kode || 'isi'; return e; }
function kunci_(fn) {
  var k = LockService.getScriptLock();
  if (!k.tryLock(20000)) throw galat_('Sedang ramai, coba lagi sebentar', 'sibuk');
  try { var h = fn(); SpreadsheetApp.flush(); return h; } finally { k.releaseLock(); }
}
function versi_() { return Number(PropertiesService.getScriptProperties().getProperty('versi') || 0); }
function naikVersi_() { PropertiesService.getScriptProperties().setProperty('versi', String(Date.now())); }

/* ---------- akun: disimpan di properti skrip, bukan di sheet ---------- */
function hash_(s) { return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(s), Utilities.Charset.UTF_8)); }
function hashPin_(pin, garam) {
  var h = garam + ':' + pin;
  for (var i = 0; i < 150; i++) h = Utilities.base64Encode(Utilities.computeHmacSha256Signature(h, garam));
  return h;
}
function semuaAkun_() {
  var p = PropertiesService.getScriptProperties().getProperties();
  return Object.keys(p).filter(function (k) { return k.indexOf('u_') === 0; }).map(function (k) { return JSON.parse(p[k]); });
}
function simpanAkun_(u) { PropertiesService.getScriptProperties().setProperty('u_' + u.id, JSON.stringify(u)); }
function umum_(u) { return { id: u.id, nama: u.nama, peran: u.peran, dibuat: u.dibuat }; }
function rapi_(s) { return String(s == null ? '' : s).trim().replace(/\s+/g, ' '); }
function cekPin_(pin) { if (!/^\d{6}$/.test(String(pin))) throw galat_('PIN harus 6 angka'); }
function buatSesi_(u) {
  var props = PropertiesService.getScriptProperties(), semua = props.getProperties(), kini = Date.now();
  Object.keys(semua).forEach(function (k) { if (k.indexOf('s_') === 0 && JSON.parse(semua[k]).exp < kini) props.deleteProperty(k); });
  var token = Utilities.getUuid() + Utilities.getUuid();
  props.setProperty('s_' + hash_(token), JSON.stringify({ u: u.id, exp: kini + 60 * 864e5 }));
  return token;
}
function sesi_(token) {
  var props = PropertiesService.getScriptProperties(), s = token && props.getProperty('s_' + hash_(token));
  s = s && JSON.parse(s);
  var u = s && s.exp > Date.now() && props.getProperty('u_' + s.u);
  if (!u) throw galat_('Silakan masuk lagi', 'sesi');
  return JSON.parse(u);
}
function putusSesi_(uid) {
  var props = PropertiesService.getScriptProperties(), p = props.getProperties();
  Object.keys(p).forEach(function (k) { if (k.indexOf('s_') === 0 && JSON.parse(p[k]).u === uid) props.deleteProperty(k); });
}
function daftar_(d) {
  var nama = rapi_(d.nama).slice(0, 60); cekPin_(d.pin);
  if (nama.length < 2) throw galat_('Isi nama kamu');
  return kunci_(function () {
    var semua = semuaAkun_();
    if (semua.some(function (u) { return u.nama.toLowerCase() === nama.toLowerCase(); })) throw galat_('Nama itu sudah terdaftar. Masuk, atau pakai nama lain');
    if (semua.filter(function (u) { return u.peran === 'menunggu'; }).length >= 20) throw galat_('Terlalu banyak pendaftar yang menunggu. Hubungi admin');
    var garam = Utilities.getUuid(), u = { id: 'u' + Utilities.getUuid().replace(/-/g, '').slice(0, 10), nama: nama, peran: semua.length ? 'menunggu' : 'admin', garam: garam, hash: hashPin_(d.pin, garam), dibuat: new Date().toISOString() };
    simpanAkun_(u); naikVersi_();
    return { token: buatSesi_(u), aku: umum_(u) };
  });
}
function masuk_(d) {
  var nama = rapi_(d.nama).toLowerCase(), cache = CacheService.getScriptCache(), kunci = 'gagal_' + hash_(nama), n = Number(cache.get(kunci) || 0);
  if (n >= 5) throw galat_('Terlalu banyak salah. Coba lagi 15 menit lagi');
  var u = semuaAkun_().filter(function (x) { return x.nama.toLowerCase() === nama; })[0];
  if (!u || hashPin_(String(d.pin), u.garam) !== u.hash) { cache.put(kunci, String(n + 1), 900); throw galat_('Nama atau PIN salah'); }
  cache.remove(kunci);
  return { token: buatSesi_(u), aku: umum_(u) };
}
function gantiPin_(aku, d) {
  cekPin_(d.pin); aku.garam = Utilities.getUuid(); aku.hash = hashPin_(d.pin, aku.garam); simpanAkun_(aku); putusSesi_(aku.id);
  return { token: buatSesi_(aku) };
}
function aturPeran_(aku, d) {
  if (['pelihat', 'pengurus', 'admin', 'ditolak'].indexOf(d.peran) < 0 || d.id === aku.id) throw galat_('Peran tidak bisa diubah');
  return kunci_(function () {
    var u = semuaAkun_().filter(function (x) { return x.id === d.id; })[0]; if (!u) throw galat_('Akun tidak ditemukan');
    var lama = u.peran; u.peran = d.peran; simpanAkun_(u); if (d.peran === 'ditolak') putusSesi_(u.id);
    catat_([{ tabel: 'profil', baris: u.id, acara_id: '', aksi: 'update', nama: u.nama, nominal: 0, lama: { peran: lama }, baru: { peran: u.peran }, oleh: aku.id }], new Date().toISOString());
    naikVersi_(); return muat_(aku);
  });
}
function resetPin_(aku, d) {
  var u = semuaAkun_().filter(function (x) { return x.id === d.id; })[0];
  if (!u || u.peran === 'admin') throw galat_('PIN akun ini tidak bisa direset dari sini');
  var angka = parseInt(hash_(Utilities.getUuid()).replace(/[^0-9]/g, '').slice(0, 6) || '0', 10), pin = ('000000' + (angka + Math.floor(Math.random() * 1e6)) % 1000000).slice(-6);
  u.garam = Utilities.getUuid(); u.hash = hashPin_(pin, u.garam); simpanAkun_(u); putusSesi_(u.id);
  return { pin: pin };
}

/* ---------- baca dan tulis sheet ---------- */
function buatTab_(t) {
  var ss = SpreadsheetApp.getActive(), s = ss.insertSheet(TAB[t], ss.getNumSheets());
  s.getRange(1, 1, 1, KOLOM[t].length).setValues([KOLOM[t]]).setFontWeight('bold').setBackground('#1B2A4E').setFontColor('#FFFFFF'); s.setFrozenRows(1); return s;
}
/* tab kas ditambahkan sendiri di pemasangan yang sudah berjalan, sekalian judul kolom nama di tab acara */
function siapkanKas_() {
  var ss = SpreadsheetApp.getActive(), a = ss.getSheetByName(TAB.acara); if (!a) return null;
  a.getRange(1, KOLOM.acara.length, 1, 1).setValues([['nama']]).setFontWeight('bold').setBackground('#1B2A4E').setFontColor('#FFFFFF');
  try { return buatTab_('kas'); } catch (e) { return ss.getSheetByName(TAB.kas); }
}
function tab_(t) { var s = SpreadsheetApp.getActive().getSheetByName(TAB[t]); if (!s && t === 'kas') s = siapkanKas_(); if (!s) throw galat_('Aplikasi belum disiapkan. Jalankan fungsi siapkan dulu'); return s; }
function keObjek_(t, r) {
  var o = {};
  KOLOM[t].forEach(function (k, i) {
    var v = r[i];
    if (ANGKA[k]) v = Number(v) || 0;
    else if (BENAR[k]) v = v === true || String(v).toUpperCase() === 'TRUE';
    else if (JSONK[k]) { try { v = v ? JSON.parse(v) : null; } catch (e) { v = null; } }
    else if (v instanceof Date) v = v.toISOString();
    else v = String(v == null ? '' : v);
    o[k] = v;
  });
  return o;
}
/* tanda petik di depan memaksa jadi teks, jadi isian seperti "=..." tidak pernah dijalankan sebagai rumus */
function keBaris_(t, o) {
  return KOLOM[t].map(function (k) {
    var v = o[k];
    if (ANGKA[k]) return Number(v) || 0;
    if (BENAR[k]) return !!v;
    if (JSONK[k]) v = v == null ? '' : JSON.stringify(v);
    v = String(v == null ? '' : v);
    return v === '' ? '' : "'" + v;
  });
}
function baca_(t) {
  var s = tab_(t), n = s.getLastRow() - 1; if (n < 1) return [];
  return s.getRange(2, 1, n, KOLOM[t].length).getValues().map(function (r, i) { var o = keObjek_(t, r); o._b = i + 2; return o; }).filter(function (o) { return o.id; });
}
function tambah_(t, daftar) { if (!daftar.length) return; var s = tab_(t); s.getRange(s.getLastRow() + 1, 1, daftar.length, KOLOM[t].length).setValues(daftar.map(function (o) { return keBaris_(t, o); })); }
function catat_(daftar, waktu) {
  tambah_('riwayat', daftar.map(function (r, i) { r.id = 'r' + Date.now() + '-' + ('000' + i).slice(-4); r.waktu = waktu; return r; }));
}
function bersih_(daftar) { return daftar.map(function (o) { var x = {}; for (var k in o) if (k.charAt(0) !== '_') x[k] = o[k]; return x; }); }
/* isi sheet disimpan sebentar di cache, jadi membuka aplikasi tidak selalu membaca semua tab */
function isi_(v) {
  var cache = CacheService.getScriptCache(), kunci = 'isi2_' + v, ada = cache.get(kunci);
  if (ada) { try { return JSON.parse(Utilities.ungzip(Utilities.newBlob(Utilities.base64Decode(ada), 'application/x-gzip')).getDataAsString()); } catch (e) {} }
  var s = tab_('riwayat'), n = s.getLastRow() - 1, ambil = Math.min(n, 400);
  var rw = ambil > 0 ? s.getRange(n + 2 - ambil, 1, ambil, KOLOM.riwayat.length).getValues().map(function (r) { return keObjek_('riwayat', r); }).reverse() : [];
  var isi = { acara: bersih_(baca_('acara')), pengurus: bersih_(baca_('pengurus')), donasi: bersih_(baca_('donasi')), kas: bersih_(baca_('kas')), riwayat: rw };
  try { var z = Utilities.base64Encode(Utilities.gzip(Utilities.newBlob(JSON.stringify(isi))).getBytes()); if (z.length < 95000) cache.put(kunci, z, 300); } catch (e) {}
  return isi;
}
function muat_(aku) { var v = versi_(), isi = isi_(v); isi.versi = v; isi.aku = umum_(aku); isi.profil = semuaAkun_().map(umum_); return isi; }
function simpan_(aku, ubah) {
  if (!Array.isArray(ubah) || !ubah.length || ubah.length > 500) throw galat_('Data tidak terbaca');
  return kunci_(function () {
    var kini = new Date().toISOString(), data = {}, log = [], baru = { acara: [], pengurus: [], donasi: [], kas: [] }, tulis = [];
    var perlu = ['acara', 'pengurus'].concat(['donasi', 'kas'].filter(function (t) { return ubah.some(function (u) { return u && u.tabel === t; }); }));
    perlu.forEach(function (t) { data[t] = {}; baca_(t).forEach(function (o) { data[t][o.id] = o; }); });
    ubah.forEach(function (u) {
      var t = u.tabel, id = String(u.id || ''); if (!BOLEH[t] || !/^[\w-]{1,60}$/.test(id)) throw galat_('Data tidak terbaca');
      var lama = data[t][id], isi = {}, dl = {}, db = {};
      BOLEH[t].forEach(function (k) { if (u.data && u.data[k] !== undefined) isi[k] = ANGKA[k] ? Math.round(Number(u.data[k]) || 0) : BENAR[k] ? !!u.data[k] : JSONK[k] ? u.data[k] : k === 'nama' ? rapi_(u.data[k]).slice(0, 120) : String(u.data[k] == null ? '' : u.data[k]).slice(0, 300); });
      periksa_(t, isi, !lama, data);
      if (lama) {
        Object.keys(isi).forEach(function (k) { if (JSON.stringify(lama[k]) !== JSON.stringify(isi[k])) { dl[k] = lama[k]; db[k] = isi[k]; lama[k] = isi[k]; } });
        if (!Object.keys(db).length) return;
        if (t === 'donasi' || t === 'kas') { lama.diubah = kini; lama.diubah_oleh = aku.id; }
        if (lama._b && tulis.indexOf(lama) < 0) tulis.push(lama); lama._t = t;
      } else {
        lama = { id: id }; KOLOM[t].forEach(function (k) { if (k !== 'id') lama[k] = isi[k] !== undefined ? isi[k] : ANGKA[k] ? 0 : BENAR[k] ? k === 'aktif' : JSONK[k] ? [] : ''; });
        if (t === 'donasi') { lama.acara_id = String(u.data.acara_id || ''); if (!data.acara[lama.acara_id]) throw galat_('Acara tidak ditemukan'); lama.dibuat = kini; lama.dibuat_oleh = aku.id; }
        if (t === 'kas') { lama.dibuat = kini; lama.dibuat_oleh = aku.id; }
        if (t === 'acara' && Object.keys(data.acara).some(function (k) { return data.acara[k].jenis === lama.jenis && data.acara[k].tahun === lama.tahun && String(data.acara[k].nama).toLowerCase() === lama.nama.toLowerCase(); })) throw galat_('Acara itu sudah ada');
        data[t][id] = lama; baru[t].push(lama); db = isi; dl = null;
      }
      log.push({ tabel: t, baris: id, acara_id: t === 'donasi' || t === 'kas' ? lama.acara_id : t === 'acara' ? id : '', aksi: dl ? 'update' : 'insert', nama: lama.nama || '', nominal: lama.nominal || 0, lama: dl, baru: db, oleh: aku.id });
    });
    tulisBaris_(tulis);
    Object.keys(baru).forEach(function (t) { tambah_(t, baru[t]); });
    var sebelum = versi_();
    if (log.length) { catat_(log, kini); SpreadsheetApp.flush(); naikVersi_(); }
    var hasil = { sebelum: sebelum, versi: versi_(), aku: umum_(aku), log: log };
    perlu.forEach(function (t) { hasil[t] = bersih_(Object.keys(data[t]).map(function (k) { return data[t][k]; })); });
    return hasil;
  });
}
/* baris yang berurutan ditulis sekaligus, jauh lebih cepat daripada satu per satu */
function tulisBaris_(tulis) {
  tulis.sort(function (a, b) { return a._t < b._t ? -1 : a._t > b._t ? 1 : a._b - b._b; });
  for (var i = 0; i < tulis.length;) {
    var j = i + 1; while (j < tulis.length && tulis[j]._t === tulis[i]._t && tulis[j]._b === tulis[j - 1]._b + 1) j++;
    var t = tulis[i]._t; tab_(t).getRange(tulis[i]._b, 1, j - i, KOLOM[t].length).setValues(tulis.slice(i, j).map(function (o) { return keBaris_(t, o); })); i = j;
  }
}
function periksa_(t, d, baru, data) {
  var orang = function (k) { if (d[k] && !data.pengurus[d[k]]) throw galat_('Pengurus tidak ditemukan'); };
  if ((baru || d.nama !== undefined) && t !== 'acara' && !d.nama) throw galat_('Nama belum diisi');
  if (t === 'donasi') {
    orang('lewat'); orang('posisi');
    if (d.nominal !== undefined && (d.nominal < 0 || d.nominal > 1e9)) throw galat_('Nominal tidak wajar');
    if (baru && !d.nominal && !d.catatan) throw galat_('Isi nominal, atau catatan kalau donasinya barang');
    if (d.cara !== undefined && ['', 'Transfer', 'Tunai'].indexOf(d.cara) < 0) throw galat_('Cara bayar tidak dikenal');
  }
  if (t === 'kas') {
    orang('posisi'); orang('ke');
    if ((baru || d.arah !== undefined) && ['masuk', 'keluar', 'pindah'].indexOf(d.arah) < 0) throw galat_('Pilih uang masuk atau keluar');
    if ((baru || d.nominal !== undefined) && !(d.nominal > 0 && d.nominal <= 1e9)) throw galat_('Isi nominalnya dulu');
    if ((baru || d.posisi !== undefined) && !d.posisi) throw galat_('Pilih siapa yang memegang uangnya');
    if (d.arah === 'pindah' && (!d.ke || d.ke === d.posisi)) throw galat_('Pilih penerima yang berbeda');
    if (d.cara !== undefined && ['', 'Transfer', 'Tunai'].indexOf(d.cara) < 0) throw galat_('Cara bayar tidak dikenal');
    if (d.acara_id && !data.acara[d.acara_id]) throw galat_('Acara tidak ditemukan');
  }
  if (t === 'acara') {
    orang('pengumpul');
    if (baru && (['sahur', 'maulid', 'lain'].indexOf(d.jenis) < 0 || !(d.tahun > 2000 && d.tahun < 2100))) throw galat_('Jenis atau tahun acara belum benar');
    if (d.jenis === 'lain' && !d.nama) throw galat_('Isi nama acaranya');
    if (d.barang !== undefined && (!Array.isArray(d.barang) || JSON.stringify(d.barang).length > 20000)) throw galat_('Daftar belanja terlalu panjang');
  }
}

/* ---------- foto: potongan teks di tab App_Foto ---------- */
function unggah_(b64) {
  if (!/^\/9j\/[A-Za-z0-9+\/=]+$/.test(String(b64)) || b64.length > 200000) throw galat_('Foto tidak bisa dipakai, coba foto lain');
  return kunci_(function () { var o = { id: 'f' + Utilities.getUuid().replace(/-/g, '') }; for (var i = 0; i < 5; i++) o['d' + (i + 1)] = b64.substr(i * 45000, 45000); tambah_('foto', [o]); return { id: o.id }; });
}
function bacaFoto_(ids) {
  var h = {}, s = tab_('foto'), n = s.getLastRow() - 1; if (n < 1 || !Array.isArray(ids)) return h;
  var semua = s.getRange(2, 1, n, 1).getValues().map(function (r) { return String(r[0]); });
  ids.slice(0, 12).forEach(function (id) { var i = semua.indexOf(String(id)); if (i >= 0) h[id] = s.getRange(i + 2, 2, 1, 5).getValues()[0].join(''); });
  return h;
}

/* ---------- edit langsung di sheet tetap tercatat di riwayat ---------- */
function onEdit(e) {
  var s = e.range.getSheet(), t = Object.keys(TAB).filter(function (k) { return TAB[k] === s.getName(); })[0];
  if (!t || t === 'riwayat' || t === 'foto' || e.range.getRow() < 2) return;
  var id = String(s.getRange(e.range.getRow(), 1).getValue()), satu = e.range.getNumRows() === 1 && e.range.getNumColumns() === 1, k = KOLOM[t][e.range.getColumn() - 1] || '';
  catat_([{ tabel: t, baris: id, acara_id: t === 'donasi' ? String(s.getRange(e.range.getRow(), 2).getValue()) : t === 'acara' ? id : '', aksi: 'sheet', nama: t === 'donasi' || t === 'kas' ? String(s.getRange(e.range.getRow(), t === 'kas' ? 3 : 4).getValue()) : id, nominal: 0, lama: satu ? { kolom: k, isi: String(e.oldValue == null ? '' : e.oldValue) } : null, baru: satu ? { isi: String(e.value == null ? '' : e.value) } : { isi: e.range.getA1Notation() }, oleh: '' }], new Date().toISOString());
  SpreadsheetApp.flush(); naikVersi_();
}

/* ---------- jalankan sekali: buat tab baru dan salin data lama ---------- */
function siapkan() {
  var ss = SpreadsheetApp.getActive();
  Object.keys(TAB).forEach(function (t) {
    var s = ss.getSheetByName(TAB[t]);
    if (!s) s = buatTab_(t);
    if (t === 'riwayat' || t === 'foto') { if (!s.getProtections(SpreadsheetApp.ProtectionType.SHEET).length) s.protect().setDescription('Diisi otomatis oleh aplikasi').setWarningOnly(true); }
  });
  if (baca_('donasi').length) { Logger.log('Data sudah pernah disalin, tidak ada yang diubah.'); return; }
  var lama = salinLama_(ss.getSheetByName('Data Sahur'), 'sahur').concat(salinLama_(ss.getSheetByName('Data Maulid'), 'maulid')), orang = {}, acara = {};
  if (!lama.length) throw new Error('Tab "Data Sahur" dan "Data Maulid" tidak ditemukan atau kosong.');
  ['Aan', 'Adam', 'Dedik', 'Iyan', 'Opal', 'Yuge'].forEach(function (n) { orang[n.toLowerCase()] = { id: n.toLowerCase(), nama: n, aktif: true }; });
  lama.forEach(function (d) { if (d.lewat && !orang[d.lewat]) orang[d.lewat] = { id: d.lewat, nama: d.lewat.charAt(0).toUpperCase() + d.lewat.slice(1), aktif: false }; });
  var pengumpul = { 'sahur-2026': 'adam', 'maulid-2026': 'aan' }, barang = [{ name: 'Nasi bungkus', price: 0 }, { name: 'Kerupuk', price: 0, mode: 'pack', unit: 'pack', isi: 1, per: 1 }, { name: 'Kresek', price: 0, mode: 'pack', unit: 'pack', isi: 1, per: 1 }];
  lama.forEach(function (d) {
    var a = acara[d.acara_id] = acara[d.acara_id] || { id: d.acara_id, jenis: d.jenis, tahun: d.tahun, ikon: d.jenis === 'sahur' ? 'bulan' : 'masjid', pengumpul: pengumpul[d.acara_id] || '', selesai: d.tahun < 2026, paket: 0, barang: d.tahun < 2026 ? [] : barang, total_sheet: 0 };
    d.posisi = d.beres && a.pengumpul ? a.pengumpul : d.lewat;
  });
  tambah_('pengurus', Object.keys(orang).map(function (k) { return orang[k]; }));
  tambah_('acara', Object.keys(acara).map(function (k) { return acara[k]; }));
  tambah_('donasi', lama); naikVersi_(); SpreadsheetApp.flush();
  Object.keys(acara).sort().forEach(function (k) { var x = lama.filter(function (d) { return d.acara_id === k; }); Logger.log(k + ': ' + x.length + ' donasi, Rp' + x.reduce(function (a, d) { return a + d.nominal; }, 0)); });
  Logger.log('SELESAI. Lanjutkan ke Deploy > New deployment.');
}
function salinLama_(s, jenis) {
  if (!s) return [];
  var v = s.getDataRange().getValues(), h = -1, hasil = [];
  for (var i = 0; i < v.length; i++) if (String(v[i][0]).trim() === 'No' && String(v[i][2]).trim() === 'Nama') { h = i; break; }
  if (h < 0) return [];
  for (var j = h + 1; j < v.length; j++) {
    var r = v[j], tahun = Number(r[1]), nama = rapi_(r[2]); if (!nama || !(tahun > 2000 && tahun < 2100)) continue;
    var via = rapi_(r[4]).replace(/^-$/, ''), m = via.match(/^(tf|transfer|cash|tunai)\b\.?\s*(.*)$/i), ket = rapi_(r[6]), siapa = rapi_(m ? m[2] : via).toLowerCase().replace(/[^\w]/g, '');
    var cara = m ? (/^t(f|r)/i.test(m[1]) ? 'Transfer' : 'Tunai') : '';
    if (/^(cash|tunai)$/i.test(ket)) { cara = 'Tunai'; ket = ''; }
    if (/^(rp)?[\d.,\s]+$/i.test(ket)) ket = '';
    var nominal = typeof r[3] === 'number' ? r[3] : Number(String(r[3]).replace(/[^\d]/g, '')) || 0, status = r[5];
    hasil.push({ id: jenis + '-' + tahun + '-r' + ('000' + (hasil.length + 1)).slice(-3), acara_id: jenis + '-' + tahun, jenis: jenis, tahun: tahun, urut: Number(r[0]) || hasil.length + 1, nama: nama, nominal: nominal, cara: cara, lewat: siapa, catatan: ket, beres: status === true || /\u2705|\u2714|true/i.test(String(status)), dihapus: false });
  }
  return hasil;
}
