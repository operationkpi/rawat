/**
 * Rawat.in - perawatan armada PT KPI.
 * Server Apps Script untuk halaman web di GitHub Pages (operationkpi.github.io/rawat/).
 *
 * Pasang (satu kali):
 * 1. script.google.com > New project, tempel file ini.
 * 2. Project Settings > Script properties: OAUTH_CLIENT_ID (sama dengan Servis.in) dan SHEET_ID (id sheet Rawat.in).
 * 3. Jalankan fungsi setup, izinkan akses. Tab Users dan Log dibuat bila belum ada.
 * 4. Deploy > New deployment > Web app. Execute as: Me. Who has access: Anyone.
 *
 * Setiap permintaan wajib membawa login Google. Semua akun Google boleh melihat data armada, melapor temuan dan accident.
 * Daftar accident, nama driver, SIM, dan perubahan data lain hanya untuk Admin (tab Users; pemilik script selalu Admin).
 */
const TZ = 'Asia/Jakarta';
const MAX_KM = 20000; // lompatan odometer terbesar yang diterima dari laporan temuan

// kolom web -> judul kolom di sheet. d = tanggal, n = angka, t = teks
const TAB = {
  kendaraan: { tab: 'Kendaraan', key: 'plat', f: { plat: 'Nomor polisi', tipe: 'Tipe', cabang: 'Cabang', bentuk: 'Bentuk', odo: 'Odometer (km)|n', kir: 'KIR sampai|d', pajak: 'Pajak sampai|d', stnk: 'STNK sampai|d', st: 'Status', stgl: 'Status sejak|d', sest: 'Perkiraan selesai|d', sket: 'Catatan status' } },
  driver: { tab: 'Driver', key: 'nama', f: { nama: 'Nama driver', nip: 'Nomor induk', cabang: 'Cabang', jsim: 'Jenis SIM', nosim: 'Nomor SIM', sim: 'SIM sampai|d', status: 'Status' } },
  riwayat: { tab: 'Riwayat Service', key: 'id', pre: 'RS-', f: { id: 'ID', tgl: 'Tanggal|d', k: 'Armada', unit: 'Unit service', jenis: 'Jenis kegiatan', parts: 'Sparepart yang diganti', biaya: 'Biaya (Rp)|n', bengkel: 'Bengkel/Vendor', kerja: 'Kegiatan', odo: 'Odometer (km) Masuk Service|n', balik: 'Odometer (km) Kembali Service|n', sumber: 'Sumber biaya' } },
  temuan: { tab: 'Temuan', key: 'id', pre: 'TM-', f: { id: 'ID', tgl: 'Tanggal|d', k: 'Armada', item: 'Bagian', ket: 'Keterangan', berat: 'Tingkat', status: 'Status', selesai: 'Tanggal selesai|d', foto: 'Foto (link)', bengkel: 'Bengkel', jadwal: 'Tanggal jadwal|d' } },
  km: { tab: 'Update KM', key: 'id', pre: 'KM-', f: { id: 'ID', tgl: 'Tanggal|d', k: 'Armada', odo: 'Odometer (km)|n' } },
  aksi: { tab: 'Accident', key: 'id', pre: 'AK-', f: { id: 'ID', tgl: 'Tanggal|d', k: 'Armada', drv: 'Nama driver', lokasi: 'Lokasi', ket: 'Kronologi', rusak: 'Kerusakan armada', rp: 'Nilai kerusakan (Rp)|n', korban: 'Kondisi korban', jml: 'Jumlah korban|n', kat: 'Kategori', status: 'Status', foto: 'Foto (link)', dok: 'Dokumen (link)' } },
  servis: { tab: 'Unit Service', key: 'nama', f: { nama: 'Unit service', km: 'Setiap (km)|n', hari: 'Atau setiap (hari)|n', sni: 'SNI untuk barang yang dipakai', elf: 'Standar Isuzu Elf (NLR, NMR)', traga: 'Standar Isuzu Traga', l300: 'Standar Mitsubishi L300', gran: 'Standar Daihatsu Gran Max' } },
  sparepart: { tab: 'Sparepart', key: 'nama', f: { nama: 'Nama sparepart', cocok: 'Untuk', satuan: 'Satuan', harga: 'Harga (Rp)|n', stok: 'Stok|n', min: 'Stok minimal|n' } },
  bengkel: { tab: 'Bengkel', key: 'nama', f: { nama: 'Nama bengkel', cabang: 'Cabang', layanan: 'Layanan', kontak: 'Kontak' } },
  cabang: { tab: 'Cabang', key: 'kode', f: { kode: 'Kode', nama: 'Nama cabang', alamat: 'Alamat', pic: 'Penanggung jawab' } }
};
// bila kunci diganti, isi tab lain yang memakainya ikut diganti
const REFS = {
  kendaraan: [['riwayat', 'k'], ['temuan', 'k'], ['km', 'k'], ['aksi', 'k']], servis: [['riwayat', 'unit']], driver: [['aksi', 'drv']],
  cabang: [['kendaraan', 'cabang'], ['driver', 'cabang'], ['bengkel', 'cabang']], bengkel: [['riwayat', 'bengkel'], ['temuan', 'bengkel']]
};

/* ------------------------------------------------------------------ sheet */
function props_() { return PropertiesService.getScriptProperties(); }
let SS_ = null;
function ss_() {
  if (SS_) return SS_;
  const id = props_().getProperty('SHEET_ID');
  if (!id) throw new Error('Server belum disiapkan: SHEET_ID belum diisi.');
  return SS_ = SpreadsheetApp.openById(id);
}
function has_(o, k) { return Object.prototype.hasOwnProperty.call(o, k); }
function open_(t) {
  if (!has_(TAB, t)) throw new Error('Data tidak dikenal.');
  const d = TAB[t], sh = ss_().getSheetByName(d.tab) || (t === 'aksi' ? ss_().getSheetByName('Aksiden') : null); // nama tab lama
  if (!sh) throw new Error('Tab "' + d.tab + '" tidak ditemukan.');
  const all = sh.getDataRange().getValues(), head = all[0].map(h => String(h).trim()), col = {}, typ = {};
  Object.keys(d.f).forEach(k => {
    const p = d.f[k].split('|');
    let i = head.indexOf(p[0]);
    if (i < 0) i = head.indexOf(p[0].replace(' Service', '')); // judul tanpa kata Service
    if (i < 0 && (k === d.key || k === 'k' || k === 'plat')) throw new Error('Kolom "' + p[0] + '" tidak ada di tab ' + d.tab + '.');
    if (i >= 0) col[k] = i; // kolom lain yang dihapus dari sheet dibaca kosong
    typ[k] = p[1] || 't';
  });
  return { t: t, d: d, sh: sh, rows: all.slice(1), col: col, typ: typ };
}
function out_(v, typ) {
  if (v === '' || v === null) return '';
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  if (typ === 'n') return typeof v === 'number' ? v : '';
  return String(v).trim();
}
function in_(v, typ) {
  if (v === '' || v === null || v === undefined) return '';
  if (typ === 'n') { const x = Number(v); if (!isFinite(x) || x < 0) throw new Error('Angka tidak valid.'); return x; }
  if (typ === 'd') {
    if (v === 'Tidak wajib') return v;
    if (!/^20\d\d-\d\d-\d\d$/.test(v)) throw new Error('Tanggal tidak valid.');
    return Utilities.parseDate(v, TZ, 'yyyy-MM-dd');
  }
  return "'" + String(v).slice(0, 2000); // tanda kutip: tetap teks, tidak jadi rumus, angka, atau tanggal
}
function read_(x) {
  const key = x.d.key || 'plat';
  return x.rows.map(r => { const o = {}; Object.keys(x.typ).forEach(k => o[k] = has_(x.col, k) ? out_(r[x.col[k]], x.typ[k]) : ''); return o; })
    .filter(o => o[key]);
}
// baris riwayat/temuan yang diketik langsung di sheet diberi ID
function fillIds_(t) {
  const x = open_(t);
  let max = maxId_(x);
  x.rows.forEach((r, i) => {
    if (String(r[x.col.k]).trim() && !String(r[x.col.id]).trim()) { x.sh.getRange(i + 2, x.col.id + 1).setValue(idStr_(x, ++max)); }
  });
}
function maxId_(x) { return x.rows.reduce((m, r) => Math.max(m, Number(String(r[x.col.id]).replace(/^\D+/, '')) || 0), 0); }
function idStr_(x, n) { return x.d.pre + ('000' + n).slice(-Math.max(4, String(n).length)); }

function data_(u) {
  const o = {}; let miss = false;
  Object.keys(TAB).forEach(t => {
    const x = open_(t); o[t] = read_(x);
    if (x.d.pre && x.rows.some(r => String(r[x.col.k]).trim() && !String(r[x.col.id]).trim())) miss = true;
  });
  if (miss) {
    lock_(() => { ['riwayat', 'temuan', 'km', 'aksi'].forEach(fillIds_); SpreadsheetApp.flush(); });
    ['riwayat', 'temuan', 'km', 'aksi'].forEach(t => o[t] = read_(open_(t)));
  }
  // untuk halaman versi lama yang masih terbuka
  o.last = o.riwayat.filter(r => r.unit).map(r => ({ tgl: r.tgl, plat: r.k, unit: r.unit, km: r.odo }));
  if (!u.admin) o.driver = o.driver.map(d => ({ cabang: d.cabang, sim: d.sim, status: d.status })); // tanpa nama dan nomor SIM
  if (!u.admin) o.aksi = []; // kejadian dan korban hanya untuk admin
  o.km = o.km.slice(-600); // cukup untuk menghitung rata-rata km per hari
  o.admin = u.admin;
  o.hari = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  return o;
}
function lock_(fn) {
  const l = LockService.getScriptLock();
  if (!l.tryLock(20000)) throw new Error('Server sedang sibuk. Coba lagi.');
  try { return fn(); } finally { l.releaseLock(); }
}

/* ------------------------------------------------------------------ simpan */
function find_(x, id) {
  const c = x.col[x.d.key];
  const i = x.rows.findIndex(r => out_(r[c], 't') === String(id));
  if (i < 0) throw new Error('Data "' + id + '" sudah tidak ada. Muat ulang halaman.');
  return i;
}
function put_(x, i, k, v) {
  if (!has_(x.typ, k)) throw new Error('Kolom tidak dikenal: ' + k);
  if (!has_(x.col, k)) throw new Error('Kolom "' + x.d.f[k].split('|')[0] + '" tidak ada di tab ' + x.d.tab + '.');
  x.sh.getRange(i + 2, x.col[k] + 1).setValue(in_(v, x.typ[k]));
}
function add_(x, o) {
  const kc = x.col[x.d.key === 'id' ? 'k' : x.d.key || 'plat'];
  let i = x.rows.length; // baris kosong pertama; tab Driver punya rumus sampai bawah
  while (i > 0 && !String(x.rows[i - 1][kc]).trim()) i--;
  if (i + 2 > x.sh.getMaxRows()) x.sh.insertRowAfter(x.sh.getMaxRows());
  Object.keys(o).forEach(k => { if (o[k] !== '' && o[k] !== null) put_(x, i, k, o[k]); });
}
// laporan dari akun biasa: hanya temuan baru, accident baru, update km, dan kenaikan odometer
function allowed_(op, u) {
  if (u.admin) return true;
  if ((op.t === 'temuan' || op.t === 'km' || op.t === 'aksi') && op.add) return true;
  return op.t === 'kendaraan' && op.max && Object.keys(op.max).join() === 'odo' && !op.set && !op.del;
}
function save_(ops, u) {
  if (!Array.isArray(ops) || !ops.length || ops.length > 60) throw new Error('Permintaan tidak valid.');
  ops.forEach(op => {
    if (op && op.t === 'last') throw new Error('Halaman ini versi lama. Muat ulang halaman lalu coba lagi.');
    if (!op || !has_(TAB, op.t)) throw new Error('Permintaan tidak valid.');
    if (!allowed_(op, u)) throw new Error('Hanya admin yang bisa mengubah data ini.');
  });
  return lock_(() => {
    const ids = {};
    ops.forEach(op => { one_(op, u, ids); SpreadsheetApp.flush(); });
    log_(u.email, ops);
    return { ids: ids, data: data_(u) };
  });
}
function one_(op, u, ids) {
  const x = open_(op.t);
  if (op.add) {
    const o = Object.assign({}, op.add);
    if (op.t === 'temuan') {
      const kd = open_('kendaraan');
      if (!kd.rows.some(r => String(r[kd.col.plat]).trim() === o.k)) throw new Error('Kendaraan tidak dikenal.');
      if (!String(o.ket || '').trim()) throw new Error('Tulis kerusakannya.');
      if (!u.admin) { o.status = 'Baru'; o.tgl = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); delete o.selesai; delete o.bengkel; delete o.jadwal; if (!/^data:/.test(o.foto || '')) o.foto = ''; }
      if (/^data:/.test(o.foto || '')) o.foto = photo_(o.foto, o.k);
    }
    if (op.t === 'km') {
      const kd = open_('kendaraan'), r = kd.rows.filter(r => String(r[kd.col.plat]).trim() === o.k)[0], v = Number(o.odo);
      if (!r) throw new Error('Kendaraan tidak dikenal.');
      if (!(v > 0) || v > (Number(r[kd.col.odo]) || 0)) throw new Error('Odometer tidak cocok dengan data kendaraan. Muat ulang halaman.');
      if (!u.admin) o.tgl = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
    }
    if (op.t === 'aksi') {
      const kd = open_('kendaraan');
      if (!kd.rows.some(r => String(r[kd.col.plat]).trim() === o.k)) throw new Error('Kendaraan tidak dikenal.');
      if (!String(o.ket || '').trim() || !String(o.lokasi || '').trim()) throw new Error('Isi lokasi dan kronologi.');
      if (!String(o.drv || '').trim()) throw new Error('Isi nama driver. Muat ulang halaman bila isiannya belum ada.');
      if (!/^20\d\d-\d\d-\d\d$/.test(o.tgl) || o.tgl > Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd')) throw new Error('Tanggal kejadian tidak valid.');
      if (!u.admin) { o.status = 'Baru'; if (!/^data:/.test(o.foto || '')) o.foto = ''; }
      if (/^data:/.test(o.foto || '')) o.foto = photo_(o.foto, 'Accident ' + o.k);
      if (o.dok) o.dok = docs_(o.dok, 'Accident ' + o.k, u.admin);
    }
    if (x.d.pre) {
      const has = /^(RS|TM|KM|AK)-\d+$/.test(o.id || '') && !x.rows.some(r => String(r[x.col.id]).trim() === o.id);
      const id = has && u.admin ? o.id : idStr_(x, maxId_(x) + 1);
      ids[o.id] = id; o.id = id;
    } else if (x.d.key && x.rows.some(r => String(r[x.col[x.d.key]]).trim().toLowerCase() === String(o[x.d.key]).trim().toLowerCase())) throw new Error('"' + o[x.d.key] + '" sudah ada.');
    return add_(x, o);
  }
  const id = has_(ids, op.id) ? ids[op.id] : op.id, i = find_(x, id);
  if (op.del) return x.sh.deleteRow(i + 2);
  if (op.t === 'aksi' && op.set && /^data:/.test(op.set.foto || '')) op.set.foto = photo_(op.set.foto, 'Accident ' + id);
  if (op.t === 'aksi' && op.set && op.set.dok) op.set.dok = docs_(op.set.dok, 'Accident ' + id, true);
  Object.keys(op.set || {}).forEach(k => {
    put_(x, i, k, op.set[k]);
    if (k === x.d.key) (REFS[op.t] || []).forEach(ref => {
      const y = open_(ref[0]);
      y.rows.forEach((r, j) => { if (String(r[y.col[ref[1]]]).trim() === String(id)) put_(y, j, ref[1], op.set[k]); });
    });
  });
  Object.keys(op.max || {}).forEach(k => {
    const old = Number(x.rows[i][x.col[k]]) || 0, v = Number(op.max[k]);
    if (!isFinite(v) || (old && v - old > MAX_KM)) throw new Error('Odometer terlalu jauh dari catatan terakhir.');
    if (v > old) put_(x, i, k, v);
  });
}
function log_(email, ops) {
  let sh = ss_().getSheetByName('Log');
  if (!sh) sh = mkLog_();
  const s = JSON.stringify(ops, (k, v) => k === 'foto' && /^data:/.test(v) ? '(foto)' : k === 'dok' ? String(v).replace(/data:[^\n]*/g, '(berkas)') : v);
  sh.appendRow([new Date(), email, s.slice(0, 5000)]);
}

/* ------------------------------------------------------------------ foto */
function folder_() {
  const id = props_().getProperty('FOTO_ID');
  if (id) return DriveApp.getFolderById(id);
  const f = DriveApp.createFolder('Rawat.in - Foto Temuan');
  props_().setProperty('FOTO_ID', f.getId());
  return f;
}
function photo_(url, plat) {
  const m = /^data:image\/jpeg;base64,([A-Za-z0-9+/=]+)$/.exec(url);
  if (!m || m[1].length > 1500000) throw new Error('Foto tidak valid.');
  const name = plat + ' ' + Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HHmmss') + '.jpg';
  return folder_().createFile(Utilities.newBlob(Utilities.base64Decode(m[1]), 'image/jpeg', name)).getUrl();
}
// dokumen accident: satu baris per berkas, "nama | isi atau link". Berkas disimpan privat di folder yang sama dengan foto
const DOC = { pdf: 'JVBERi', doc: '0M8R4K', xls: '0M8R4K', docx: 'UEsD', xlsx: 'UEsD' }; // awal isi berkas yang benar
function docs_(s, pre, admin) {
  const rows = String(s).split('\n').filter(Boolean);
  if (rows.length > 3) throw new Error('Paling banyak 3 dokumen.');
  const list = rows.map(r => {
    const i = r.lastIndexOf(' | '), name = r.slice(0, i).trim().slice(0, 90), v = r.slice(i + 3), ext = (/\.(\w+)$/.exec(name) || [])[1];
    if (i < 1) throw new Error('Dokumen tidak valid.');
    if (admin && /^https:\/\/(drive|docs)\.google\.com\/[\w\-\/?=&.]+$/.test(v)) return { name: name, url: v };
    const b = v.slice(v.indexOf(',') + 1);
    if (!/^data:;base64,/.test(v) || !has_(DOC, String(ext)) || b.indexOf(DOC[ext]) !== 0) throw new Error('Isi "' + name + '" bukan PDF, Word, atau Excel.');
    if (b.length > 6800000) throw new Error('"' + name + '" lebih dari 5 MB.');
    return { name: name, b: b };
  });
  return list.map(x => x.name + ' | ' + (x.url || folder_().createFile(Utilities.newBlob(Utilities.base64Decode(x.b), 'application/octet-stream', pre + ' ' + x.name)).getUrl())).join('\n');
}
function dok_(id, i, u) {
  if (!u.admin) throw new Error('Dokumen hanya bisa dibuka admin.');
  const o = read_(open_('aksi')).filter(t => t.id === String(id))[0];
  const m = o && /\/d\/([\w-]+)|[?&]id=([\w-]+)/.exec(o.dok.split('\n').filter(Boolean)[Number(i)] || '');
  if (!m) throw new Error('Dokumen tidak ditemukan.');
  return Utilities.base64Encode(file_(m[1] || m[2]).getBlob().getBytes());
}
function file_(id) {
  const f = DriveApp.getFileById(id), p = f.getParents(); let ok = false;
  while (p.hasNext()) if (p.next().getId() === folder_().getId()) ok = true;
  if (!ok) throw new Error('Berkas ini hanya bisa dibuka dari sheet.');
  return f;
}
// foto tetap privat di Drive; hanya foto yang tercatat di tab Temuan atau Accident yang dikirim ke web
function foto_(id, u) {
  const o = read_(open_('temuan')).concat(u.admin ? read_(open_('aksi')) : []).filter(t => t.id === String(id))[0];
  const m = o && /\/d\/([\w-]+)|[?&]id=([\w-]+)/.exec(o.foto);
  if (!m) throw new Error('Foto tidak ditemukan.');
  return 'data:image/jpeg;base64,' + Utilities.base64Encode(file_(m[1] || m[2]).getBlob().getBytes());
}

/* ------------------------------------------------------------------ web */
const API_FNS = { data: (a, u) => data_(u), save: (a, u) => save_(a[0], u), foto: (a, u) => foto_(a[0], u), dok: (a, u) => dok_(a[0], a[1], u) };
function doGet() { return json_({ ok: true, app: 'Rawat.in' }); }
function doPost(e) {
  let body, email;
  try { body = JSON.parse(e && e.postData ? e.postData.contents : '{}'); } catch (err) { return json_({ ok: false, error: 'Bad request.' }); }
  try { email = verifyToken_(String(body.token || '')); } catch (err) { return json_({ ok: false, auth: true, error: err.message }); }
  if (!has_(API_FNS, String(body.fn || ''))) return json_({ ok: false, error: 'Unknown action.' });
  try { return json_({ ok: true, result: API_FNS[body.fn](Array.isArray(body.args) ? body.args : [], { email: email, admin: isAdmin_(email) }) }); }
  catch (err) { return json_({ ok: false, error: err && err.message ? err.message : String(err) }); }
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function isAdmin_(email) {
  if (email === String(Session.getEffectiveUser().getEmail()).toLowerCase()) return true;
  const sh = ss_().getSheetByName('Users');
  return !!sh && sh.getDataRange().getValues().slice(1).some(r => String(r[0]).trim().toLowerCase() === email && String(r[2]).trim() === 'Admin');
}
function verifyToken_(tok) {
  if (!tok || tok.length > 4096) throw new Error('Silakan login.');
  const clientId = props_().getProperty('OAUTH_CLIENT_ID');
  if (!clientId) throw new Error('Server belum disiapkan: OAUTH_CLIENT_ID belum diisi.');
  const key = 'tok:' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, tok));
  const cache = CacheService.getScriptCache(), hit = cache.get(key);
  if (hit) return hit;
  const res = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(tok), { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw new Error('Login sudah kedaluwarsa. Silakan login lagi.');
  const t = JSON.parse(res.getContentText()), now = Math.floor(Date.now() / 1000), exp = Number(t.exp) || 0;
  if (t.aud !== clientId) throw new Error('Login untuk aplikasi lain.');
  if (['accounts.google.com', 'https://accounts.google.com'].indexOf(t.iss) < 0) throw new Error('Login tidak valid.');
  if (String(t.email_verified) !== 'true' || !t.email) throw new Error('Email Google belum terverifikasi.');
  if (exp <= now + 30) throw new Error('Login sudah kedaluwarsa. Silakan login lagi.');
  const email = String(t.email).toLowerCase();
  cache.put(key, email, Math.min(exp - now - 30, 3000));
  return email;
}

/* ------------------------------------------------------------------ pasang */
function mkLog_() {
  const sh = ss_().insertSheet('Log', ss_().getSheets().length);
  sh.getRange('A1:C1').setValues([['Waktu', 'Email', 'Perubahan']]).setFontWeight('bold');
  sh.setFrozenRows(1); sh.getRange('A:A').setNumberFormat('dd/MM/yyyy HH:mm:ss');
  return sh;
}
// Aman dijalankan ulang: tab dan kolom yang sudah ada tidak ditimpa.
function setup() {
  const ss = ss_();
  if (!ss.getSheetByName('Users')) {
    const sh = ss.insertSheet('Users', ss.getSheets().length);
    sh.getRange('A1:C1').setValues([['Email', 'Nama', 'Peran']]).setFontWeight('bold');
    sh.setFrozenRows(1); sh.setColumnWidth(1, 280);
    sh.getRange('C2:C200').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Admin']).build());
    sh.getRange('A1').setNote('Email Google yang boleh mengubah data serta melihat nama driver dan SIM di web Rawat.in.');
  }
  if (!ss.getSheetByName('Log')) mkLog_();
  folder_();
  return testSetup();
}
function testSetup() {
  const out = ['OAUTH_CLIENT_ID: ' + (props_().getProperty('OAUTH_CLIENT_ID') ? 'OK' : 'BELUM DIISI')];
  Object.keys(TAB).forEach(t => { try { out.push(TAB[t].tab + ': ' + read_(open_(t)).length + ' baris'); } catch (e) { out.push(TAB[t].tab + ': GAGAL ' + e.message); } });
  out.push('Pemilik (Admin): ' + Session.getEffectiveUser().getEmail());
  Logger.log(out.join('\n'));
  return out.join('\n');
}
