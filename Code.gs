/**
 * Server laporan job service (Google Apps Script)
 * Menyimpan setiap laporan dari semua HP ke sheet "DATA",
 * dan menyediakan daftar Service Order untuk Taufiq Maulana Ishaq.
 * Develop by Taufiq Maulana Ishaq
 */
const SHEET = 'DATA';
const SO_USER = 'TAUFIQMAULANAISHAQ'; // username menu SO (tanpa spasi, huruf besar)
const SO_PASS = 'Tmi270600_**';       // password menu SO
const MIN_VER = 2026112402;
// Aksi yang boleh tanpa login (pendaftaran & login). Aksi lain butuh token sesi saat MODE KUNCI aktif.
const OPEN_ = { ping: 1, creg: 1, sreg: 1, clogin: 1, auth2: 1, login: 1, chpass: 1, cpass: 1, cfg: 1 };          // laporan dari versi formulir yang lebih lama ditolak
const HEAD = ['UID', 'Diterima', 'Tanggal', 'Customer', 'No Unit', 'SN Unit', 'Type Job', 'Mekanik', 'No SO', 'HM', 'Status', 'ID HP', 'DATA (jangan diedit)'];

const FORM_FILE = 'Laporan_Job_Service_KKS.html'; // nama file formulir di Google Drive

// Link /exec membuka formulir langsung (file diambil dari Google Drive Anda).
// Update formulir: cukup ganti file di Drive dengan nama yang sama, link tidak berubah.

// Bisa dipasang dari Google Sheet (Ekstensi → Apps Script) maupun langsung dari script.new.
// Jika dari script.new, spreadsheet "SERVICE ORDER SITE KS" dibuat otomatis di Google Drive Anda.
function ss_() {
  let ss = null;
  try { ss = SpreadsheetApp.getActiveSpreadsheet(); } catch (e) {}
  if (ss) return ss;
  const pr = PropertiesService.getScriptProperties();
  const id = pr.getProperty('SS_ID');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  ss = SpreadsheetApp.create('SERVICE ORDER SITE KS');
  pr.setProperty('SS_ID', ss.getId());
  return ss;
}

// Jalankan sekali dari editor (tombol ▶ Jalankan) untuk memberi izin & membuat spreadsheet.
function setup() {
  const ss = ss_(); sheet_(); akun_();
  Logger.log('Spreadsheet siap: ' + ss.getUrl());
}

function doGet(e) {
  if (e && e.parameter && e.parameter.ping) return out_({ ok: true, info: 'Server laporan aktif' });
  let file = null;
  const it = DriveApp.getFilesByName(FORM_FILE);
  while (it.hasNext()) { const f = it.next(); if (!f.isTrashed() && (!file || f.getLastUpdated() > file.getLastUpdated())) file = f; }
  if (!file) {
    return HtmlService.createHtmlOutput('<p style="font-family:Arial;padding:20px">File <b>' + FORM_FILE +
      '</b> belum ada di Google Drive. Unggah file formulir ke Drive dengan nama tersebut, lalu buka link ini lagi.</p>');
  }
  const html = file.getBlob().getDataAsString('UTF-8').split('__SERVER__').join(ScriptApp.getService().getUrl());
  return HtmlService.createHtmlOutput(html)
    .setTitle('Site KKS · Laporan Job Service')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// Aksi baca tidak perlu antre kunci (supaya banyak HP bisa sinkron bersamaan)
const READ_ACTIONS_ = ['cfg','mget','ping','history','clogin','clist','pget','unget','psget','ulist','slist','jkget','hmget','cust','auth2','login','list'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  let locked = false;
  try {
    const b = JSON.parse(e.postData.contents || '{}');
    if (READ_ACTIONS_.indexOf(b.action) < 0) {
      if (!lock.tryLock(45000)) throw new Error('Server sedang sibuk menyimpan data lain, coba lagi sebentar');
      locked = true;
    }
    const sh = sheet_();
    const T = gate_(b);
    switch (b.action) {
      case 'cfg':       // status mode kunci server (untuk aplikasi)
        return out_({ ok: true, strict: strict_(), mver: mver_(), custs: custs_() });
      case 'strict': {  // Taufiq: nyalakan / matikan mode kunci server
        authOwner_(b.key);
        PropertiesService.getScriptProperties().setProperty('STRICT', b.on ? '1' : '');
        return out_({ ok: true, strict: !!b.on });
      }
      case 'mset': {    // Taufiq: unggah data induk (populasi, histori Excel, laporan manual) bertahap
        authOwner_(b.key);
        return out_(mset_(b));
      }
      case 'mget':      // data induk untuk aplikasi tanpa data bawaan (wajib login saat mode kunci)
        return out_(mget_(b));
      case 'ping':
        return out_({ ok: true });
      case 'save':
        if ((+b.ver || 0) < MIN_VER) throw new Error('versi formulir lama, gunakan file terbaru');
        return out_(save_(sh, b.record || {}));
      case 'history':   // data minimal untuk cek double service (tanpa PIC / nomor HP)
        return out_({ ok: true, items: rows_(sh).map(r => ({ sn: (r.rec.f || {}).snunit || r.rec.sn, unit: r.rec.unit, cust: r.rec.cust, date: r.rec.date, hm: (r.rec.f || {}).hm || '', job: r.rec.job, mech: (r.rec.f || {}).soname || (r.rec.f || {}).mech || '', mechs: (r.rec.f || {}).mech || '', type: r.rec.type || '', so: (r.rec.f || {}).so || '', uid: r.rec.uid, ap: r.rec.ap || 0, bl: String((r.rec.f || {}).backlog || '').slice(0, 300) })) });
      case 'creg': {    // pendaftaran akun pelanggan (status MENUNGGU sampai dikonfirmasi pemilik)
        const u = String(b.user || '').trim().toLowerCase();
        if (!/^[a-z0-9._]{3,30}$/.test(u)) throw new Error('username 3-30 huruf/angka, tanpa spasi');
        if (!b.ph || !b.cs || !b.name) throw new Error('data pendaftaran belum lengkap');
        const P = pel_();
        if (P.rows.some(r => r.user === u)) throw new Error('username sudah dipakai, pilih yang lain');
        P.sh.appendRow([u, b.ph, String(b.name).toUpperCase(), b.cs, b.cname || '', "'" + (b.hp || ''), b.job || '', 'MENUNGGU', new Date(), '', b64_(b.pw)]);
        return out_({ ok: true });
      }
      case 'clogin': {
        const r = pelLogin_(b.user, b.ph);
        return out_({ ok: true, cs: r.cs, name: r.name, cname: r.cname, exp: r.exp, tok: tok_(r.user || String(b.user).toLowerCase(), 'cust', r.cs, 30) });
      }
      case 'clist':
        authOwner_(b.key);
        return out_({ ok: true, items: pel_().rows.map(r => ({ user: r.user, name: r.name, cs: r.cs, cname: r.cname, hp: r.hp, job: r.job, status: r.status, exp: r.exp, daftar: r.daftar, pw: r.pw })) });
      case 'cset': {    // pemilik: AKTIF (6 bulan) / TOLAK / NONAKTIF
        authOwner_(b.key);
        const P = pel_(), r = P.rows.find(x => x.user === String(b.user || '').toLowerCase());
        if (!r) throw new Error('akun tidak ditemukan');
        const st = String(b.status || '').toUpperCase();
        let exp = r.exp;
        if (st === 'AKTIF') { const d = new Date(); d.setMonth(d.getMonth() + 6); exp = Utilities.formatDate(d, 'Asia/Makassar', 'yyyy-MM-dd'); }
        P.sh.getRange(r.row, 8, 1, 3).setValues([[st, P.sh.getRange(r.row, 9).getValue(), exp]]);
        return out_({ ok: true, exp });
      }
      case 'pget':      // part terpakai per service + PN baru
        return out_({ ok: true, used: pu_().rows.map(r => ({ key: r.key, parts: r.parts, oils: r.oils, by: r.by })), pn: pn_().rows, names: nm_().map });
      case 'pset': {    // mekanik edit part terpakai; PN baru masuk antrean persetujuan
        if (!b.key) throw new Error('data service tidak lengkap');
        const U = pu_(), row = U.rows.find(x => x.key === b.key), now = new Date();
        const vals = [b.key, b.sn || '', b.date || '', b.svc || '', JSON.stringify(b.parts || []), JSON.stringify(b.oils || {}), String(b.by || '').slice(0, 60), now];
        if (row) U.sh.getRange(row.row, 1, 1, 8).setValues([vals]); else U.sh.appendRow(vals);
        const NM = nm_();
        Object.keys(b.names || {}).forEach(k => { const pn = String(k).toUpperCase().trim(), v = String(b.names[k] || '').toUpperCase().trim(); if (pn && v && !NM.map[pn]) NM.sh.appendRow([pn, v, String(b.by || ''), new Date()]); });
        const P = pn_();
        (b.newpn || []).forEach(pn => {
          pn = String(pn).toUpperCase().trim();
          if (pn && !P.rows.some(x => x.type === b.type && x.svc === b.svc && x.pn === pn && x.status !== 'DITOLAK'))
            P.sh.appendRow([Utilities.getUuid().slice(0, 8), b.type || '', b.svc || '', pn, String((b.irep || {})[pn] || ''), 'MENUNGGU', String(b.by || ''), b.unit || '', b.date || '', now]);
        });
        return out_({ ok: true });
      }
      case 'unget':     // database populasi unit (menimpa data bawaan file HTML)
        return out_({ ok: true, items: un_().rows.map(r => ({ sn: r.sn, unit: r.unit, type: r.type, sneng: r.sneng, snchs: r.snchs, cust: r.cust, war: r.war, del: r.del })) });
      case 'psget':     // database part standar per type unit & service
        return out_({ ok: true, items: ps_().rows.map(r => ({ type: r.type, svc: r.svc, parts: r.parts, eo: r.eo, go: r.go, ho: r.ho, desc: r.desc, del: r.del })) });
      case 'unset':     // simpan populasi unit (Database)
      case 'psset':     // simpan part standar (Database)
      case 'nameset':   // ubah nama part (admin tanpa izin bebas → usulan ke Taufiq)
      case 'pnset':     // setujui / tolak PN baru
      case 'delete': {  // hapus laporan
        const A = auth_(b.key);
        if (A.kind === 'admin' && !A.bebas) { usulan_(b, A.name); return out_({ ok: true, pending: true }); }
        apply_(b, A.kind === 'owner' ? 'TAUFIQ' : A.name);
        return out_({ ok: true });
      }
      case 'ulist':     // Taufiq: daftar usulan admin
        authOwner_(b.key);
        return out_({ ok: true, items: us_().rows });
      case 'uset': {    // Taufiq: setujui / tolak usulan admin
        authOwner_(b.key);
        const U = us_(), r = U.rows.find(x => x.id === b.id);
        if (!r) throw new Error('usulan tidak ditemukan');
        if (r.status !== 'MENUNGGU') throw new Error('usulan sudah diputuskan');
        if (b.ok) apply_(r.data, r.by + ' (disetujui TAUFIQ)');
        U.sh.getRange(r.row, 7, 1, 2).setValues([[b.ok ? 'DISETUJUI' : 'DITOLAK', new Date()]]);
        return out_({ ok: true });
      }
      case 'sreg': {    // pendaftaran akun Sany (mekanik / supervisor / manager / admin), aktif setelah dikonfirmasi Taufiq
        const u = String(b.user || '').trim().toLowerCase();
        if (!/^[a-z0-9._]{3,30}$/.test(u)) throw new Error('username 3-30 huruf/angka, tanpa spasi');
        const j = JAB_[b.jab]; if (!j) throw new Error('pilih jabatan');
        if (!b.name || !b.hp) throw new Error('data pendaftaran belum lengkap');
        if (String(b.pass || '').length < 6) throw new Error('password minimal 6 karakter');
        const A = akunSh_();
        if (DEF_[u] || u === SO_USER.toLowerCase() || A.rows.some(r => r.user === u)) throw new Error('username sudah dipakai, pilih yang lain');
        A.sh.appendRow([u, 'h:' + pwh_(u, b.pass), String(b.name).toUpperCase().trim(), 'MENUNGGU', j[1], j[0], "'" + b.hp, '', new Date(), b64_(b.pass)]);
        return out_({ ok: true });
      }
      case 'slist': {   // Taufiq: semua akun Sany (terdaftar & mendaftar) + password (lihat saja)
        authOwner_(b.key);
        const A = akunSh_(), seen = {}, items = [];
        A.rows.filter(r => r.user !== SO_USER.toLowerCase()).forEach(r => { seen[r.user] = 1; const d = DEF_[r.user];
          items.push({ user: r.user, name: r.name || (d && d[1]) || r.user.toUpperCase(), status: stTxt_(r.st), kind: r.kind || (d && d[2]) || 'mek', jab: r.jab || jabOf_(r.kind || (d && d[2])), hp: r.hp, bebas: r.bebas, daftar: r.daftar, pw: r.pw || (r.pass.indexOf('h:') === 0 ? (d && r.pass.slice(2) === d[0] ? DEFPW_(r.user) : '') : r.pass) }); });
        Object.keys(DEF_).forEach(k => { if (!seen[k]) items.push({ user: k, name: DEF_[k][1], status: 'AKTIF', kind: DEF_[k][2] || 'mek', jab: jabOf_(DEF_[k][2] || 'mek'), hp: '', bebas: false, daftar: '', pw: DEFPW_(k) }); });
        return out_({ ok: true, items });
      }
      case 'sset': {    // Taufiq: setujui / tolak / nonaktifkan, ubah jabatan, izin admin tanpa persetujuan (password tidak bisa diubah)
        authOwner_(b.key);
        const u = String(b.user || '').trim().toLowerCase(), A = akunSh_();
        let r = A.rows.find(x => x.user === u);
        if (!r) { const d = DEF_[u]; if (!d) throw new Error('akun tidak ditemukan');
          A.sh.appendRow([u, 'h:' + d[0], d[1], 'YA', d[2] || 'mek', jabOf_(d[2] || 'mek'), '', '', '', b64_(DEFPW_(u))]); r = akunSh_().rows.find(x => x.user === u); }
        const st = { AKTIF: 'YA', NONAKTIF: 'TIDAK', TOLAK: 'TOLAK' }[String(b.status || '').toUpperCase()] || r.st || 'YA';
        const j = JAB_[b.jab], kind = j ? j[1] : r.kind, jab = j ? j[0] : r.jab;
        A.sh.getRange(r.row, 4, 1, 3).setValues([[st, kind, jab]]);
        A.sh.getRange(r.row, 8).setValue(kind === 'admin' && b.bebas ? 'YA' : '');
        return out_({ ok: true });
      }
      case 'jkget':     // jam kerja unit per hari, per pelanggan
        return out_({ ok: true, items: jk_().rows });
      case 'jkset': {
        auth_(b.key);
        const J = jk_(), it = (b.items || []).filter(x => x.cs && x.jam !== '' && +x.jam >= 0 && +x.jam <= 24);
        if (J.sh.getLastRow() > 1) J.sh.getRange(2, 1, J.sh.getLastRow() - 1, 4).clearContent();
        if (it.length) J.sh.getRange(2, 1, it.length, 4).setValues(it.map(x => [x.cs, x.cname || '', +x.jam, new Date()]));
        return out_({ ok: true, n: it.length });
      }
      case 'hmget': {   // HM terbaru per SN (sinkron ke semua akun)
        const m = {};
        hm_().rows.forEach(r => { const o = m[r.sn]; if (!o || r.date > o.date || (r.date === o.date && r.t >= o.t)) m[r.sn] = r; });
        return out_({ ok: true, items: Object.keys(m).map(k => ({ sn: k, hm: m[k].hm, date: m[k].date, by: m[k].by })) });
      }
      case 'hmset': {   // simpan update HM (manual / Excel)
        const it = (b.items || []).slice(0, 2000).filter(x => x.sn && /^\d+(\.\d+)?$/.test(String(x.hm)) && /^\d{4}-\d{2}-\d{2}$/.test(String(x.date)));
        if (!it.length) throw new Error('tidak ada data HM yang valid');
        const H = hm_(), now = new Date();
        H.sh.getRange(H.sh.getLastRow() + 1, 1, it.length, 6).setValues(it.map(x => [String(x.sn).toUpperCase(), x.unit || '', +x.hm, x.date, String(b.by || '').slice(0, 60), now]));
        return out_({ ok: true, n: it.length });
      }
      case 'cust': {    // data histori untuk pelanggan: hanya unit perusahaannya, tanpa No SO / PIC / HP
        const cs = pelLogin_(b.user, b.ph).cs;
        const del = {};
        rows_(sh).forEach(r => { if (String(r.rec.uid).indexOf('DEL|') === 0) del[String(r.rec.uid).slice(4)] = 1; });
        return out_({ ok: true, items: rows_(sh).filter(r => !del[r.rec.uid] && String(r.rec.uid).indexOf('DEL|') !== 0 && short_(r.rec.cust || (r.rec.f || {}).cust) === cs)
          .map(r => ({ sn: (r.rec.f || {}).snunit || r.rec.sn, unit: r.rec.unit, date: r.rec.date, hm: (r.rec.f || {}).hm || '', job: r.rec.job,
                       mech: String((r.rec.f || {}).soname || (r.rec.f || {}).mech || '').split(/[ ,\/]/)[0], ap: r.rec.ap || 0, bl: String((r.rec.f || {}).backlog || '').slice(0, 300) })) });
      }
      case 'auth2': {   // login Sany (Taufiq / SiteKKS / mekanik / supervisor / manager / admin)
        const r = sanyAuth_(b.user, b.pass);
        return out_({ ok: true, kind: r.kind, name: r.name, key: r.key, h: r.h, jab: r.jab, bebas: r.bebas, tok: tok_(r.key, r.kind, '', 30) });
      }
      case 'chpass': {  // ganti password akun Sany
        const r = sanyAuth_(b.user, b.old);
        const np = String(b.pass || '');
        if (np.length < 6) throw new Error('password baru minimal 6 karakter');
        const h = pwh_(r.key, np), A = akunSh_();
        const row = A.rows.find(x => x.user === r.key);
        if (row) { A.sh.getRange(row.row, 2, 1, 2).setValues([['h:' + h, r.name]]); A.sh.getRange(row.row, 5).setValue(r.kind); A.sh.getRange(row.row, 10).setValue(b64_(np)); }
        else A.sh.appendRow([r.key, 'h:' + h, r.name, 'YA', r.kind, jabOf_(r.kind), '', '', '', b64_(np)]);
        return out_({ ok: true, key: r.key, h });
      }
      case 'cpass': {   // ganti password akun customer
        const r = pelLogin_(b.user, b.ph);
        if (!b.nph) throw new Error('password baru kosong');
        const PS = pel_().sh; PS.getRange(r.row, 2).setValue(b.nph); if (b.pw) PS.getRange(r.row, 11).setValue(b64_(b.pw));
        return out_({ ok: true });
      }
      case 'login': {   // login Last Service: akun dikelola di sheet AKUN
        const acc = akun_().find(x => x.user === String(b.user || '').trim().toLowerCase());
        if (!acc || acc.pass !== String(b.pass || '')) throw new Error('username atau password salah');
        if (!acc.aktif) throw new Error('akun nonaktif');
        return out_({ ok: true, name: acc.name || acc.user, tok: tok_(acc.user, 'mek', '', 30) });
      }
      case 'list':
        auth_(b.key);
        return out_({ ok: true, records: rows_(sh).map(r => r.rec) });
      case 'approve': {   // persetujuan last service oleh pemilik (1 = setuju, -1 = tolak)
        auth_(b.key);
        const r = rows_(sh).find(x => x.rec.uid === b.uid);
        if (!r) throw new Error('laporan tidak ditemukan');
        r.rec.ap = b.ap === -1 ? -1 : 1;
        sh.getRange(r.row, HEAD.length).setValue(JSON.stringify(r.rec));
        return out_({ ok: true });
      }
      case 'override': {
        auth_(b.key);
        const r = rows_(sh).find(x => x.rec.uid === b.uid);
        if (!r) throw new Error('laporan tidak ditemukan');
        r.rec.o = b.o || {};
        sh.getRange(r.row, HEAD.length).setValue(JSON.stringify(r.rec));
        return out_({ ok: true });
      }
      default:
        throw new Error('aksi tidak dikenal');
    }
  } catch (err) {
    return out_({ ok: false, error: String(err.message || err) });
  } finally {
    if (locked) lock.releaseLock();
  }
}

function save_(sh, rec) {
  if (!rec.uid || !rec.date) throw new Error('data laporan tidak lengkap');
  const f = rec.f || {};
  const old = rows_(sh).find(x => x.rec.uid === rec.uid);
  if (old && old.rec.o) rec.o = old.rec.o;          // pertahankan editan di menu Service Order
  if (old && old.rec.ap) rec.ap = old.rec.ap;        // pertahankan status persetujuan last service
  const line = [rec.uid, new Date(), rec.date, rec.cust || '', rec.unit || '', f.snunit || rec.sn || '',
    rec.job || '', (f.soname || f.mech || ''), f.so || '', f.hm || '', f.status || '', rec.dev || '', JSON.stringify(rec)];
  if (old) sh.getRange(old.row, 1, 1, line.length).setValues([line]);
  else sh.appendRow(line);
  return { ok: true, updated: !!old };
}

function rows_(sh) {
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  const v = sh.getRange(2, HEAD.length, n, 1).getValues();
  const res = [];
  v.forEach((x, i) => { try { const rec = JSON.parse(x[0]); if (rec && rec.uid) res.push({ row: i + 2, rec }); } catch (e) {} });
  return res;
}

function sheet_() {
  const ss = ss_();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) {
    sh = ss.insertSheet(SHEET);
    sh.appendRow(HEAD);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEAD.length).setFontWeight('bold').setBackground('#0f2a4f').setFontColor('#ffffff');
  }
  return sh;
}

// Sheet AKUN: Username | Password | Nama | Aktif (YA/TIDAK). Tambah/ubah/nonaktifkan akun langsung di sheet ini.
function akun_() {
  const ss = ss_();
  let sh = ss.getSheetByName('AKUN');
  if (!sh) {
    sh = ss.insertSheet('AKUN');
    sh.appendRow(['Username', 'Password', 'Nama', 'Aktif (YA/TIDAK)']);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, 4).setFontWeight('bold').setBackground('#0f2a4f').setFontColor('#ffffff');
  }
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, 4).getDisplayValues().filter(r => r[0]).map(r => ({
    user: String(r[0]).trim().toLowerCase(), pass: String(r[1]), name: String(r[2]).trim(),
    aktif: String(r[3] || 'YA').trim().toUpperCase() !== 'TIDAK' }));
}

// kunci akses menu Admin: "USERNAME|password" milik Taufiq (owner) atau akun berjabatan Admin
function auth_(k) {
  const s = String(k || ''), i = s.indexOf('|');
  if (i < 0) throw new Error('kode akses salah');
  const u = s.slice(0, i), own = u.toUpperCase().replace(/\s+/g, '') === SO_USER;
  let r; try { r = sanyAuth_(own ? SO_USER : u, s.slice(i + 1)); } catch (e) { throw new Error('kode akses salah'); }
  if (r.kind !== 'owner' && r.kind !== 'admin') throw new Error('kode akses salah');
  return r;
}
function authOwner_(k) { const r = auth_(k); if (r.kind !== 'owner') throw new Error('hanya untuk Taufiq Maulana Ishaq'); return r; }

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* ================= Menu di Google Sheets: buat & ekspor Service Order bulanan ================= */
const SOH = ['No', 'Indonesia / Chinese Cust.', 'branch', '召请    日期 \nDate of Call', '客户姓名\nCustomer Name', '施工地点\nLocation Site', '机型 Type', '主机编号\nS/NUnit', 'Warranty (Y/N)', '召请电话\nReceive Call No.', '工作   小时\nHM', '故障内容\nGangguan yang dialami', '召请  时间 Time of Call\n', 'Depart', 'Go there', 'Tech Hour', 'Go Back', '责任     工程师 Mekanik', '处理方法\nCara Penanganan', 'UNIT NUMBER', '发动机号\nEngine S/N', '下车架号\n Chassis No.', 'Job Type', '资料是否齐全\nDocument Complete ', 'Remaks', 'Maintenance Active / Pasif', 'Component', 'Solution', 'Jenis Trouble', 'CRM NUMBER'];
const BULAN = ['JANUARI', 'FEBRUARI', 'MARET', 'APRIL', 'MEI', 'JUNI', 'JULI', 'AGUSTUS', 'SEPTEMBER', 'OKTOBER', 'NOVEMBER', 'DESEMBER'];

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Service Order')
    .addItem('Buat sheet service order bulanan', 'menuBuat')
    .addItem('Ekspor service order bulanan ke Excel', 'menuEkspor')
    .addToUi();
}

function askMonth_() {
  const ui = SpreadsheetApp.getUi();
  const now = new Date();
  const def = Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyy-MM');
  const r = ui.prompt('Service Order bulanan', 'Bulan (format TAHUN-BULAN, contoh ' + def + '):', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return null;
  const m = (r.getResponseText() || def).trim();
  if (!/^\d{4}-\d{2}$/.test(m)) { ui.alert('Format bulan salah. Contoh: ' + def); return null; }
  return m;
}

function menuBuat() {
  const m = askMonth_(); if (!m) return;
  const sh = buildMonth_(m);
  if (sh) ss_().setActiveSheet(sh);
}

function menuEkspor() {
  const m = askMonth_(); if (!m) return;
  const sh = buildMonth_(m); if (!sh) return;
  const name = m.replace('-', '') + '-SITEKS-SERVICEORDER-' + BULAN[+m.slice(5) - 1];
  const tmp = SpreadsheetApp.create(name);
  const c = sh.copyTo(tmp).setName(BULAN[+m.slice(5) - 1]);
  tmp.deleteSheet(tmp.getSheets()[0]);
  SpreadsheetApp.flush();
  const url = 'https://docs.google.com/spreadsheets/d/' + tmp.getId() + '/export?format=xlsx';
  const html = HtmlService.createHtmlOutput('<p style="font-family:Arial">File <b>' + name + '.xlsx</b> siap.</p><p><a href="' + url + '" target="_blank" style="font-family:Arial;font-size:16px">⬇ Unduh Excel</a></p><p style="font-family:Arial;color:#666;font-size:12px">Salinannya juga tersimpan di Google Drive Anda.</p>').setWidth(360).setHeight(170);
  SpreadsheetApp.getUi().showModalDialog(html, 'Ekspor Service Order');
}

function buildMonth_(m) {
  const recs = rows_(sheet_()).map(r => r.rec).filter(r => String(r.date || '').slice(0, 7) === m)
    .sort((a, b) => a.date < b.date ? -1 : a.date > b.date ? 1 : (a.id || 0) - (b.id || 0));
  if (!recs.length) { SpreadsheetApp.getUi().alert('Belum ada laporan di bulan ' + m + '.'); return null; }
  const ss = ss_();
  const nm = BULAN[+m.slice(5) - 1] + ' ' + m.slice(0, 4);
  let sh = ss.getSheetByName(nm);
  if (sh) sh.clear(); else sh = ss.insertSheet(nm);
  const rows = recs.map((x, i) => soRow_(x, i));
  sh.getRange(1, 1, 1, SOH.length).setValues([SOH]).setFontWeight('bold').setBackground('#0f2a4f').setFontColor('#ffffff').setWrap(true).setVerticalAlignment('middle');
  sh.getRange(2, 1, rows.length, SOH.length).setValues(rows);
  sh.getRange(2, 4, rows.length, 1).setNumberFormat('m/d/yy');
  sh.getRange(2, 13, rows.length, 1).setNumberFormat('m/d/yy h:mm');
  sh.getRange(2, 14, rows.length, 4).setNumberFormat('h:mm');
  sh.setFrozenRows(1);
  sh.getRange(1, 1, rows.length + 1, SOH.length).setBorder(true, true, true, true, true, true, '#bfbfbf', SpreadsheetApp.BorderStyle.SOLID);
  [5, 10, 8, 12, 32, 10, 10, 20, 9, 28, 8, 26, 16, 8, 8, 9, 8, 24, 60, 13, 14, 22, 16, 12, 10, 10, 12, 13, 16, 13]
    .forEach((w, i) => sh.setColumnWidth(i + 1, w * 7));
  return sh;
}

function psH_(t) { const m = String(t).toUpperCase().replace(/\s+/g, '').match(/^(?:PS|SERVICE|PM)?(\d+)H?(?:INITIAL)?$/); return m ? +m[1] : 0; }
function isPS_(h) { return h === 50 || (h > 0 && h % 250 === 0); }
// tanggal & jam ditulis sebagai angka seri Excel/Sheets supaya tidak terpengaruh zona waktu
function min_(hhmm) { if (!/^\d{1,2}:\d{2}$/.test(hhmm || '')) return null; const t = hhmm.split(':').map(Number); return t[0] * 60 + t[1]; }
function d_(iso, hhmm) {
  if (!iso) return '';
  const p = iso.split('-').map(Number);
  return (Date.UTC(p[0], p[1] - 1, p[2]) - Date.UTC(1899, 11, 30)) / 864e5 + (min_(hhmm) || 0) / 1440;
}
function t_(hhmm) { const m = min_(hhmm); return m == null ? '' : m / 1440; }
function dur_(a, b) { a = min_(a); b = min_(b); if (a == null || b == null) return ''; let d = b - a; if (d < 0) d += 1440; return d / 1440; }
function soRow_(x, i) {
  const f = x.f || {}, job = String(x.job || '').toUpperCase(), h = psH_(job);
  let gg = job, jt = 'REPAIR', comp = '', sol = '', jen = '';
  if (job === 'PDI') { gg = 'PRE DELIVERY INSPECTION'; jt = gg; comp = 'PDI'; jen = '检查Inspection'; }
  else if (job === 'HANDOVER UNIT') { jt = job; comp = 'HANDOVER'; jen = '交出Handover'; }
  else if (job === 'START UP') { jt = job; comp = 'START UP'; jen = '检查Inspection'; }
  else if (isPS_(h)) { gg = 'SERVICE ' + h + 'H'; jt = 'MAINTENANCE'; comp = 'SERVICE'; sol = 'MAINTENANCE'; jen = '保养Maintenance'; }
  const fin = String(f.status || '').toLowerCase() === 'finish';
  const br = String(f.branch || 'SANY PERKASA ASERA').toUpperCase();
  const war = f.warranty ? (f.warranty === 'WARRANTY' ? 'Y' : 'N') : '';
  const hm = /^\d+(\.\d+)?$/.test(f.hm || '') ? Number(f.hm) : (f.hm || '');
  const crm = /^\d{1,15}$/.test(f.so || '') ? Number(f.so) : (f.so || '');
  const row = [i + 1, 'CN', br.indexOf('ASERA') >= 0 ? 'ASERA' : br, d_(x.date), f.cust || x.cust || '', 'SITE KS', f.tunit || x.type || '', f.snunit || x.sn || '', war,
    [f.pic, f.hp].filter(String).join(' ').toUpperCase(), hm, gg, d_(x.date, f.tdep), t_(f.tdep), t_(f.tarr), dur_(f.tarr, f.tfin), t_(f.toff),
    String(f.soname || f.mech || '').toUpperCase(), String(f.djobx || '').toUpperCase(), f.unit || x.unit || '', f.sneng || '', f.snchs || '', jt,
    fin ? 'Completed' : '', fin ? 'RFU' : String(f.status || '').toUpperCase(), 'Active', comp, sol, jen, crm];
  Object.keys(x.o || {}).forEach(c => { if (+c > 0) row[+c] = x.o[c]; });
  return row;
}


/* ===== akses pelanggan (kode dibuat di menu SO formulir) ===== */
const SHORT_ = [["KRISTAL","KMJ"],["FUXIANG","FMI"],["ZHONGREN","ZHONGREN"],["KONUTARA","KS"],["MUTUAL REALITY","MRI"],["SUMBER DAYA MOROWALI","SDM"],["BAHANA","BSA"],["PANCA PERTIWI","PPT"],["KONAWE UTARA","KKU"],["SIFANG","SIFANG"],["PRIMA UTAMA","PUL"],["COLORADO","CAB"],["GARDA","GAP"],["CHARM","CHARM"],["MULIA RENTALINDO","MRP"],["NEXUS","NEXUS"]];
function short_(c) { const C = String(c || '').toUpperCase(); const m = SHORT_.find(x => C.indexOf(x[0]) >= 0); return m ? m[1] : ''; }
function h53_(str) { let h1 = 0xdeadbeef ^ 7, h2 = 0x41c6ce57 ^ 11;
  for (let r = 0; r < 3; r++) for (let i = 0; i < str.length; i++) { const c = str.charCodeAt(i); h1 = Math.imul(h1 ^ c, 2654435761); h2 = Math.imul(h2 ^ c, 1597334677); }
  h1 = Math.imul(h1 ^ (h1 >>> 16), 2246822507) ^ Math.imul(h2 ^ (h2 >>> 13), 3266489909); h2 = Math.imul(h2 ^ (h2 >>> 16), 2246822507) ^ Math.imul(h1 ^ (h1 >>> 13), 3266489909);
  return (4294967296 * (2097151 & h2) + (h1 >>> 0)).toString(36); }
function custCheck_(name, code) {
  const m = String(code || '').trim().toUpperCase().match(/^([A-Z0-9]+)-(\d{6})-([A-Z0-9]{6})$/);
  if (!m) throw new Error('kode akses salah');
  const nm = String(name || '').toUpperCase().replace(/[^A-Z]/g, '');
  if (h53_('CUST#KKS|' + m[1] + '|' + nm + '|' + m[2]).slice(0, 6).toUpperCase() !== m[3]) throw new Error('kode akses salah');
  const e = m[2], exp = new Date(2000 + (+e.slice(0, 2)), +e.slice(2, 4) - 1, +e.slice(4, 6), 23, 59, 59);
  if (new Date() > exp) throw new Error('kode akses kedaluwarsa');
  return m[1];
}

/* ===== akun pelanggan: sheet PELANGGAN ===== */
function pel_() {
  const ss = ss_();
  let sh = ss.getSheetByName('PELANGGAN');
  if (!sh) {
    sh = ss.insertSheet('PELANGGAN');
    sh.appendRow(['Username', 'Password (terenkripsi)', 'Nama', 'Kode PT', 'Perusahaan', 'No HP', 'Jabatan', 'Status (MENUNGGU/AKTIF/TOLAK/NONAKTIF)', 'Tanggal daftar', 'Berlaku s/d']);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, 10).setFontWeight('bold').setBackground('#0f2a4f').setFontColor('#ffffff');
  }
  const n = sh.getLastRow() - 1;
  if (sh.getLastColumn() < 11) sh.getRange(1, 11).setValue('Password (tersamar, hanya dilihat Taufiq)');
  const v = n > 0 ? sh.getRange(2, 1, n, 11).getDisplayValues() : [];
  return { sh, rows: v.map((r, i) => ({ row: i + 2, user: String(r[0]).trim().toLowerCase(), ph: r[1], name: r[2], cs: r[3], cname: r[4], hp: r[5], job: r[6],
    status: String(r[7] || '').trim().toUpperCase(), daftar: r[8], exp: r[9], pw: unb64_(r[10]) })).filter(r => r.user) };
}
function pelLogin_(user, ph) {
  const r = pel_().rows.find(x => x.user === String(user || '').trim().toLowerCase());
  if (!r || r.ph !== String(ph || '')) throw new Error('username atau password salah');
  if (r.status === 'MENUNGGU') throw new Error('akun menunggu konfirmasi');
  if (r.status !== 'AKTIF') throw new Error('akun nonaktif');
  if (r.exp && new Date() > new Date(r.exp + 'T23:59:59')) throw new Error('masa berlaku akun habis');
  return r;
}

/* ===== update HM: sheet HM (bisa juga diisi/ditempel langsung dari Excel) ===== */
function hm_() {
  const ss = ss_();
  let sh = ss.getSheetByName('HM');
  if (!sh) {
    sh = ss.insertSheet('HM');
    sh.appendRow(['SN Unit', 'No Unit', 'HM', 'Tanggal (yyyy-mm-dd)', 'Oleh', 'Waktu input']);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, 6).setFontWeight('bold').setBackground('#0f2a4f').setFontColor('#ffffff');
    sh.getRange('D:D').setNumberFormat('@');
  }
  const n = sh.getLastRow() - 1;
  const v = n > 0 ? sh.getRange(2, 1, n, 6).getValues() : [];
  const ds = d => d instanceof Date ? Utilities.formatDate(d, 'Asia/Makassar', 'yyyy-MM-dd') : String(d || '').trim();
  return { sh, rows: v.filter(r => r[0] && r[2] !== '').map(r => ({ sn: String(r[0]).toUpperCase().replace(/[^A-Z0-9]/g, ''), hm: +r[2], date: ds(r[3]), by: r[4], t: r[5] instanceof Date ? r[5].getTime() : 0 })) };
}

/* ===== jam kerja unit per pelanggan: sheet JAM KERJA ===== */
function jk_() {
  const ss = ss_();
  let sh = ss.getSheetByName('JAM KERJA');
  if (!sh) {
    sh = ss.insertSheet('JAM KERJA');
    sh.appendRow(['Kode PT', 'Perusahaan', 'Jam kerja / hari', 'Diubah']);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, 4).setFontWeight('bold').setBackground('#0f2a4f').setFontColor('#ffffff');
  }
  const n = sh.getLastRow() - 1;
  const v = n > 0 ? sh.getRange(2, 1, n, 3).getValues() : [];
  return { sh, rows: v.filter(r => r[0] && r[2] !== '').map(r => ({ cs: String(r[0]).trim().toUpperCase(), jam: +r[2] })) };
}

/* ===== akun Sany: default + password yang sudah diganti (disimpan terenkripsi di sheet AKUN) ===== */
const DEF_ = { sitekks: ['g4j63005s3', 'SITE KKS', 'gen'], rendi: ['1n9zvw8s9hx', 'RENDI ANDIKA PUTRA'], ananda: ['1t5iju5x2p2', 'ANANDA TRI CAHYONO'],
  osama: ['4nh9ky7dmc', 'OSAMA ROZA RIZALDI'], rizki: ['2fu8usdks85', 'RIZKY DWI YULIANTO'], rizky: ['uk7552t2jm', 'RIZKY DWI YULIANTO'],
  hamzah: ['1jsjghbzkxw', 'HAMZAH'], rifan: ['194rokja2sv', 'RIFAN'],
  baibo: ['2d7j13nz7pl', 'BAI BO', 'lead'] };   // atasan (manager): hanya lihat DailyAct, Service, Next Service
function pwh_(u, p) { return h53_('KKS#2026|' + u + '|' + p); }
function akunSh_() {
  akun_();
  const sh = ss_().getSheetByName('AKUN');
  if (sh.getLastColumn() < 10) sh.getRange(1, 1, 1, 10).setValues([['Username', 'Password (terenkripsi)', 'Nama', 'Status (YA/TIDAK/MENUNGGU/TOLAK)', 'Jenis', 'Jabatan', 'No HP', 'Admin tanpa persetujuan (YA)', 'Tanggal daftar', 'Password (tersamar, hanya dilihat Taufiq)']]);
  const n = sh.getLastRow() - 1, v = n > 0 ? sh.getRange(2, 1, n, 10).getDisplayValues() : [];
  return { sh, rows: v.map((r, i) => { const st = String(r[3] || 'YA').trim().toUpperCase();
    return { row: i + 2, user: String(r[0]).trim().toLowerCase().replace(/\s+/g, ''), pass: String(r[1]), name: r[2], st, aktif: st === 'YA' || st === 'AKTIF', kind: r[4], jab: r[5], hp: r[6], bebas: String(r[7]).toUpperCase() === 'YA', daftar: r[8], pw: unb64_(r[9]) }; }).filter(r => r.user) };
}
function sanyAuth_(user, pass) {
  const raw = String(user || '').trim(), p = String(pass || '');
  const own = raw.toUpperCase().replace(/\s+/g, '') === SO_USER;
  const key = own ? SO_USER : raw.toLowerCase().replace(/\s+/g, ''), k2 = own ? SO_USER.toLowerCase() : key;
  const row = akunSh_().rows.find(x => x.user === k2);
  let ok = false, h = pwh_(key, p);
  if (row && row.pass) {
    if (row.st === 'MENUNGGU') throw new Error('akun belum dikonfirmasi Taufiq');
    if (row.st === 'TOLAK') throw new Error('pendaftaran akun ditolak');
    if (!row.aktif) throw new Error('akun nonaktif');
    ok = row.pass.indexOf('h:') === 0 ? row.pass.slice(2) === h : row.pass === p;
  } else if (own) ok = p === SO_PASS;
  else if (DEF_[key]) ok = DEF_[key][0] === h;
  if (!ok) throw new Error('username atau password salah');
  const kind = own ? 'owner' : (row && row.kind) || (DEF_[key] && DEF_[key][2]) || 'mek';
  const name = own ? 'TAUFIQ MAULANA ISHAQ' : (row && row.name) || (DEF_[key] && DEF_[key][1]) || key.toUpperCase();
  return { kind, name, key, h, jab: own ? 'PEMILIK' : (row && row.jab) || jabOf_(kind), bebas: !!(row && row.bebas) };
}

/* ===== jabatan & password tersamar ===== */
const JAB_ = { mek: ['MEKANIK', 'mek'], spv: ['SUPERVISOR', 'lead'], mgr: ['MANAGER', 'lead'], admin: ['ADMIN', 'admin'] };
function jabOf_(kind) { return { owner: 'PEMILIK', admin: 'ADMIN', lead: 'SUPERVISOR / MANAGER', gen: 'AKUN UMUM', mek: 'MEKANIK' }[kind || 'mek'] || 'MEKANIK'; }
function DEFPW_(u) { return u === 'sitekks' ? 'KS-KKU-TMS' : u === 'baibo' ? 'BaiBo01KKS' : 'Akses123'; }
function b64_(x) { return x ? 'b:' + Utilities.base64Encode(String(x), Utilities.Charset.UTF_8) : ''; }
function unb64_(x) { x = String(x || ''); if (x.indexOf('b:') !== 0) return x; try { return Utilities.newBlob(Utilities.base64Decode(x.slice(2))).getDataAsString('UTF-8'); } catch (e) { return ''; } }
function stTxt_(st) { return { YA: 'AKTIF', AKTIF: 'AKTIF', TIDAK: 'NONAKTIF', MENUNGGU: 'MENUNGGU', TOLAK: 'TOLAK' }[st] || st; }

/* ===== usulan admin: perubahan sparepart & hapus laporan menunggu persetujuan Taufiq ===== */
function us_() {
  const ss = ss_(); let sh = ss.getSheetByName('USULAN ADMIN');
  if (!sh) { sh = ss.insertSheet('USULAN ADMIN'); sh.appendRow(['ID', 'Jenis', 'Ringkasan', 'Data (JSON)', 'Oleh', 'Waktu', 'Status (MENUNGGU/DISETUJUI/DITOLAK)', 'Diputuskan']); sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, 8).setFontWeight('bold').setBackground('#0f2a4f').setFontColor('#ffffff'); }
  const n = sh.getLastRow() - 1, v = n > 0 ? sh.getRange(2, 1, n, 8).getDisplayValues() : [];
  const js = x => { try { return JSON.parse(x); } catch (e) { return {}; } };
  return { sh, rows: v.map((r, i) => ({ row: i + 2, id: r[0], jenis: r[1], info: r[2], data: js(r[3]), by: r[4], t: r[5], status: String(r[6] || '').toUpperCase(), done: r[7] })).filter(r => r.id) };
}
function usulan_(b, by) {
  const d = {}; ['action', 'id', 'status', 'replace', 'items', 'uid', 'info'].forEach(k => { if (b[k] != null) d[k] = b[k]; });
  const jenis = { pnset: 'PN baru', nameset: 'Nama part', delete: 'Hapus laporan', unset: 'Database unit', psset: 'Database part standar' }[b.action] || b.action;
  us_().sh.appendRow([Utilities.getUuid().slice(0, 8), jenis, String(b.info || '').slice(0, 300), JSON.stringify(d), by, new Date(), 'MENUNGGU', '']);
}
function apply_(b, by) {
  if (b.action === 'nameset') {
    const NM = nm_();
    (b.items || []).forEach(x => { const pn = String(x.pn || '').toUpperCase().trim(), v = String(x.name || '').toUpperCase().trim(); if (!pn) return;
      const r = NM.rows.find(q => q.pn === pn); if (r) NM.sh.getRange(r.row, 2, 1, 3).setValues([[v, by, new Date()]]); else NM.sh.appendRow([pn, v, by, new Date()]); });
  } else if (b.action === 'pnset') {
    const P = pn_(), r = P.rows.find(x => x.id === b.id);
    if (!r) throw new Error('data PN tidak ditemukan');
    P.sh.getRange(r.row, 5, 1, 2).setValues([[b.replace || '', String(b.status || '').toUpperCase()]]);
  } else if (b.action === 'unset') {
    const U = un_(), now = new Date();
    (b.items || []).slice(0, 3000).forEach(x => { const sn = String(x.sn || '').toUpperCase().replace(/[^A-Z0-9-]/g, ''); if (!sn) return;
      const vals = [sn, x.unit || '', x.type || '', x.sneng || '', x.snchs || '', x.cust || '', x.war || '', x.del ? 'YA' : '', by, now];
      const r = U.rows.find(q => q.k === sn.replace(/[^A-Z0-9]/g, ''));
      if (r) U.sh.getRange(r.row, 1, 1, 10).setValues([vals]); else { U.sh.appendRow(vals); U.rows.push({ row: U.sh.getLastRow(), k: sn.replace(/[^A-Z0-9]/g, '') }); } });
  } else if (b.action === 'psset') {
    const P = ps_(), now = new Date();
    (b.items || []).slice(0, 500).forEach(x => { const t = String(x.type || '').toUpperCase().trim(), sv = String(x.svc || '').toUpperCase().replace(/\s+/g, ''); if (!t || !sv) return;
      const vals = [t, sv, (x.parts || []).join(', '), +x.eo || 0, +x.go || 0, +x.ho || 0, x.desc || '', x.del ? 'YA' : '', by, now];
      const r = P.rows.find(q => q.type === t && q.svc === sv);
      if (r) P.sh.getRange(r.row, 1, 1, 10).setValues([vals]); else { P.sh.appendRow(vals); P.rows.push({ row: P.sh.getLastRow(), type: t, svc: sv }); } });
  } else if (b.action === 'delete') {
    const sh = sheet_(), r = rows_(sh).find(x => x.rec.uid === b.uid);
    if (r) { const rec = r.rec; sh.deleteRow(r.row);
      save_(sh, { uid: 'DEL|' + b.uid, date: rec.date, unit: '(DIHAPUS) ' + (rec.unit || ''), cust: rec.cust || '', job: 'DIHAPUS', f: {}, del: 1 }); }
  }
}

/* ===== database: populasi unit & part standar ===== */
function un_() {
  const ss = ss_(); let sh = ss.getSheetByName('UNIT');
  if (!sh) { sh = ss.insertSheet('UNIT'); sh.appendRow(['SN Unit', 'No Unit', 'Type', 'SN Engine', 'SN Chasis', 'Customer', 'Warranty', 'Hapus (YA)', 'Oleh', 'Waktu']); sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, 10).setFontWeight('bold').setBackground('#0f2a4f').setFontColor('#ffffff'); }
  const n = sh.getLastRow() - 1, v = n > 0 ? sh.getRange(2, 1, n, 8).getDisplayValues() : [];
  return { sh, rows: v.map((r, i) => ({ row: i + 2, sn: String(r[0]).toUpperCase().trim(), k: String(r[0]).toUpperCase().replace(/[^A-Z0-9]/g, ''), unit: r[1], type: r[2], sneng: r[3], snchs: r[4], cust: r[5], war: r[6], del: String(r[7]).toUpperCase() === 'YA' })).filter(r => r.k) };
}
function ps_() {
  const ss = ss_(); let sh = ss.getSheetByName('PART STANDAR');
  if (!sh) { sh = ss.insertSheet('PART STANDAR'); sh.appendRow(['Type unit', 'Service', 'Part number (pisah koma)', 'Engine oil (L)', 'Gear oil (L)', 'Hydraulic oil (L)', 'Keterangan', 'Hapus (YA)', 'Oleh', 'Waktu']); sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, 10).setFontWeight('bold').setBackground('#0f2a4f').setFontColor('#ffffff'); }
  const n = sh.getLastRow() - 1, v = n > 0 ? sh.getRange(2, 1, n, 8).getDisplayValues() : [];
  return { sh, rows: v.map((r, i) => ({ row: i + 2, type: String(r[0]).toUpperCase().trim(), svc: String(r[1]).toUpperCase().replace(/\s+/g, ''), parts: String(r[2]).split(/[,;\s]+/).map(x => x.trim().toUpperCase()).filter(Boolean), eo: +r[3] || 0, go: +r[4] || 0, ho: +r[5] || 0, desc: r[6], del: String(r[7]).toUpperCase() === 'YA' })).filter(r => r.type && r.svc) };
}

/* ===== part terpakai & PN baru ===== */
function pu_() {
  const ss = ss_(); let sh = ss.getSheetByName('PART PAKAI');
  if (!sh) { sh = ss.insertSheet('PART PAKAI'); sh.appendRow(['Key service', 'SN Unit', 'Tanggal', 'Service', 'Part (JSON)', 'Oli (JSON)', 'Oleh', 'Waktu']); sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, 8).setFontWeight('bold').setBackground('#0f2a4f').setFontColor('#ffffff'); }
  const n = sh.getLastRow() - 1, v = n > 0 ? sh.getRange(2, 1, n, 8).getDisplayValues() : [];
  const js = x => { try { return JSON.parse(x); } catch (e) { return null; } };
  return { sh, rows: v.map((r, i) => ({ row: i + 2, key: r[0], parts: js(r[4]) || [], oils: js(r[5]) || {}, by: r[6] })).filter(r => r.key) };
}
function pn_() {
  const ss = ss_(); let sh = ss.getSheetByName('PART BARU');
  if (!sh) { sh = ss.insertSheet('PART BARU'); sh.appendRow(['ID', 'Type unit', 'Service', 'PN baru', 'Mengganti PN', 'Status (MENUNGGU/DISETUJUI/DITOLAK)', 'Dari', 'Unit', 'Tanggal service', 'Waktu']); sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, 10).setFontWeight('bold').setBackground('#0f2a4f').setFontColor('#ffffff'); }
  const n = sh.getLastRow() - 1, v = n > 0 ? sh.getRange(2, 1, n, 10).getDisplayValues() : [];
  return { sh, rows: v.map((r, i) => ({ row: i + 2, id: r[0], type: r[1], svc: r[2], pn: String(r[3]).toUpperCase().trim(), replace: r[4], status: String(r[5] || '').toUpperCase(), by: r[6], unit: r[7], date: r[8] })).filter(r => r.id) };
}

function nm_() {
  const ss = ss_(); let sh = ss.getSheetByName('NAMA PART');
  if (!sh) { sh = ss.insertSheet('NAMA PART'); sh.appendRow(['Part number', 'Nama part', 'Oleh', 'Waktu']); sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, 4).setFontWeight('bold').setBackground('#0f2a4f').setFontColor('#ffffff'); }
  const n = sh.getLastRow() - 1, v = n > 0 ? sh.getRange(2, 1, n, 2).getDisplayValues() : [], map = {};
  const rows = v.map((r, i) => ({ row: i + 2, pn: String(r[0]).toUpperCase().trim(), name: r[1] })).filter(r => r.pn);
  rows.forEach(r => map[r.pn] = r.name);
  return { sh, rows, map };
}

/* ===== Keamanan: token sesi & mode kunci ===== */
function secret_() {
  const pr = PropertiesService.getScriptProperties();
  let k = pr.getProperty('SECRET');
  if (!k) { k = Utilities.getUuid() + Utilities.getUuid(); pr.setProperty('SECRET', k); }
  return k;
}
function sig_(s) { return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(s, secret_())).replace(/=+$/, ''); }
function tok_(user, kind, cs, days) {
  const p = Utilities.base64EncodeWebSafe(JSON.stringify({ u: String(user || ''), k: kind, c: cs || '', x: Date.now() + days * 864e5 }), Utilities.Charset.UTF_8).replace(/=+$/, '');
  return p + '.' + sig_(p);
}
function vtok_(t) {
  t = String(t || ''); const i = t.indexOf('.'); if (i < 1) return null;
  const p = t.slice(0, i); if (sig_(p) !== t.slice(i + 1)) return null;
  try { const o = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(p + '==='.slice((p.length + 3) % 4))).getDataAsString()); return o.x > Date.now() ? o : null; } catch (e) { return null; }
}
function strict_() { return PropertiesService.getScriptProperties().getProperty('STRICT') === '1'; }
function gate_(b) {
  const t = vtok_(b.tok);
  if (OPEN_[b.action] || !strict_()) return t;
  if (t) return t;
  if (b.key) { try { auth_(b.key); return { k: 'key' }; } catch (e) {} }
  throw new Error('sesi habis, silakan login ulang');
}
/* ===== Data induk (pengganti data bawaan di file HTML) ===== */
function mst_() {
  const ss = ss_(); let sh = ss.getSheetByName('DATA INDUK');
  if (!sh) { sh = ss.insertSheet('DATA INDUK'); sh.appendRow(['Nama', 'Bagian', 'Isi (jangan diedit)', 'Versi', 'Waktu']); sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, 5).setFontWeight('bold').setBackground('#0f2a4f').setFontColor('#ffffff'); }
  return sh;
}
function custs_() {   // daftar nama perusahaan untuk form pendaftaran customer (tanpa data unit)
  const c = CacheService.getScriptCache(), k = 'custs|' + mver_(), hit = c.get(k); if (hit) return JSON.parse(hit);
  const u = mget_({}).units || [], seen = {}, out = [];
  u.forEach(r => { const n = String(r[5] || '').trim(); if (n && !seen[n.toUpperCase()]) { seen[n.toUpperCase()] = 1; out.push(n); } });
  try { c.put(k, JSON.stringify(out), 21600); } catch (e) {}
  return out;
}
function mver_() { return PropertiesService.getScriptProperties().getProperty('MVER') || ''; }
function mset_(b) {
  const name = String(b.name || ''); if (!/^(units|hist|seed|pics)$/.test(name)) throw new Error('nama data tidak dikenal');
  const sh = mst_(), parts = b.parts || [];
  if (+b.from === 0) {   // bagian pertama: hapus isi lama dengan nama yang sama
    const n = sh.getLastRow() - 1;
    if (n > 0) { const v = sh.getRange(2, 1, n, 1).getValues(); for (let i = v.length - 1; i >= 0; i--) if (v[i][0] === name) sh.deleteRow(i + 2); }
  }
  if (parts.length) sh.getRange(sh.getLastRow() + 1, 1, parts.length, 5).setValues(parts.map((x, i) => [name, (+b.from || 0) + i, x, String(b.ver || ''), new Date()]));
  if (b.last) PropertiesService.getScriptProperties().setProperty('MVER', String(b.ver || Date.now()));
  return { ok: true, n: parts.length };
}
function mget_(b) {
  const ver = mver_(); if (b.ver && b.ver === ver) return { ok: true, ver, same: true };
  const sh = mst_(), n = sh.getLastRow() - 1, v = n > 0 ? sh.getRange(2, 1, n, 3).getValues() : [], g = {};
  v.forEach(r => { (g[r[0]] = g[r[0]] || []).push([+r[1], String(r[2])]); });
  const js = k => { const a = (g[k] || []).sort((x, y) => x[0] - y[0]).map(x => x[1]).join(''); try { return a ? JSON.parse(a) : null; } catch (e) { return null; } };
  return { ok: true, ver, units: js('units') || [], hist: js('hist') || {}, seed: js('seed') || [], pics: js('pics') || [] };
}
