// === Jodoh Dekat — Google Apps Script (Code.gs) ===
// JANGAN unggah file ini ke GitHub publik (berisi sandi admin).
const ADMIN_USER = 'icalbwi';
const ADMIN_PASS = 'Ical200699!';
const SALT = 'ganti-teks-acak-ini';        // ganti dengan teks acak sebelum dipakai
const RESET_PASS = '123456';                 // sandi default saat admin menyetujui reset
const ADMIN_LIHAT_SEMUA = true;              // false = admin hanya melihat percakapan yang dilaporkan
const TTL = 24 * 3600 * 1000;                // status & foto galeri hilang setelah 24 jam
const SS = SpreadsheetApp.getActiveSpreadsheet();
const H = {
  Users: ['id','name','email','pass','photo','age','city','gender','bio','lat','lng','photos','photo_ts','ts','token'],
  Status: ['id','uid','text','fid','ts'],
  Pesan: ['id','from','to','type','text','fid','meta','ts'],
  Interaksi: ['id','sid','uid','type','text','ts'],
  Teman: ['id','from','to','status','ts'],
  Reset: ['id','uid','email','status','newpass','ts'],
  Laporan: ['id','by','other','ts']
};
const CACHE = {};

/* ---------- Sheet helpers (kolom otomatis ditambah jika sheet lama) ---------- */
function sh(n) {
  let s = SS.getSheetByName(n);
  if (!s) { s = SS.insertSheet(n); s.appendRow(H[n]); s.getRange(1, 1, s.getMaxRows(), H[n].length).setNumberFormat('@'); }
  if (!CACHE[n]) {
    let hd = s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0].map(String);
    const miss = H[n].filter(k => hd.indexOf(k) < 0);
    if (miss.length) {
      if (s.getMaxColumns() < hd.length + miss.length) s.insertColumnsAfter(s.getMaxColumns(), hd.length + miss.length - s.getMaxColumns());
      s.getRange(1, hd.length + 1, 1, miss.length).setValues([miss]);
      s.getRange(1, hd.length + 1, s.getMaxRows(), miss.length).setNumberFormat('@');
      hd = hd.concat(miss);
    }
    CACHE[n] = hd;
  }
  return s;
}
function rows(s) {
  const v = s.getDataRange().getValues(); const hd = v.shift();
  return v.map((r, i) => { const o = { _r: i + 2 }; hd.forEach((k, j) => o[k] = r[j]); return o; });
}
function put(s, o, r) {
  const a = CACHE[s.getName()].map(k => o[k] === undefined || o[k] === null ? '' : o[k]);
  const row = r || s.getLastRow() + 1;
  s.getRange(row, 1, 1, a.length).setNumberFormat('@').setValues([a]);
}
function delWhere(s, fn) { rows(s).filter(fn).reverse().forEach(r => s.deleteRow(r._r)); }

/* ---------- Util ---------- */
function uuid() { return Utilities.getUuid(); }
function hash(p) { return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, SALT + p)); }
function N(x) { if (x === '' || x == null) return ''; const v = +x; return isFinite(v) ? v : ''; }
function J(s, def) { try { const v = JSON.parse(s); return v == null ? def : v; } catch (e) { return def; } }
function tx(v, n) { v = String(v || '').trim().slice(0, n); return /^[=+\-@]/.test(v) ? ' ' + v : v; }
function img(p) { p = String(p || ''); return /^data:image\/(jpeg|png|webp);base64,/.test(p) && p.length < 45000 ? p : ''; }
function okImg(f) { return !!f && /^image\/(jpeg|png|webp|gif)$/.test(f.mime || '') && typeof f.data === 'string' && f.data.length < 7e6; }
function pk(a, b) { return [a, b].sort().join('|'); }
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function doGet() { return out({ ok: 'API aktif' }); }

/* ---------- Google Drive (foto, dokumen, suara) ---------- */
function folder() {
  const P = PropertiesService.getScriptProperties(), id = P.getProperty('FOLDER');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder('JodohDekat-Files'); P.setProperty('FOLDER', f.getId()); return f;
}
function saveFile(f, share) {
  const blob = Utilities.newBlob(Utilities.base64Decode(f.data), f.mime, f.name);
  const file = folder().createFile(blob);
  if (share) file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return file.getId();
}
function trash(id) { try { if (id) DriveApp.getFileById(id).setTrashed(true); } catch (e) {} }

/* ---------- Pembersihan otomatis (status & galeri 24 jam) ---------- */
function bersihkan() {
  const su = sh('Users'), ss = sh('Status'), si = sh('Interaksi'), sr = sh('Reset'), now = Date.now();
  rows(ss).filter(s => now - +s.ts > TTL).reverse().forEach(s => { trash(s.fid); delWhere(si, x => x.sid === s.id); ss.deleteRow(s._r); });
  rows(su).forEach(u => {
    const ph = J(u.photos, []), ts = J(u.photo_ts, []); if (!ph.length) return;
    const kp = [], kt = []; ph.forEach((id, i) => { if (now - (+ts[i] || 0) > TTL) trash(id); else { kp.push(id); kt.push(ts[i]); } });
    if (kp.length !== ph.length) { u.photos = JSON.stringify(kp); u.photo_ts = JSON.stringify(kt); put(su, u, u._r); }
  });
  delWhere(sr, r => now - +r.ts > 3 * TTL);
}
function maybeClean() {
  const P = PropertiesService.getScriptProperties();
  if (Date.now() - (+P.getProperty('LASTCLEAN') || 0) < 600000) return;
  P.setProperty('LASTCLEAN', String(Date.now()));
  const lock = LockService.getScriptLock();
  if (lock.tryLock(5000)) { try { bersihkan(); } finally { lock.releaseLock(); } }
}

/* ---------- Entry point ---------- */
function doPost(e) {
  let d; try { d = JSON.parse(e.postData.contents); } catch (er) { return out({ err: 'Permintaan tidak valid.' }); }
  const readOnly = ['data', 'file', 'resetcheck'].indexOf(d.a) >= 0;
  const lock = LockService.getScriptLock();
  if (!readOnly) lock.waitLock(30000);
  try { return out(handle(d)); }
  catch (er) { return out({ err: 'Terjadi kesalahan server.' }); }
  finally { if (!readOnly) lock.releaseLock(); }
}

function pub(u, admin) {
  return { id: u.id, name: u.name, age: N(u.age), city: u.city, gender: u.gender, bio: u.bio, photo: u.photo,
    photos: J(u.photos, []), photo_ts: J(u.photo_ts, []).map(Number), lat: N(u.lat), lng: N(u.lng), email: admin ? u.email : undefined };
}

function handle(d) {
  const su = sh('Users'), ss = sh('Status'), sm = sh('Pesan'), si = sh('Interaksi'), sr = sh('Reset'), sl = sh('Laporan'), sf = sh('Teman');
  const P = PropertiesService.getScriptProperties(), C = CacheService.getScriptCache();
  const users = rows(su);

  /* ----- publik: daftar, login, lupa sandi ----- */
  if (d.a === 'register') {
    const em = String(d.email || '').trim().toLowerCase(), nm = tx(d.name, 60), gd = (d.gender === 'pria' || d.gender === 'wanita') ? d.gender : '';
    if (!nm || !gd || !/^\S+@\S+\.\S+$/.test(em) || String(d.pass || '').length < 6 || !d.agree) return { err: 'Nama, jenis kelamin, email valid, sandi (min 6), dan persetujuan wajib diisi.' };
    if (users.some(u => String(u.email).toLowerCase() === em)) return { err: 'Email sudah terdaftar.' };
    const u = { id: uuid(), name: nm, email: em, pass: hash(d.pass), photo: img(d.photo), age: N(d.age), city: tx(d.city, 60), gender: gd, bio: tx(d.bio, 200),
      lat: N(d.lat), lng: N(d.lng), photos: '[]', photo_ts: '[]', ts: Date.now(), token: uuid() };
    put(su, u); return { token: u.token };
  }
  if (d.a === 'login') {
    const id = String(d.id || '').trim(), key = 'f_' + id.toLowerCase().slice(0, 80), n = +C.get(key) || 0;
    if (n >= 8) return { err: 'Terlalu banyak percobaan. Coba lagi 15 menit lagi.' };
    const fail = () => { C.put(key, String(n + 1), 900); return { err: id === ADMIN_USER ? 'Username atau sandi salah.' : 'Email atau sandi salah.' }; };
    if (id === ADMIN_USER) {
      if (d.pass !== ADMIN_PASS) return fail();
      let t = P.getProperty('ADMIN_TOKEN'); if (!t) { t = uuid(); P.setProperty('ADMIN_TOKEN', t); }
      return { token: t };
    }
    const u = users.find(x => String(x.email).toLowerCase() === id.toLowerCase() && x.pass === hash(d.pass));
    if (!u) return fail();
    if (!u.token) { u.token = uuid(); put(su, u, u._r); }
    return { token: u.token };
  }
  if (d.a === 'forgot') {
    const u = users.find(x => String(x.email).toLowerCase() === String(d.email || '').trim().toLowerCase());
    if (!u || String(u.name).trim().toLowerCase() !== String(d.name || '').trim().toLowerCase()) return { err: 'Nama dan email tidak cocok dengan akun terdaftar.' };
    delWhere(sr, r => r.uid === u.id);
    const r = { id: uuid(), uid: u.id, email: u.email, status: 'menunggu', newpass: '', ts: Date.now() };
    put(sr, r); return { rid: r.id };
  }
  if (d.a === 'resetcheck') {
    const r = rows(sr).find(x => x.id === d.rid);
    if (!r) return { err: 'Permintaan tidak ditemukan.' };
    if (r.status !== 'selesai') return { status: 'menunggu' };
    sr.deleteRow(r._r); return { pass: r.newpass };
  }

  /* ----- wajib login ----- */
  let me = null, admin = false;
  if (d.t && d.t === P.getProperty('ADMIN_TOKEN')) { admin = true; me = { id: 'admin', name: 'Admin' }; }
  else me = users.find(u => d.t && u.token === d.t);
  if (!me) return { err: 'auth' };

  const isFriend = (a, b) => rows(sf).some(f => f.status === 'diterima' && ((f.from === a && f.to === b) || (f.from === b && f.to === a)));
  const canSee = s => s && (admin || s.uid === me.id || isFriend(me.id, s.uid));
  const purge = id => {
    rows(sm).filter(m => m.from === id || m.to === id).forEach(m => trash(m.fid));
    rows(ss).filter(s => s.uid === id).forEach(s => { trash(s.fid); delWhere(si, x => x.sid === s.id); });
    const u = users.find(x => x.id === id); if (u) J(u.photos, []).forEach(trash);
    delWhere(ss, s => s.uid === id); delWhere(si, x => x.uid === id); delWhere(sm, m => m.from === id || m.to === id);
    delWhere(sf, f => f.from === id || f.to === id); delWhere(sr, r => r.uid === id); delWhere(sl, r => r.by === id || r.other === id); delWhere(su, x => x.id === id);
  };

  if (d.a === 'data') {
    maybeClean();
    const now = Date.now(), mine = admin ? [] : rows(sf).filter(f => f.from === me.id || f.to === me.id), ok = {};
    mine.filter(f => f.status === 'diterima').forEach(f => ok[f.from === me.id ? f.to : f.from] = 1);
    const reps = admin ? rows(sl) : [], rp = {}; reps.forEach(r => rp[pk(r.by, r.other)] = 1);
    const sts = rows(ss).filter(s => now - +s.ts < TTL && (admin || s.uid === me.id || ok[s.uid])).slice(-100).reverse()
      .map(s => ({ id: s.id, uid: s.uid, text: s.text, fid: s.fid, ts: +s.ts }));
    const vis = {}; sts.forEach(s => vis[s.id] = 1);
    const inter = rows(si).filter(x => vis[x.sid]).map(x => ({ id: x.id, sid: x.sid, uid: x.uid, type: x.type, text: x.text, ts: +x.ts }));
    const msgs = rows(sm).filter(m => admin ? (ADMIN_LIHAT_SEMUA || rp[pk(m.from, m.to)] || m.from === 'admin') : (m.from === me.id || m.to === me.id))
      .slice(admin ? -1000 : -400).map(m => ({ id: m.id, from: m.from, to: m.to, type: m.type || 'text', text: m.text, fid: m.fid, meta: m.meta, ts: +m.ts }));
    return { me: admin ? { id: 'admin', admin: true, name: 'Admin' } : pub(me), users: users.map(u => pub(u, admin)), sts: sts, interactions: inter, msgs: msgs,
      friends: mine.map(f => ({ id: f.id, from: f.from, to: f.to, status: f.status })), reports: reps.map(r => pk(r.by, r.other)),
      resets: admin ? rows(sr).filter(r => r.status === 'menunggu').map(r => ({ id: r.id, email: r.email, name: (users.find(u => u.id === r.uid) || {}).name, ts: +r.ts })) : [] };
  }
  if (d.a === 'file') {
    const m = rows(sm).find(x => x.fid && x.fid === d.id && (admin || x.from === me.id || x.to === me.id));
    if (!m) return { err: 'File tidak ditemukan.' };
    try { const b = DriveApp.getFileById(d.id).getBlob(); return { data: Utilities.base64Encode(b.getBytes()), mime: b.getContentType() }; }
    catch (e) { return { err: 'File sudah tidak tersedia.' }; }
  }

  /* ----- profil & galeri ----- */
  if (d.a === 'profile' && !admin) {
    me.name = tx(d.name, 60) || me.name; me.bio = tx(d.bio, 200); me.city = tx(d.city, 60); me.age = N(d.age);
    const p = img(d.photo); if (p) me.photo = p;
    if (d.lat !== '' && d.lat != null) { me.lat = N(d.lat); me.lng = N(d.lng); }
    put(su, me, me._r); return { ok: 1 };
  }
  if (d.a === 'addphoto' && !admin) {
    const ph = J(me.photos, []), ts = J(me.photo_ts, []);
    if (ph.length >= 5) return { err: 'Galeri penuh (maksimal 5 foto).' };
    if (!okImg(d.file)) return { err: 'File foto tidak valid.' };
    ph.push(saveFile({ name: 'galeri.jpg', mime: d.file.mime, data: d.file.data }, true)); ts.push(Date.now());
    me.photos = JSON.stringify(ph); me.photo_ts = JSON.stringify(ts); put(su, me, me._r); return { ok: 1 };
  }
  if (d.a === 'delphoto' && !admin) {
    const ph = J(me.photos, []), ts = J(me.photo_ts, []), i = ph.indexOf(d.id);
    if (i >= 0) { ph.splice(i, 1); ts.splice(i, 1); trash(d.id); me.photos = JSON.stringify(ph); me.photo_ts = JSON.stringify(ts); put(su, me, me._r); }
    return { ok: 1 };
  }
  if (d.a === 'changepass' && !admin) {
    if (me.pass !== hash(d.oldpass)) return { err: 'Sandi saat ini salah.' };
    if (String(d.newpass || '').length < 6) return { err: 'Sandi baru minimal 6 karakter.' };
    me.pass = hash(d.newpass); put(su, me, me._r); return { ok: 1 };
  }
  if (d.a === 'delself' && !admin) {
    if (me.pass !== hash(d.pass)) return { err: 'Sandi salah.' };
    purge(me.id); return { ok: 1 };
  }

  /* ----- status, suka, komentar ----- */
  if (d.a === 'status' && !admin) {
    const t = tx(d.text, 280), hasF = d.file && okImg(d.file);
    if (!t && !hasF) return { err: 'Status kosong.' };
    if (d.file && !hasF) return { err: 'Foto tidak valid.' };
    put(ss, { id: uuid(), uid: me.id, text: t, fid: hasF ? saveFile({ name: 'status.jpg', mime: d.file.mime, data: d.file.data }, true) : '', ts: Date.now() }); return { ok: 1 };
  }
  if (d.a === 'delstatus') {
    const s = rows(ss).find(x => x.id === d.id && (admin || x.uid === me.id));
    if (s) { trash(s.fid); delWhere(si, x => x.sid === s.id); ss.deleteRow(s._r); } return { ok: 1 };
  }
  if (d.a === 'likestatus' && !admin) {
    if (!canSee(rows(ss).find(x => x.id === d.sid))) return { err: 'Status tidak ditemukan.' };
    const l = rows(si).find(x => x.sid === d.sid && x.uid === me.id && x.type === 'like');
    if (l) si.deleteRow(l._r); else put(si, { id: uuid(), sid: d.sid, uid: me.id, type: 'like', text: '', ts: Date.now() });
    return { ok: 1 };
  }
  if (d.a === 'commentstatus' && !admin) {
    const t = tx(d.text, 200); if (!t) return { err: 'Komentar kosong.' };
    if (!canSee(rows(ss).find(x => x.id === d.sid))) return { err: 'Status tidak ditemukan.' };
    put(si, { id: uuid(), sid: d.sid, uid: me.id, type: 'comment', text: t, ts: Date.now() }); return { ok: 1 };
  }
  if (d.a === 'delcomment') { delWhere(si, x => x.id === d.id && x.type === 'comment' && (admin || x.uid === me.id)); return { ok: 1 }; }

  /* ----- pesan ----- */
  if (d.a === 'send') {
    if (admin) {
      const t = tx(d.text, 600);
      if (d.type !== 'warn' || !users.some(u => u.id === d.to)) return { err: 'Tidak valid.' };
      if (!t) return { err: 'Teguran kosong.' };
      put(sm, { id: uuid(), from: 'admin', to: d.to, type: 'warn', text: t, fid: '', meta: JSON.stringify({ ctx: tx(d.ctx, 120) }), ts: Date.now() }); return { ok: 1 };
    }
    if (d.to === me.id || !users.some(u => u.id === d.to)) return { err: 'Penerima tidak valid.' };
    const ty = d.type || 'text', o = { id: uuid(), from: me.id, to: d.to, type: ty, text: '', fid: '', meta: '', ts: Date.now() };
    if (ty === 'text') { o.text = tx(d.text, 500); if (!o.text) return { err: 'Pesan kosong.' }; }
    else if (ty === 'image') { if (!okImg(d.file)) return { err: 'Foto tidak valid.' }; o.text = tx(d.text, 200); o.fid = saveFile({ name: 'foto.jpg', mime: d.file.mime, data: d.file.data }, true); }
    else if (ty === 'doc') {
      const f = d.file || {};
      if (!f.data || f.data.length > 6.8e6 || !/\.(pdf|docx?|xlsx?|pptx?|txt|csv|rtf|odt|zip)$/i.test(f.name || '')) return { err: 'Dokumen tidak valid (maks 5 MB).' };
      const nm = tx(f.name, 100); o.fid = saveFile({ name: nm, mime: f.mime || 'application/octet-stream', data: f.data }, false);
      o.meta = JSON.stringify({ name: nm, size: Math.round(f.data.length * 0.75) });
    }
    else if (ty === 'audio') {
      const f = d.file || {};
      if (!/^audio\//.test(f.mime || '') || !f.data || f.data.length > 4.1e6) return { err: 'Pesan suara tidak valid.' };
      o.fid = saveFile({ name: tx(f.name, 60) || 'suara.webm', mime: f.mime.split(';')[0], data: f.data }, false);
      o.meta = JSON.stringify({ dur: Math.min(120, +d.dur || 0) });
    }
    else if (ty === 'loc') {
      const la = +d.lat, ln = +d.lng;
      if (!isFinite(la) || !isFinite(ln) || Math.abs(la) > 90 || Math.abs(ln) > 180) return { err: 'Lokasi tidak valid.' };
      o.meta = JSON.stringify({ lat: la, lng: ln });
    }
    else return { err: 'Jenis pesan tidak dikenal.' };
    put(sm, o); return { ok: 1 };
  }
  if (d.a === 'broadcast' && admin) {
    const t = tx(d.text, 600); if (!t) return { err: 'Isi teguran kosong.' };
    const meta = JSON.stringify({ ctx: 'Pengumuman Admin' }), now = Date.now();
    users.forEach(u => put(sm, { id: uuid(), from: 'admin', to: u.id, type: 'warn', text: t, fid: '', meta: meta, ts: now }));
    return { count: users.length };
  }

  /* ----- teman & laporan ----- */
  if (d.a === 'addfriend' && !admin) {
    if (d.to === me.id || !users.some(u => u.id === d.to)) return { err: 'Tidak valid.' };
    const f = rows(sf).find(x => (x.from === me.id && x.to === d.to) || (x.from === d.to && x.to === me.id));
    if (f) { if (f.status === 'menunggu' && f.to === me.id) { f.status = 'diterima'; put(sf, f, f._r); } return { ok: 1 }; }
    put(sf, { id: uuid(), from: me.id, to: d.to, status: 'menunggu', ts: Date.now() }); return { ok: 1 };
  }
  if (d.a === 'friendok' && !admin) {
    const f = rows(sf).find(x => x.id === d.id && x.to === me.id && x.status === 'menunggu');
    if (f) { f.status = 'diterima'; put(sf, f, f._r); } return { ok: 1 };
  }
  if (d.a === 'friendrm' && !admin) { delWhere(sf, f => f.id === d.id && (f.from === me.id || f.to === me.id)); return { ok: 1 }; }
  if (d.a === 'report' && !admin) {
    if (!users.some(u => u.id === d.other)) return { err: 'Tidak valid.' };
    put(sl, { id: uuid(), by: me.id, other: d.other, ts: Date.now() }); return { ok: 1 };
  }

  /* ----- khusus admin ----- */
  if (d.a === 'deluser' && admin) { purge(d.id); return { ok: 1 }; }
  if (d.a === 'setpass' && admin) {
    const r = rows(sr).find(x => x.id === d.id);
    if (!r) return { err: 'Permintaan tidak ditemukan.' };
    const u = users.find(x => x.id === r.uid); if (!u) return { err: 'User tidak ada.' };
    u.pass = hash(RESET_PASS); u.token = ''; put(su, u, u._r);
    r.status = 'selesai'; r.newpass = RESET_PASS; put(sr, r, r._r); return { ok: 1 };
  }
  return { err: 'Aksi tidak dikenal.' };
}
