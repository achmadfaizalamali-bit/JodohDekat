// === Google Apps Script (Code.gs) — JANGAN diunggah ke GitHub publik ===
const ADMIN_USER = 'icalbwi';
const ADMIN_PASS = 'Ical200699!';   // SEBAIKNYA DIGANTI (sandi ini sudah pernah dibagikan)
const SALT = 'ganti-teks-acak-ini';
// true = admin melihat semua percakapan; false = hanya yang dilaporkan user
const ADMIN_LIHAT_SEMUA = true;
const SS = SpreadsheetApp.getActiveSpreadsheet();
// Kolom baru SELALU ditambah di akhir agar sheet lama tetap kompatibel (dimigrasi otomatis)
const H = {
  Users: ['id','name','email','pass','photo','age','bio','lat','lng','ts','token','gender','photos'],
  Status: ['id','uid','text','ts','fid'],
  Pesan: ['id','from','to','text','ts','type','fid','meta'],
  Reset: ['id','uid','email','status','newpass','ts'],
  Laporan: ['id','by','other','ts'],
  Teman: ['id','from','to','status','ts']
};
const LIMIT = { image: 700000, doc: 5000000, audio: 3000000 }; // byte
const DOC_EXT = ['pdf','doc','docx','xls','xlsx','ppt','pptx','txt','csv','rtf','odt','zip'];
const MAX_FOTO = 5;
const STATUS_TTL = 24 * 60 * 60 * 1000; // status hilang setelah 24 jam

function sh(n) {
  let s = SS.getSheetByName(n);
  if (!s) { s = SS.insertSheet(n); s.appendRow(H[n]); s.getRange(1, 1, s.getMaxRows(), H[n].length).setNumberFormat('@'); }
  else if (s.getLastColumn() < H[n].length) {
    const a = s.getLastColumn();
    s.getRange(1, 1, 1, H[n].length).setValues([H[n]]);
    s.getRange(1, a + 1, s.getMaxRows(), H[n].length - a).setNumberFormat('@');
  }
  return s;
}
function rows(s) { const v = s.getDataRange().getValues(), h = v.shift(); return v.map((r, i) => { const o = { _r: i + 2 }; h.forEach((k, j) => o[k] = r[j]); return o; }); }
function put(s, o, r) { const a = H[s.getName()].map(k => o[k] === undefined || o[k] === null ? '' : o[k]); r ? s.getRange(r, 1, 1, a.length).setValues([a]) : s.appendRow(a); }
function delWhere(s, fn) { rows(s).filter(fn).reverse().forEach(r => s.deleteRow(r._r)); }
function hash(p) { return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, SALT + p)); }
function N(x) { return x === '' || x == null ? '' : +x; }
function tx(v, n) { v = String(v || '').trim().slice(0, n); return /^[=+\-@]/.test(v) ? ' ' + v : v; }
function img(p) { p = String(p || ''); return /^data:image\/(jpeg|png|webp);base64,/.test(p) && p.length < 45000 ? p : ''; }
function pk(a, b) { return [a, b].sort().join('|'); }
function pl(u) { return String(u.photos || '').split(',').filter(Boolean); }
function gd(g) { return g === 'pria' || g === 'wanita' ? g : ''; }
function pub(u, admin) { return { id: u.id, name: u.name, age: N(u.age), bio: u.bio, photo: u.photo, lat: N(u.lat), lng: N(u.lng), gender: gd(u.gender), photos: pl(u), email: admin ? u.email : undefined }; }
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function doGet() { return out({ ok: 'API aktif' }); }

// ---------- File (Google Drive) ----------
function folder() {
  const P = PropertiesService.getScriptProperties(); let f = null, id = P.getProperty('FOLDER');
  if (id) { try { f = DriveApp.getFolderById(id); } catch (e) {} }
  if (!f) { f = DriveApp.createFolder('JodohDekat_Files'); P.setProperty('FOLDER', f.getId()); }
  return f;
}
function trash(fid) { if (!fid) return; try { DriveApp.getFileById(fid).setTrashed(true); } catch (e) {} }
// kind: image | doc | audio. Foto dibuat "siapa saja dengan link" (agar cepat tampil); dokumen & suara privat (lewat aksi 'file').
function saveFile(f, kind, owner) {
  if (!f || !f.data) return { err: 'File kosong.' };
  const b64 = String(f.data), size = Math.floor(b64.length * 3 / 4);
  if (size > LIMIT[kind]) return { err: (kind === 'image' ? 'Foto' : kind === 'audio' ? 'Pesan suara' : 'Dokumen') + ' terlalu besar (maks ' + (LIMIT[kind] / 1e6) + ' MB).' };
  let mime = String(f.mime || '').split(';')[0].toLowerCase(), name = String(f.name || 'file').replace(/[^\w.\- ]+/g, '_').slice(0, 80) || 'file';
  if (kind === 'image') { if (!/^image\/(jpeg|png|webp)$/.test(mime)) return { err: 'Format foto tidak didukung.' }; }
  else if (kind === 'audio') { if (!/^audio\/(webm|ogg|mp4|mpeg|mp3|wav|aac|m4a|x-m4a)$/.test(mime)) return { err: 'Format suara tidak didukung.' }; }
  else { const ext = (name.split('.').pop() || '').toLowerCase(); if (DOC_EXT.indexOf(ext) < 0) return { err: 'Jenis dokumen tidak didukung.' }; mime = 'application/octet-stream'; }
  const bytes = Utilities.base64Decode(b64);
  const file = folder().createFile(Utilities.newBlob(bytes, mime, name));
  file.setDescription(String(owner));
  if (kind === 'image') file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return { fid: file.getId(), name: name, mime: mime, size: bytes.length };
}

function doPost(e) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try { return out(handle(JSON.parse(e.postData.contents))); }
  catch (er) { return out({ err: 'Terjadi kesalahan server.' }); }
  finally { lock.releaseLock(); }
}

function handle(d) {
  const su = sh('Users'), ss = sh('Status'), sm = sh('Pesan'), sr = sh('Reset'), sl = sh('Laporan'), sf = sh('Teman'), P = PropertiesService.getScriptProperties();
  const users = rows(su);
  if (d.a === 'register') {
    const em = String(d.email || '').trim().toLowerCase(), nm = tx(d.name, 60);
    if (!nm || !/^\S+@\S+\.\S+$/.test(em) || String(d.pass || '').length < 6 || !d.agree) return { err: 'Nama, email valid, sandi (min 6), dan persetujuan wajib diisi.' };
    if (!gd(d.gender)) return { err: 'Pilih jenis kelamin.' };
    if (users.some(u => String(u.email).toLowerCase() === em)) return { err: 'Email sudah terdaftar.' };
    const u = { id: Utilities.getUuid(), name: nm, email: em, pass: hash(d.pass), photo: img(d.photo), age: N(d.age), bio: tx(d.bio, 200), lat: N(d.lat), lng: N(d.lng), ts: Date.now(), token: Utilities.getUuid(), gender: gd(d.gender), photos: '' };
    put(su, u); return { token: u.token };
  }
  if (d.a === 'login') {
    const id = String(d.id || '').trim();
    if (id === ADMIN_USER) {
      if (d.pass !== ADMIN_PASS) return { err: 'Username atau sandi salah.' };
      let t = P.getProperty('ADMIN_TOKEN'); if (!t) { t = Utilities.getUuid(); P.setProperty('ADMIN_TOKEN', t); }
      return { token: t };
    }
    const u = users.find(x => String(x.email).toLowerCase() === id.toLowerCase() && x.pass === hash(d.pass));
    if (!u) return { err: 'Email atau sandi salah.' };
    if (!u.token) { u.token = Utilities.getUuid(); put(su, u, u._r); }
    return { token: u.token };
  }
  if (d.a === 'forgot') {
    const u = users.find(x => String(x.email).toLowerCase() === String(d.email || '').trim().toLowerCase());
    if (!u) return { err: 'Email tidak terdaftar.' };
    const r = { id: Utilities.getUuid(), uid: u.id, email: u.email, status: 'menunggu', newpass: '', ts: Date.now() };
    put(sr, r); return { rid: r.id };
  }
  if (d.a === 'resetcheck') {
    const r = rows(sr).find(x => x.id === d.rid);
    if (!r) return { err: 'Permintaan tidak ditemukan.' };
    if (r.status !== 'selesai') return { status: 'menunggu' };
    sr.deleteRow(r._r); return { pass: r.newpass };
  }
  let me = null, admin = false;
  if (d.t && d.t === P.getProperty('ADMIN_TOKEN')) { admin = true; me = { id: 'admin', name: 'Admin' }; }
  else me = users.find(u => d.t && u.token === d.t);
  if (!me) return { err: 'auth' };

  if (d.a === 'data') {
    const mine = admin ? [] : rows(sf).filter(f => f.from === me.id || f.to === me.id), ok = {};
    mine.filter(f => f.status === 'diterima').forEach(f => ok[f.from === me.id ? f.to : f.from] = 1);
    const reps = admin ? rows(sl) : [], rp = {}; reps.forEach(r => rp[pk(r.by, r.other)] = 1);
    const msgs = rows(sm).filter(m => admin ? (ADMIN_LIHAT_SEMUA || rp[pk(m.from, m.to)]) : (m.from === me.id || m.to === me.id)).slice(admin ? -1000 : -300)
      .map(m => ({ id: m.id, from: m.from, to: m.to, text: m.text, ts: +m.ts, type: m.type || 'text', fid: m.fid || '', meta: m.meta || '' }));
    // hapus status yang sudah lewat 24 jam (beserta fotonya)
    const cut = Date.now() - STATUS_TTL, allSt = rows(ss);
    allSt.filter(s => +s.ts < cut).reverse().forEach(s => { trash(s.fid); ss.deleteRow(s._r); });
    const sts = allSt.filter(s => +s.ts >= cut && (admin || s.uid === me.id || ok[s.uid])).slice(-80).reverse().map(s => ({ id: s.id, uid: s.uid, text: s.text, ts: +s.ts, fid: s.fid || '' }));
    return { me: admin ? { id: 'admin', admin: true, name: 'Admin' } : pub(me), users: users.map(u => pub(u, admin)), sts: sts, msgs: msgs,
      friends: mine.map(f => ({ id: f.id, from: f.from, to: f.to, status: f.status })), reports: reps.map(r => pk(r.by, r.other)),
      resets: admin ? rows(sr).filter(r => r.status === 'menunggu').map(r => ({ id: r.id, email: r.email, name: (users.find(u => u.id === r.uid) || {}).name, ts: +r.ts })) : [] };
  }
  if (d.a === 'profile' && !admin) {
    if (!gd(d.gender)) return { err: 'Pilih jenis kelamin.' };
    me.name = tx(d.name, 60) || me.name; me.bio = tx(d.bio, 200); me.age = N(d.age); me.photo = img(d.photo) || me.photo; me.gender = gd(d.gender);
    if (d.lat !== '' && d.lat != null) { me.lat = N(d.lat); me.lng = N(d.lng); }
    put(su, me, me._r); return { ok: 1 };
  }
  if (d.a === 'addphoto' && !admin) {
    const l = pl(me); if (l.length >= MAX_FOTO) return { err: 'Maksimal ' + MAX_FOTO + ' foto.' };
    const r = saveFile(d.file, 'image', me.id); if (r.err) return r;
    l.push(r.fid); me.photos = l.join(','); put(su, me, me._r); return { ok: 1 };
  }
  if (d.a === 'delphoto' && !admin) {
    const l = pl(me); if (l.indexOf(d.id) < 0) return { err: 'Foto tidak ditemukan.' };
    trash(d.id); me.photos = l.filter(x => x !== d.id).join(','); put(su, me, me._r); return { ok: 1 };
  }
  if (d.a === 'status') {
    const t = tx(d.text, 280);
    if (!t && !(d.file && d.file.data)) return { err: 'Status kosong.' };
    let fid = ''; if (d.file && d.file.data) { const r = saveFile(d.file, 'image', me.id); if (r.err) return r; fid = r.fid; }
    put(ss, { id: Utilities.getUuid(), uid: me.id, text: t, ts: Date.now(), fid: fid }); return { ok: 1 };
  }
  if (d.a === 'delstatus') {
    const s = rows(ss).find(x => x.id === d.id && (admin || x.uid === me.id));
    if (s) { trash(s.fid); ss.deleteRow(s._r); } return { ok: 1 };
  }
  if (d.a === 'send' && !admin) {
    if (d.to === me.id || !users.some(u => u.id === d.to)) return { err: 'Pesan tidak valid.' };
    const ty = ['text', 'image', 'doc', 'audio', 'loc'].indexOf(d.type) < 0 ? 'text' : d.type;
    const t = tx(d.text, ty === 'text' ? 500 : 200); let fid = '', meta = '';
    if (ty === 'text' && !t) return { err: 'Pesan kosong.' };
    if (ty === 'loc') {
      const la = +d.lat, ln = +d.lng;
      if (!isFinite(la) || !isFinite(ln) || Math.abs(la) > 90 || Math.abs(ln) > 180) return { err: 'Lokasi tidak valid.' };
      meta = JSON.stringify({ lat: +la.toFixed(5), lng: +ln.toFixed(5) });
    }
    if (ty === 'image' || ty === 'doc' || ty === 'audio') {
      const r = saveFile(d.file, ty, me.id); if (r.err) return r;
      fid = r.fid; meta = JSON.stringify({ name: r.name, size: r.size, mime: r.mime, dur: Math.min(600, Math.max(0, Math.round(+d.dur || 0))) });
    }
    put(sm, { id: Utilities.getUuid(), from: me.id, to: d.to, text: t, ts: Date.now(), type: ty, fid: fid, meta: meta }); return { ok: 1 };
  }
  if (d.a === 'file') {   // ambil dokumen / suara (privat): hanya pengirim, penerima, atau admin
    const m = rows(sm).find(x => x.fid && x.fid === d.id && (admin || x.from === me.id || x.to === me.id));
    if (!m) return { err: 'File tidak ditemukan.' };
    try { const f = DriveApp.getFileById(d.id), b = f.getBlob(); return { name: f.getName(), mime: String(m.type) === 'audio' ? JSON.parse(m.meta || '{}').mime || b.getContentType() : b.getContentType(), data: Utilities.base64Encode(b.getBytes()) }; }
    catch (e) { return { err: 'File sudah tidak tersedia.' }; }
  }
  if (d.a === 'addfriend' && !admin) {
    if (d.to === me.id || !users.some(u => u.id === d.to)) return { err: 'Tidak valid.' };
    const f = rows(sf).find(x => (x.from === me.id && x.to === d.to) || (x.from === d.to && x.to === me.id));
    if (f) { if (f.status === 'menunggu' && f.to === me.id) { f.status = 'diterima'; put(sf, f, f._r); } return { ok: 1 }; }
    put(sf, { id: Utilities.getUuid(), from: me.id, to: d.to, status: 'menunggu', ts: Date.now() }); return { ok: 1 };
  }
  if (d.a === 'friendok' && !admin) {
    const f = rows(sf).find(x => x.id === d.id && x.to === me.id && x.status === 'menunggu');
    if (f) { f.status = 'diterima'; put(sf, f, f._r); } return { ok: 1 };
  }
  if (d.a === 'friendrm' && !admin) { delWhere(sf, f => f.id === d.id && (f.from === me.id || f.to === me.id)); return { ok: 1 }; }
  if (d.a === 'report' && !admin) {
    if (!users.some(u => u.id === d.other)) return { err: 'Tidak valid.' };
    put(sl, { id: Utilities.getUuid(), by: me.id, other: d.other, ts: Date.now() }); return { ok: 1 };
  }
  if (d.a === 'deluser' && admin) {
    rows(sm).filter(m => (m.from === d.id || m.to === d.id) && m.fid).forEach(m => trash(m.fid));
    rows(ss).filter(s => s.uid === d.id).forEach(s => trash(s.fid));
    const du = users.find(x => x.id === d.id); if (du) pl(du).forEach(trash);
    delWhere(su, u => u.id === d.id); delWhere(ss, s => s.uid === d.id); delWhere(sm, m => m.from === d.id || m.to === d.id);
    delWhere(sf, f => f.from === d.id || f.to === d.id); delWhere(sr, r => r.uid === d.id); delWhere(sl, r => r.by === d.id || r.other === d.id);
    return { ok: 1 };
  }
  if (d.a === 'setpass' && admin) {
    const r = rows(sr).find(x => x.id === d.id), pw = String(d.pass || '');
    if (!r || pw.length < 6) return { err: 'Sandi minimal 6 karakter.' };
    const u = users.find(x => x.id === r.uid); if (!u) return { err: 'User tidak ada.' };
    u.pass = hash(pw); u.token = ''; put(su, u, u._r);
    r.status = 'selesai'; r.newpass = pw; put(sr, r, r._r); return { ok: 1 };
  }
  return { err: 'Aksi tidak dikenal.' };
}
