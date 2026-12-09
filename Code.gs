// Backend: Google Apps Script. Database = Google Sheets (tab dibuat otomatis).
// Login: Nama + PIN (min. 4 digit). PIN disimpan sebagai hash bersalt, sesi memakai token acak.
const H = {
  Pengguna: ['nip', 'nama', 'daftar', 'salt', 'pinhash', 'sesi'],
  Kegiatan: ['id', 'judul', 'tanggal', 'lokasi', 'deskripsi', 'dibuat', 'pembuat'],
  Tugas: ['id', 'kegiatanId', 'teks', 'selesai', 'nama', 'nip', 'waktu']
};
function sh(n) {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(n);
  if (!s) {
    s = ss.insertSheet(n);
    s.getRange(1, 1, s.getMaxRows(), H[n].length).setNumberFormat('@'); // semua teks (NIP 18 digit aman)
    s.getRange(1, 1, 1, H[n].length).setValues([H[n]]);
    s.setFrozenRows(1);
  } else if (s.getLastColumn() < H[n].length) { // sheet versi lama: tambahkan kolom baru
    const c = s.getLastColumn() + 1;
    s.getRange(1, c, s.getMaxRows(), H[n].length - c + 1).setNumberFormat('@');
    s.getRange(1, 1, 1, H[n].length).setValues([H[n]]);
  }
  return s;
}
const cell = v => v == null ? '' : (v instanceof Date ? Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(v));
function rows(n) {
  const v = sh(n).getDataRange().getValues(), h = v.shift();
  return v.filter(r => cell(r[0]) !== '').map(r => Object.fromEntries(h.map((k, i) => [k, cell(r[i])])));
}
function users() {
  const v = sh('Pengguna').getDataRange().getValues(), h = v.shift();
  return v.map((r, i) => ({ row: i + 2, ...Object.fromEntries(h.map((k, j) => [k, cell(r[j])])) })).filter(u => u.nip !== '');
}
function findRow(n, col, val) {
  const v = sh(n).getDataRange().getValues();
  for (let i = 1; i < v.length; i++) if (cell(v[i][col]) === String(val)) return i + 1;
  return 0;
}
function append(n, arr) { // format teks diset SEBELUM nilai diisi (baris di luar 1000 pertama tetap aman)
  const s = sh(n), r = s.getLastRow() + 1;
  if (r > s.getMaxRows()) s.insertRowsAfter(s.getMaxRows(), 200);
  const g = s.getRange(r, 1, 1, arr.length);
  g.setNumberFormat('@'); g.setValues([arr.map(String)]);
}
function setCells(n, row, col, vals) {
  const g = sh(n).getRange(row, col, 1, vals.length);
  g.setNumberFormat('@'); g.setValues([vals.map(String)]);
}
const clean = (v, max) => String(v == null ? '' : v).trim().replace(/\s+/g, ' ').slice(0, max);
const norm = s => clean(s, 100).toLowerCase();
function hash(salt, text) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + ':' + text, Utilities.Charset.UTF_8)
    .map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('');
}
// pembatas percobaan salah: 5x gagal = terkunci 15 menit
const lockKey = s => 'f_' + hash('k', s).slice(0, 40);
const isLocked = k => Number(CacheService.getScriptCache().get(k) || 0) >= 5;
const addFail = k => { const c = CacheService.getScriptCache(); c.put(k, String(Number(c.get(k) || 0) + 1), 900); };
function newSession(u) {
  const token = Utilities.getUuid() + Utilities.getUuid();
  const list = (u.sesi ? u.sesi.split(',') : []).filter(Boolean).slice(-4); // maks. 5 perangkat
  list.push(hash('t', token));
  setCells('Pengguna', u.row, 6, [list.join(',')]);
  return token;
}
function auth(d) {
  if (!d.token || !d.nip) return null;
  const th = hash('t', String(d.token));
  return users().find(u => u.nip === String(d.nip) && u.sesi.split(',').includes(th)) || null;
}
const validPin = p => /^\d{4,12}$/.test(p);
const PINERR = 'PIN minimal 4 digit angka.';

function snapshot() {
  return {
    pengguna: rows('Pengguna').length,
    kegiatan: rows('Kegiatan'),
    tugas: rows('Tugas').map(t => ({ ...t, selesai: t.selesai === 'ya', waktu: Number(t.waktu) || 0 }))
  };
}
function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function doGet() { return out({ ok: true }); } // data tidak dibuka lewat GET

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const d = JSON.parse(e.postData.contents), now = String(Date.now());

    if (d.action === 'register') {
      const nama = clean(d.nama, 100), nip = String(d.nip || '').replace(/\s/g, ''), pin = String(d.pin || '');
      if (!nama || !/^\d{8,20}$/.test(nip)) return out({ error: 'Nama dan NIP (angka) wajib diisi.' });
      if (!validPin(pin)) return out({ error: PINERR });
      const us = users(), ada = us.find(u => u.nip === nip);
      if (ada) return out({ error: ada.pinhash ? 'NIP sudah terdaftar. Silakan masuk dengan Nama dan PIN.' : 'NIP ini akun lama tanpa PIN. Pilih "Akun lama? Buat PIN".' });
      if (us.some(u => norm(u.nama) === norm(nama))) return out({ error: 'Nama sudah dipakai pengguna lain. Tambahkan nama belakang/gelar agar unik.' });
      const salt = Utilities.getUuid(), token = Utilities.getUuid() + Utilities.getUuid();
      append('Pengguna', [nip, nama, now, salt, hash(salt, pin), hash('t', token)]);
      return out({ user: { nip, nama, token } });
    }
    if (d.action === 'login') {
      const nama = clean(d.nama, 100), pin = String(d.pin || ''), k = lockKey(norm(nama));
      if (isLocked(k)) return out({ error: 'Terlalu banyak percobaan gagal. Coba lagi 15 menit lagi.' });
      const u = users().find(x => x.pinhash && norm(x.nama) === norm(nama) && hash(x.salt, pin) === x.pinhash);
      if (!u) { addFail(k); return out({ error: 'Nama atau PIN salah. (Akun lama? Pilih "Akun lama? Buat PIN".)' }); }
      CacheService.getScriptCache().remove(k);
      return out({ user: { nip: u.nip, nama: u.nama, token: newSession(u) } });
    }
    if (d.action === 'claimPin') { // akun lama (terdaftar tanpa PIN) membuat PIN
      const nama = clean(d.nama, 100), nip = String(d.nip || '').replace(/\s/g, ''), pin = String(d.pin || ''), k = lockKey('c' + nip);
      if (isLocked(k)) return out({ error: 'Terlalu banyak percobaan gagal. Coba lagi 15 menit lagi.' });
      if (!validPin(pin)) return out({ error: PINERR });
      const u = users().find(x => x.nip === nip);
      if (!u || norm(u.nama) !== norm(nama)) { addFail(k); return out({ error: 'Nama dan NIP tidak cocok dengan akun terdaftar.' }); }
      if (u.pinhash) return out({ error: 'Akun ini sudah punya PIN. Silakan masuk dengan Nama dan PIN.' });
      const salt = Utilities.getUuid();
      setCells('Pengguna', u.row, 4, [salt, hash(salt, pin)]);
      return out({ user: { nip: u.nip, nama: u.nama, token: newSession(u) } });
    }

    const u = auth(d);                                       // semua aksi lain wajib sesi yang sah
    if (!u) return out({ error: 'Sesi berakhir. Silakan masuk lagi.' });
    const nama = u.nama;
    if (d.action === 'logout') {
      const th = hash('t', String(d.token));
      setCells('Pengguna', u.row, 6, [u.sesi.split(',').filter(x => x && x !== th).join(',')]);
      return out({ ok: true });
    }
    if (d.action === 'list') {
      // tidak ada perubahan
    } else if (d.action === 'addKegiatan') {
      const judul = clean(d.judul, 150), tgl = String(d.tanggal || '');
      if (!judul) return out({ error: 'Nama kegiatan wajib diisi.' });
      if (tgl && !/^\d{4}-\d{2}-\d{2}$/.test(tgl)) return out({ error: 'Format tanggal tidak valid.' });
      append('Kegiatan', [Utilities.getUuid().slice(0, 8), judul, tgl, clean(d.lokasi, 150), clean(d.deskripsi, 1000), now, nama]);
    } else if (d.action === 'delKegiatan') {
      const r = findRow('Kegiatan', 0, d.id); if (r) sh('Kegiatan').deleteRow(r);
      const t = sh('Tugas'), v = t.getDataRange().getValues();
      for (let i = v.length - 1; i > 0; i--) if (cell(v[i][1]) === String(d.id)) t.deleteRow(i + 1);
    } else if (d.action === 'addTugas') {
      const teks = clean(d.teks, 300);
      if (!teks) return out({ error: 'Tugas wajib diisi.' });
      if (!findRow('Kegiatan', 0, d.kegiatanId)) return out({ error: 'Kegiatan tidak ditemukan (mungkin sudah dihapus).' });
      append('Tugas', [Utilities.getUuid().slice(0, 8), d.kegiatanId, teks, '', '', '', '']);
    } else if (d.action === 'delTugas') {
      const r = findRow('Tugas', 0, d.id); if (r) sh('Tugas').deleteRow(r);
    } else if (d.action === 'toggleTugas') {
      const r = findRow('Tugas', 0, d.id);
      if (r) setCells('Tugas', r, 4, d.selesai ? ['ya', nama, u.nip, now] : ['', '', '', '']);
    } else {
      return out({ error: 'Aksi tidak dikenal.' });
    }
    return out(snapshot());
  } catch (err) {
    console.error(err);
    return out({ error: 'Server sibuk atau terjadi kesalahan. Coba lagi.' });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

// Opsional: cadangkan data ke GitHub (Project Settings > Script properties: GH_REPO="akun/repo", GH_TOKEN).
// Pasang trigger berkala (Triggers > Add trigger > backupGithub > Time-driven). Gunakan repo PRIVAT: berisi NIP.
function backupGithub() {
  const p = PropertiesService.getScriptProperties(), repo = p.getProperty('GH_REPO'), tok = p.getProperty('GH_TOKEN');
  if (!repo || !tok) return;
  const url = 'https://api.github.com/repos/' + repo + '/contents/data/kegiatan.json';
  const hd = { Authorization: 'Bearer ' + tok, Accept: 'application/vnd.github+json' };
  const g = UrlFetchApp.fetch(url, { headers: hd, muteHttpExceptions: true });
  const body = {
    message: 'Backup ' + new Date().toISOString(),
    content: Utilities.base64Encode(JSON.stringify(snapshot(), null, 2), Utilities.Charset.UTF_8)
  };
  if (g.getResponseCode() === 200) body.sha = JSON.parse(g.getContentText()).sha;
  UrlFetchApp.fetch(url, { method: 'put', headers: hd, contentType: 'application/json', payload: JSON.stringify(body) });
}
