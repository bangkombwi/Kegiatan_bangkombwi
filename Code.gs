// Backend: Google Apps Script. Database = Google Sheets (tab dibuat otomatis).
// Login: Nama + PIN (min. 4 digit). PIN & jawaban pengaman disimpan sebagai hash bersalt, sesi memakai token acak.
const H = {
  Pengguna: ['nip', 'nama', 'daftar', 'salt', 'pinhash', 'sesi', 'tanya', 'jawab'],
  Kegiatan: ['id', 'judul', 'tanggal', 'lokasi', 'deskripsi', 'dibuat', 'pembuat', 'pembuatNip'],
  Tugas: ['id', 'kegiatanId', 'teks', 'selesai', 'nama', 'nip', 'waktu'],
  Komentar: ['id', 'tugasId', 'teks', 'nama', 'nip', 'waktu']
};
// Tugas template otomatis untuk setiap kegiatan baru (pembuat boleh membuang centang item yang tidak perlu)
const TEMPLATE = [
  'Presensi / daftar hadir',
  'Kendaraan untuk tamu (penjemputan dan parkir)',
  'Cek lokasi (ruangan, sound system, proyektor, AC)',
  'Pointer sambutan',
  'Susunan acara dan MC',
  'Konsumsi',
  'Dokumentasi (foto/video)',
  'Undangan dan konfirmasi kehadiran',
  'Perlengkapan dan materi',
  'Laporan kegiatan'
];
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
function appendMany(n, list) { // tambah beberapa baris sekaligus
  if (!list.length) return;
  const s = sh(n), r = s.getLastRow() + 1, last = r + list.length - 1;
  if (last > s.getMaxRows()) s.insertRowsAfter(s.getMaxRows(), last - s.getMaxRows() + 200);
  const g = s.getRange(r, 1, list.length, list[0].length);
  g.setNumberFormat('@'); g.setValues(list.map(a => a.map(String)));
}
function delKomentarTugas(ids) { // ids: objek {idTugas: 1}
  const s = sh('Komentar'), v = s.getDataRange().getValues();
  for (let i = v.length - 1; i > 0; i--) if (ids[cell(v[i][1])]) s.deleteRow(i + 1);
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
const ansHash = (salt, a) => hash(salt, 'j:' + norm(a));
function qaCheck(d) { // pertanyaan 5-150 huruf, jawaban min. 2 huruf
  const tanya = clean(d.tanya, 150), jawab = norm(d.jawab);
  if (tanya.length < 5) return { error: 'Pertanyaan pengaman minimal 5 karakter.' };
  if (jawab.length < 2) return { error: 'Jawaban pengaman minimal 2 karakter.' };
  return { tanya };
}
const TOOMANY = 'Terlalu banyak percobaan gagal. Coba lagi 15 menit lagi.';

// pemilik kegiatan = pembuatnya (NIP). Data lama tanpa pembuatNip: dicocokkan lewat nama pembuat.
const isOwner = (k, u) => k.pembuatNip ? k.pembuatNip === u.nip : norm(k.pembuat) === norm(u.nama);
const NOTOWNER = 'Hanya pembuat kegiatan yang dapat menambah atau menghapus kegiatan dan tugasnya. Anda dapat mencentang tugas dan memberi komentar.';
function snapshot(u) {
  const kom = rows('Komentar');
  return {
    pengguna: rows('Pengguna').length,
    template: TEMPLATE,
    kegiatan: rows('Kegiatan').map(k => ({ ...k, milik: u ? isOwner(k, u) : false })),
    tugas: rows('Tugas').map(t => ({
      ...t, selesai: t.selesai === 'ya', waktu: Number(t.waktu) || 0,
      komentar: kom.filter(x => x.tugasId === t.id)
        .map(x => ({ id: x.id, teks: x.teks, nama: x.nama, nip: x.nip, waktu: Number(x.waktu) || 0 }))
        .sort((a, b) => a.waktu - b.waktu)
    }))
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
      const qa = qaCheck(d); if (qa.error) return out(qa);
      const us = users(), ada = us.find(u => u.nip === nip);
      if (ada) return out({ error: ada.pinhash ? 'NIP sudah terdaftar. Silakan masuk dengan Nama dan PIN.' : 'NIP ini akun lama tanpa PIN. Pilih "Akun lama? Buat PIN".' });
      if (us.some(u => norm(u.nama) === norm(nama))) return out({ error: 'Nama sudah dipakai pengguna lain. Tambahkan nama belakang/gelar agar unik.' });
      const salt = Utilities.getUuid(), token = Utilities.getUuid() + Utilities.getUuid();
      append('Pengguna', [nip, nama, now, salt, hash(salt, pin), hash('t', token), qa.tanya, ansHash(salt, d.jawab)]);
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
      const qa = qaCheck(d); if (qa.error) return out(qa);
      const u = users().find(x => x.nip === nip);
      if (!u || norm(u.nama) !== norm(nama)) { addFail(k); return out({ error: 'Nama dan NIP tidak cocok dengan akun terdaftar.' }); }
      if (u.pinhash) return out({ error: 'Akun ini sudah punya PIN. Silakan masuk dengan Nama dan PIN.' });
      const salt = Utilities.getUuid();
      setCells('Pengguna', u.row, 4, [salt, hash(salt, pin), '', qa.tanya, ansHash(salt, d.jawab)]);
      return out({ user: { nip: u.nip, nama: u.nama, token: newSession(u) } });
    }

    if (d.action === 'tanyaPengaman' || d.action === 'lupaPin') { // lupa PIN lewat pertanyaan pengaman buatan sendiri
      const nama = clean(d.nama, 100), nip = String(d.nip || '').replace(/\s/g, ''), k = lockKey('r' + nip);
      if (isLocked(k)) return out({ error: TOOMANY });
      const x = users().find(v => v.nip === nip && norm(v.nama) === norm(nama));
      if (!x || !x.pinhash || !x.tanya) { addFail(k); return out({ error: 'Data tidak cocok, atau pertanyaan pengaman belum diatur. Hubungi admin untuk reset PIN.' }); }
      if (d.action === 'tanyaPengaman') return out({ tanya: x.tanya });
      if (!validPin(String(d.pinBaru || ''))) return out({ error: PINERR });
      if (ansHash(x.salt, d.jawab) !== x.jawab) { addFail(k); return out({ error: 'Jawaban salah.' }); }
      CacheService.getScriptCache().remove(k);
      setCells('Pengguna', x.row, 5, [hash(x.salt, String(d.pinBaru))]);
      x.sesi = '';                                           // semua perangkat lama keluar
      return out({ user: { nip: x.nip, nama: x.nama, token: newSession(x) } });
    }

    const u = auth(d);                                       // semua aksi lain wajib sesi yang sah
    if (!u) return out({ error: 'Sesi berakhir. Silakan masuk lagi.' });
    const nama = u.nama;
    if (d.action === 'logout') {
      const th = hash('t', String(d.token));
      setCells('Pengguna', u.row, 6, [u.sesi.split(',').filter(x => x && x !== th).join(',')]);
      return out({ ok: true });
    }
    if (d.action === 'getProfil') return out({ profil: { tanya: u.tanya } });
    if (d.action === 'gantiPin' || d.action === 'setPengaman') {  // wajib PIN saat ini
      const k = lockKey('p' + u.nip), pinNow = String(d.action === 'gantiPin' ? d.pinLama : d.pin || '');
      if (isLocked(k)) return out({ error: TOOMANY });
      if (!u.pinhash || hash(u.salt, pinNow) !== u.pinhash) { addFail(k); return out({ error: 'PIN saat ini salah.' }); }
      CacheService.getScriptCache().remove(k);
      if (d.action === 'gantiPin') {
        if (!validPin(String(d.pinBaru || ''))) return out({ error: PINERR });
        setCells('Pengguna', u.row, 5, [hash(u.salt, String(d.pinBaru))]);
        setCells('Pengguna', u.row, 6, [hash('t', String(d.token))]); // perangkat lain harus masuk ulang
        return out({ ok: true });
      }
      const qa = qaCheck(d); if (qa.error) return out(qa);
      setCells('Pengguna', u.row, 7, [qa.tanya, ansHash(u.salt, d.jawab)]);
      return out({ ok: true, tanya: qa.tanya });
    }
    if (d.action === 'list') {
      // tidak ada perubahan
    } else if (d.action === 'addKegiatan') {
      const judul = clean(d.judul, 150), tgl = String(d.tanggal || '');
      if (!judul) return out({ error: 'Nama kegiatan wajib diisi.' });
      if (tgl && !/^\d{4}-\d{2}-\d{2}$/.test(tgl)) return out({ error: 'Format tanggal tidak valid.' });
      const id = Utilities.getUuid().slice(0, 8);
      append('Kegiatan', [id, judul, tgl, clean(d.lokasi, 150), clean(d.deskripsi, 1000), now, nama, u.nip]);
      const pilih = [...new Set((Array.isArray(d.template) ? d.template : []).map(Number))]
        .filter(i => Number.isInteger(i) && i >= 0 && i < TEMPLATE.length).sort((a, b) => a - b);
      appendMany('Tugas', pilih.map(i => [Utilities.getUuid().slice(0, 8), id, TEMPLATE[i], '', '', '', '']));
    } else if (d.action === 'delKegiatan') {
      const kg = rows('Kegiatan').find(k => k.id === String(d.id));
      if (kg) {
        if (!isOwner(kg, u)) return out({ error: NOTOWNER });
        sh('Kegiatan').deleteRow(findRow('Kegiatan', 0, d.id));
        const t = sh('Tugas'), v = t.getDataRange().getValues(), ids = {};
        for (let i = v.length - 1; i > 0; i--) if (cell(v[i][1]) === String(d.id)) { ids[cell(v[i][0])] = 1; t.deleteRow(i + 1); }
        delKomentarTugas(ids);
      }
    } else if (d.action === 'addTugas') {
      const teks = clean(d.teks, 300);
      if (!teks) return out({ error: 'Tugas wajib diisi.' });
      const kg = rows('Kegiatan').find(k => k.id === String(d.kegiatanId));
      if (!kg) return out({ error: 'Kegiatan tidak ditemukan (mungkin sudah dihapus).' });
      if (!isOwner(kg, u)) return out({ error: NOTOWNER });
      append('Tugas', [Utilities.getUuid().slice(0, 8), d.kegiatanId, teks, '', '', '', '']);
    } else if (d.action === 'delTugas') {
      const tg = rows('Tugas').find(t => t.id === String(d.id));
      if (tg) {
        const kg = rows('Kegiatan').find(k => k.id === tg.kegiatanId);
        if (kg && !isOwner(kg, u)) return out({ error: NOTOWNER });
        sh('Tugas').deleteRow(findRow('Tugas', 0, d.id));
        delKomentarTugas({ [tg.id]: 1 });
      }
    } else if (d.action === 'toggleTugas') {
      const r = findRow('Tugas', 0, d.id);
      if (r) setCells('Tugas', r, 4, d.selesai ? ['ya', nama, u.nip, now] : ['', '', '', '']);
    } else if (d.action === 'addKomentar') { // semua pengguna boleh berkomentar
      const teks = clean(d.teks, 500);
      if (!teks) return out({ error: 'Komentar wajib diisi.' });
      if (!findRow('Tugas', 0, d.tugasId)) return out({ error: 'Tugas tidak ditemukan (mungkin sudah dihapus).' });
      append('Komentar', [Utilities.getUuid().slice(0, 8), d.tugasId, teks, nama, u.nip, now]);
    } else if (d.action === 'delKomentar') { // hanya komentar milik sendiri
      const r = findRow('Komentar', 0, d.id);
      if (r) {
        if (cell(sh('Komentar').getRange(r, 5).getValue()) !== u.nip) return out({ error: 'Anda hanya dapat menghapus komentar Anda sendiri.' });
        sh('Komentar').deleteRow(r);
      }
    } else {
      return out({ error: 'Aksi tidak dikenal.' });
    }
    return out(snapshot(u));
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
