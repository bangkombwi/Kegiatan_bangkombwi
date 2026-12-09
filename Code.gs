// Backend: Google Apps Script. Database = Google Sheets (tab dibuat otomatis).
const H = {
  Pengguna: ['nip', 'nama', 'daftar'],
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
  }
  return s;
}
const cell = v => v instanceof Date ? Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(v);
function rows(n) {
  const v = sh(n).getDataRange().getValues(), h = v.shift();
  return v.filter(r => String(r[0]) !== '').map(r => Object.fromEntries(h.map((k, i) => [k, cell(r[i])])));
}
function findRow(n, col, val) {
  const v = sh(n).getDataRange().getValues();
  for (let i = 1; i < v.length; i++) if (String(v[i][col]) === String(val)) return i + 1;
  return 0;
}
function append(n, arr) { // format teks diset SEBELUM nilai diisi (baris di luar 1000 pertama tetap aman)
  const s = sh(n), r = s.getLastRow() + 1;
  if (r > s.getMaxRows()) s.insertRowsAfter(s.getMaxRows(), 200);
  const g = s.getRange(r, 1, 1, arr.length);
  g.setNumberFormat('@'); g.setValues([arr.map(String)]);
}
const clean = (v, max) => String(v == null ? '' : v).trim().slice(0, max);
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
      const nama = clean(d.nama, 100), nip = String(d.nip || '').replace(/\s/g, '');
      if (!nama || !/^\d{8,20}$/.test(nip)) return out({ error: 'Nama dan NIP (angka) wajib diisi.' });
      const r = findRow('Pengguna', 0, nip);
      if (r) return out({ user: { nip, nama: cell(sh('Pengguna').getRange(r, 2).getValue()) } }); // NIP sudah ada = masuk
      append('Pengguna', [nip, nama, now]);
      return out({ user: { nip, nama } });
    }
    const ur = findRow('Pengguna', 0, d.nip);               // semua aksi lain wajib pengguna terdaftar
    if (!ur) return out({ error: 'Pengguna belum terdaftar.' });
    const nama = cell(sh('Pengguna').getRange(ur, 2).getValue());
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
      for (let i = v.length - 1; i > 0; i--) if (String(v[i][1]) === String(d.id)) t.deleteRow(i + 1);
    } else if (d.action === 'addTugas') {
      const teks = clean(d.teks, 300);
      if (!teks) return out({ error: 'Tugas wajib diisi.' });
      if (!findRow('Kegiatan', 0, d.kegiatanId)) return out({ error: 'Kegiatan tidak ditemukan (mungkin sudah dihapus).' });
      append('Tugas', [Utilities.getUuid().slice(0, 8), d.kegiatanId, teks, '', '', '', '']);
    } else if (d.action === 'delTugas') {
      const r = findRow('Tugas', 0, d.id); if (r) sh('Tugas').deleteRow(r);
    } else if (d.action === 'toggleTugas') {
      const r = findRow('Tugas', 0, d.id);
      if (r) { const g = sh('Tugas').getRange(r, 4, 1, 4); g.setNumberFormat('@'); g.setValues([d.selesai ? ['ya', nama, String(d.nip), now] : ['', '', '', '']]); }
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
