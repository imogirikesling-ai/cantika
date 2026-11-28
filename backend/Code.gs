/*  CANTIKA — Backend Google Apps Script
    Spreadsheet sebagai database. Jalankan setup() SEKALI untuk membuat tab + kolom.
    Deploy > Manage deployments > edit (pensil) > Version: New version > Deploy
    (Execute as: Me, Who has access: Anyone) — URL /exec tetap sama.

    KEAMANAN PETUGAS
    - Akun petugas diatur di tab "Petugas" pada spreadsheet CANTIKA DATABASE:
      isi kolom Username dan SandiBaru. Saat login berikutnya, SandiBaru otomatis
      diubah menjadi hash SHA-256 + salt lalu dikosongkan (tidak tersimpan sebagai teks).
      Kolom Aktif = TIDAK untuk menonaktifkan akun. Ganti sandi: isi lagi SandiBaru.
    - Login menghasilkan token sesi acak yang berlaku 2 jam (CacheService).
    - Data petugas (triase, konsultasi) hanya dikirim bila token sah.
    - 5x salah sandi berturut-turut untuk satu username = username itu dikunci 15 menit.
*/

const SHEET_ID = '1nGiFerfKfGLRLl8rZNkzB9_M6w6yh2jJ6AujtAz6aKY'; // CANTIKA DATABASE

const SESI_DETIK   = 2 * 60 * 60; // masa berlaku token login
const MAKS_GAGAL   = 5;
const KUNCI_DETIK  = 15 * 60;
const PUTARAN_HASH = 500;

function ss(){ return SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet(); }

const TABS = {
  Skrining:   ['Waktu','Kode','Nama','Tipe','UsiaKehamilan','Umur','HP','Kalurahan','Padukuhan','SkorPre','SkorPost','Triase','JmlRisiko','CatatanRisiko','Status'],
  Lapor:      ['Waktu','Kode','Jenis','Kalurahan','Padukuhan','Deskripsi','HP','Status'],
  Konsultasi: ['Waktu','Kode','Nama','Kategori','Umur','HP','Kalurahan','Padukuhan','Masalah','Mode','Hari','Antrean','Status'],
  Petugas:    ['Username','SandiBaru','Aktif','Hash','Salt','TerakhirLogin','Keterangan']
};

// Jalankan ini SEKALI (menu Run > setup) untuk menyiapkan tab & judul kolom.
function setup(){
  const s = ss();
  Object.keys(TABS).forEach(function(name){
    let sh = s.getSheetByName(name) || s.insertSheet(name);
    if (sh.getLastRow() === 0){
      sh.getRange(1,1,1,TABS[name].length).setValues([TABS[name]]).setFontWeight('bold');
      sh.setFrozenRows(1);
    }
  });
  const def = s.getSheetByName('Sheet1');
  if (def && def.getLastRow() === 0) s.deleteSheet(def);
}

/* ================= Akun petugas (tab "Petugas") ================= */

const KOL = { user:0, baru:1, aktif:2, hash:3, salt:4, terakhir:5 };

function sheetPetugas(){
  const s = ss();
  let sh = s.getSheetByName('Petugas');
  if (!sh){
    sh = s.insertSheet('Petugas');
    sh.getRange(1,1,1,TABS.Petugas.length).setValues([TABS.Petugas]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange('A1').setNote('Isi Username dan SandiBaru (min. 8 karakter). Saat login berikutnya sandi otomatis diacak (hash) dan kolom SandiBaru dikosongkan.');
  }
  return sh;
}

// Ubah semua SandiBaru menjadi hash lalu kosongkan kolomnya.
function prosesSandiBaru(){
  const sh = sheetPetugas();
  const n = sh.getLastRow();
  if (n < 2) return false;
  const v = sh.getRange(2,1,n-1,TABS.Petugas.length).getValues();
  let ubah = false;
  v.forEach(function(r){
    const baru = String(r[KOL.baru]||'');
    if (baru && baru.length < 8){ r[KOL.baru] = ''; r[KOL.hash] = ''; r[KOL.salt] = ''; ubah = true; return; }
    if (baru){
      const salt = Utilities.getUuid();
      r[KOL.salt] = salt;
      r[KOL.hash] = hashSandi(baru, salt);
      r[KOL.baru] = '';
      if (!r[KOL.aktif]) r[KOL.aktif] = 'YA';
      ubah = true;
    }
  });
  if (ubah){
    sh.getRange(2,1,v.length,TABS.Petugas.length).setValues(v);
    cabutSemuaSesi();
  }
  return ubah;
}

// Mengganti "versi sesi" membuat semua token lama tidak berlaku.
function cabutSemuaSesi(){
  PropertiesService.getScriptProperties().setProperty('SESI_VERSI', Utilities.getUuid());
}

// Sekali jalan: siapkan baris akun tim (tanpa sandi). Tidak menimpa baris yang sudah ada.
function isiAkunTim(){
  const sh = sheetPetugas();
  sh.getRange(1,1,1,TABS.Petugas.length).setValues([TABS.Petugas]).setFontWeight('bold');
  const tim = [
    ['kesling','Tenaga Sanitasi Lingkungan (ketua tim)'],
    ['bidan','Bidan - modul catin & ANC'],
    ['drg','Dokter gigi - mutu klinis'],
    ['terapisgigi','Terapis gigi - kanal WA & lapangan'],
    ['promkes','Promkes - KIE & monev']
  ];
  const n = sh.getLastRow();
  const ada = n < 2 ? [] : sh.getRange(2,1,n-1,1).getValues().map(function(r){ return String(r[0]).trim().toLowerCase(); });
  tim.forEach(function(t){
    if (ada.indexOf(t[0]) < 0) sh.appendRow([t[0], '', 'YA', '', '', '', t[1]]);
  });
  sh.setColumnWidth(1, 140); sh.setColumnWidth(2, 160); sh.setColumnWidth(7, 280);
  sh.getRange('B1').setNote('Isi sandi baru di sini (min. 8 karakter). Saat login berikutnya otomatis diacak lalu dikosongkan.');
  sh.getRange('A1').setNote('Username boleh diganti (misal NIP). Tulis TIDAK di kolom Aktif untuk menonaktifkan akun.');
  sh.hideColumns(4, 2); // Hash & Salt disembunyikan agar tidak terhapus tak sengaja
}

/* ================= Autentikasi ================= */

function hashSandi(pw, salt){
  let h = salt + '|' + pw;
  for (let i = 0; i < PUTARAN_HASH; i++){
    h = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h + salt, Utilities.Charset.UTF_8));
  }
  return h;
}

function samaPersis(a, b){ // perbandingan waktu-konstan
  a = String(a); b = String(b);
  if (a.length !== b.length) return false;
  let x = 0;
  for (let i = 0; i < a.length; i++) x |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return x === 0;
}

function login(d){
  const cache = CacheService.getScriptCache();
  const user = String(d.user||'').trim().toLowerCase();
  const pw = String(d.pw||'');
  const kGagal = 'gagal_' + Utilities.base64EncodeWebSafe(user).slice(0,200);
  const gagal = Number(cache.get(kGagal) || 0);
  if (gagal >= MAKS_GAGAL) return { ok:false, msg:'Terlalu banyak percobaan. Coba lagi 15 menit lagi.' };

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try{
    prosesSandiBaru();
    const sh = sheetPetugas();
    const n = sh.getLastRow();
    const v = n < 2 ? [] : sh.getRange(2,1,n-1,TABS.Petugas.length).getValues();
    const akun = v.filter(function(r){ return r[KOL.user] && r[KOL.hash] && r[KOL.salt]; });
    if (!akun.length) return { ok:false, msg:'Akun petugas belum diatur. Isi tab "Petugas" di spreadsheet CANTIKA DATABASE.' };

    let idx = -1;
    v.forEach(function(r,i){
      if (idx >= 0 || !r[KOL.hash] || !r[KOL.salt]) return;
      if (String(r[KOL.aktif]||'YA').toUpperCase() === 'TIDAK') return;
      if (samaPersis(String(r[KOL.user]).trim().toLowerCase(), user) && samaPersis(hashSandi(pw, String(r[KOL.salt])), String(r[KOL.hash]))) idx = i;
    });
    if (idx < 0){
      cache.put(kGagal, String(gagal + 1), KUNCI_DETIK);
      return { ok:false, msg:'NIP/username atau kata sandi salah.' };
    }
    cache.remove(kGagal);
    sh.getRange(idx+2, KOL.terakhir+1).setValue(new Date());
    const token = Utilities.getUuid() + Utilities.getUuid().replace(/-/g,'');
    cache.put('sesi_' + token, versiSesi(), SESI_DETIK);
    return { ok:true, token:token, ttl:SESI_DETIK };
  } finally {
    lock.releaseLock();
  }
}

function versiSesi(){
  const props = PropertiesService.getScriptProperties();
  let v = props.getProperty('SESI_VERSI');
  if (!v){ v = Utilities.getUuid(); props.setProperty('SESI_VERSI', v); }
  return v;
}

function tokenSah(token){
  if (!token || String(token).length < 40) return false;
  const v = CacheService.getScriptCache().get('sesi_' + token);
  return !!v && v === versiSesi();
}

function logout(d){
  if (d.token) CacheService.getScriptCache().remove('sesi_' + d.token);
  return { ok:true };
}

/* ================= Data ================= */

function dataPetugas(){
  const s = ss();
  const triase = rows(s,'Skrining').map(function(r){
    return {
      nm: r.Nama,
      tipe: (r.Tipe==='bumil'?'Ibu hamil':'Calon pengantin') + (r.UsiaKehamilan? ' · '+r.UsiaKehamilan+' mgg':''),
      desa: r.Kalurahan,
      pre: Number(r.SkorPre)||0,
      post: Number(r.SkorPost)||0,
      tri: r.Triase,
      note: r.CatatanRisiko || 'Tidak ada faktor risiko rumah.'
    };
  });
  const konsultasi = rows(s,'Konsultasi').map(function(r){
    return { nama:r.Nama, kategori:r.Kategori, desa:r.Kalurahan, mode:r.Mode, hari:r.Hari, antrean:r.Antrean, masalah:r.Masalah };
  });
  return { triase:triase, konsultasi:konsultasi };
}

function doPost(e){
  try{
    const d = JSON.parse(e.postData.contents);
    const s = ss();
    if (d.action === 'login')   return json(login(d));
    if (d.action === 'logout')  return json(logout(d));
    if (d.action === 'petugas'){
      if (!tokenSah(d.token)) return json({ error:'auth' });
      return json(dataPetugas());
    }
    if (d.action === 'skrining'){
      s.getSheetByName('Skrining').appendRow([new Date(), aman(d.kode), aman(d.nama), aman(d.tipe), aman(d.uk), aman(d.umur), aman(d.hp), aman(d.desa), aman(d.pad), d.pre, d.post, aman(d.triase), d.riskCount, aman((d.riskList||[]).join('; ')), 'baru']);
    } else if (d.action === 'lapor'){
      s.getSheetByName('Lapor').appendRow([new Date(), aman(d.kode), aman(d.jenis), aman(d.desa), aman(d.pad), aman(d.deskripsi), aman(d.hp), 'diterima']);
    } else if (d.action === 'konsultasi'){
      s.getSheetByName('Konsultasi').appendRow([new Date(), aman(d.kode), aman(d.nama), aman(d.kategori), aman(d.umur), aman(d.hp), aman(d.desa), aman(d.pad), aman(d.masalah), aman(d.mode), aman(d.hari), aman(d.antrean), 'terdaftar']);
    }
    return json({ ok:true });
  }catch(err){
    return json({ ok:false, error:String(err) });
  }
}

function doGet(e){
  const a = ((e.parameter.action)||'').toLowerCase();
  const s = ss();
  if (a === 'petugas'){
    // Data petugas tidak lagi dibuka lewat GET. Wajib login (POST + token).
    return json({ error:'auth' });
  }
  if (a === 'status'){
    const kode = ((e.parameter.kode)||'').toUpperCase();
    if (!kode) return json({ found:false });
    const lap = rows(s,'Lapor').filter(function(r){ return String(r.Kode).toUpperCase()===kode; })[0];
    if (lap) return json({ found:true, type:'lapor', jenis:lap.Jenis, desa:lap.Kalurahan, pad:lap.Padukuhan, status:lap.Status });
    const sk = rows(s,'Skrining').filter(function(r){ return String(r.Kode).toUpperCase()===kode; })[0];
    if (sk) return json({ found:true, type:'skrining', triase:sk.Triase });
    const kon = rows(s,'Konsultasi').filter(function(r){ return String(r.Kode).toUpperCase()===kode; })[0];
    if (kon) return json({ found:true, type:'konsultasi', hari:kon.Hari, antrean:kon.Antrean });
    return json({ found:false });
  }
  return json({ ok:true, msg:'CANTIKA API aktif' });
}

/* ================= Utilitas ================= */

// Cegah isian warga terbaca sebagai rumus di Spreadsheet (=, +, -, @).
function aman(v){
  if (v === undefined || v === null) return '';
  const t = String(v);
  return /^[=+\-@]/.test(t) ? "'" + t : t;
}

function rows(s, name){
  const sh = s.getSheetByName(name);
  if (!sh) return [];
  const v = sh.getDataRange().getValues();
  if (v.length < 2) return [];
  const h = v[0];
  return v.slice(1).map(function(r){
    const o = {}; h.forEach(function(k,i){ o[k] = r[i]; }); return o;
  });
}

function json(o){
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
