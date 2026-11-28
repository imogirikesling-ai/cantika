/*  CANTIKA — Backend Google Apps Script
    Spreadsheet sebagai database. Jalankan setup() SEKALI untuk membuat tab + kolom.
    Deploy > Manage deployments > edit (pensil) > Version: New version > Deploy
    (Execute as: Me, Who has access: Anyone) — URL /exec tetap sama.

    KEAMANAN PETUGAS
    - Akun petugas diatur dari Spreadsheet: menu "Cantika" > "Atur akun petugas".
      Sandi disimpan sebagai hash SHA-256 + salt di Script Properties, tidak pernah
      tersimpan sebagai teks biasa dan tidak ada di kode ini.
    - Login menghasilkan token sesi acak yang berlaku 2 jam (CacheService).
    - Data petugas (triase, konsultasi) hanya dikirim bila token sah.
    - 5x salah sandi berturut-turut = login dikunci 15 menit.
*/

const SHEET_ID = ''; // kosongkan jika script ini menempel pada spreadsheet-nya (Extensions > Apps Script)

const SESI_DETIK   = 2 * 60 * 60; // masa berlaku token login
const MAKS_GAGAL   = 5;
const KUNCI_DETIK  = 15 * 60;
const PUTARAN_HASH = 500;

function ss(){ return SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet(); }

const TABS = {
  Skrining:   ['Waktu','Kode','Nama','Tipe','UsiaKehamilan','Umur','HP','Kalurahan','Padukuhan','SkorPre','SkorPost','Triase','JmlRisiko','CatatanRisiko','Status'],
  Lapor:      ['Waktu','Kode','Jenis','Kalurahan','Padukuhan','Deskripsi','HP','Status'],
  Konsultasi: ['Waktu','Kode','Nama','Kategori','Umur','HP','Kalurahan','Padukuhan','Masalah','Mode','Hari','Antrean','Status']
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

/* ================= Menu Spreadsheet: atur akun petugas ================= */

function onOpen(){
  SpreadsheetApp.getUi().createMenu('Cantika')
    .addItem('Atur akun petugas', 'bukaFormAkun')
    .addItem('Keluarkan semua sesi petugas', 'cabutSemuaSesi')
    .addToUi();
}

function bukaFormAkun(){
  const userLama = PropertiesService.getScriptProperties().getProperty('PETUGAS_USER') || '';
  const html = HtmlService.createHtmlOutput(
    '<div style="font-family:Arial,sans-serif;font-size:13px">' +
    '<p style="margin:0 0 10px">Username/NIP dan kata sandi ini dipakai untuk <b>Masuk Petugas</b> di Cantika. Sandi disimpan dalam bentuk hash, tidak bisa dibaca ulang.</p>' +
    '<label>NIP / Username<br><input id="u" style="width:100%;padding:6px;margin:4px 0 10px" autocomplete="off" value="' + escHtml(userLama) + '"></label>' +
    '<label>Kata sandi baru (min. 8 karakter)<br><input id="p1" type="password" style="width:100%;padding:6px;margin:4px 0 10px" autocomplete="new-password"></label>' +
    '<label>Ulangi kata sandi<br><input id="p2" type="password" style="width:100%;padding:6px;margin:4px 0 10px" autocomplete="new-password"></label>' +
    '<div id="m" style="color:#b3261e;min-height:18px;margin-bottom:6px"></div>' +
    '<button id="b" style="padding:8px 16px;background:#17695b;color:#fff;border:0;border-radius:6px;cursor:pointer">Simpan</button>' +
    '<script>' +
    'document.getElementById("b").onclick=function(){' +
    ' var u=document.getElementById("u").value.trim(),p1=document.getElementById("p1").value,p2=document.getElementById("p2").value,m=document.getElementById("m");' +
    ' if(!u){m.textContent="Username wajib diisi.";return;}' +
    ' if(p1.length<8){m.textContent="Kata sandi minimal 8 karakter.";return;}' +
    ' if(p1!==p2){m.textContent="Kedua kata sandi tidak sama.";return;}' +
    ' this.disabled=true;m.style.color="#555";m.textContent="Menyimpan…";' +
    ' google.script.run.withSuccessHandler(function(){m.style.color="#17695b";m.textContent="Tersimpan. Semua sesi lama sudah dikeluarkan.";setTimeout(function(){google.script.host.close();},1500);})' +
    '  .withFailureHandler(function(e){m.style.color="#b3261e";m.textContent=String(e.message||e);document.getElementById("b").disabled=false;})' +
    '  .simpanAkunPetugas(u,p1);' +
    '};' +
    '</script></div>'
  ).setWidth(360).setHeight(330);
  SpreadsheetApp.getUi().showModalDialog(html, 'Akun Petugas Cantika');
}

function simpanAkunPetugas(user, pw){
  user = String(user||'').trim();
  pw = String(pw||'');
  if (!user) throw new Error('Username wajib diisi.');
  if (pw.length < 8) throw new Error('Kata sandi minimal 8 karakter.');
  const salt = Utilities.getUuid();
  const props = PropertiesService.getScriptProperties();
  props.setProperties({
    PETUGAS_USER: user,
    PETUGAS_SALT: salt,
    PETUGAS_HASH: hashSandi(pw, salt)
  });
  cabutSemuaSesi();
  return true;
}

// Mengganti "versi sesi" membuat semua token lama tidak berlaku.
function cabutSemuaSesi(){
  PropertiesService.getScriptProperties().setProperty('SESI_VERSI', Utilities.getUuid());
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
  const props = PropertiesService.getScriptProperties();
  const USER = props.getProperty('PETUGAS_USER');
  const HASH = props.getProperty('PETUGAS_HASH');
  const SALT = props.getProperty('PETUGAS_SALT');
  if (!USER || !HASH || !SALT) return { ok:false, msg:'Akun petugas belum diatur. Buka Spreadsheet > menu Cantika > Atur akun petugas.' };

  const cache = CacheService.getScriptCache();
  const kGagal = 'gagal_login';
  const gagal = Number(cache.get(kGagal) || 0);
  if (gagal >= MAKS_GAGAL) return { ok:false, msg:'Terlalu banyak percobaan. Coba lagi 15 menit lagi.' };

  const user = String(d.user||'').trim();
  const pw = String(d.pw||'');
  const cocok = samaPersis(user.toLowerCase(), USER.toLowerCase()) & samaPersis(hashSandi(pw, SALT), HASH);
  if (!cocok){
    cache.put(kGagal, String(gagal + 1), KUNCI_DETIK);
    return { ok:false, msg:'NIP/username atau kata sandi salah.' };
  }
  cache.remove(kGagal);
  const token = Utilities.getUuid() + Utilities.getUuid().replace(/-/g,'');
  cache.put('sesi_' + token, versiSesi(), SESI_DETIK);
  return { ok:true, token:token, ttl:SESI_DETIK };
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

function escHtml(t){ return String(t).replace(/[&<>"]/g, function(c){ return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]; }); }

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
