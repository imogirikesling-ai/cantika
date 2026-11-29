/*  CANTIKA — Backend Google Apps Script (v4: skrining tersimpan bertahap sejak identitas)
    Spreadsheet: CANTIKA DATABASE. Deploy > Kelola deployment > edit > Versi baru > Terapkan
    (Jalankan sebagai: Saya, Akses: Siapa saja) — URL /exec tetap sama.

    KEAMANAN PETUGAS (standar berlapis)
    1. "Saya bukan robot" (Google reCAPTCHA v2) diverifikasi di server.
       Kunci rahasia disimpan di Script Properties: RECAPTCHA_SECRET (diisi admin, tidak ada di kode).
    2. Username + kata sandi (hash SHA-256 berulang + salt).
    3. Kode verifikasi 6 angka dikirim ke email petugas (berlaku 5 menit, maks. 5 kali salah).
    4. Sandi lemah wajib diganti setelah verifikasi. Lupa sandi = kode reset lewat email.
    5. Sesi berakhir setelah 15 menit tidak aktif, maksimal 2 jam. 5x salah sandi = username dikunci 15 menit.

    PERLINDUNGAN DATA PRIBADI
    Nama, nomor HP, dan alamat warga TIDAK disimpan di CANTIKA DATABASE. Data itu disimpan di spreadsheet
    terpisah "CANTIKA IDENTITAS (RAHASIA)" (dibuat otomatis, ID di Script Properties IDENTITAS_ID),
    dihubungkan lewat kolom Kode. CANTIKA DATABASE berisi data penelitian tanpa nama (pseudonim).
    Setiap login, gagal login, ganti/reset sandi, dan pembukaan dasbor tercatat di tab LogAkses.

    PERINGATAN TRIASE MERAH
    Setiap skrining dengan triase merah langsung dikirim email ke petugas kesling (otomatis, saat data masuk).
    Alamat tujuan: Script Properties EMAIL_PERINGATAN (boleh beberapa, pisahkan koma); jika kosong dipakai
    kolom Email akun "kesling" di tab Petugas. Status pengiriman tercatat di kolom NotifEmail tab Skrining.
    Uji: jalankan fungsi ujiNotifMerah() dari editor (mengirim email contoh, tidak menulis data).

    TAB "Petugas": Username | SandiBaru | Aktif | Hash | Salt | TerakhirLogin | Keterangan | Email | StatusSandi
    - Akun baru / reset oleh admin: isi Username, Email, dan SandiBaru (min. 8 karakter, ada huruf & angka).
    - Aktif = TIDAK untuk menonaktifkan akun.
*/

const SHEET_ID = '1nGiFerfKfGLRLl8rZNkzB9_M6w6yh2jJ6AujtAz6aKY'; // CANTIKA DATABASE
const HOST_DIIZINKAN = ['cantika-six.vercel.app'];

const SESI_IDLE    = 15 * 60;      // detik tanpa aktivitas
const SESI_MAKS    = 2 * 60 * 60;  // umur maksimal sesi
const OTP_DETIK    = 5 * 60;
const RESET_DETIK  = 10 * 60;
const OTP_MAKS     = 5;
const MAKS_GAGAL   = 5;
const KUNCI_DETIK  = 15 * 60;
const PUTARAN_HASH = 500;

function ss(){ return SpreadsheetApp.openById(SHEET_ID); }
function props(){ return PropertiesService.getScriptProperties(); }
function cache(){ return CacheService.getScriptCache(); }

const TABS = {
  Skrining:   ['Waktu','Kode','Nama','Tipe','UsiaKehamilan','Umur','HP','Kalurahan','Padukuhan','SkorPre','SkorPost','Triase','JmlRisiko','CatatanRisiko','Status',
               'Versi','VersiPersetujuan','SetujuRiset','WaktuSetuju','JawabanPre','JawabanPost','BenarPre','BenarPost','DurasiPreDetik','DurasiPostDetik',
               'KondisiRumah','KodeRumah','Pos','Grup','CatatanData','NotifEmail','Identitas',
               // Kolom data register poli (catin & ANC bumil yang tercatat dilayani Puskesmas, belum tentu sudah skrining CANTIKA)
               'Sumber','KunjunganPertama','KunjunganTerakhir','JumlahKunjungan','JenisKelamin','JenisPasien','KodeSkrining',
               // Skrining bertahap (v4): baris dibuat saat identitas disimpan, lalu diperbarui setelah pre-test dan saat selesai
               'Tahap','WaktuMulai','DurasiSuratDetik'],
  Lapor:      ['Waktu','Kode','Jenis','Kalurahan','Padukuhan','Deskripsi','HP','Status','Persetujuan','Pos','Identitas'],
  Konsultasi: ['Waktu','Kode','Nama','Kategori','Umur','HP','Kalurahan','Padukuhan','Masalah','Mode','Hari','Antrean','Status','Persetujuan','Pos','Identitas'],
  Petugas:    ['Username','SandiBaru','Aktif','Hash','Salt','TerakhirLogin','Keterangan','Email','StatusSandi']
};
// Baris di tab Skrining yang berasal dari rekap poli (bukan hasil skrining): Sumber = 'Register Catin' / 'Register ANC Bumil',
// kode CATIN-xxxx / BUMIL-xxxx, skor & triase kosong, Status 'belum skrining' (berubah 'sudah skrining' bila orangnya skrining).
const SUMBER_REG = { catin:'Register Catin', bumil:'Register ANC Bumil' };
const AWALAN_REG = { catin:'CATIN-', bumil:'BUMIL-' };
function dariRegister(r){ return /^Register/i.test(String(r.Sumber||'')); }
// Skrining yang baru sampai identitas/pre-test (peserta berhenti di tengah atau masih mengisi).
const STATUS_PROSES = 'belum selesai';
function belumSelesai(r){ return String(r.Status||'') === STATUS_PROSES; }

function setup(){ Object.keys(TABS).forEach(function(n){ sheet(n); }); }

function sheet(name){
  const s = ss();
  let sh = s.getSheetByName(name);
  if (!sh) sh = s.insertSheet(name);
  pastikanKolom(sh, TABS[name]);
  return sh;
}

// Menambah judul kolom yang belum ada di ujung kanan (data lama tidak bergeser).
function pastikanKolom(sh, cols){
  const lc = sh.getLastColumn();
  let head = lc ? sh.getRange(1,1,1,lc).getValues()[0].map(String) : [];
  const kurang = cols.filter(function(c){ return head.indexOf(c) < 0; });
  if (kurang.length){
    sh.getRange(1, head.length+1, 1, kurang.length).setValues([kurang]).setFontWeight('bold');
    head = head.concat(kurang);
  }
  if (sh.getFrozenRows() === 0) sh.setFrozenRows(1);
  return head;
}

function tambahBaris(name, obj){
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try{
    const sh = sheet(name);
    const head = pastikanKolom(sh, TABS[name]);
    sh.appendRow(head.map(function(h){ return Object.prototype.hasOwnProperty.call(obj,h) ? obj[h] : ''; }));
    return { sh:sh, row:sh.getLastRow(), head:head };
  } finally { lock.releaseLock(); }
}

// Cari nomor baris berdasarkan Kode (dari bawah, karena baris terbaru di bawah). 0 = tidak ada.
function barisKode(sh, head, kode){
  const c = head.indexOf('Kode'); const n = sh.getLastRow();
  const k = String(kode||'').replace(/^'/,'').trim().toUpperCase();
  if (c < 0 || n < 2 || !k) return 0;
  const v = sh.getRange(2, c+1, n-1, 1).getValues();
  for (let i = v.length - 1; i >= 0; i--) if (String(v[i][0]).trim().toUpperCase() === k) return i + 2;
  return 0;
}
// Perbarui baris dengan Kode yang sama; bila belum ada, tambah baris baru. Hanya kolom yang dikirim yang ditulis
// (per sel, supaya nilai lama seperti nomor berawalan 0 tidak berubah format).
function perbaruiAtauTambah(name, kode, obj){
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try{
    const sh = sheet(name); const head = pastikanKolom(sh, TABS[name]);
    const row = barisKode(sh, head, kode);
    if (!row){
      sh.appendRow(head.map(function(h){ return Object.prototype.hasOwnProperty.call(obj,h) ? obj[h] : ''; }));
      return { sh:sh, row:sh.getLastRow(), head:head, baru:true };
    }
    head.forEach(function(h, i){ if (Object.prototype.hasOwnProperty.call(obj,h)) sh.getRange(row, i+1).setValue(obj[h]); });
    return { sh:sh, row:row, head:head, baru:false };
  } finally { lock.releaseLock(); }
}

/* ================= Penyimpanan identitas terpisah ================= */

const TABS_ID = {
  Identitas: ['Waktu','Kode','Sumber','Nama','HP','Kalurahan','Padukuhan','RT','Alamat','RW','TanggalLahir','RM'],
  LogAkses:  ['Waktu','Pengguna','Aksi','Keterangan'],
  // Diisi petugas: nama dusun di alamat rekap -> padukuhan & kalurahan resmi (berlaku untuk semua data dengan alamat sama)
  PetaAlamat:['TeksAlamat','Padukuhan','Kalurahan','JumlahData','Keterangan']
};
function identitasSS(){
  let id = props().getProperty('IDENTITAS_ID'), s = null;
  if (id){ try{ s = SpreadsheetApp.openById(id); }catch(e){ s = null; } }
  if (!s){
    s = SpreadsheetApp.create('CANTIKA IDENTITAS (RAHASIA) - jangan dibagikan');
    props().setProperty('IDENTITAS_ID', s.getId());
    const def = s.getSheets()[0]; def.setName('Identitas');
  }
  return s;
}
function sheetId(name){
  const s = identitasSS(); let sh = s.getSheetByName(name);
  if (!sh) sh = s.insertSheet(name);
  pastikanKolom(sh, TABS_ID[name]);
  return sh;
}
function simpanIdentitas(o){
  const sh = sheetId('Identitas'); const head = pastikanKolom(sh, TABS_ID.Identitas);
  sh.appendRow(head.map(function(h){ return Object.prototype.hasOwnProperty.call(o,h) ? o[h] : ''; }));
}
function bacaIdentitas(){
  const id = props().getProperty('IDENTITAS_ID'); if (!id) return {};
  let s; try{ s = SpreadsheetApp.openById(id); }catch(e){ return {}; }
  const m = {}; rows(s,'Identitas').forEach(function(r){ m[String(r.Kode).toUpperCase()] = r; }); return m;
}
function catatAkses(user, aksi, ket){
  try{ const sh = sheetId('LogAkses'); sh.appendRow([new Date(), teks(user||'-'), teks(aksi), teks(ket||'')]); }catch(e){}
}
// Menandai skrining lama (sebelum 10 soal) sebagai versi v1 agar tidak tercampur saat analisis.
function tandaiVersiLama(){
  const sh = sheet('Skrining'); const head = pastikanKolom(sh, TABS.Skrining); const n = sh.getLastRow(); if (n < 2) return 0;
  const cv = head.indexOf('Versi'); const v = sh.getRange(2, cv+1, n-1, 1).getValues(); let k = 0;
  v.forEach(function(r,i){ if (!r[0]){ sh.getRange(i+2, cv+1).setValue('v1 (6 soal)'); k++; } });
  return k;
}

// Baris register untuk tab Skrining. o: {kode,kat,awal,akhir,jml,umur,jk,jenis,status,ks,cat}
function barisRegister(head, o){
  const cat = [o.cat, 'data rekap poli; Waktu = tanggal kunjungan pertama; skor & triase kosong karena belum skrining CANTIKA'].filter(function(x){ return x; }).join(' | ');
  const v = { Waktu:o.awal || '', Kode:teks(o.kode), Tipe:o.kat, Umur:angka(o.umur), Status:o.status || 'belum skrining', Versi:'register poli',
    Sumber:SUMBER_REG[o.kat], KunjunganPertama:o.awal || '', KunjunganTerakhir:o.akhir || '', JumlahKunjungan:angka(o.jml),
    JenisKelamin:teks(o.jk), JenisPasien:teks(o.jenis), KodeSkrining:teks(o.ks), CatatanData:teks(cat), Identitas:'terpisah' };
  return head.map(function(h){ return Object.prototype.hasOwnProperty.call(v,h) ? v[h] : ''; });
}
function urutRegister(a, b){ return (a.kat === b.kat ? 0 : (a.kat === 'catin' ? -1 : 1)) || (a.awal && b.awal ? a.awal - b.awal : 0); }

// Impor register (dipanggil fungsi sekali-jalan; data tidak disimpan di kode permanen).
// D: [Kode, Kategori, KunjunganPertama, KunjunganTerakhir, Jumlah, Umur, JK, JenisPasien, Nama, TglLahir, HP, Alamat, RT, RW, RM]
// Kode boleh CATIN-xxxx / BUMIL-xxxx; kode lain diganti otomatis sesuai kategori.
function imporRegisterData(D, sumber){
  const shS = sheet('Skrining'); const headS = pastikanKolom(shS, TABS.Skrining);
  const shI = sheetId('Identitas'); const headI = pastikanKolom(shI, TABS_ID.Identitas);
  const ada = {}; rows(ss(),'Skrining').forEach(function(r){ ada[String(r.Kode).toUpperCase()] = 1; });
  const tg = function(s){ if (!s) return ''; const p = String(s).split('-'); return new Date(+p[0], +p[1]-1, +p[2]); };
  const L = [], skr = new Date();
  D.forEach(function(d){
    const kat = d[1] === 'bumil' ? 'bumil' : 'catin';
    let kode = String(d[0]); if (kode.indexOf(AWALAN_REG[kat]) !== 0) kode = AWALAN_REG[kat] + kode.replace(/^\D+/, '').replace(/\D/g,'').slice(-4);
    if (ada[kode.toUpperCase()]) return;
    const cat = (d[5] !== '' && (d[5] < 10 || d[5] > 60)) ? 'umur tidak wajar, cek tanggal lahir di rekap' : '';
    L.push({ kode:kode, kat:kat, awal:tg(d[2]), akhir:tg(d[3]), jml:d[4], umur:d[5], jk:d[6], jenis:d[7], cat:cat,
      id:{ Waktu:skr, Kode:teks(kode), Sumber:SUMBER_REG[kat], Nama:teks(d[8]), HP:teks(d[10]), Alamat:teks(d[11]), RT:teks(d[12]), RW:teks(d[13]), TanggalLahir:tg(d[9]), RM:teks(d[14]) } });
  });
  L.sort(urutRegister);
  if (L.length){
    shS.getRange(shS.getLastRow()+1, 1, L.length, headS.length).setValues(L.map(function(o){ return barisRegister(headS, o); }));
    shI.getRange(shI.getLastRow()+1, 1, L.length, headI.length).setValues(L.map(function(o){ return headI.map(function(h){ return Object.prototype.hasOwnProperty.call(o.id,h) ? o.id[h] : ''; }); }));
  }
  catatAkses('admin', 'impor register', L.length + ' orang dari ' + sumber);
  try { isiWilayahRegister(); } catch (e) {}
  return L.length;
}

// Sekali jalan: pindahkan isi tab 'Register' (versi awal, kode REG-B/REG-C) ke tab Skrining dengan kode BUMIL-/CATIN-,
// ganti kode & sumber di file Identitas, lalu hapus tab 'Register'. Tidak berisi data warga.
function pindahRegisterKeSkrining(){
  const s = ss(); const shR = s.getSheetByName('Register'); if (!shR) return 'tab Register tidak ada (sudah dipindah)';
  const R = rows(s, 'Register');
  const shS = sheet('Skrining'); const headS = pastikanKolom(shS, TABS.Skrining);
  const kodeSkr = {}; rows(s,'Skrining').forEach(function(r){ kodeSkr[String(r.Kode).toUpperCase()] = 1; });
  const shI = sheetId('Identitas'); pastikanKolom(shI, TABS_ID.Identitas);
  const vI = shI.getDataRange().getValues(); const hI = vI[0].map(String);
  const cK = hI.indexOf('Kode'), cSb = hI.indexOf('Sumber'), cTL = hI.indexOf('TanggalLahir');
  const posI = {}; for (let i = 1; i < vI.length; i++) posI[String(vI[i][cK]).toUpperCase()] = i;
  const baru = function(k){ const m = String(k).match(/^REG-([BC])-(\d+)$/i); return m ? (m[1].toUpperCase() === 'B' ? 'BUMIL-' : 'CATIN-') + m[2] : String(k); };
  // Cari baris identitas tiap register; bila kodenya terubah (bukan kode REG-), pakai posisi tetangga (impor ditulis berurutan).
  const pos = R.map(function(r){ const p = posI[String(r.Kode).toUpperCase()]; return p === undefined ? -1 : p; });
  const diperbaiki = [];
  for (let i = 0; i < R.length; i++){
    if (pos[i] >= 0) continue;
    const kand = (i > 0 && pos[i-1] >= 0) ? pos[i-1] + 1 : ((i+1 < R.length && pos[i+1] >= 0) ? pos[i+1] - 1 : -1);
    if (kand > 0 && kand < vI.length && !/^REG-/i.test(String(vI[kand][cK])) && vI[kand][cTL] !== '' && !kodeSkr[String(vI[kand][cK]).toUpperCase()]){
      diperbaiki.push('baris ' + (kand+1) + ': "' + vI[kand][cK] + '" -> ' + baru(R[i].Kode)); pos[i] = kand;
    }
  }
  const L = R.map(function(r, i){
    const kat = r.Kategori === 'bumil' ? 'bumil' : 'catin'; const kode = baru(r.Kode);
    if (pos[i] >= 0){ vI[pos[i]][cK] = "'" + kode; vI[pos[i]][cSb] = SUMBER_REG[kat]; }
    const isTgl = function(v){ return v && typeof v.getTime === 'function' && !isNaN(v.getTime()); };
    const awal = isTgl(r.KunjunganPertama) ? r.KunjunganPertama : '';
    return { kode:kode, kat:kat, awal:awal, akhir:isTgl(r.KunjunganTerakhir) ? r.KunjunganTerakhir : '', jml:r.JumlahKunjungan, umur:r.Umur,
      jk:r.JenisKelamin, jenis:r.JenisPasien, cat:r.CatatanData, ks:r.KodeSkrining, status:String(r.StatusSkrining) === 'sudah' ? 'sudah skrining' : 'belum skrining' };
  }).filter(function(o){ return !kodeSkr[o.kode.toUpperCase()]; });
  L.sort(urutRegister);
  if (L.length) shS.getRange(shS.getLastRow()+1, 1, L.length, headS.length).setValues(L.map(function(o){ return barisRegister(headS, o); }));
  // Tulis ulang kolom Kode & Sumber identitas saja.
  shI.getRange(2, cK+1, vI.length-1, 1).setValues(vI.slice(1).map(function(r){ return [r[cK]]; }));
  shI.getRange(2, cSb+1, vI.length-1, 1).setValues(vI.slice(1).map(function(r){ return [r[cSb]]; }));
  const tanpaId = pos.filter(function(p){ return p < 0; }).length;
  if (L.length === R.length && tanpaId === 0) s.deleteSheet(shR);
  const ket = L.length + ' baris dipindah ke Skrining; identitas tanpa pasangan: ' + tanpaId + (diperbaiki.length ? '; kode identitas diperbaiki: ' + diperbaiki.join('; ') : '');
  catatAkses('admin', 'pindah register ke Skrining', ket);
  return ket;
}

// Sekali jalan dari editor: memindahkan nama/HP baris lama ke CANTIKA IDENTITAS lalu mengosongkannya di CANTIKA DATABASE.
function pindahkanIdentitasLama(){
  const s = ss(); const sudah = bacaIdentitas(); let pindah = 0;
  [['Skrining',['Nama','HP']],['Konsultasi',['Nama','HP']],['Lapor',['HP']]].forEach(function(t){
    const sh = sheet(t[0]); const head = pastikanKolom(sh, TABS[t[0]]); const n = sh.getLastRow(); if (n < 2) return;
    const v = sh.getRange(2,1,n-1,head.length).getValues();
    v.forEach(function(r,i){
      const o = {}; head.forEach(function(h,j){ o[h]=r[j]; });
      const ada = t[1].some(function(k){ return String(o[k]||'') !== ''; });
      if (!ada) return;
      const kode = String(o.Kode||'').toUpperCase();
      if (!sudah[kode]) simpanIdentitas({ Waktu:o.Waktu, Kode:teks(o.Kode), Sumber:t[0], Nama:teks(o.Nama), HP:teks(hpBersih(o.HP)), Kalurahan:teks(o.Kalurahan), Padukuhan:teks(o.Padukuhan) });
      t[1].forEach(function(k){ const c = head.indexOf(k); if (c>=0) sh.getRange(i+2, c+1).setValue(''); });
      const ci = head.indexOf('Identitas'); if (ci>=0) sh.getRange(i+2, ci+1).setValue('terpisah');
      pindah++;
    });
  });
  catatAkses('admin','pindahkan identitas lama', pindah + ' baris');
  Logger.log('Dipindahkan: ' + pindah + ' baris. File identitas: ' + identitasSS().getUrl());
}

/* ================= Peringatan triase merah ================= */

function emailPeringatan(){
  const p = String(props().getProperty('EMAIL_PERINGATAN') || '').split(',').map(function(x){ return x.trim(); }).filter(emailValid);
  if (p.length) return p;
  const P = bacaPetugas(); const r = cariAkun(P, 'kesling');
  return (r && emailValid(r.Email)) ? [String(r.Email).trim()] : [];
}

function alamatLengkap(d){ return [d.alamat, d.rt ? 'RT ' + d.rt : '', 'Padukuhan ' + (d.pad||'-'), 'Kalurahan ' + (d.desa||'-'), 'Imogiri, Bantul'].filter(function(x){ return x; }).join(', '); }
function escH(t){ return String(t==null?'':t).replace(/[&<>"]/g, function(c){ return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]; }); }

function kirimPeringatanMerah(d){
  const tujuan = emailPeringatan();
  if (!tujuan.length) return 'gagal: alamat email peringatan belum diatur';
  const tipe = d.tipe === 'bumil' ? 'Ibu hamil' + (d.uk ? ' (' + d.uk + ' minggu)' : '') : 'Calon pengantin';
  const risiko = (d.riskList || []).length ? d.riskList.join('; ') : 'Tidak ada faktor risiko rumah (merah karena skor pengetahuan)';
  const baris = [
    ['Kode', d.kode], ['Nama', d.nama], ['Kategori', tipe], ['Umur', d.umur ? d.umur + ' tahun' : '-'],
    ['No. HP', hpBersih(d.hp)], ['Alamat', alamatLengkap(d)],
    ['Skor pre / post', (d.pre||0) + ' / ' + (d.post||0)], ['Faktor risiko rumah', risiko],
    ['Waktu', Utilities.formatDate(new Date(), 'Asia/Jakarta', 'dd/MM/yyyy HH:mm') + ' WIB']
  ];
  const url = 'https://docs.google.com/spreadsheets/d/' + SHEET_ID + '/edit';
  MailApp.sendEmail({
    to: tujuan.join(','), name: 'CANTIKA Puskesmas Imogiri I',
    subject: '[CANTIKA] Triase MERAH: ' + (d.nama||'-') + ' (' + (d.pad||'-') + ', ' + (d.desa||'-') + ')',
    body: 'Ada hasil skrining dengan triase MERAH yang perlu diprioritaskan (kunjungan rumah/IKL dan konseling).\n\n'
      + baris.map(function(b){ return b[0] + ': ' + b[1]; }).join('\n') + '\n\nBuka data: ' + url
      + '\n\nEmail ini berisi data pribadi warga. Jangan diteruskan ke pihak lain.',
    htmlBody: '<div style="font-family:Arial,sans-serif;font-size:14px;color:#1a271e">'
      + '<p style="background:#fbe6e5;color:#7c2b2b;padding:10px 12px;border-radius:8px;margin:0 0 12px"><b>Triase MERAH</b>: perlu diprioritaskan untuk kunjungan rumah (IKL) dan konseling.</p>'
      + '<table style="border-collapse:collapse;font-size:14px">' + baris.map(function(b){ return '<tr><td style="padding:4px 14px 4px 0;color:#566b60;vertical-align:top">' + escH(b[0]) + '</td><td style="padding:4px 0"><b>' + escH(b[1]) + '</b></td></tr>'; }).join('') + '</table>'
      + '<p style="margin:14px 0"><a href="' + url + '">Buka CANTIKA DATABASE</a></p>'
      + '<p style="color:#8ba093;font-size:12px">Email ini berisi data pribadi warga. Jangan diteruskan ke pihak lain.</p></div>'
  });
  return 'terkirim ' + stempel() + ' ke ' + tujuan.join(', ');
}

// Uji dari editor: mengirim email contoh (data fiktif, tidak menulis ke spreadsheet).
function ujiNotifMerah(){
  const hasil = kirimPeringatanMerah({ kode:'UJI-0000', nama:'UJI SISTEM (bukan data warga)', tipe:'catin', umur:'25', hp:'081200000000', desa:'Imogiri', pad:'Contoh', pre:30, post:40, riskList:['Contoh faktor risiko'] });
  Logger.log(hasil);
}

/* ================= Akun petugas ================= */

function bacaPetugas(){
  const sh = sheet('Petugas');
  const head = pastikanKolom(sh, TABS.Petugas);
  const n = sh.getLastRow();
  const v = n < 2 ? [] : sh.getRange(2,1,n-1,head.length).getValues();
  const rows = v.map(function(r,i){ const o={_row:i+2}; head.forEach(function(h,j){ o[h]=r[j]; }); return o; });
  return { sh:sh, head:head, rows:rows };
}
function tulisSel(P, row, kolom, nilai){ const c = P.head.indexOf(kolom); if (c>=0) P.sh.getRange(row, c+1).setValue(nilai); }
function cariAkun(P, user){
  user = String(user||'').trim().toLowerCase();
  return P.rows.filter(function(r){ return String(r.Username).trim().toLowerCase() === user && user; })[0] || null;
}
function aktif(r){ return r && String(r.Aktif||'YA').toUpperCase() !== 'TIDAK'; }
function stempel(){ return Utilities.formatDate(new Date(), 'Asia/Jakarta', 'dd/MM/yyyy HH:mm'); }

// Sandi baru yang diisi admin di kolom SandiBaru -> diperiksa kekuatannya, di-hash, lalu dikosongkan.
function prosesSandiBaru(P){
  P.rows.forEach(function(r){
    const baru = String(r.SandiBaru||'');
    if (!baru) return;
    const k = kuatSandi(baru, r.Username);
    tulisSel(P, r._row, 'SandiBaru', '');
    if (!k.ok){ tulisSel(P, r._row, 'StatusSandi', 'DITOLAK ' + stempel() + ': ' + k.msg); r.SandiBaru=''; return; }
    const salt = Utilities.getUuid();
    tulisSel(P, r._row, 'Salt', salt); tulisSel(P, r._row, 'Hash', hashSandi(baru, salt));
    if (!r.Aktif) tulisSel(P, r._row, 'Aktif', 'YA');
    tulisSel(P, r._row, 'StatusSandi', 'Diatur admin ' + stempel());
    r.Salt = salt; r.Hash = hashSandi(baru, salt); r.SandiBaru = '';
    naikkanVersiUser(r.Username);
  });
}

function kuatSandi(pw, user){
  pw = String(pw||''); const u = String(user||'').trim().toLowerCase();
  if (pw.length < 8) return { ok:false, msg:'minimal 8 karakter' };
  if (!/[A-Za-z]/.test(pw) || !/\d/.test(pw)) return { ok:false, msg:'harus berisi huruf dan angka' };
  if (u && u.length >= 3 && pw.toLowerCase().indexOf(u) >= 0) return { ok:false, msg:'tidak boleh mengandung username' };
  if (/(.)\1{3,}/.test(pw)) return { ok:false, msg:'ada karakter yang berulang 4 kali atau lebih' };
  if (deret(pw.toLowerCase()) >= 4) return { ok:false, msg:'ada deret berurutan seperti 1234 atau abcd' };
  const umum = ['password','sandi','katasandi','cantika','puskesmas','imogiri','qwerty','bantul','admin'];
  if (umum.some(function(w){ return pw.toLowerCase().indexOf(w) >= 0; }) && pw.length < 12) return { ok:false, msg:'terlalu mudah ditebak (kata umum)' };
  return { ok:true };
}
function deret(s){ let best=1, up=1, dn=1; for (let i=1;i<s.length;i++){ const a=s.charCodeAt(i-1), b=s.charCodeAt(i); up=(b===a+1)?up+1:1; dn=(b===a-1)?dn+1:1; best=Math.max(best,up,dn); } return best; }

function hashSandi(pw, salt){
  let h = salt + '|' + pw;
  for (let i = 0; i < PUTARAN_HASH; i++){
    h = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h + salt, Utilities.Charset.UTF_8));
  }
  return h;
}
function samaPersis(a, b){ a=String(a); b=String(b); if (a.length!==b.length) return false; let x=0; for (let i=0;i<a.length;i++) x|=a.charCodeAt(i)^b.charCodeAt(i); return x===0; }
function kunci(user){ return Utilities.base64EncodeWebSafe(String(user||'').trim().toLowerCase()).slice(0,180); }
function kodeAcak(){
  const b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Utilities.getUuid());
  let n = 0; for (let i=0;i<4;i++) n = n*256 + ((b[i]+256)%256);
  return ('000000' + (n % 1000000)).slice(-6);
}
function idAcak(){ return Utilities.getUuid().replace(/-/g,'') + Utilities.getUuid().replace(/-/g,''); }
function samarkanEmail(e){ e=String(e||''); const p=e.split('@'); if (p.length!==2) return ''; return p[0].slice(0,2) + '***@' + p[1]; }
function emailValid(e){ return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(e||'').trim()); }

/* ---- versi sesi: global (cabut semua) & per pengguna (ganti sandi) ---- */
function versiGlobal(){ let v = props().getProperty('SESI_VERSI'); if (!v){ v = Utilities.getUuid(); props().setProperty('SESI_VERSI', v); } return v; }
function cabutSemuaSesi(){ props().setProperty('SESI_VERSI', Utilities.getUuid()); }
function versiUser(u){ return props().getProperty('uv_' + kunci(u)) || '0'; }
function naikkanVersiUser(u){ props().setProperty('uv_' + kunci(u), Utilities.getUuid()); }

function buatSesi(user){
  const token = idAcak();
  cache().put('sesi_' + token, JSON.stringify({ u:String(user), v:versiGlobal(), uv:versiUser(user), iat:Date.now() }), SESI_IDLE);
  return token;
}
function cekSesi(token){
  if (!token || String(token).length < 40) return null;
  const raw = cache().get('sesi_' + token); if (!raw) return null;
  let s; try{ s = JSON.parse(raw); }catch(e){ return null; }
  if (s.v !== versiGlobal() || s.uv !== versiUser(s.u)) return null;
  if (Date.now() - s.iat > SESI_MAKS*1000){ cache().remove('sesi_' + token); return null; }
  const P = bacaPetugas(); const r = cariAkun(P, s.u);
  if (!aktif(r)) return null;
  cache().put('sesi_' + token, raw, SESI_IDLE); // perpanjang selama aktif
  return { user:s.u, row:r };
}

/* ---- reCAPTCHA ---- */
function cekCaptcha(resp){
  const secret = props().getProperty('RECAPTCHA_SECRET');
  if (!secret) return { ok:false, msg:'Verifikasi "Saya bukan robot" belum dikonfigurasi oleh admin.' };
  if (!resp) return { ok:false, msg:'Centang "Saya bukan robot" dulu.' };
  const r = UrlFetchApp.fetch('https://www.google.com/recaptcha/api/siteverify', { method:'post', payload:{ secret:secret, response:String(resp) }, muteHttpExceptions:true });
  let j = {}; try{ j = JSON.parse(r.getContentText()); }catch(e){}
  if (!j.success) return { ok:false, msg:'Verifikasi "Saya bukan robot" gagal atau kedaluwarsa. Centang ulang.' };
  if (j.hostname && HOST_DIIZINKAN.indexOf(j.hostname) < 0) return { ok:false, msg:'Asal permintaan tidak dikenal.' };
  return { ok:true };
}

/* ---- email ---- */
function kirimKode(email, kode, jenis){
  const judul = jenis === 'reset' ? 'Kode reset kata sandi CANTIKA' : 'Kode masuk CANTIKA';
  const ket = jenis === 'reset' ? 'untuk mengganti kata sandi akun petugas CANTIKA' : 'untuk masuk ke dasbor petugas CANTIKA';
  const menit = Math.round((jenis === 'reset' ? RESET_DETIK : OTP_DETIK)/60);
  MailApp.sendEmail({
    to: email, name: 'CANTIKA Puskesmas Imogiri I', subject: judul + ': ' + kode,
    body: 'Kode ' + ket + ': ' + kode + '\nBerlaku ' + menit + ' menit. Jangan berikan kode ini kepada siapa pun, termasuk yang mengaku petugas.\nJika Anda tidak sedang masuk ke CANTIKA, abaikan email ini dan segera hubungi admin.',
    htmlBody: '<div style="font-family:Arial,sans-serif;font-size:14px;color:#1a271e"><p>Kode ' + ket + ':</p><p style="font-size:28px;letter-spacing:6px;font-weight:bold;margin:8px 0">' + kode + '</p><p>Berlaku <b>' + menit + ' menit</b>. Jangan berikan kode ini kepada siapa pun, termasuk yang mengaku petugas.</p><p style="color:#566b60">Jika Anda tidak sedang masuk ke CANTIKA, abaikan email ini dan segera hubungi admin.</p></div>'
  });
}

/* ---- alur masuk ---- */
function login(d){
  const cap = cekCaptcha(d.captcha); if (!cap.ok) return { ok:false, msg:cap.msg, ulangCaptcha:true };
  const user = String(d.user||'').trim().toLowerCase();
  const kg = 'gagal_' + kunci(user);
  const gagal = Number(cache().get(kg) || 0);
  if (gagal >= MAKS_GAGAL) return { ok:false, msg:'Terlalu banyak percobaan. Coba lagi 15 menit lagi.', ulangCaptcha:true };

  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  let r, P;
  try{ P = bacaPetugas(); prosesSandiBaru(P); r = cariAkun(P, user); } finally { lock.releaseLock(); }

  const cocok = r && aktif(r) && r.Hash && r.Salt && samaPersis(hashSandi(String(d.pw||''), String(r.Salt)), String(r.Hash));
  if (!cocok){
    cache().put(kg, String(gagal + 1), KUNCI_DETIK);
    catatAkses(user, 'gagal login', 'percobaan ke-' + (gagal + 1));
    return { ok:false, msg:'NIP/username atau kata sandi salah.', ulangCaptcha:true };
  }
  cache().remove(kg);
  if (!emailValid(r.Email)) return { ok:false, msg:'Akun ini belum memiliki email terdaftar. Minta admin mengisi kolom Email di tab Petugas.', ulangCaptcha:true };

  const kode = kodeAcak(), ch = idAcak();
  const wajibGanti = !kuatSandi(String(d.pw||''), r.Username).ok;
  cache().put('otp_' + ch, JSON.stringify({ u:r.Username, h:hashSandi(kode, ch), n:0, wg:wajibGanti }), OTP_DETIK);
  kirimKode(String(r.Email).trim(), kode, 'masuk');
  return { ok:true, langkah:'otp', ch:ch, email:samarkanEmail(r.Email), detik:OTP_DETIK };
}

function cocokkanKode(prefix, ch, kode){
  const raw = cache().get(prefix + ch); if (!raw) return { ok:false, msg:'Kode sudah kedaluwarsa. Ulangi dari awal.', habis:true };
  const o = JSON.parse(raw);
  if (o.n >= OTP_MAKS){ cache().remove(prefix + ch); return { ok:false, msg:'Terlalu banyak salah kode. Ulangi dari awal.', habis:true }; }
  if (!/^\d{6}$/.test(String(kode||'')) || !samaPersis(hashSandi(String(kode), ch), o.h)){
    o.n++; cache().put(prefix + ch, JSON.stringify(o), prefix === 'otp_' ? OTP_DETIK : RESET_DETIK);
    return { ok:false, msg:'Kode salah. Sisa percobaan: ' + (OTP_MAKS - o.n) + '.', habis:o.n >= OTP_MAKS };
  }
  cache().remove(prefix + ch);
  return { ok:true, o:o };
}

function verifikasiOtp(d){
  const c = cocokkanKode('otp_', String(d.ch||''), d.kode); if (!c.ok) return c;
  const P = bacaPetugas(); const r = cariAkun(P, c.o.u);
  if (!aktif(r)) return { ok:false, msg:'Akun tidak aktif.', habis:true };
  if (c.o.wg){
    const tiket = idAcak();
    cache().put('ganti_' + tiket, JSON.stringify({ u:r.Username }), RESET_DETIK);
    return { ok:true, langkah:'ganti', tiket:tiket, msg:'Kata sandi Anda terlalu lemah dan wajib diganti sekarang.' };
  }
  const terakhir = r.TerakhirLogin ? Utilities.formatDate(new Date(r.TerakhirLogin), 'Asia/Jakarta', 'dd/MM/yyyy HH:mm') : '';
  tulisSel(P, r._row, 'TerakhirLogin', new Date());
  catatAkses(r.Username, 'login berhasil', '');
  return { ok:true, token:buatSesi(r.Username), idle:SESI_IDLE, user:r.Username, terakhir:terakhir };
}

function setelSandi(P, r, pw){
  const k = kuatSandi(pw, r.Username); if (!k.ok) return { ok:false, msg:'Kata sandi ' + k.msg + '.' };
  const salt = Utilities.getUuid();
  tulisSel(P, r._row, 'Salt', salt); tulisSel(P, r._row, 'Hash', hashSandi(pw, salt)); tulisSel(P, r._row, 'SandiBaru', '');
  tulisSel(P, r._row, 'StatusSandi', 'Diganti pengguna ' + stempel());
  naikkanVersiUser(r.Username);
  return { ok:true };
}

function gantiSandi(d){
  const raw = cache().get('ganti_' + String(d.tiket||'')); if (!raw) return { ok:false, msg:'Waktu habis. Silakan masuk ulang.', habis:true };
  if (String(d.pw1||'') !== String(d.pw2||'')) return { ok:false, msg:'Kedua kata sandi tidak sama.' };
  const o = JSON.parse(raw); const P = bacaPetugas(); const r = cariAkun(P, o.u);
  if (!aktif(r)) return { ok:false, msg:'Akun tidak aktif.', habis:true };
  const s = setelSandi(P, r, String(d.pw1||'')); if (!s.ok) return s;
  cache().remove('ganti_' + d.tiket);
  catatAkses(r.Username, 'ganti sandi wajib', '');
  tulisSel(P, r._row, 'TerakhirLogin', new Date());
  return { ok:true, token:buatSesi(r.Username), idle:SESI_IDLE, user:r.Username };
}

function lupaSandi(d){
  const cap = cekCaptcha(d.captcha); if (!cap.ok) return { ok:false, msg:cap.msg, ulangCaptcha:true };
  const user = String(d.user||'').trim().toLowerCase();
  const kl = 'lupa_' + kunci(user); const n = Number(cache().get(kl) || 0);
  const ch = idAcak();
  const umum = { ok:true, ch:ch, msg:'Jika username terdaftar dan memiliki email, kode reset sudah dikirim ke email tersebut.' };
  if (n >= 3) return umum;
  cache().put(kl, String(n + 1), KUNCI_DETIK);
  const P = bacaPetugas(); const r = cariAkun(P, user);
  if (!aktif(r) || !emailValid(r.Email)) return umum; // jawaban sama agar username tidak bisa ditebak
  const kode = kodeAcak();
  cache().put('reset_' + ch, JSON.stringify({ u:r.Username, h:hashSandi(kode, ch), n:0 }), RESET_DETIK);
  kirimKode(String(r.Email).trim(), kode, 'reset');
  return umum;
}

function resetSandi(d){
  if (String(d.pw1||'') !== String(d.pw2||'')) return { ok:false, msg:'Kedua kata sandi tidak sama.' };
  const raw = cache().get('reset_' + String(d.ch||''));
  if (raw){ const k = kuatSandi(String(d.pw1||''), JSON.parse(raw).u); if (!k.ok) return { ok:false, msg:'Kata sandi ' + k.msg + '.' }; }
  const c = cocokkanKode('reset_', String(d.ch||''), d.kode); if (!c.ok) return c;
  const P = bacaPetugas(); const r = cariAkun(P, c.o.u);
  if (!aktif(r)) return { ok:false, msg:'Akun tidak aktif.', habis:true };
  const s = setelSandi(P, r, String(d.pw1||''));
  if (!s.ok) return { ok:false, msg:s.msg + ' Minta kode baru lalu ulangi.', habis:true };
  catatAkses(r.Username, 'reset sandi lewat email', '');
  return { ok:true, msg:'Kata sandi berhasil diganti. Silakan masuk dengan kata sandi baru.' };
}

function logout(d){ if (d.token) cache().remove('sesi_' + d.token); return { ok:true }; }

/* ================= Data ================= */

function dataPetugas(){
  try { isiWilayahRegister(); } catch (e) {} // terapkan isian PetaAlamat terbaru sebelum data dibaca
  const s = ss(); const idm = bacaIdentitas();
  const ambil = function(r){ const k = String(r.Kode||'').toUpperCase(); return idm[k] || {}; };
  const semua = rows(s,'Skrining').filter(function(r){ return !dariRegister(r); });
  // Peserta yang berhenti sebelum selesai: tetap terlihat petugas supaya bisa dihubungi.
  const berhenti = semua.filter(belumSelesai).map(function(r){
    const i = ambil(r);
    return { kode:r.Kode, nm:i.Nama || '(tanpa nama)', hp:String(i.HP || ''),
      tipe:(r.Tipe==='bumil'?'Ibu hamil':'Calon pengantin') + (r.UsiaKehamilan? ' · '+r.UsiaKehamilan+' mgg':''),
      desa:r.Kalurahan, pad:r.Padukuhan, tahap:String(r.Tahap||'identitas'), pre:r.SkorPre === '' ? '' : Number(r.SkorPre),
      waktu:r.WaktuMulai ? Utilities.formatDate(new Date(r.WaktuMulai), 'Asia/Jakarta', 'dd/MM/yyyy HH:mm') : '' };
  }).reverse();
  const triase = semua.filter(function(r){ return !belumSelesai(r); }).map(function(r){
    const i = ambil(r);
    return {
      kode: r.Kode,
      nm: i.Nama || r.Nama || '(tanpa nama)',
      hp: String(i.HP || r.HP || ''),
      alamat: [i.Alamat, i.RT ? 'RT ' + i.RT : '', i.Padukuhan || r.Padukuhan ? 'Pdk. ' + (i.Padukuhan || r.Padukuhan) : ''].filter(function(x){ return x; }).join(', '),
      tipe: (r.Tipe==='bumil'?'Ibu hamil':'Calon pengantin') + (r.UsiaKehamilan? ' · '+r.UsiaKehamilan+' mgg':''),
      desa: r.Kalurahan,
      pre: Number(r.SkorPre)||0,
      post: Number(r.SkorPost)||0,
      tri: r.Triase,
      note: r.CatatanRisiko || 'Tidak ada faktor risiko rumah.'
    };
  });
  const konsultasi = rows(s,'Konsultasi').map(function(r){
    const i = ambil(r);
    return { nama:i.Nama || r.Nama || '(tanpa nama)', hp:String(i.HP || r.HP || ''), kategori:r.Kategori, desa:r.Kalurahan, mode:r.Mode, hari:r.Hari, antrean:r.Antrean, masalah:r.Masalah };
  });
  return { triase:triase, berhenti:berhenti, konsultasi:konsultasi, register:dataRegister(s, idm) };
}

/* Register catin/bumil dari rekap poli + pencocokan ke skrining CANTIKA.
   Cocok bila kategori sama DAN (nomor HP sama, atau nama sama). Cocok nama saja ditandai 'nama' supaya petugas mengecek. */
function normNama(v){ return String(v||'').toLowerCase().replace(/\(.*?\)/g,' ').replace(/[^a-z ]/g,' ').replace(/\s+/g,' ').trim(); }
function tglIso(v){
  if (!v) return '';
  const d = (v && typeof v.getTime === 'function') ? v : new Date(v);
  return isNaN(d.getTime()) ? String(v) : Utilities.formatDate(d, 'Asia/Jakarta', 'yyyy-MM-dd');
}
function dataRegister(s, idm){
  const sh = s.getSheetByName('Skrining'); if (!sh) return [];
  const S = rows(s,'Skrining'); if (!S.length) return [];
  const byHp = {}, byNm = {};
  S.forEach(function(r){
    if (dariRegister(r) || belumSelesai(r)) return;
    const i = idm[String(r.Kode||'').toUpperCase()] || {};
    const kat = r.Tipe === 'bumil' ? 'bumil' : 'catin';
    const o = { kode:String(r.Kode||''), tri:String(r.Triase||'') };
    const hp = hpBersih(i.HP || r.HP); if (hp.length >= 9) byHp[kat + '|' + hp] = o;
    const nm = normNama(i.Nama || r.Nama); if (nm) byNm[kat + '|' + nm] = o;
  });
  const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const cS = head.indexOf('Status'), cK = head.indexOf('KodeSkrining');
  const out = [];
  S.forEach(function(r, idx){
    if (!dariRegister(r)) return;
    const i = idm[String(r.Kode||'').toUpperCase()] || {};
    const kat = r.Tipe === 'bumil' ? 'bumil' : 'catin';
    const hp = hpBersih(i.HP);
    let m = null, cara = '';
    if (hp.length >= 9 && byHp[kat + '|' + hp]){ m = byHp[kat + '|' + hp]; cara = 'hp'; }
    else { const nm = normNama(i.Nama); if (nm && byNm[kat + '|' + nm]){ m = byNm[kat + '|' + nm]; cara = 'nama'; } }
    const status = m ? 'sudah skrining' : 'belum skrining';
    // Simpan status ke sheet hanya bila berubah, supaya rekap di spreadsheet ikut benar.
    if (cS >= 0 && String(r.Status||'') !== status){
      sh.getRange(idx + 2, cS + 1).setValue(status);
      if (cK >= 0) sh.getRange(idx + 2, cK + 1).setValue(m ? teks(m.kode) : '');
    }
    out.push({
      kode:r.Kode, kat:kat, nm:i.Nama || '(tanpa nama)', hp:String(i.HP||''),
      alamat:[i.Alamat, i.RT ? 'RT ' + i.RT : '', i.RW ? 'RW ' + i.RW : ''].filter(function(x){ return x; }).join(', '),
      kal:String(r.Kalurahan||''), pad:String(r.Padukuhan||''),
      umur:r.Umur, jk:r.JenisKelamin || '', jml:Number(r.JumlahKunjungan)||1,
      awal:tglIso(r.KunjunganPertama), akhir:tglIso(r.KunjunganTerakhir),
      st:m ? 'sudah' : 'belum', ks:m ? m.kode : '', tri:m ? m.tri : '', cara:cara,
      cat:String(r.CatatanData||'').split(' | ').filter(function(x){ return x.indexOf('data rekap poli') !== 0; }).join(' | ')
    });
  });
  return out;
}

function doPost(e){
  try{
    const d = JSON.parse(e.postData.contents);
    switch (d.action){
      case 'login':   return json(login(d));
      case 'otp':     return json(verifikasiOtp(d));
      case 'ganti':   return json(gantiSandi(d));
      case 'lupa':    return json(lupaSandi(d));
      case 'reset':   return json(resetSandi(d));
      case 'logout':  return json(logout(d));
      case 'petugas': {
        const s = cekSesi(d.token); if (!s) return json({ error:'auth' });
        const out = dataPetugas(); out.me = { user:s.user };
        catatAkses(s.user, 'buka dasbor', out.triase.length + ' skrining, ' + out.konsultasi.length + ' konsultasi, ' + out.register.length + ' register');
        return json(out);
      }
      // Tahap 1: identitas + kondisi rumah tersimpan begitu peserta menekan "Mulai Pre-test".
      case 'skrining_mulai': {
        const sh0 = sheet('Skrining'); const h0 = pastikanKolom(sh0, TABS.Skrining);
        const ada0 = barisKode(sh0, h0, d.kode);
        // Peserta kembali ke halaman identitas lalu mengubah data: baris identitas baru ditambahkan (bacaIdentitas memakai baris terakhir per Kode).
        simpanIdentitas({ Waktu:new Date(), Kode:teks(d.kode), Sumber:'Skrining', Nama:teks(d.nama), HP:teks(hpBersih(d.hp)), Kalurahan:teks(d.desa), Padukuhan:teks(d.pad), RT:teks(d.rt), Alamat:teks(d.alamat) });
        const o0 = {
          Waktu:new Date(), Kode:teks(d.kode), Tipe:teks(d.tipe), UsiaKehamilan:angka(d.uk), Umur:angka(d.umur), JenisKelamin:teks(d.jk), Identitas:'terpisah',
          Kalurahan:teks(d.desa), Padukuhan:teks(d.pad), JmlRisiko:angka(d.riskCount), CatatanRisiko:teks((d.riskList||[]).join('; ')),
          Status:STATUS_PROSES, Tahap:'identitas', Versi:teks(d.versi), VersiPersetujuan:teks(d.ic), SetujuRiset:teks(d.setujuRiset), WaktuSetuju:teks(d.waktuSetuju),
          KondisiRumah:teks(d.kondisiRumah), KodeRumah:teks(d.kodeRumah), Pos:teks(d.pos), Grup:teks(d.grup), CatatanData:teks(d.catatanData)
        };
        if (!ada0) o0.WaktuMulai = new Date();
        perbaruiAtauTambah('Skrining', d.kode, o0);
        break;
      }
      // Tahap 2: nilai pre-test (baris yang sama diperbarui).
      case 'skrining_pre': {
        const sh1 = sheet('Skrining'); const h1 = pastikanKolom(sh1, TABS.Skrining);
        if (!barisKode(sh1, h1, d.kode)) break; // baris awal belum ada: data lengkap tetap masuk saat selesai
        perbaruiAtauTambah('Skrining', d.kode, { SkorPre:angka(d.pre), JawabanPre:teks(d.jawabanPre), BenarPre:teks(d.benarPre), DurasiPreDetik:angka(d.durasiPre), Tahap:'pretest' });
        break;
      }
      // Tahap 3: selesai. Bila baris awal sudah ada, diperbarui; bila belum (mis. sinyal putus di awal), ditambah seperti versi lama.
      case 'skrining': {
        const sh2 = sheet('Skrining'); const h2 = pastikanKolom(sh2, TABS.Skrining);
        if (!barisKode(sh2, h2, d.kode))
          simpanIdentitas({ Waktu:new Date(), Kode:teks(d.kode), Sumber:'Skrining', Nama:teks(d.nama), HP:teks(hpBersih(d.hp)), Kalurahan:teks(d.desa), Padukuhan:teks(d.pad), RT:teks(d.rt), Alamat:teks(d.alamat) });
        const ins = perbaruiAtauTambah('Skrining', d.kode, {
          Waktu:new Date(), Kode:teks(d.kode), Tipe:teks(d.tipe), UsiaKehamilan:angka(d.uk), Umur:angka(d.umur), JenisKelamin:teks(d.jk), Identitas:'terpisah',
          Kalurahan:teks(d.desa), Padukuhan:teks(d.pad), SkorPre:angka(d.pre), SkorPost:angka(d.post), Triase:teks(d.triase), JmlRisiko:angka(d.riskCount),
          CatatanRisiko:teks((d.riskList||[]).join('; ')), Status:'baru', Tahap:'selesai',
          Versi:teks(d.versi), VersiPersetujuan:teks(d.ic), SetujuRiset:teks(d.setujuRiset), WaktuSetuju:teks(d.waktuSetuju),
          JawabanPre:teks(d.jawabanPre), JawabanPost:teks(d.jawabanPost), BenarPre:teks(d.benarPre), BenarPost:teks(d.benarPost),
          DurasiPreDetik:angka(d.durasiPre), DurasiPostDetik:angka(d.durasiPost), DurasiSuratDetik:angka(d.durasiSurat), KondisiRumah:teks(d.kondisiRumah), KodeRumah:teks(d.kodeRumah),
          Pos:teks(d.pos), Grup:teks(d.grup), CatatanData:teks(d.catatanData)
        });
        if (String(d.triase) === 'm'){
          let status;
          try { status = kirimPeringatanMerah(d); } catch (err) { status = 'gagal: ' + String(err).slice(0,200); }
          const c = ins.head.indexOf('NotifEmail'); if (c >= 0) ins.sh.getRange(ins.row, c+1).setValue(status);
        }
        break;
      }
      case 'lapor':
        simpanIdentitas({ Waktu:new Date(), Kode:teks(d.kode), Sumber:'Lapor', HP:teks(hpBersih(d.hp)), Kalurahan:teks(d.desa), Padukuhan:teks(d.pad), Alamat:teks(d.alamat) });
        tambahBaris('Lapor', { Waktu:new Date(), Kode:teks(d.kode), Jenis:teks(d.jenis), Kalurahan:teks(d.desa), Padukuhan:teks(d.pad), Deskripsi:teks(d.deskripsi),
          Status:'diterima', Persetujuan:teks(d.persetujuan), Pos:teks(d.pos), Identitas:'terpisah' });
        break;
      case 'konsultasi':
        simpanIdentitas({ Waktu:new Date(), Kode:teks(d.kode), Sumber:'Konsultasi', Nama:teks(d.nama), HP:teks(hpBersih(d.hp)), Kalurahan:teks(d.desa), Padukuhan:teks(d.pad) });
        tambahBaris('Konsultasi', { Waktu:new Date(), Kode:teks(d.kode), Kategori:teks(d.kategori), Umur:angka(d.umur),
          Kalurahan:teks(d.desa), Padukuhan:teks(d.pad), Masalah:teks(d.masalah), Mode:teks(d.mode), Hari:teks(d.hari), Antrean:angka(d.antrean), Status:'terdaftar',
          Persetujuan:teks(d.persetujuan), Pos:teks(d.pos), Identitas:'terpisah' });
        break;
      default: return json({ ok:false, error:'aksi tidak dikenal' });
    }
    return json({ ok:true });
  }catch(err){
    return json({ ok:false, error:String(err) });
  }
}

function doGet(e){
  const a = ((e.parameter.action)||'').toLowerCase();
  const s = ss();
  if (a === 'petugas') return json({ error:'auth' }); // data petugas hanya lewat POST + sesi
  if (a === 'status'){
    const kode = ((e.parameter.kode)||'').toUpperCase().slice(0,40);
    if (!kode) return json({ found:false });
    const lap = rows(s,'Lapor').filter(function(r){ return String(r.Kode).toUpperCase()===kode; })[0];
    if (lap) return json({ found:true, type:'lapor', jenis:lap.Jenis, desa:lap.Kalurahan, pad:lap.Padukuhan, status:lap.Status });
    const sk = rows(s,'Skrining').filter(function(r){ return !dariRegister(r) && !belumSelesai(r) && String(r.Kode).toUpperCase()===kode; })[0];
    if (sk) return json({ found:true, type:'skrining', triase:sk.Triase });
    const kon = rows(s,'Konsultasi').filter(function(r){ return String(r.Kode).toUpperCase()===kode; })[0];
    if (kon) return json({ found:true, type:'konsultasi', hari:kon.Hari, antrean:kon.Antrean });
    return json({ found:false });
  }
  return json({ ok:true, msg:'CANTIKA API aktif' });
}


/* ================= Wilayah (kalurahan & padukuhan) ================= */
// Daftar padukuhan resmi Kapanewon Imogiri — Biro Tata Pemerintahan Setda DIY, "Wilayah Administrasi Pemerintahan DIY 2023".
const WILAYAH_IMOGIRI = {
  'Wukirsari':   ['Singosaren','Bendo','Manggung','Sindet','Tilaman','Pundung','Kedungbuweng','Karangkulon','Giriloyo','Cengkehan','Nogosari I','Nogosari II','Karangasem','Jatirejo','Karangtalun','Dengkeng'],
  'Girirejo':    ['Dronco','Kradenan','Pajimatan','Banyusumurup','Tegalrejo'],
  'Karangtalun': ['Karangtalun','Setran','Bandungan','Sareyan','Salaman'],
  'Imogiri':     ['Dukuh','Kertan','Paduresan','Imogiri'],
  'Selopamioro': ['Lanteng I','Lanteng II','Lemahrubuh','Jetis','Kedungjati','Nogosari','Nawungan I','Nawungan II','Kajor Wetan','Kajor Kulon','Siluk I','Siluk II','Pelemantung','Putat','Kalidadap I','Kalidadap II','Srunggo I','Srunggo II'],
  'Sriharjo':    ['Miri','Jati','Mojohuro','Pelemadu','Sungapan','Gondosuli','Trukan','Dogongan','Ketos','Ngrancah','Pengkol','Sompok','Wunut'],
  'Kebonagung':  ['Mandingan','Kanten','Jayan','Kalangan','Tlogo'],
  'Karangtengah':['Kemasan','Karangtengah','Pucungrowong','Karangrejek','Mojolegi','Numpukan']
};
const WILKER = ['Karangtalun','Imogiri','Wukirsari','Girirejo']; // wilayah kerja Puskesmas Imogiri I
function polaPad(nama){
  const m = nama.match(/^(.*?)\s+(I|II)$/); let base = m ? m[1] : nama; const rom = m ? m[2] : '';
  base = base.toLowerCase().replace(/^(karang|kedung|lemah|pucung|kajor|kali|pelem|nawungan)(\w)/, '$1\\s*$2').replace(/\s+/g, '\\s*');
  let re = '\\b' + base;
  if (rom === 'I') re += '\\s*(?:i|1)\\b(?!\\s*i)';
  else if (rom === 'II') re += '\\s*(?:ii|2)\\b';
  else re += '\\b' + (base === 'nogosari' ? '(?!\\s*(?:i{1,2}|[12])\\b)' : '');
  return new RegExp(re, 'i');
}
let DAFTAR_PAD_ = null;
function daftarPad(){
  if (DAFTAR_PAD_) return DAFTAR_PAD_;
  const L = []; Object.keys(WILAYAH_IMOGIRI).forEach(function(k){ WILAYAH_IMOGIRI[k].forEach(function(p){ L.push({ kal:k, pad:p, re:polaPad(p), n:p.length, kecil:p.toLowerCase() }); }); });
  L.sort(function(a,b){ return b.n - a.n; }); DAFTAR_PAD_ = L; return L;
}
function jarak1(a, b){ // true bila beda tepat 1 huruf (sisip/hapus/ganti)
  if (a === b || Math.abs(a.length - b.length) > 1) return false;
  let i = 0, j = 0, beda = 0;
  while (i < a.length && j < b.length){ if (a[i] === b[j]){ i++; j++; continue; } if (++beda > 1) return false; if (a.length > b.length) i++; else if (b.length > a.length) j++; else { i++; j++; } }
  return beda + (a.length - i) + (b.length - j) === 1;
}
const LUAR_IMOGIRI = /\b(sleman|gunung\s*kidul|kulon\s*progo|klaten|magelang|temanggung|purworejo|lampung|jawa|sumatera|jakarta|bandung|bekasi|bogor|kota|banjarnegara|kebumen|wonosobo|sukoharjo|surakarta|solo|semarang|kp|ds|jl|perum|kalasan|banguntapan|pleret|pundong|dlingo|piyungan|sewon|kasihan|bambanglipuro|lamongan)\b/i;
function normTeksAlamat(a){ return String(a||'').toLowerCase().replace(/[^a-z0-9]+/g,' ').trim(); }
// Tebak kalurahan & padukuhan dari teks alamat. Hanya mengisi bila nama padukuhan resmi disebut (atau salah ketik 1 huruf pada nama panjang).
function tebakWilayah(alamat){
  let s = ' ' + String(alamat||'').toLowerCase().replace(/[\/,.;()]+/g,' ').replace(/\s+/g,' ') + ' ';
  const kalDisebut = Object.keys(WILAYAH_IMOGIRI).filter(function(k){ return k !== 'Imogiri' && k !== 'Karangtalun' && new RegExp('\\b' + k.toLowerCase().replace(/^karang/, 'karang\\s*') + '\\b').test(s); });
  const hit = [];
  daftarPad().forEach(function(d){
    if (hit.some(function(x){ return x.pad === d.pad; })){ hit.push(d); return; } // nama padukuhan sama di kalurahan lain (mis. Karangtalun)
    const m = s.match(d.re); if (m){ hit.push(d); s = s.slice(0, m.index) + ' # ' + s.slice(m.index + m[0].length); }
  });
  if (!hit.length){
    s.split(/[^a-z]+/).forEach(function(t){ if (t.length < 8) return; daftarPad().forEach(function(d){ if (d.kecil.indexOf(' ') < 0 && d.kecil.length >= 8 && jarak1(t, d.kecil)) hit.push(d); }); });
  }
  let H = hit.filter(function(d){ return d.pad !== 'Imogiri'; }); if (!H.length) H = hit;
  if (kalDisebut.length){ const f = H.filter(function(d){ return kalDisebut.indexOf(d.kal) >= 0; }); if (f.length) H = f; }
  if (H.filter(function(d){ return d.pad === 'Karangtalun'; }).length === 2){
    const lain = H.filter(function(d){ return d.pad !== 'Karangtalun'; });
    if (lain.length) H = lain;
    else return { kal:'', pad:'', ket:'"Karangtalun" bisa padukuhan di Wukirsari atau kalurahan Karangtalun' };
  }
  const kals = H.map(function(d){ return d.kal; }).filter(function(x,i,a){ return a.indexOf(x) === i; });
  if (H.length && kals.length === 1){
    const pads = H.map(function(d){ return d.pad; }).filter(function(x,i,a){ return a.indexOf(x) === i; });
    const pad = pads.length > 1 ? (pads.filter(function(p){ return p !== kals[0]; })[0] || pads[0]) : pads[0];
    return { kal:kals[0], pad:pad, ket:'' };
  }
  if (H.length > 1) return { kal:'', pad:'', ket:'alamat menyebut padukuhan dari beberapa kalurahan' };
  if (/\bnogosari\b/i.test(alamat)) return { kal:'', pad:'', ket:'"Nogosari" tanpa I/II (Nogosari I/II di Wukirsari, Nogosari di Selopamioro)' };
  if (LUAR_IMOGIRI.test(alamat)) return { kal:'', pad:'', ket:'alamat di luar Kapanewon Imogiri', luar:true };
  return { kal:'', pad:'', ket:'nama dusun belum dikenali' };
}
// Peta alamat isian petugas (di file IDENTITAS, tab PetaAlamat): teks alamat -> padukuhan & kalurahan.
function bacaPetaAlamat(){
  const sh = sheetId('PetaAlamat'); const v = sh.getDataRange().getValues(); const h = v[0].map(String);
  const cT = h.indexOf('TeksAlamat'), cP = h.indexOf('Padukuhan'), cKl = h.indexOf('Kalurahan');
  const m = {}; for (let i = 1; i < v.length; i++){ const t = normTeksAlamat(v[i][cT]); if (t) m[t] = { pad:String(v[i][cP]||'').trim(), kal:String(v[i][cKl]||'').trim(), row:i+1 }; }
  return { sh:sh, head:h, map:m, n:v.length };
}
// Isi Kalurahan/Padukuhan baris register (tab Skrining + file IDENTITAS) yang masih kosong. Aman dijalankan berulang.
function isiWilayahRegister(){
  const s = ss(); const shS = sheet('Skrining'); const headS = pastikanKolom(shS, TABS.Skrining);
  const vS = shS.getDataRange().getValues();
  const cKode = headS.indexOf('Kode'), cSum = headS.indexOf('Sumber'), cKal = headS.indexOf('Kalurahan'), cPad = headS.indexOf('Padukuhan'), cCat = headS.indexOf('CatatanData');
  const shI = sheetId('Identitas'); const vI = shI.getDataRange().getValues(); const hI = vI[0].map(String);
  const iK = hI.indexOf('Kode'), iA = hI.indexOf('Alamat'), iKl = hI.indexOf('Kalurahan'), iP = hI.indexOf('Padukuhan');
  const posI = {}; for (let i = 1; i < vI.length; i++) posI[String(vI[i][iK]).toUpperCase()] = i;
  const peta = bacaPetaAlamat(); const baruPeta = {};
  let terisi = 0, belum = 0, ubahI = false;
  for (let r = 1; r < vS.length; r++){
    if (!/^Register/i.test(String(vS[r][cSum]||''))) continue;
    const pi = posI[String(vS[r][cKode]).toUpperCase()]; if (pi === undefined) continue;
    const alamat = String(vI[pi][iA]||'');
    let w = null; const pm = peta.map[normTeksAlamat(alamat)];
    if (pm && pm.kal) w = { kal:pm.kal, pad:pm.pad, ket:'' };
    if (!w && String(vS[r][cKal]||'')) continue; // sudah terisi dan tidak ada isian peta
    if (!w) w = tebakWilayah(alamat);
    const catLama = String(vS[r][cCat]||'').split(' | ').filter(function(x){ return x && x.indexOf('wilayah: ') !== 0; });
    if (w.kal){
      if (String(vS[r][cKal]) !== w.kal || String(vS[r][cPad]) !== w.pad){
        shS.getRange(r+1, cKal+1).setValue(teks(w.kal)); shS.getRange(r+1, cPad+1).setValue(teks(w.pad));
        vI[pi][iKl] = "'" + w.kal; vI[pi][iP] = "'" + w.pad; ubahI = true; terisi++;
      }
      if (catLama.join(' | ') !== String(vS[r][cCat]||'')) shS.getRange(r+1, cCat+1).setValue(teks(catLama.join(' | ')));
    } else {
      belum++;
      const cat = catLama.concat(['wilayah: ' + w.ket + (w.luar ? '' : ' — isi di tab PetaAlamat (file IDENTITAS)')]).join(' | ');
      if (cat !== String(vS[r][cCat]||'')) shS.getRange(r+1, cCat+1).setValue(teks(cat));
      if (!w.luar){ const t = normTeksAlamat(alamat); if (t && !peta.map[t]){ baruPeta[t] = baruPeta[t] || { teks:alamat.trim(), n:0, ket:w.ket }; baruPeta[t].n++; } }
    }
  }
  if (ubahI){
    shI.getRange(2, iKl+1, vI.length-1, 1).setValues(vI.slice(1).map(function(x){ return [x[iKl]]; }));
    shI.getRange(2, iP+1, vI.length-1, 1).setValues(vI.slice(1).map(function(x){ return [x[iP]]; }));
  }
  const tambah = Object.keys(baruPeta).sort().map(function(t){ const o = baruPeta[t];
    return peta.head.map(function(h){ return ({ TeksAlamat:teks(o.teks), Padukuhan:'', Kalurahan:'', JumlahData:o.n, Keterangan:teks(o.ket) })[h] || ''; }); });
  if (tambah.length) peta.sh.getRange(peta.sh.getLastRow()+1, 1, tambah.length, peta.head.length).setValues(tambah);
  const ket = terisi + ' baris diisi kalurahan/padukuhan; ' + belum + ' belum; ' + tambah.length + ' teks alamat baru di PetaAlamat';
  if (terisi || tambah.length) catatAkses('sistem', 'isi wilayah register', ket);
  return ket;
}

/* ================= Utilitas ================= */

// Teks disimpan sebagai teks (awalan ') supaya nomor HP tidak kehilangan angka 0 dan isian tidak terbaca sebagai rumus.
function teks(v){ if (v === undefined || v === null || v === '') return ''; return "'" + String(v).slice(0, 2000); }
function angka(v){ const n = Number(v); return (v === '' || v === null || v === undefined || isNaN(n)) ? '' : n; }
function hpBersih(v){ let s = String(v||'').replace(/[\s\-\.\(\)]/g,''); if (s.indexOf('+62')===0) s='0'+s.slice(3); else if (/^62\d/.test(s)) s='0'+s.slice(2); return s.replace(/\D/g,'').slice(0,15); }

function rows(s, name){
  const sh = s.getSheetByName(name);
  if (!sh) return [];
  const v = sh.getDataRange().getValues();
  if (v.length < 2) return [];
  const h = v[0];
  return v.slice(1).map(function(r){ const o = {}; h.forEach(function(k,i){ o[k] = r[i]; }); return o; });
}

function json(o){ return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

// Sekali jalan oleh admin dari editor: memicu layar izin Google (kirim email & cek reCAPTCHA) dan menyiapkan kolom.
function izinkanLayanan(){
  setup(); sheetId('Identitas'); sheetId('LogAkses');
  UrlFetchApp.fetch('https://www.google.com/recaptcha/api/siteverify', { method:'post', payload:{ secret:'x', response:'x' }, muteHttpExceptions:true });
  Logger.log('Kuota email tersisa hari ini: ' + MailApp.getRemainingDailyQuota());
}
