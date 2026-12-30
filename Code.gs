/** RCELL.NET - JINOM BOGOR | Google Apps Script backend */
const APP = { TITLE:'RCELL.NET - JINOM BOGOR', SHEETS:{REG:'PENDAFTARAN',PKG:'PAKET_WIFI',SPECIAL:'PAKET_SPESIAL_UP_TO',FEAT:'KEUNGGULAN',SET:'PENGATURAN'}, DEFAULT_PIN:'1234', SESSION_SECONDS:21600 };
const DEFAULT_PACKAGES = [
 {id:'pkg-10',speed:'10 Mbps',price:120000,badge:'Paket Hemat',badgeClass:'bg-blue-100 text-rcell-blue',desc:'Ideal untuk browsing, sosial media, dan kebutuhan belajar online.',features:['Unlimited Tanpa FUP','Ideal untuk 1–3 perangkat','Koneksi Fiber Optic Stabil','Dukungan Teknisi Lokal'],popular:false},
 {id:'pkg-15',speed:'15 Mbps',price:155000,badge:'Paling Populer',badgeClass:'bg-white/15 text-emerald-300',desc:'Pilihan favorit keluarga untuk streaming HD dan WFH lancar.',features:['Unlimited Tanpa FUP','Ideal untuk 3–5 perangkat','Streaming & Gaming Lancar','Dukungan Prioritas Tetangga'],popular:true},
 {id:'pkg-20',speed:'20 Mbps',price:165000,badge:'Keluarga',badgeClass:'bg-blue-100 text-rcell-blue',desc:'Nyaman untuk aktivitas internet keluarga sehari-hari.',features:['Unlimited Tanpa FUP','Cocok untuk beberapa perangkat','Fiber Optic Stabil','Dukungan Teknisi Lokal'],popular:false},
 {id:'pkg-30',speed:'30 Mbps',price:205000,badge:'Super Cepat',badgeClass:'bg-blue-100 text-rcell-blue',desc:'Cocok untuk rumah ramai, kos, CCTV, dan usaha kecil.',features:['Unlimited Tanpa FUP','Ideal untuk 6+ perangkat','Upload & Download Ngebut','Stabil di Segala Cuaca'],popular:false},
 {id:'pkg-50',speed:'UP TO 50 Mbps',price:250000,badge:'Paket Spesial',badgeClass:'bg-amber-100 text-amber-700',desc:'Pilihan paket spesial untuk kebutuhan internet lebih tinggi.',features:['Kecepatan hingga 50 Mbps','Unlimited Tanpa FUP','Fiber Optic','Dukungan Teknisi Lokal'],popular:false},
 {id:'pkg-100',speed:'100 Mbps',price:290000,badge:'Premium',badgeClass:'bg-blue-100 text-rcell-blue',desc:'Untuk banyak perangkat, streaming, dan aktivitas usaha.',features:['Kecepatan hingga 100 Mbps','Unlimited Tanpa FUP','Fiber Optic','Dukungan Teknisi Lokal'],popular:false},
 {id:'pkg-150',speed:'150 Mbps',price:350000,badge:'Ultra',badgeClass:'bg-blue-100 text-rcell-blue',desc:'Kecepatan tinggi untuk kebutuhan koneksi intensif.',features:['Kecepatan hingga 150 Mbps','Unlimited Tanpa FUP','Fiber Optic','Dukungan Teknisi Lokal'],popular:false}
];
const DEFAULT_SPECIAL_PACKAGES = [
 {id:'special-75',speed:'Dijinet Premium 75 Mbps',price:230000,badge:'SPESIAL UP TO',desc:'Paket spesial untuk kebutuhan internet berkecepatan tinggi.',features:['Kecepatan hingga 75 Mbps','Unlimited Tanpa FUP','Fiber Optic','Dukungan Teknisi Lokal'],popular:false},
 {id:'special-100',speed:'Dijinet Start+ 100 Mbps',price:260000,badge:'SPESIAL UP TO',desc:'Paket spesial untuk banyak perangkat dan aktivitas digital.',features:['Kecepatan hingga 100 Mbps','Unlimited Tanpa FUP','Fiber Optic','Dukungan Teknisi Lokal'],popular:true},
 {id:'special-150',speed:'Dijinet Super+ 150 Mbps',price:300000,badge:'SPESIAL UP TO',desc:'Paket kecepatan tinggi untuk kebutuhan koneksi intensif.',features:['Kecepatan hingga 150 Mbps','Unlimited Tanpa FUP','Fiber Optic','Dukungan Teknisi Lokal'],popular:false}
];
const DEFAULT_FEATURES = [
 {id:'feat-1',icon:'fa-solid fa-infinity',gradient:'from-blue-500 to-rcell-blue',title:'100% Unlimited',desc:'Tanpa batas kuota dan tanpa FUP. Bebas streaming, gaming, dan kerja dari rumah sepuasnya.'},
 {id:'feat-2',icon:'fa-solid fa-gauge-high',gradient:'from-emerald-500 to-rcell-green',title:'Cepat & Stabil',desc:'Menggunakan jaringan Fiber Optic modern yang minim gangguan dan stabil di segala cuaca.'},
 {id:'feat-3',icon:'fa-solid fa-headset',gradient:'from-rose-500 to-rcell-red',title:'Support Tetangga',desc:'Tim teknisi lokal yang ramah dan cepat tanggap siap membantu kendala jaringan di rumah Anda.'},
 {id:'feat-4',icon:'fa-solid fa-wallet',gradient:'from-amber-400 to-amber-600',title:'Harga Terjangkau',desc:'Biaya bulanan transparan dan bersahabat tanpa biaya tersembunyi yang memberatkan.'}
];
function doGet(e){
 setup_();
 const page = e && e.parameter && String(e.parameter.page||'').toLowerCase();
 const file = page === 'admin' ? 'Admin' : 'index';
 return HtmlService.createHtmlOutputFromFile(file)
   .setTitle(page === 'admin' ? 'Portal Admin RCELL.NET' : APP.TITLE)
   .addMetaTag('viewport','width=device-width, initial-scale=1');
}
function setup_(){
 const props=PropertiesService.getScriptProperties();
 let ss=SpreadsheetApp.getActiveSpreadsheet();
 // Web App yang dibuat dari project standalone tetap dapat memakai database
 // jika SPREADSHEET_ID sudah disimpan pada Script Properties.
 if(!ss){
   // Fallback ke Spreadsheet database RCELL.NET yang sebelumnya digunakan.
   // Jika project terikat ke Spreadsheet lain, nilai Script Properties tetap diprioritaskan.
   const savedId=props.getProperty('SPREADSHEET_ID') || '1UVSj3sivp58LkAxsTHiFrgNzdfMo4kJNsNqpeagudPo';
   try{
     ss=SpreadsheetApp.openById(savedId);
     if(!props.getProperty('SPREADSHEET_ID')) props.setProperty('SPREADSHEET_ID', savedId);
   }catch(err){
     throw new Error('Database Spreadsheet RCELL.NET tidak dapat dibuka. Pastikan akun pemilik Apps Script memiliki akses Editor ke Google Sheets database. Detail: '+err.message);
   }
 }
 if(!ss) throw new Error('Database belum terhubung. Buka Apps Script dari Google Sheets atau atur Script Properties SPREADSHEET_ID dengan ID Google Sheets RCELL.NET.');
 ensureSheet_(ss,APP.SHEETS.REG,['ID Pendaftaran','Tanggal','Nama','WhatsApp','Email','Paket','Alamat','Koordinat','Catatan','Status','KTP File ID','KTP Nama File']);
  ensureHeaders_(ss.getSheetByName(APP.SHEETS.REG),['ID Pendaftaran','Tanggal','Nama','WhatsApp','Email','Paket','Alamat','Koordinat','Catatan','Status','KTP File ID','KTP Nama File','Kode Voucher','Nama Voucher']);
 ensureSheet_(ss,APP.SHEETS.PKG,['ID','Kecepatan','Harga','Badge','Deskripsi','Fitur JSON','Populer']);
 const specialSheet=ensureSheet_(ss,APP.SHEETS.SPECIAL,['ID','Kecepatan','Harga','Badge','Deskripsi','Fitur JSON','Populer']);
 ensureSheet_(ss,APP.SHEETS.FEAT,['ID','Icon','Gradient','Judul','Deskripsi']);
 ensureSheet_(ss,APP.SHEETS.SET,['Kunci','Nilai']);
 if(!props.getProperty('ADMIN_PIN_HASH')) props.setProperty('ADMIN_PIN_HASH',hash_(APP.DEFAULT_PIN));
 if(!props.getProperty('ADMIN_USERNAME')) props.setProperty('ADMIN_USERNAME','admin');
 if(!props.getProperty('SPREADSHEET_ID')) props.setProperty('SPREADSHEET_ID',ss.getId());
 if(!props.getProperty('LOGO_URL')) props.setProperty('LOGO_URL','jinom-logo.png');
 if(specialSheet.getLastRow()<2) writeSpecialPackages_(DEFAULT_SPECIAL_PACKAGES);
 const p=ss.getSheetByName(APP.SHEETS.PKG); if(p.getLastRow()<2) writePackages_(DEFAULT_PACKAGES);
 // Migrasi aman: tambahkan paket 20 Mbps ke spreadsheet lama jika belum ada.
 const existingPackageIds = p.getLastRow() >= 2 ? p.getRange(2,1,p.getLastRow()-1,1).getValues().flat().map(String) : [];
 const package20 = DEFAULT_PACKAGES.find(x => x.id === 'pkg-20');
 if(package20 && !existingPackageIds.includes('pkg-20')) {
   p.appendRow([package20.id,package20.speed,package20.price,package20.badge,package20.desc,JSON.stringify(package20.features),package20.popular]);
 }
 const f=ss.getSheetByName(APP.SHEETS.FEAT); if(f.getLastRow()<2) writeFeatures_(DEFAULT_FEATURES);
 const st=ss.getSheetByName(APP.SHEETS.SET); if(st.getLastRow()<2) saveSettings_({whatsapp:'6287873970043',heroArea:'Melayani Wilayah Kota & Kabupaten Bogor',heroDesc:'Nikmati koneksi internet Fiber Optic stabil, cepat, dan Unlimited Tanpa FUP dari RCELL.NET untuk rumah, kos, dan tempat usaha Anda di Kota & Kabupaten Bogor.'});
}
function ensureSheet_(ss,name,headers){let sh=ss.getSheetByName(name)||ss.insertSheet(name); if(sh.getLastRow()===0) sh.appendRow(headers); sh.setFrozenRows(1); return sh;}
function ensureHeaders_(sh,headers){
  const lastCol=Math.max(sh.getLastColumn(),1);
  const current=sh.getRange(1,1,1,lastCol).getValues()[0].map(v=>String(v||'').trim());
  headers.forEach(h=>{if(current.indexOf(h)<0){sh.getRange(1,sh.getLastColumn()+1).setValue(h);current.push(h);}});
  sh.setFrozenRows(1);
}
function ss_(){const id=PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID'); if(!id) throw new Error('Database belum disiapkan. Jalankan setupDatabase.'); return SpreadsheetApp.openById(id);}
function setupDatabase(){setup_(); return 'Database siap: '+ss_().getUrl();}
function readObjects_(sheetName){const sh=ss_().getSheetByName(sheetName); if(!sh||sh.getLastRow()<2)return []; return sh.getDataRange().getValues().slice(1);}
function readPackages_(){return readObjects_(APP.SHEETS.PKG).map(r=>({id:String(r[0]),speed:String(r[1]),price:Number(r[2]),badge:String(r[3]),badgeClass:Number(r[6])?'bg-white/15 text-emerald-300':'bg-blue-100 text-rcell-blue',desc:String(r[4]),features:parseJson_(r[5],[]),popular:r[6]===true||String(r[6])==='true'}));}
function readSpecialPackages_(){return readObjects_(APP.SHEETS.SPECIAL).map(r=>({id:String(r[0]),speed:String(r[1]),price:Number(r[2])||0,badge:String(r[3]||''),badgeClass:'bg-amber-100 text-amber-700',desc:String(r[4]||''),features:parseJson_(r[5],[]),popular:r[6]===true||String(r[6])==='true'}));}
function readFeatures_(){return readObjects_(APP.SHEETS.FEAT).map(r=>({id:String(r[0]),icon:String(r[1]),gradient:String(r[2]),title:String(r[3]),desc:String(r[4])}));}
function parseJson_(s,fallback){try{return JSON.parse(s)}catch(e){return fallback}}
function readSettings_(){const out={}; readObjects_(APP.SHEETS.SET).forEach(r=>out[String(r[0])]=String(r[1])); return {whatsapp:out.whatsapp||'6287873970043',heroArea:out.heroArea||'Melayani Wilayah Kota & Kabupaten Bogor',heroDesc:out.heroDesc||'Nikmati internet RCELL.NET bersama JINOM BOGOR.'};}
function getLogoData_(){
  const props=PropertiesService.getScriptProperties();
  let fileId=props.getProperty('LOGO_FILE_ID')||'';
  // Migrasi otomatis dari URL Drive versi sebelumnya.
  if(!fileId){
    const oldUrl=props.getProperty('LOGO_URL')||'';
    const m=oldUrl.match(/[?&]id=([a-zA-Z0-9_-]+)/);
    if(m){fileId=m[1];props.setProperty('LOGO_FILE_ID',fileId);}
  }
  if(!fileId) return 'jinom-logo.png';
  try{
    const file=DriveApp.getFileById(fileId);
    const blob=file.getBlob();
    const mime=blob.getContentType()||'image/png';
    const encoded=Utilities.base64Encode(blob.getBytes());
    return 'data:'+mime+';base64,'+encoded;
  }catch(err){
    console.error('Logo tidak dapat dibaca dari Drive: '+err.message);
    return 'jinom-logo.png';
  }
}
function getPublicData(){setup_(); return {packages:readPackages_(),specialPackages:readSpecialPackages_(),features:readFeatures_(),settings:readSettings_(),logo:getLogoData_()};}
function hash_(s){const bytes=Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,String(s),Utilities.Charset.UTF_8); return bytes.map(b=>(b<0?b+256:b).toString(16).padStart(2,'0')).join('');}
function adminLogin(username,password){setup_(); const props=PropertiesService.getScriptProperties(); if(String(username||'').trim().toLowerCase()!==String(props.getProperty('ADMIN_USERNAME')||'admin').toLowerCase() || hash_(password)!==props.getProperty('ADMIN_PIN_HASH')) throw new Error('Username atau password admin salah.'); const token=Utilities.getUuid()+Utilities.getUuid(); CacheService.getScriptCache().put('admin:'+token,'1',APP.SESSION_SECONDS); return {token:token};}
function auth_(token){if(!token||CacheService.getScriptCache().get('admin:'+token)!=='1') throw new Error('Sesi admin berakhir. Silakan login kembali.');}
function adminLogout(token){if(token)CacheService.getScriptCache().remove('admin:'+token);return true;}
function adminGetData(token){auth_(token);const d=getPublicData();d.registrations=adminGetRegistrations(token);return d;}
function registrationColumns_(sh){
  const headers=sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0].map(v=>String(v||'').trim());
  const out={}; headers.forEach((h,i)=>out[h]=i+1); return out;
}
function adminGetRegistrations(token){
  auth_(token);
  const sh=ss_().getSheetByName(APP.SHEETS.REG);
  if(sh.getLastRow()<2)return [];
  const c=registrationColumns_(sh);
  return sh.getDataRange().getValues().slice(1).reverse().map(r=>({
    id:String(r[(c['ID Pendaftaran']||1)-1]||''),
    date:r[(c['Tanggal']||2)-1] instanceof Date?Utilities.formatDate(r[(c['Tanggal']||2)-1],Session.getScriptTimeZone(),'dd/MM/yyyy HH:mm'):String(r[(c['Tanggal']||2)-1]||''),
    name:String(r[(c['Nama']||3)-1]||''),phone:String(r[(c['WhatsApp']||4)-1]||''),
    email:String(r[(c['Email']||5)-1]||''),package:String(r[(c['Paket']||6)-1]||''),
    address:String(r[(c['Alamat']||7)-1]||''),coordinates:String(r[(c['Koordinat']||8)-1]||''),
    notes:String(r[(c['Catatan']||9)-1]||''),status:String(r[(c['Status']||10)-1]||'Baru'),
    ktpFileId:String(r[(c['KTP File ID']||11)-1]||''),ktpFileName:String(r[(c['KTP Nama File']||12)-1]||''),
     voucherCode:String(r[(c['Kode Voucher']||13)-1]||((String(r[(c['Catatan']||9)-1]||'').match(/Kode Voucher Otomatis:\s*([A-Z0-9-]+)/i)||[])[1]||'')),voucherName:String(r[(c['Nama Voucher']||14)-1]||r[(c['Nama']||3)-1]||'')
  }));
}
function adminGetKtpImage(token,fileId){
  auth_(token);
  if(!fileId)throw new Error('ID foto KTP tidak ditemukan.');
  const file=DriveApp.getFileById(String(fileId));
  if(file.isTrashed())throw new Error('File foto KTP sudah dihapus.');
  const blob=file.getBlob(), mime=blob.getContentType()||'image/jpeg';
  if(!/^image\/(jpeg|png|webp)$/i.test(mime))throw new Error('File bukan gambar KTP yang didukung.');
  if(blob.getBytes().length>4*1024*1024)throw new Error('Ukuran foto terlalu besar untuk ditampilkan. Unduh melalui Google Drive admin.');
  return {name:file.getName(),mimeType:mime,dataUrl:'data:'+mime+';base64,'+Utilities.base64Encode(blob.getBytes())};
}
function adminUpdateRegistrationStatus(token,id,status){
  auth_(token);
  const allowed=['Baru','Diproses','Survey','Terpasang','Ditolak'];
  if(allowed.indexOf(status)<0)throw new Error('Status tidak valid.');
  const sh=ss_().getSheetByName(APP.SHEETS.REG), c=registrationColumns_(sh);
  const idCol=c['ID Pendaftaran']||1, statusCol=c['Status']||10;
  if(sh.getLastRow()<2)throw new Error('Data pelanggan tidak ditemukan.');
  const values=sh.getRange(2,idCol,sh.getLastRow()-1,1).getValues();
  for(let i=0;i<values.length;i++){if(String(values[i][0])===String(id)){sh.getRange(i+2,statusCol).setValue(status);return true;}}
  throw new Error('Data pelanggan tidak ditemukan.');
}
function adminDeleteRegistration(token,id){
  auth_(token);
  const sh=ss_().getSheetByName(APP.SHEETS.REG), c=registrationColumns_(sh);
  const idCol=c['ID Pendaftaran']||1, fileCol=c['KTP File ID']||0;
  if(sh.getLastRow()<2)throw new Error('Data pelanggan tidak ditemukan.');
  const values=sh.getRange(2,idCol,sh.getLastRow()-1,1).getValues();
  for(let i=0;i<values.length;i++){
    if(String(values[i][0])===String(id)){
      if(fileCol){const fid=String(sh.getRange(i+2,fileCol).getValue()||'');if(fid){try{DriveApp.getFileById(fid).setTrashed(true);}catch(ignore){}}}
      sh.deleteRow(i+2);return true;
    }
  }
  throw new Error('Data pelanggan tidak ditemukan.');
}
function adminChangeCredentials(token,oldPassword,newUsername,newPassword){
 auth_(token);
 const props=PropertiesService.getScriptProperties();
 if(hash_(oldPassword)!==props.getProperty('ADMIN_PIN_HASH')) throw new Error('Password lama salah.');
 const username=String(newUsername||'').trim();
 const password=String(newPassword||'');
 if(username.length<3||username.length>40||!/^[a-zA-Z0-9._-]+$/.test(username)) throw new Error('Username harus 3-40 karakter dan hanya boleh berisi huruf, angka, titik, garis bawah, atau tanda hubung.');
 if(password.length<8||password.length>128) throw new Error('Password baru harus 8-128 karakter.');
 props.setProperty('ADMIN_USERNAME',username);
 props.setProperty('ADMIN_PIN_HASH',hash_(password));
 return true;
}
function adminChangePin(token,oldPin,newPin){auth_(token);if(hash_(oldPin)!==PropertiesService.getScriptProperties().getProperty('ADMIN_PIN_HASH'))throw new Error('PIN/password lama salah.');if(String(newPin).length<8)throw new Error('Password baru minimal 8 karakter.');PropertiesService.getScriptProperties().setProperty('ADMIN_PIN_HASH',hash_(newPin));return true;}
function getKtpFolder_(){
  const props=PropertiesService.getScriptProperties();
  let id=props.getProperty('KTP_FOLDER_ID')||'';
  if(id){try{return DriveApp.getFolderById(id);}catch(ignore){}}
  const folder=DriveApp.createFolder('RCELL.NET - DOKUMEN KTP PELANGGAN');
  folder.setDescription('Dokumen identitas pelanggan RCELL.NET. Akses dibatasi kepada pemilik dan admin Drive.');
  props.setProperty('KTP_FOLDER_ID',folder.getId());
  return folder;
}
function saveRegistration(data){
  setup_();
  ['name','phone','email','package','address'].forEach(k=>{if(!data||!String(data[k]||'').trim())throw new Error('Kolom wajib belum lengkap: '+k);});
  const id='RC-'+Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'yyyyMMdd-HHmmss')+'-'+Math.floor(Math.random()*900+100);
  let ktpFile=null, ktpFileId='', ktpFileName='';
  try{
    if(data.ktpDataUrl){
      const match=String(data.ktpDataUrl).match(/^data:(image\/(?:jpeg|png|webp));base64,([A-Za-z0-9+/=]+)$/i);
      if(!match)throw new Error('Format foto KTP harus JPG, PNG, atau WEBP.');
      const bytes=Utilities.base64Decode(match[2]);
      if(!bytes.length||bytes.length>3*1024*1024)throw new Error('Ukuran foto KTP maksimal 3 MB.');
      const mime=match[1].toLowerCase();
      const ext=mime==='image/jpeg'?'jpg':mime.split('/')[1];
      const safeOriginal=String(data.ktpFileName||'foto-ktp').replace(/[^a-zA-Z0-9._-]/g,'_').slice(0,80);
      ktpFileName=id+'-KTP-'+safeOriginal;
      const blob=Utilities.newBlob(bytes,mime,ktpFileName);
      ktpFile=getKtpFolder_().createFile(blob);
      ktpFileId=ktpFile.getId();
      // Jangan aktifkan akses "anyone". File tetap privat di Drive.
    }
    const sh=ss_().getSheetByName(APP.SHEETS.REG), c=registrationColumns_(sh);
    const row=new Array(sh.getLastColumn()).fill('');
    const put=(header,value)=>{const col=c[header];if(col)row[col-1]=value;};
    put('ID Pendaftaran',id);put('Tanggal',new Date());put('Nama',safeCell_(data.name));
    put('WhatsApp',safeCell_(data.phone));put('Email',safeCell_(data.email));put('Paket',safeCell_(data.package));
    put('Alamat',safeCell_(data.address));put('Koordinat',safeCell_(data.coordinates));put('Catatan',safeCell_(data.notes));
    put('Status','Baru');put('KTP File ID',ktpFileId);put('KTP Nama File',ktpFileName);
    put('Kode Voucher',safeCell_(String(data.voucherCode||'')));put('Nama Voucher',safeCell_(String(data.voucherName||data.name||'')));
    sh.appendRow(row);
    return {registrationId:id,ktpUploaded:!!ktpFileId,voucherCode:String(data.voucherCode||''),voucherName:String(data.voucherName||data.name||'')};
  }catch(err){
    if(ktpFile){try{ktpFile.setTrashed(true);}catch(ignore){}}
    throw new Error('Pendaftaran gagal disimpan: '+err.message);
  }
}
function safeCell_(v){const s=String(v||'').trim();return /^[=+@]/.test(s)?"'"+s:s;}
function writePackages_(items){const sh=ss_().getSheetByName(APP.SHEETS.PKG);if(sh.getLastRow()>1)sh.getRange(2,1,sh.getLastRow()-1,7).clearContent();if(items.length)sh.getRange(2,1,items.length,7).setValues(items.map(p=>[p.id,p.speed,Number(p.price)||0,p.badge,p.desc,JSON.stringify(p.features||[]),!!p.popular]));}
function adminSavePackages(token,items){auth_(token);if(!Array.isArray(items)||items.length>100)throw new Error('Data paket tidak valid.');writePackages_(items);return true;}
// Simpan seluruh daftar Paket Spesial UP TO secara atomik pada sheet khusus.
function writeSpecialPackages_(items){
  const sh=ensureSheet_(ss_(),APP.SHEETS.SPECIAL,['ID','Kecepatan','Harga','Badge','Deskripsi','Fitur JSON','Populer']);
  const rows=items.map((p,i)=>{
    const speed=String(p.speed||'').trim();
    const price=Number(p.price);
    if(!speed)throw new Error('Nama/kecepatan paket spesial pada baris '+(i+1)+' wajib diisi.');
    if(!Number.isFinite(price)||price<0)throw new Error('Harga paket spesial pada baris '+(i+1)+' tidak valid.');
    const id=String(p.id||'').trim()||('special-'+Utilities.getUuid());
    const features=Array.isArray(p.features)?p.features.map(v=>String(v).trim()).filter(Boolean):[];
    return [id,speed,price,String(p.badge||''),String(p.desc||''),JSON.stringify(features),!!p.popular];
  });
  const lock=LockService.getScriptLock();lock.waitLock(15000);
  try{
    if(sh.getLastRow()>1)sh.getRange(2,1,sh.getLastRow()-1,7).clearContent();
    if(rows.length)sh.getRange(2,1,rows.length,7).setValues(rows);
    SpreadsheetApp.flush();
  }finally{lock.releaseLock();}
}
function adminSaveSpecialPackages(token,items){
  auth_(token);
  if(!Array.isArray(items)||items.length>100)throw new Error('Data Paket Spesial UP TO tidak valid. Maksimal 100 paket.');
  writeSpecialPackages_(items);
  return {success:true,count:items.length};
}
function writeFeatures_(items){const sh=ss_().getSheetByName(APP.SHEETS.FEAT);if(sh.getLastRow()>1)sh.getRange(2,1,sh.getLastRow()-1,5).clearContent();if(items.length)sh.getRange(2,1,items.length,5).setValues(items.map(f=>[f.id,f.icon,f.gradient||'from-blue-500 to-rcell-blue',f.title,f.desc]));}
function adminSaveFeatures(token,items){auth_(token);if(!Array.isArray(items)||items.length>100)throw new Error('Data keunggulan tidak valid.');writeFeatures_(items);return true;}
function saveSettings_(obj){const sh=ss_().getSheetByName(APP.SHEETS.SET);if(sh.getLastRow()>1)sh.getRange(2,1,sh.getLastRow()-1,2).clearContent();sh.getRange(2,1,3,2).setValues([['whatsapp',String(obj.whatsapp||'')],['heroArea',String(obj.heroArea||'')],['heroDesc',String(obj.heroDesc||'')]]);}
function adminSaveSettings(token,obj){auth_(token);if(!/^\+?[0-9\s-]{8,20}$/.test(obj.whatsapp||''))throw new Error('Nomor WhatsApp tidak valid.');saveSettings_(obj);return true;}
function adminSaveLogo(token,dataUrl,fileName){
  auth_(token);
  if(typeof dataUrl!=='string') throw new Error('Data gambar tidak terbaca. Pilih ulang file logo.');
  const match=dataUrl.match(/^data:image\/(png|jpeg|webp);base64,([A-Za-z0-9+/=]+)$/);
  if(!match) throw new Error('Format logo harus PNG, JPG/JPEG, atau WEBP.');
  if(dataUrl.length>2800000) throw new Error('Ukuran logo maksimal 2 MB.');
  const mime='image/'+match[1];
  const bytes=Utilities.base64Decode(match[2]);
  if(!bytes || !bytes.length) throw new Error('File logo kosong atau rusak.');
  const safeName=String(fileName||'logo-rcellnet').replace(/[^a-zA-Z0-9._-]/g,'_').slice(0,100);
  let file=null;
  try {
    file=DriveApp.createFile(Utilities.newBlob(bytes,mime,safeName));
    file.setName('Logo Profil RCELL.NET - '+safeName);
    file.setDescription('Logo profil RCELL.NET - JINOM BOGOR');
    // Simpan ID file, bukan URL tampilan Drive. Browser menerima gambar sebagai data URL
    // yang dibuat server, sehingga tidak bergantung pada halaman preview/login Google Drive.
    const props=PropertiesService.getScriptProperties();
    const oldId=props.getProperty('LOGO_FILE_ID');
    props.setProperty('LOGO_FILE_ID',file.getId());
    props.setProperty('LOGO_URL','');
    if(oldId && oldId!==file.getId()){try{DriveApp.getFileById(oldId).setTrashed(true);}catch(ignore){}}
    return 'data:'+mime+';base64,'+match[2];
  } catch(err) {
    if(file) { try { file.setTrashed(true); } catch(ignore) {} }
    throw new Error('Logo berhasil dipilih tetapi gagal disimpan. Periksa izin Google Drive. Detail: '+err.message);
  }
}
function adminResetLogo(token){auth_(token);const p=PropertiesService.getScriptProperties();const id=p.getProperty('LOGO_FILE_ID');if(id){try{DriveApp.getFileById(id).setTrashed(true);}catch(ignore){}}p.deleteProperty('LOGO_FILE_ID');p.setProperty('LOGO_URL','jinom-logo.png');return 'jinom-logo.png';}
