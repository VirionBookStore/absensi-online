// Fitur tambahan Absensi Online. File ini satu project dengan Code.gs.
function getSessionUser_(token) {
  if (!token) return null;
  // Sesi persisten sampai pengguna menekan tombol Keluar.
  var key="ABS_SESSION_"+String(token), props=PropertiesService.getScriptProperties();
  var raw=props.getProperty(key);
  if (!raw) {
    raw=CacheService.getScriptCache().get(key);
    if(raw) props.setProperty(key,raw);
  }
  if (!raw) return null;
  var session=JSON.parse(raw), sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Karyawan");
  if (!sh) return null;
  var rows=sh.getDataRange().getValues();
  for(var i=1;i<rows.length;i++) {
    if(String(rows[i][0])===String(session.userId) && String(rows[i][7]||"Aktif").toLowerCase()==="aktif") {
      return {id:String(rows[i][0]),username:String(rows[i][1]),nama:String(rows[i][3]),jabatan:String(rows[i][4]),cabangId:String(rows[i][5]),role:String(rows[i][6]).toLowerCase()};
    }
  }
  return null;
}

function requireRole_(actor, allowed) {
  if(!actor || allowed.indexOf(String(actor.role||"").toLowerCase())===-1) throw new Error("Akses ditolak.");
}

function ensureAttendanceSchema_() {
  var ss=SpreadsheetApp.getActiveSpreadsheet(), sh=ss.getSheetByName("Absensi");
  if(!sh) throw new Error("Sheet Absensi tidak ditemukan.");
  var headers=["Catatan","Drive_File_ID","Alasan_Status","Status_Asli","Diubah_Oleh","Waktu_Diubah"];
  var last=Math.max(sh.getLastColumn(),16), current=sh.getRange(1,1,1,last).getValues()[0];
  headers.forEach(function(h){if(current.indexOf(h)===-1){sh.getRange(1,sh.getLastColumn()+1).setValue(h);current.push(h);}});
  var kar=ss.getSheetByName("Karyawan");
  if(kar && kar.getLastColumn()<9) kar.getRange(1,9).setValue("Foto_Wajib");
  return {sheet:sh,headers:sh.getRange(1,1,1,sh.getLastColumn()).getValues()[0]};
}
function headerCol_(headers,name){return headers.indexOf(name)+1;}

function getSettingValue_(key,fallback) {
  var sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Pengaturan");
  if(!sh || sh.getLastRow()<2) return fallback||"";
  var rows=sh.getRange(2,1,sh.getLastRow()-1,2).getValues();
  for(var i=0;i<rows.length;i++) if(String(rows[i][0])===key) return String(rows[i][1]||"");
  return fallback||"";
}
function setSettingValue_(key,value) {
  var ss=SpreadsheetApp.getActiveSpreadsheet(), sh=ss.getSheetByName("Pengaturan");
  if(!sh){sh=ss.insertSheet("Pengaturan");sh.getRange("A1:B1").setValues([["Kunci","Nilai"]]);}
  var rows=sh.getLastRow()>1?sh.getRange(2,1,sh.getLastRow()-1,2).getValues():[];
  for(var i=0;i<rows.length;i++) if(String(rows[i][0])===key){sh.getRange(i+2,2).setValue(value);return;}
  sh.appendRow([key,value]);
}

function getAttendanceSettings(actor) {
  var sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Karyawan"), rows=sh.getDataRange().getValues(), required=false;
  for(var i=1;i<rows.length;i++) if(String(rows[i][0])===String(actor.id)) required=String(rows[i][8]||"TIDAK").toUpperCase()==="YA";
  return {photoRequired:required,checkoutMessage:getSettingValue_("CHECKOUT_MESSAGE","Terima kasih, hati-hati di perjalanan!")};
}
function saveAttendanceSettings(payload,actor) {
  requireRole_(actor,["owner"]);
  var sh=SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Karyawan");
  if(sh.getLastColumn()<9) sh.getRange(1,9).setValue("Foto_Wajib");
  if(payload.employeeId) {
    var rows=sh.getDataRange().getValues(), found=false;
    for(var i=1;i<rows.length;i++) if(String(rows[i][0])===String(payload.employeeId)){sh.getRange(i+1,9).setValue(payload.photoRequired?"YA":"TIDAK");found=true;break;}
    if(!found) return {success:false,message:"Karyawan tidak ditemukan."};
  }
  if(typeof payload.checkoutMessage==="string") setSettingValue_("CHECKOUT_MESSAGE",payload.checkoutMessage.trim());
  return {success:true,message:"Pengaturan absensi berhasil disimpan."};
}

function getOrCreateFolder_(parent,name) {
  var it=parent.getFoldersByName(name);
  return it.hasNext()?it.next():parent.createFolder(name);
}
function saveAttendancePhoto_(dataUrl,actor,tipe,now) {
  if(!dataUrl) return "";
  var match=String(dataUrl).match(/^data:(image\/(?:jpeg|png|webp));base64,([A-Za-z0-9+/=]+)$/);
  if(!match) throw new Error("Format foto tidak valid.");
  var bytes=Utilities.base64Decode(match[2]);
  if(bytes.length>2*1024*1024) throw new Error("Ukuran foto maksimal 2 MB.");
  var mime=match[1],ext=mime==="image/png"?"png":(mime==="image/webp"?"webp":"jpg"), folder=DriveApp.getRootFolder();
  folder=getOrCreateFolder_(folder,"Absensi Online");
  folder=getOrCreateFolder_(folder,Utilities.formatDate(now,Session.getScriptTimeZone(),"yyyy"));
  folder=getOrCreateFolder_(folder,Utilities.formatDate(now,Session.getScriptTimeZone(),"MM"));
  folder=getOrCreateFolder_(folder,String(actor.id)+" - "+String(actor.nama).replace(/[\\/:*?"<>|]/g,"_"));
  folder=getOrCreateFolder_(folder,tipe==="MASUK"?"Foto Masuk":"Foto Pulang");
  var blob=Utilities.newBlob(bytes,mime,"ABS-"+actor.id+"-"+Utilities.formatDate(now,Session.getScriptTimeZone(),"yyyyMMdd-HHmmss")+"."+ext);
  return folder.createFile(blob).getId();
}

function getAttendancePhoto(absensiId) {
  var info=ensureAttendanceSchema_(), rows=info.sheet.getDataRange().getValues(), idCol=headerCol_(info.headers,"ID_Absensi"), fileCol=headerCol_(info.headers,"Drive_File_ID");
  for(var i=1;i<rows.length;i++) if(String(rows[i][idCol-1])===String(absensiId)){
    var fileId=String(rows[i][fileCol-1]||"");
    if(!fileId) return {success:false,message:"Foto tidak tersedia."};
    var blob=DriveApp.getFileById(fileId).getBlob();
    return {success:true,mimeType:blob.getContentType(),data:Utilities.base64Encode(blob.getBytes())};
  }
  return {success:false,message:"Data absensi tidak ditemukan."};
}

function saveAttendanceNote(payload,actor) {
  var info=ensureAttendanceSchema_(), rows=info.sheet.getDataRange().getValues(), idCol=headerCol_(info.headers,"ID_Absensi"), noteCol=headerCol_(info.headers,"Catatan");
  for(var i=1;i<rows.length;i++) if(String(rows[i][idCol-1])===String(payload.absensiId)){
    if(actor.role==="admin" && String(rows[i][6])!==String(actor.cabangId)) return {success:false,message:"Admin hanya dapat mengubah catatan absensi cabangnya."};
    info.sheet.getRange(i+1,noteCol).setValue(String(payload.note||"").trim());
    return {success:true,message:"Catatan absensi disimpan."};
  }
  return {success:false,message:"Data absensi tidak ditemukan."};
}

function overrideAttendanceStatus(payload,actor) {
  requireRole_(actor,["owner"]);
  var reason=String(payload.reason||"").trim();
  if(!reason) return {success:false,message:"Alasan perubahan wajib diisi."};
  var info=ensureAttendanceSchema_(), rows=info.sheet.getDataRange().getValues(), h=info.headers;
  var idCol=headerCol_(h,"ID_Absensi"), statusCol=headerCol_(h,"Status_Absensi"), oldCol=headerCol_(h,"Status_Asli"), reasonCol=headerCol_(h,"Alasan_Status"), byCol=headerCol_(h,"Diubah_Oleh"), atCol=headerCol_(h,"Waktu_Diubah");
  for(var i=1;i<rows.length;i++) if(String(rows[i][idCol-1])===String(payload.absensiId)){
    var oldStatus=String(rows[i][statusCol-1]||"HADIR"), newStatus=String(payload.status||"");
    if(["HADIR","ALFA"].indexOf(newStatus)===-1) return {success:false,message:"Status tujuan tidak valid."};
    if(!rows[i][oldCol-1]) info.sheet.getRange(i+1,oldCol).setValue(oldStatus);
    info.sheet.getRange(i+1,statusCol).setValue(newStatus);
    info.sheet.getRange(i+1,reasonCol).setValue(reason);
    info.sheet.getRange(i+1,byCol).setValue(actor.nama+" ("+actor.id+")");
    info.sheet.getRange(i+1,atCol).setValue(new Date());
    var ss=SpreadsheetApp.getActiveSpreadsheet(), audit=ss.getSheetByName("Audit_Absensi");
    if(!audit){audit=ss.insertSheet("Audit_Absensi");audit.appendRow(["ID_Absensi","Status_Sebelumnya","Status_Baru","Alasan_Tampil","Diubah_Oleh","Waktu"]); }
    audit.appendRow([payload.absensiId,oldStatus,newStatus,reason,actor.nama+" ("+actor.id+")",new Date()]);
    return {success:true,message:"Status absensi berhasil diperbarui."};
  }
  return {success:false,message:"Data absensi tidak ditemukan."};
}
