const CONFIG = {
  spreadsheetId: '1Af8RyUS4J7CFW7a2JiuVXU-42cX9u2JpHltSiFENFzU',
  sheetName: 'สมาชิก_ปัจจุบัน',
  legacySheetName: 'สมาชิก',
  profileFolderId: '1HufDunvxpecOzwsi04bNYA0ja_7FiJNG',
  passwordHash: '9c5ccedb3652bbb98260f164dc2cf54c0c8a823ced24290251b5958e16c23f5c'
};
const LEGACY_LABELS = ['เลขที่ใบสมัคร','วันที่สมัคร','ประเภทสมาชิก','คำนำหน้า','ชื่อ','นามสกุล','วันเกิด','ที่อยู่ปัจจุบัน','โทรศัพท์','อีเมล','LINE ID','ตำแหน่ง','สังกัด','สถานที่ทำงาน','ที่อยู่ที่ทำงาน','โทรศัพท์ที่ทำงาน','จังหวัด','สถานะ','หมายเหตุผู้ตรวจสอบ','วันที่ตรวจสอบ','วันที่ยินยอม','รหัสไฟล์รูปสมาชิก','เพศ','ลิงก์รูปสมาชิก'];
const FIELDS = ["id", "createdAt", "type", "prefix", "firstName", "lastName", "gender", "phone", "lineId", "position", "school", "affiliation", "province", "status", "note", "reviewedAt", "consentAt", "photoId", "photoUrl"];
const LABELS = ["เลขที่ใบสมัคร", "วันที่สมัคร", "ประเภทสมาชิก", "คำนำหน้า", "ชื่อ", "นามสกุล", "เพศ", "โทรศัพท์", "LINE ID", "ตำแหน่ง", "สถานที่ทำงาน", "สังกัด", "จังหวัด", "สถานะ", "หมายเหตุผู้ตรวจสอบ", "วันที่ตรวจสอบ", "วันที่ยินยอม", "รหัสไฟล์รูปสมาชิก", "ลิงก์รูปสมาชิก"];
function doGet() { return json_({ok:true, service:'SSAC membership API',photoUpload:true}); }
function json_(value) { return ContentService.createTextOutput(JSON.stringify(value)).setMimeType(ContentService.MimeType.JSON); }
// GitHub Pages sends a simple text/plain POST; ContentService returns JSON via Google's redirect.
function doPost(event) {
  try {
    const body=event&&event.postData&&event.postData.contents;
    if(typeof body!=='string'||body.length>380000) throw new Error('ข้อมูลคำขอไม่ถูกต้อง');
    const request=JSON.parse(body);
    const handlers={registerMember:registerMember,login:login,logout:logout,listMembers:listMembers,reviewMember:reviewMember,deleteMember:deleteMember,getMemberPhoto:getMemberPhoto,getCapabilities:getCapabilities};
    if(!Object.prototype.hasOwnProperty.call(handlers,request.method)||!Array.isArray(request.args)) throw new Error('ไม่พบคำสั่ง');
    return json_({ok:true,data:handlers[request.method].apply(null,request.args)});
  } catch(error) { return json_({ok:false,error:error.message||'ไม่สามารถดำเนินการได้'}); }
}
// Run setup after deploying this version. The original sheet is retained as a backup.
function setup() {
  const lock=LockService.getScriptLock();lock.waitLock(30000);
  try {
    DriveApp.getFolderById(CONFIG.profileFolderId).getName();
    const book=SpreadsheetApp.openById(CONFIG.spreadsheetId);
    if(book.getSheetByName(CONFIG.sheetName)){sheet_();return;}
    const legacy=book.getSheetByName(CONFIG.legacySheetName);
    let converted=[];
    if(legacy&&legacy.getLastRow()){
      const width=legacy.getLastColumn();
      const values=legacy.getRange(1,1,legacy.getLastRow(),width).getDisplayValues();
      const headers=values[0];
      if(![21,22,23,24].includes(width)||headers.some((h,i)=>h!==LEGACY_LABELS[i])) throw new Error('หัวตารางเดิมไม่ตรงกับระบบ กรุณาตรวจสอบก่อนย้ายข้อมูล');
      const ids=new Set();
      converted=values.slice(1).filter(row=>row.some(v=>v!=='')).map(row=>{
        if(!row[0]||ids.has(row[0])) throw new Error('เลขที่ใบสมัครเดิมว่างหรือซ้ำ กรุณาตรวจสอบก่อนย้ายข้อมูล');
        ids.add(row[0]);
        return LABELS.map(label=>{
          if(label==='ลิงก์รูปสมาชิก')return photoUrl_(row[headers.indexOf('รหัสไฟล์รูปสมาชิก')]||'');
          const index=headers.indexOf(label);return index<0?'':row[index];
        });
      });
    }
    // Build and verify a staging sheet before making it the active database.
    const staged=book.insertSheet('กำลังย้าย_'+Utilities.getUuid().slice(0,8));
    try {
      initializeSheet_(staged);
      if(converted.length)staged.getRange(2,1,converted.length,FIELDS.length).setNumberFormat('@').setValues(converted.map(row=>row.map(safeCell_)));
      SpreadsheetApp.flush();
      const actual=converted.length?staged.getRange(2,1,converted.length,FIELDS.length).getDisplayValues():[];
      if(JSON.stringify(actual)!==JSON.stringify(converted))throw new Error('ตรวจสอบข้อมูลหลังย้ายไม่ผ่าน');
      staged.setName(CONFIG.sheetName);
    } catch(error){book.deleteSheet(staged);throw error;}
  } finally {lock.releaseLock();}
}
function photoUrl_(id) { return id?'https://drive.google.com/file/d/'+encodeURIComponent(id)+'/view':''; }
function getCapabilities() { return {photoUpload:true}; }
function initializeSheet_(sheet){
  sheet.getRange(1,1,1,LABELS.length).setValues([LABELS]).setFontWeight('bold').setBackground('#123e35').setFontColor('#ffffff');
  sheet.setFrozenRows(1);
}
function sheet_() {
  const book=SpreadsheetApp.openById(CONFIG.spreadsheetId);
  let sheet=book.getSheetByName(CONFIG.sheetName);
  if(!sheet){
    if(book.getSheetByName(CONFIG.legacySheetName))throw new Error('กรุณารัน setup เพื่อย้ายฐานข้อมูลให้ตรงกับฟอร์มปัจจุบัน');
    sheet=book.insertSheet(CONFIG.sheetName);initializeSheet_(sheet);
  }
  const headers=sheet.getRange(1,1,1,LABELS.length).getDisplayValues()[0];
  if(sheet.getLastColumn()!==LABELS.length||headers.join('|')!==LABELS.join('|'))throw new Error('หัวตารางสมาชิกไม่ตรงกับระบบ กรุณาติดต่อผู้ดูแล');
  return sheet;
}
function hash_(value) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,value,Utilities.Charset.UTF_8).map(b=>('0'+((b+256)%256).toString(16)).slice(-2)).join('');
}
function login(password) {
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const cache=CacheService.getScriptCache();
    const attempts=Number(cache.get('loginAttempts')||0);
    if(attempts>=15) throw new Error('ลองเข้าสู่ระบบหลายครั้งเกินไป กรุณารอ 5 นาที');
    const expected=PropertiesService.getScriptProperties().getProperty('ADMIN_PASSWORD_HASH')||CONFIG.passwordHash;
    if(typeof password!=='string'||hash_('ssac-sbp-admin-v1:'+password)!==expected){
      cache.put('loginAttempts',String(attempts+1),300); throw new Error('รหัสผ่านไม่ถูกต้อง');
    }
    cache.remove('loginAttempts');
    const token=Utilities.getUuid()+Utilities.getUuid();
    cache.put('session:'+hash_(token),'admin',3600);
    return {token:token};
  } finally {lock.releaseLock();}
}
function auth_(token) {
  if(typeof token!=='string'||!CacheService.getScriptCache().get('session:'+hash_(token))) throw new Error('กรุณาเข้าสู่ระบบอีกครั้ง');
}
function logout(token) { if(typeof token==='string') CacheService.getScriptCache().remove('session:'+hash_(token)); return true; }
function clean_(value,max) {
  const s=typeof value==='string'?value.trim():'';
  if(s.length>(max||200)) throw new Error('ข้อมูลยาวเกินกำหนด');
  return s;
}
function validate_(input) {
  if(!input||input.consent!==true) throw new Error('กรุณายินยอมให้ใช้ข้อมูลเพื่อจัดการสมาชิก');
  const data={gender:clean_(input.gender,20)};
  if(data.gender&&!['ชาย','หญิง'].includes(data.gender)) throw new Error('เพศไม่ถูกต้อง');
  FIELDS.slice(2,13).forEach(k=>data[k]=clean_(input[k],200));
  ['type','prefix','firstName','lastName','phone','position','affiliation','school','province'].forEach(k=>{if(!data[k]) throw new Error('กรุณากรอกข้อมูลที่จำเป็นให้ครบ');});
  if(!['สามัญ','สมทบ'].includes(data.type)) throw new Error('ประเภทสมาชิกไม่ถูกต้อง');
  if(!['ยะลา','ปัตตานี','นราธิวาส'].includes(data.province)) throw new Error('จังหวัดไม่ถูกต้อง');
  data.phone=data.phone.replace(/[\s-]/g,'');
  if(!/^0\d{8,9}$/.test(data.phone)) throw new Error('หมายเลขโทรศัพท์ไม่ถูกต้อง');
  return data;
}
function safeCell_(value) { return /^[=+\-@']/.test(String(value))?"'"+value:value; }
function rows_(sheet) {
  if(sheet.getLastRow()<2) return [];
  return sheet.getRange(2,1,sheet.getLastRow()-1,FIELDS.length).getDisplayValues().map(row=>Object.fromEntries(FIELDS.map((k,i)=>[k,row[i]])));
}
function registerMember(input) {
  const data=validate_(input);
  const photoBytes=photoBytes_(input.photo);
  const lock=LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const sheet=sheet_();
    if(rows_(sheet).some(r=>r.phone===data.phone)) throw new Error('โทรศัพท์นี้มีใบสมัครแล้ว กรุณาติดต่อผู้ดูแล');
    data.id='SSAC-'+Utilities.getUuid().slice(0,8).toUpperCase();
    data.createdAt=new Date().toISOString();data.consentAt=data.createdAt;data.status='รอตรวจสอบ';
    let photoFile=null;
    if(photoBytes){
      photoFile=DriveApp.getFolderById(CONFIG.profileFolderId).createFile(Utilities.newBlob(photoBytes,'image/jpeg',data.id+'.jpg'));
      data.photoId=photoFile.getId();
      data.photoUrl=photoUrl_(data.photoId);
    }
    try {
      const range=sheet.getRange(sheet.getLastRow()+1,1,1,FIELDS.length);
      range.setNumberFormat('@').setValues([FIELDS.map(k=>safeCell_(data[k]||''))]);
    } catch(error) {
      // Only remove a new upload when the sheet confirms it was not linked.
      if(photoFile){try{if(!rows_(sheet).some(r=>r.photoId===data.photoId))photoFile.setTrashed(true);}catch(cleanupError){console.error('Photo cleanup could not be verified');}}
      throw error;
    }
    SpreadsheetApp.flush();
    return {id:data.id,status:data.status};
  } finally {lock.releaseLock();}
}
function listMembers(token) { auth_(token); return rows_(sheet_()).reverse(); }
function reviewMember(token,id,status,note) {
  auth_(token);
  if(!['รอตรวจสอบ','อนุมัติ','ไม่อนุมัติ'].includes(status)) throw new Error('สถานะไม่ถูกต้อง');
  note=clean_(note,1000);
  if(status==='ไม่อนุมัติ'&&!note) throw new Error('กรุณาระบุเหตุผลที่ไม่อนุมัติ');
  const lock=LockService.getScriptLock();lock.waitLock(10000);
  try {
    const sheet=sheet_();const index=rows_(sheet).findIndex(r=>r.id===id);
    if(index<0) throw new Error('ไม่พบใบสมัคร');
    sheet.getRange(index+2,FIELDS.indexOf('status')+1,1,3).setNumberFormat('@').setValues([[status,safeCell_(note),new Date().toISOString()]]);
    SpreadsheetApp.flush(); return {ok:true};
  } finally {lock.releaseLock();}
}

function deleteMember(token,id) {
  auth_(token);
  if(typeof id!=='string'||!id.trim()) throw new Error('เลขที่ใบสมัครไม่ถูกต้อง');
  const lock=LockService.getScriptLock();lock.waitLock(10000);
  try {
    auth_(token);
    const sheet=sheet_();const members=rows_(sheet);const index=members.findIndex(r=>r.id===id);
    if(index<0) throw new Error('ไม่พบสมาชิก รายการอาจถูกลบไปแล้ว');
    const member=members[index];
    // Trash first so a Drive failure preserves the member and its photo reference.
    // Already-trashed photos allow retry after a previous sheet deletion failure.
    if(member.photoId){
      const file=DriveApp.getFileById(member.photoId);
      const parents=file.getParents();let inFolder=false;
      while(parents.hasNext()){if(parents.next().getId()===CONFIG.profileFolderId)inFolder=true;}
      if(!inFolder) throw new Error('รูปสมาชิกไม่ได้อยู่ในโฟลเดอร์ profile ไม่สามารถลบสมาชิกได้');
      if(members.some((other,i)=>i!==index&&other.photoId===member.photoId)) throw new Error('รูปนี้เชื่อมกับสมาชิกอื่น ไม่สามารถลบสมาชิกได้');
      if(!file.isTrashed()) file.setTrashed(true);
    }
    sheet.deleteRow(index+2);
    SpreadsheetApp.flush();
    return {ok:true,id:id};
  } finally {lock.releaseLock();}
}

// Accept only bounded JPEG data produced by the form. Never accept client-supplied Drive IDs.
function photoBytes_(photo) {
  if(photo===undefined||photo===null||photo==='') return null;
  if(typeof photo!=='string'||photo.length>341360||!/^data:image\/jpeg;base64,[A-Za-z0-9+/]+={0,2}$/.test(photo)) throw new Error('รูปต้องเป็น JPEG ขนาดไม่เกิน 250 KB');
  let bytes;
  try{bytes=Utilities.base64Decode(photo.slice(23));}catch(error){throw new Error('ข้อมูลรูปภาพไม่ถูกต้อง');}
  const u=i=>(bytes[i]+256)%256;
  if(bytes.length<4||bytes.length>256000||u(0)!==255||u(1)!==216||u(bytes.length-2)!==255||u(bytes.length-1)!==217) throw new Error('ข้อมูลรูป JPEG ไม่ถูกต้องหรือขนาดเกิน 250 KB');
  return bytes;
}
function getMemberPhoto(token,id) {
  auth_(token);
  const member=rows_(sheet_()).find(r=>r.id===id);
  if(!member) throw new Error('ไม่พบสมาชิก');
  if(!member.photoId) return {photo:null};
  const file=DriveApp.getFileById(member.photoId);
  const parents=file.getParents();let inFolder=false;
  while(parents.hasNext()){if(parents.next().getId()===CONFIG.profileFolderId)inFolder=true;}
  if(!inFolder||file.isTrashed()||file.getMimeType()!=='image/jpeg'||file.getSize()>256000) throw new Error('ไม่สามารถเปิดรูปสมาชิกได้');
  return {photo:'data:image/jpeg;base64,'+Utilities.base64Encode(file.getBlob().getBytes())};
}
