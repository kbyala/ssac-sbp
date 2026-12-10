import {test} from 'node:test';
import assert from 'node:assert/strict';
import {createBackend,valid} from './gas-harness.mjs';
test('registration persists normalized data and prevents duplicate phones and emails',()=>{const b=createBackend();const result=b.call('registerMember',[{...valid,phone:'081-234-5678'}]);assert.match(result.id,/^SSAC-/);assert.equal(result.status,'รอตรวจสอบ');assert.throws(()=>b.call('registerMember',[valid]),/มีใบสมัครแล้ว/);assert.throws(()=>b.call('registerMember',[{...valid,phone:'0899999999',email:'TEST@example.com'}]),/มีใบสมัครแล้ว/);const {token}=b.call('login',['123456']);const rows=b.call('listMembers',[token]);assert.equal(rows.length,1);assert.equal(rows[0].phone,'0812345678');assert.ok(rows[0].consentAt)});
test('all admin reads and writes require a valid server session',()=>{const b=createBackend();assert.throws(()=>b.call('listMembers',['fake']),/เข้าสู่ระบบ/);assert.throws(()=>b.call('reviewMember',['fake','id','อนุมัติ','']),/เข้าสู่ระบบ/);assert.throws(()=>b.call('login',['wrong']),/ไม่ถูกต้อง/);const {token}=b.call('login',['123456']);b.call('logout',[token]);assert.throws(()=>b.call('listMembers',[token]),/เข้าสู่ระบบ/)});
test('review records status and note and rejects invalid transitions',()=>{const b=createBackend();const {id}=b.call('registerMember',[valid]);const {token}=b.call('login',['123456']);assert.throws(()=>b.call('reviewMember',[token,id,'ไม่อนุมัติ','']),/เหตุผล/);assert.throws(()=>b.call('reviewMember',[token,id,'invalid','']),/สถานะ/);b.call('reviewMember',[token,id,'อนุมัติ','ตรวจสอบแล้ว']);const row=b.call('listMembers',[token])[0];assert.equal(row.status,'อนุมัติ');assert.equal(row.note,'ตรวจสอบแล้ว');assert.ok(row.reviewedAt);assert.throws(()=>b.call('reviewMember',[token,'missing','อนุมัติ','']),/ไม่พบ/)});
test('validates consent, required fields, email, phone, date and enum values',()=>{for(const patch of [{consent:false},{firstName:''},{email:'x'},{phone:'555'},{birthDate:'2025-02-30'},{birthDate:'2099-01-01'},{type:'bad'},{province:'bad'},{address:'x'.repeat(1001)}]){const b=createBackend();assert.throws(()=>b.call('registerMember',[{...valid,...patch}]),undefined,JSON.stringify(patch));assert.equal(b.data.length,0)}});
test('formula-like text is escaped at the spreadsheet boundary',()=>{const b=createBackend();assert.equal(b.context.safeCell_('=IMPORTXML("x")'),"'=IMPORTXML(\"x\")");assert.equal(b.context.safeCell_('+123'),"'+123");});
test('repeated incorrect passwords are rate limited',()=>{const b=createBackend();for(let i=0;i<15;i++)assert.throws(()=>b.call('login',['bad']),/ไม่ถูกต้อง/);assert.throws(()=>b.call('login',['123456']),/5 นาที/)});
test('HTTP API returns envelopes, protects admin actions, and blocks private helpers',()=>{const b=createBackend();const post=request=>JSON.parse(b.call('doPost',[{postData:{contents:JSON.stringify(request)}}]).text);assert.equal(post({method:'setup',args:[]}).ok,false);assert.equal(post({method:'toString',args:[]}).ok,false);assert.equal(post({method:'listMembers',args:['fake']}).ok,false);const registered=post({method:'registerMember',args:[valid]});assert.equal(registered.ok,true);const login=post({method:'login',args:['123456']});assert.equal(login.ok,true);assert.equal(post({method:'listMembers',args:[login.data.token]}).data.length,1);assert.equal(JSON.parse(b.call('doPost',[{}]).text).ok,false);});
test('blank emails are optional and do not collide across applicants',()=>{const b=createBackend();b.call('registerMember',[{...valid,email:''}]);b.call('registerMember',[{...valid,phone:'0898765432',email:'  '}]);b.call('registerMember',[{...valid,phone:'0891234567',email:undefined}]);const {token}=b.call('login',['123456']);const rows=b.call('listMembers',[token]);assert.equal(rows.length,3);assert.ok(rows.every(r=>r.email===''));assert.throws(()=>b.call('registerMember',[{...valid,email:''}]),/มีใบสมัครแล้ว/);});
test('only authenticated admins can delete a specific member without affecting other rows',()=>{const b=createBackend();const first=b.call('registerMember',[valid]);const second=b.call('registerMember',[{...valid,phone:'0891111111',email:'other@example.com'}]);assert.throws(()=>b.call('deleteMember',['fake',first.id]),/เข้าสู่ระบบ/);const {token}=b.call('login',['123456']);assert.throws(()=>b.call('deleteMember',[token,'']),/เลขที่/);assert.throws(()=>b.call('deleteMember',[token,'missing']),/ไม่พบ/);const response=JSON.parse(b.call('doPost',[{postData:{contents:JSON.stringify({method:'deleteMember',args:[token,first.id]})}}]).text);assert.equal(response.ok,true);const rows=b.call('listMembers',[token]);assert.equal(rows.length,1);assert.equal(rows[0].id,second.id);assert.equal(b.data[0][0],'เลขที่ใบสมัคร');assert.throws(()=>b.call('deleteMember',[token,first.id]),/ไม่พบ/);b.call('logout',[token]);assert.throws(()=>b.call('deleteMember',[token,second.id]),/เข้าสู่ระบบ/);});
const smallPhoto='data:image/jpeg;base64,'+Buffer.from([255,216,255,224,0,2,255,217]).toString('base64');
test('photos save to configured folder and only admins can read the linked image',()=>{const b=createBackend();const {id}=b.call('registerMember',[{...valid,photo:smallPhoto}]);assert.equal(b.files.size,1);assert.throws(()=>b.call('getMemberPhoto',['invalid',id]),/เข้าสู่ระบบ/);const {token}=b.call('login',['123456']);const member=b.call('listMembers',[token])[0];assert.ok(member.photoId);assert.equal(b.call('getMemberPhoto',[token,id]).photo,smallPhoto);assert.throws(()=>b.call('getMemberPhoto',[token,'missing']),/ไม่พบ/);assert.throws(()=>b.call('registerMember',[{...valid,photo:smallPhoto}]),/มีใบสมัครแล้ว/);assert.equal(b.files.size,1);});
test('legacy sheet migration appends photo column without changing existing member cells',()=>{const b=createBackend();b.call('registerMember',[valid]);const old=b.data.map(row=>row.slice(0,21));b.data.forEach(row=>row.splice(21));const {token}=b.call('login',['123456']);const member=b.call('listMembers',[token])[0];assert.equal(member.photoId,'');assert.deepEqual(b.data.map(row=>row.slice(0,21)),old);assert.equal(b.data[0][21],'รหัสไฟล์รูปสมาชิก');assert.equal(b.call('getMemberPhoto',[token,member.id]).photo,null);});
test('bad and oversized photo payloads are rejected before Drive writes',()=>{for(const photo of ['data:image/png;base64,abcd','data:image/jpeg;base64,abcd','data:image/jpeg;base64,'+'A'.repeat(350000),{id:'external-drive-file'}]){const b=createBackend();assert.throws(()=>b.call('registerMember',[{...valid,photo}]));assert.equal(b.files.size,0);assert.equal(b.data.length,0);}});
test('failed sheet write trashes an unlinked new upload',()=>{const b=createBackend();b.setFailWrite(true);assert.throws(()=>b.call('registerMember',[{...valid,photo:smallPhoto}]),/write failed/);assert.equal([...b.files.values()][0].trashed,true);});
test('member deletion trashes only its linked photo and requires authentication',()=>{
 const b=createBackend();const first=b.call('registerMember',[{...valid,photo:smallPhoto}]);
 const second=b.call('registerMember',[{...valid,phone:'0891111111',email:'other@example.com',photo:smallPhoto}]);
 const [photo,other]=[...b.files.values()];
 assert.throws(()=>b.call('deleteMember',['fake',first.id]),/เข้าสู่ระบบ/);assert.equal(photo.trashed,false);
 const {token}=b.call('login',['123456']);b.call('deleteMember',[token,first.id]);
 assert.equal(photo.trashed,true);assert.equal(other.trashed,false);assert.equal(b.call('listMembers',[token])[0].id,second.id);
});
test('Drive failure preserves member; already trashed photo permits retry',()=>{
 const b=createBackend();const {id}=b.call('registerMember',[{...valid,photo:smallPhoto}]);const {token}=b.call('login',['123456']);
 const file=[...b.files.values()][0];file.setTrashed=()=>{throw new Error('Drive denied')};
 assert.throws(()=>b.call('deleteMember',[token,id]),/Drive denied/);assert.equal(b.call('listMembers',[token]).length,1);
 file.trashed=true;b.call('deleteMember',[token,id]);assert.equal(b.call('listMembers',[token]).length,0);
});
test('missing, out-of-folder and shared photos block deletion without losing the row',()=>{
 for(const mode of ['missing','outside','shared']){
  const b=createBackend();const {id}=b.call('registerMember',[{...valid,photo:smallPhoto}]);const {token}=b.call('login',['123456']);
  const file=[...b.files.values()][0];
  if(mode==='missing')b.files.clear();
  if(mode==='outside')file.getParents=()=>({hasNext:()=>false});
  if(mode==='shared'){b.call('registerMember',[{...valid,phone:'0891111111',email:'other@example.com'}]);b.data[2][21]=b.data[1][21];}
  assert.throws(()=>b.call('deleteMember',[token,id]));assert.equal(file.trashed,false);assert.ok(b.call('listMembers',[token]).some(r=>r.id===id));
 }
});
test('gender and Drive links persist; setup backfills legacy links without changing existing fields',()=>{
 const b=createBackend();b.call('registerMember',[{...valid,gender:'หญิง',photo:smallPhoto}]);
 const photoId=b.data[1][21];assert.equal(b.data[1][22],'หญิง');assert.equal(b.data[1][23],`https://drive.google.com/file/d/${photoId}/view`);
 b.data.forEach(row=>row.splice(22));const old=b.data.map(row=>row.slice());
 old[1][6]='1 มกราคม 2523';b.call('setup');assert.deepEqual(b.data.map(row=>row.slice(0,22)),old);assert.equal(b.data[1][22],undefined);assert.equal(b.data[1][23],`https://drive.google.com/file/d/${photoId}/view`);
 b.call('setup');assert.equal(b.data.length,2);
 assert.throws(()=>b.call('registerMember',[{...valid,gender:'bad'}]),/เพศ/);
});

test('Buddhist birth dates store as text and legacy conversion is idempotent',()=>{
 const b=createBackend();b.call('registerMember',[{...valid,birthDate:'2000-02-29'}]);assert.equal(b.data[1][6],'29 กุมภาพันธ์ 2543');
 b.data[1][6]='1980-01-01';b.call('setup');assert.equal(b.data[1][6],'1 มกราคม 2523');b.call('setup');assert.equal(b.data[1][6],'1 มกราคม 2523');
 assert.equal(b.call('buddhistBirthDate_',['2001-02-29']),'2001-02-29');
});
test('simplified applications accept omitted retired fields and reject honorary membership',()=>{
 const b=createBackend();const input={...valid};for(const key of ['birthDate','address','workAddress','workPhone'])delete input[key];
 b.call('registerMember',[input]);const {token}=b.call('login',['123456']);const member=b.call('listMembers',[token])[0];for(const key of ['birthDate','address','workAddress','workPhone'])assert.equal(member[key],'');
 assert.throws(()=>b.call('registerMember',[{...input,type:'กิตติมศักดิ์',phone:'0891111111'}]),/ประเภทสมาชิก/);
});
