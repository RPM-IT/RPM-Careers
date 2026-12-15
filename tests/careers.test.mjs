import test from 'node:test';
import assert from 'node:assert/strict';
import {sharePointFixture} from './sharepoint-fixture.mjs';

const fixture=await sharePointFixture({
 manage:'./app/api/careers/manage/route',publicApi:'./app/api/careers/route',
 files:'./app/api/files/route',store:'./lib/sharepoint-store',applications:'./app/api/applications/route',sample:'./lib/test-application'
});
const {manage,publicApi,files,store,applications,sample}=fixture.api;
const origin='https://rpm.example';
function request(path,method='GET',data,cookie,crossOrigin=origin){
 return new Request(origin+path,{
  method,headers:{Origin:crossOrigin,...(cookie?{Cookie:cookie}:{}),...(data===undefined?{}:{'Content-Type':'application/json'})},
  ...(data===undefined?{}:{body:JSON.stringify(data)})
 });
}
const job={titleTh:'เจ้าหน้าที่ทดสอบ',titleEn:'Test Officer',department:'IT',location:'Phuket',salary:'ตามตกลง',detailsTh:'',detailsEn:''};
let cookie,reference;
test('HR can publish, close and delete jobs directly in SharePoint',async()=>{
 assert.deepEqual((await (await publicApi.GET()).json()).jobs,[]);
 assert.equal((await manage.POST(request('/api/careers/manage','POST',{data:job,status:'open'}))).status,403);
 fixture.identity('test-hr');
 assert.equal((await manage.POST(request('/api/careers/manage','POST',{data:job,status:'open'},undefined,'https://elsewhere.invalid'))).status,403);
 const result=await manage.POST(request('/api/careers/manage','POST',{data:job,status:'open'}));
 assert.equal(result.status,201);
 const {id}=await result.json();
 assert.equal((await (await publicApi.GET()).json()).jobs[0].id,id);
 assert.equal((await manage.PATCH(request('/api/careers/manage','PATCH',{id,data:job,status:'closed'}))).status,200);
 assert.deepEqual((await (await publicApi.GET()).json()).jobs,[]);
 const company={aboutTh:'แนะนำบริษัท',aboutEn:'About the company'};
 assert.equal((await manage.PATCH(request('/api/careers/manage','PATCH',{type:'company',data:company}))).status,200);
 assert.deepEqual((await (await publicApi.GET()).json()).company,company);
 assert.equal((await manage.DELETE(request('/api/careers/manage?id='+id,'DELETE'))).status,200);
 fixture.identity(null);
});

test('drafts are private to the applicant session',async()=>{
 const response=await applications.POST(request('/api/applications','POST',{data:{nameTh:'Candidate'},status:'Draft'}));
 assert.equal(response.status,200);
 cookie=response.headers.get('Set-Cookie').split(';')[0];
 assert.match(response.headers.get('Set-Cookie'),/HttpOnly; Secure/);
 const {id}=await response.json();
 assert.deepEqual(await (await applications.GET(request('/api/applications'))).json(),[]);
 assert.equal((await applications.POST(request('/api/applications','POST',{id,data:{},status:'Draft'}))).status,404);
 const own=await (await applications.GET(request('/api/applications','GET',undefined,cookie))).json();
 assert.equal(own[0].id,id);
 assert.equal(own[0].data.nameTh,'Candidate');
 assert.ok(!('owner' in own[0]));
});

test('a 5 MiB CV uploads in two server-side Graph chunks and is scoped to its owner',async()=>{
 const size=5*1024*1024,chunkSize=320*1024*10;
 const start=await files.POST(request('/api/files','POST',{name:'cv.pdf',type:'application/pdf',size},cookie));
 assert.equal(start.status,201);
 const session=await start.json();
 assert.deepEqual(Object.keys(session),['key']);
 const bytes=Buffer.alloc(size);bytes.write('%PDF-');
 for(let offset=0;offset<size;offset+=chunkSize){
  const path=origin+'/api/files?key='+session.key+'&offset='+offset;
  const body=bytes.subarray(offset,offset+chunkSize);
  if(!offset){
   const denied=await files.POST(new Request(path,{method:'POST',headers:{Origin:origin,'Content-Type':'application/octet-stream',Cookie:'rpm_applicant='+'f'.repeat(64)},body}));
   assert.equal(denied.status,404);
  }
  const response=await files.POST(new Request(path,{method:'POST',headers:{Origin:origin,'Content-Type':'application/octet-stream',Cookie:cookie},body}));
  assert.equal(response.status,200);
  const result=await response.json();
  if(offset)reference=result.file;
  else assert.equal(result.nextOffset,chunkSize);
 }
 assert.equal(reference.size,size);
 assert.equal(fixture.uploadRanges.length,2);
 assert.equal(fixture.largestChunk,chunkSize);
 const path='/api/files?key='+reference.key;
 assert.equal((await files.GET(request(path))).status,404);
 assert.equal((await files.GET(request(path,'GET',undefined,cookie))).status,302);
 const range=await files.GET(new Request(origin+path,{headers:{Range:'bytes=0-31',Cookie:cookie}}));
 assert.equal(range.status,206);
 assert.equal((await range.arrayBuffer()).byteLength,32);
});

test('submission uses the Graph content endpoint if the file has no download URL and sends one receipt',async()=>{
 fixture.omitDownloadUrl=true;
 process.env.M365_RECEIPT_ENABLED='true';
 const data={...sample.fillTestApplication({}),files:[reference],email:'candidate@example.invalid'};
 const invalid=await applications.POST(request('/api/applications','POST',{data:{...data,files:[]},status:'New'},cookie));
 assert.equal(invalid.status,400);
 fixture.failCommit=true;
 const first=await applications.POST(request('/api/applications','POST',{data,status:'New'},cookie));
 assert.equal(first.status,502);
 const {id}=await first.json();
 assert.ok(id);
 assert.equal(fixture.rows.get('Applications').size,0);
 assert.equal(fixture.messages.length,0);
 fixture.failCommit=false;
 const retry=await applications.POST(request('/api/applications','POST',{id,data,status:'New'},cookie));
 assert.equal(retry.status,200);
 assert.equal((await retry.json()).sharePoint,'synced');
 assert.equal(fixture.rows.get('Applications').size,1);
 assert.equal([...fixture.drive.values()].filter(item=>item.fields.DocumentType==='ApplicationPDF').length,1);
 assert.equal(fixture.messages[0].body.message.toRecipients[0].emailAddress.address,data.email);
 assert.equal((await applications.POST(request('/api/applications','POST',{id,data,status:'New'},cookie))).status,200);
 assert.equal(fixture.messages.length,1);
 const record=[...fixture.rows.get('RecruitmentRuntime').values()].find(item=>item.fields.RecordKey==='receipt:'+id);
 assert.equal(JSON.parse(record.fields.Payload1).status,'accepted');
 assert.equal((await applications.GET(request('/api/applications?scope=hr'))).status,403);
 fixture.identity('test-hr');
 const patch=await applications.PATCH(request('/api/applications','PATCH',{id,status:'Interview',note:'HR private note'}));
 assert.equal(patch.status,200);
 const hr=await (await applications.GET(request('/api/applications?scope=hr'))).json();
 assert.equal(hr[0].status,'Interview');
 assert.equal(hr[0].note,'HR private note');
 assert.equal(hr[0].data.files.length,1);
 assert.equal((await files.GET(request('/api/files?key='+hr[0].data.files[0].key))).status,302);
 fixture.identity(null);
 assert.equal((await files.GET(request('/api/files?key='+hr[0].data.files[0].key))).status,404);
 const publicRows=await (await applications.GET(request('/api/applications','GET',undefined,cookie))).json();
 assert.ok(!JSON.stringify(publicRows).includes('HR private note'));
});

test('legacy synced SharePoint records still appear in HR without runtime ownership metadata',async()=>{
 fixture.seed('Applications',{ApplicationKey:'legacy',FullNameTH:'ผู้สมัครเดิม',PositionApplied:'IT',RecruitmentStatus:'New'});
 fixture.seed('ApplicationDetails',{ApplicationKey:'legacy',PersonalJSON:JSON.stringify({dob:'2000-01-01'})});
 fixture.seed('HRNotes',{ApplicationKey:'legacy',NoteText:'Legacy note'});
 fixture.identity('test-hr');
 const rows=await (await applications.GET(request('/api/applications?scope=hr'))).json();
 const legacy=rows.find(row=>row.id==='legacy');
 assert.equal(legacy.data.dob,'2000-01-01');
 assert.equal(legacy.note,'Legacy note');
});
test('daily application numbers remain unique during concurrent creation and old drafts still open',async()=>{
 const create=()=>applications.POST(request('/api/applications','POST',{data:{nameTh:'Concurrent'},status:'Draft'}));
 const firstBatch=await Promise.all(Array.from({length:6},create));
 assert.ok(firstBatch.every(response=>response.status===200));
 const ids=(await Promise.all(firstBatch.map(response=>response.json()))).map(result=>result.id).sort();
 const day=ids[0].slice(0,6);
 assert.match(day,/^\d{6}$/);
 assert.deepEqual(ids.map(id=>id.slice(0,6)),Array(6).fill(day));
 assert.deepEqual(ids.map(id=>Number(id.slice(7))),Array.from({length:6},(_,i)=>Number(ids[0].slice(7))+i));
 const owner=firstBatch[0].headers.get('Set-Cookie').split(';')[0];
 const rows=await (await applications.GET(request('/api/applications','GET',undefined,owner))).json();
 assert.equal(rows.length,1);
 const original=[...fixture.rows.get('RecruitmentRuntime').values()].find(row=>row.fields.RecordKey==='application:'+rows[0].id);
 const legacyId=day+'-72BAA317';
 fixture.seed('RecruitmentRuntime',{...original.fields,RecordKey:'application:'+legacyId,
  Payload1:JSON.stringify({...JSON.parse(original.fields.Payload1),id:legacyId})
 });
 const edited=await applications.POST(request('/api/applications','POST',{id:legacyId,data:{nameTh:'Updated'},status:'Draft'},owner));
 assert.equal(edited.status,200);
 assert.equal((await edited.json()).id,legacyId);
});
test('a missing runtime list leaves published jobs visible and reports an upload outage',async()=>{
 fixture.rows.delete('RecruitmentRuntime');
 store.invalidateSharePointSchema();
 fixture.seed('Jobs',{JobKey:'published-job',Title:'Published job',JobStatus:'Open'});
 const careers=await publicApi.GET();
 assert.equal(careers.status,200);
 assert.equal((await careers.json()).jobs[0].id,'published-job');
 fixture.identity('test-hr');
 assert.equal((await manage.GET(request('/api/careers/manage'))).status,200);
 const upload=await files.POST(request('/api/files','POST',{name:'cv.pdf',type:'application/pdf',size:100}));
 assert.equal(upload.status,503);
 assert.match((await upload.json()).error,/ระบบจัดเก็บไฟล์/);
});
test.after(()=>fixture.close());
