import test from 'node:test';
import assert from 'node:assert/strict';
import {sharePointFixture} from './sharepoint-fixture.mjs';
const fixture=await sharePointFixture({admin:'./app/api/integrations/microsoft/route',access:'./app/api/admin/access/route'});
const {admin,access}=fixture.api;
function request(body,origin='https://rpm.example'){
 return new Request('https://rpm.example/api/integrations/microsoft',{
  method:'POST',headers:{Origin:origin,'Content-Type':'application/json'},body:JSON.stringify(body)
 });
}
test('admin settings require a Microsoft identity in both role lists',async()=>{
 for(const user of [null,'test-hr','outsider']){
  fixture.identity(user);
  assert.equal((await admin.GET()).status,403);
 }
 fixture.identity('test-admin');
 assert.equal((await admin.POST(request({action:'test'},'https://elsewhere.invalid'))).status,403);
 assert.equal((await admin.GET()).status,200);
});
test('Admin can read policy but the Vercel secret is never exposed or editable over HTTP',async()=>{
 const settings={retentionYears:3,privacyNoticeVersion:'2026-12'};
 assert.equal((await admin.POST(request({action:'save-system-settings',settings}))).status,200);
 const response=await admin.GET();
 const body=await response.text();
 assert.deepEqual(JSON.parse(body).systemSettings,settings);
 assert.ok(!body.includes(process.env.M365_CLIENT_SECRET));
 assert.equal((await admin.POST(request({action:'save',secret:'new-secret'}))).status,400);
});
test('connection validation and a test email are separate admin actions',async()=>{
 assert.equal((await admin.POST(request({action:'test'}))).status,200);
 assert.equal(fixture.messages.length,0);
 assert.equal((await admin.POST(request({action:'send-test',recipient:'bad-address'}))).status,400);
 assert.equal((await admin.POST(request({action:'clear-test-data'}))).status,400);
 const result=await admin.POST(request({action:'send-test',recipient:'test@example.invalid'}));
 assert.equal(result.status,200);
 assert.equal(fixture.messages.length,1);
 assert.equal(fixture.messages[0].body.message.toRecipients[0].emailAddress.address,'test@example.invalid');
});
test('admin can still open SharePoint setup when the connection fails',async()=>{
 fixture.failToken=true;
 const response=await admin.GET();
 assert.equal(response.status,200);
 const settings=await response.json();
 assert.equal(settings.secretConfigured,true);
 assert.match(settings.sharePointIssue,/TokenRequestFailed/);
});
test('owners can delegate access and Admins can manage only HR accounts',async()=>{
 fixture.failToken=false;
 const owner='11111111-1111-4111-8111-111111111111';
 const delegate='22222222-2222-4222-8222-222222222222';
 const hr='33333333-3333-4333-8333-333333333333';
 process.env.HR_ADMIN_OBJECT_IDS=owner+','+hr;
 process.env.M365_SETUP_OBJECT_IDS=owner;
 const change=(id,role,origin='https://rpm.example')=>new Request('https://rpm.example/api/admin/access',{
  method:'POST',headers:{Origin:origin,'Content-Type':'application/json'},body:JSON.stringify({id,role,label:'Member'})
 });
 fixture.identity(hr);
 assert.equal((await access.GET()).status,403);
 assert.equal((await access.POST(change(delegate,'admin'))).status,403);
 fixture.identity(owner);
 assert.equal((await access.POST(change(delegate,'admin','https://elsewhere.invalid'))).status,403);
 assert.equal((await access.POST(change(owner,'revoked'))).status,403);
 assert.equal((await access.POST(change(delegate,'admin'))).status,200);
 fixture.identity(delegate);
 const settings=await (await access.GET()).json();
 assert.equal(settings.canAssignAdmin,false);
 assert.equal(settings.members.find(member=>member.id===owner).editable,false);
 assert.equal((await access.POST(change(delegate,'revoked'))).status,403);
 assert.equal((await access.POST(change(hr,'admin'))).status,403);
 assert.equal((await access.POST(change(hr,'revoked'))).status,200);
 assert.equal((await (await access.GET()).json()).members.find(member=>member.id===hr).role,'revoked');
 assert.equal((await admin.POST(request({action:'clear-test-data',confirmation:'DELETE_TEST_APPLICATIONS'}))).status,403);
 assert.equal((await access.POST(change(hr,'hr'))).status,200);
});
test.after(()=>fixture.close());
