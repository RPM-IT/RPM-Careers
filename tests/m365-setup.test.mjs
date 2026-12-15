import test from 'node:test';
import assert from 'node:assert/strict';
import {sharePointFixture} from './sharepoint-fixture.mjs';
const fixture=await sharePointFixture({admin:'./app/api/integrations/microsoft/route'});
const {admin}=fixture.api;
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
test.after(()=>fixture.close());
