import test from 'node:test';
import assert from 'node:assert/strict';
import {sharePointFixture} from './sharepoint-fixture.mjs';
const fixture=await sharePointFixture({receipts:'./lib/mail-receipts',store:'./lib/sharepoint-store',api:'./app/api/mail/receipts/route'});
const {receipts,store,api}=fixture.api;
const ctx=await store.sharePointContext();
const data={email:'candidate@example.invalid',nameTh:'ทดสอบ',nameEn:'Candidate <script>',position:'Marina',applicationLanguage:'en'};
const now='2026-12-02T03:00:00.000Z';
test('email flag controls automatic queuing',async()=>{
 await receipts.queueReceipt(ctx,'disabled',data,now);
 assert.equal((await receipts.listReceipts(ctx)).length,0);
 assert.equal(await receipts.processReceipt(ctx,'receipt:disabled'),'disabled');
 assert.equal(fixture.messages.length,0);
});
test('an accepted email is persisted and cannot be sent twice',async()=>{
 process.env.M365_RECEIPT_ENABLED='true';
 await receipts.queueReceipt(ctx,'accepted',data,now);
 await receipts.queueReceipt(ctx,'accepted',data,now);
 assert.equal(await receipts.processReceipt(ctx,'receipt:accepted'),'accepted');
 assert.equal(await receipts.processReceipt(ctx,'receipt:accepted'),'not-claimed');
 assert.equal(fixture.messages.length,1);
 assert.equal(fixture.messages[0].body.message.toRecipients[0].emailAddress.address,data.email);
 assert.ok(!fixture.messages[0].body.message.body.content.includes('<script>'));
 const [record]=await receipts.listReceipts(ctx);
 assert.equal(record.status,'accepted');
 assert.ok(!('payload' in record));
});
test('network failure after send becomes unknown and is never resent',async()=>{
 fixture.mailResponse='network';
 await receipts.queueReceipt(ctx,'uncertain',data,now);
 assert.equal(await receipts.processReceipt(ctx,'receipt:uncertain'),'unknown');
 assert.equal(await receipts.processReceipt(ctx,'receipt:uncertain'),'not-claimed');
 assert.equal(fixture.messages.length,2);
});
test('acknowledgment history requires HR access',async()=>{
 assert.equal((await api.GET()).status,403);
 fixture.identity('test-hr');
 const body=await (await api.GET()).json();
 assert.deepEqual(body.receipts.map(x=>x.status).sort(),['accepted','unknown']);
 assert.ok(body.receipts.every(x=>!('payload' in x)));
});
test.after(()=>fixture.close());
