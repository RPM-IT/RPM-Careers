import test from 'node:test';
import assert from 'node:assert/strict';
import {build} from 'esbuild';
import {generateKeyPair,exportJWK,SignJWT} from 'jose';
import {mkdtemp,rm} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join} from 'node:path';
import {pathToFileURL} from 'node:url';
const dir=await mkdtemp(join(tmpdir(),'rpm-ms-auth-'));
const tenant='11111111-1111-4111-8111-111111111111',client='22222222-2222-4222-8222-222222222222',oid='33333333-3333-4333-8333-333333333333';
Object.assign(process.env,{HR_AUTH_PROVIDER:'microsoft',M365_TENANT_ID:tenant,M365_CLIENT_ID:client,M365_CLIENT_SECRET:'test-only-app-secret',HR_SESSION_SECRET:'test-only-session-key-at-least-32-characters',HR_ADMIN_OBJECT_IDS:oid});
globalThis.__msHeaders=new Map();
const plugin={name:'runtime',setup(b){b.onResolve({filter:/^(cloudflare:workers|next\/headers|next\/navigation)$/},a=>({path:a.path,namespace:'mock'}));b.onLoad({filter:/.*/,namespace:'mock'},a=>({contents:a.path==='cloudflare:workers'?'export const env=globalThis.__msEnv':a.path==='next/headers'?'export async function headers(){return globalThis.__msHeaders}':'export function redirect(){throw Error("redirect")}'}));}};
for(const [name,entry] of [['auth','lib/microsoft-auth.ts'],['login','app/api/auth/microsoft/login/route.ts'],['callback','app/api/auth/microsoft/callback/route.ts'],['hr','lib/hr-auth.ts']])await build({entryPoints:[entry],bundle:true,platform:'node',format:'esm',outfile:join(dir,name+'.mjs'),plugins:[plugin]});
const auth=await import(pathToFileURL(join(dir,'auth.mjs'))),login=await import(pathToFileURL(join(dir,'login.mjs'))),callback=await import(pathToFileURL(join(dir,'callback.mjs'))),hr=await import(pathToFileURL(join(dir,'hr.mjs')));
const {privateKey,publicKey}=await generateKeyPair('RS256');const jwk={...await exportJWK(publicKey),kid:'test-key',use:'sig',alg:'RS256'};
const originalFetch=globalThis.fetch;let idToken='',networkCalls=0,accessEntries={},directoryUnavailable=false;
globalThis.fetch=async (input,init)=>{
 networkCalls++;
 const url=new URL(input);
 if(url.pathname.endsWith('/keys'))return Response.json({keys:[jwk]});
 if(url.pathname.endsWith('/token')){
  return init?.body?.get('grant_type')==='client_credentials'
   ?Response.json({access_token:'graph-access'}):Response.json({id_token:idToken});
 }
 if(url.hostname==='graph.microsoft.com'){
  if(directoryUnavailable)return new Response(null,{status:503});
  if(url.pathname.includes(':/sites/'))return Response.json({id:'site'});
  if(url.pathname.endsWith('/lists'))return Response.json({value:[{id:'runtime',displayName:'RecruitmentRuntime'}]});
  if(url.pathname.endsWith('/items'))return Response.json({value:[{id:'1',fields:{Payload1:JSON.stringify(accessEntries)}}]});
 }
 throw Error('Unexpected request');
};
async function flow(returnTo='/hr'){const r=await login.GET(new Request('https://example.com/api/auth/microsoft/login?return_to='+encodeURIComponent(returnTo)));const location=new URL(r.headers.get('Location'));const cookie=r.headers.get('Set-Cookie').split(';')[0];const payload=await auth.verifyAuth(cookie.slice(cookie.indexOf('=')+1),'rpm-hr-flow');return{r,location,cookie,payload};}
async function token(nonce,override={}){return new SignJWT({tid:tenant,oid,nonce,preferred_username:'it@example.com',name:'IT Admin',...override}).setProtectedHeader({alg:'RS256',kid:'test-key'}).setIssuer(`https://login.microsoftonline.com/${tenant}/v2.0`).setAudience(client).setIssuedAt().setExpirationTime('5m').sign(privateKey);}
async function complete(f,state=f.payload.state){return callback.GET(new Request('https://example.com/api/auth/microsoft/callback?code=test-code&state='+encodeURIComponent(state),{headers:{Cookie:f.cookie}}));}
test('Microsoft login fails closed when configuration is missing',async()=>{const secret=process.env.HR_SESSION_SECRET;delete process.env.HR_SESSION_SECRET;assert.equal((await login.GET(new Request('https://example.com/api/auth/microsoft/login'))).status,503);process.env.HR_SESSION_SECRET=secret;});
test('login uses single-tenant code flow, PKCE, state and nonce with secure cookies',async()=>{const f=await flow();assert.equal(f.r.status,302);assert.equal(f.location.hostname,'login.microsoftonline.com');assert.equal(f.location.searchParams.get('response_type'),'code');assert.equal(f.location.searchParams.get('code_challenge_method'),'S256');assert.ok(f.location.searchParams.get('code_challenge'));assert.ok(f.payload.verifier);assert.ok(f.payload.nonce);assert.ok(f.r.headers.get('Set-Cookie').includes('HttpOnly; Secure; SameSite=Lax'));assert.equal(f.location.searchParams.get('redirect_uri'),'https://example.com/api/auth/microsoft/callback');});
test('return path cannot redirect outside the HR routes',async()=>{assert.equal((await flow('https://evil.example')).payload.returnTo,'/hr');assert.equal((await flow('/hr/manage')).payload.returnTo,'/hr/manage');});
test('Microsoft sign-in returns to the admin page and normalizes legacy settings links',async()=>{
 const adminFlow=await flow('/admin');
 assert.equal(adminFlow.payload.returnTo,'/admin');
 assert.equal((await flow('/hr/settings')).payload.returnTo,'/admin');
 idToken=await token(adminFlow.payload.nonce);
 const response=await complete(adminFlow);
 assert.equal(response.status,302);
 assert.equal(response.headers.get('Location'),'/admin');
});
test('wrong state is rejected before token exchange',async()=>{const f=await flow();const before=networkCalls;assert.equal((await complete(f,'wrong')).status,400);assert.equal(networkCalls,before);});
test('correct signed Microsoft identity creates an HR session only for allowed object IDs',async()=>{const f=await flow('/hr/manage');idToken=await token(f.payload.nonce);const r=await complete(f);assert.equal(r.status,302);assert.equal(r.headers.get('Location'),'/hr/manage');const session=r.headers.getSetCookie().find(c=>c.startsWith(auth.HR_COOKIE+'='));assert.ok(session);globalThis.__msHeaders=new Map([['cookie',session.split(';')[0]]]);assert.equal(await hr.canManageCareers(),true);});
test('any company account outside the HR object-ID allowlist is rejected',async()=>{const f=await flow();idToken=await token(f.payload.nonce,{oid:'44444444-4444-4444-8444-444444444444'});const r=await complete(f);assert.equal(r.status,403);assert.ok(!r.headers.getSetCookie().some(c=>c.startsWith(auth.HR_COOKIE+'=')));});
test('wrong nonce, tenant or audience never creates an HR session',async()=>{for(const override of [{nonce:'wrong'},{tid:'other-tenant'},{aud:'other-app'}]){const f=await flow();idToken=await token(f.payload.nonce,override);if(override.aud){idToken=await new SignJWT({tid:tenant,oid,nonce:f.payload.nonce}).setProtectedHeader({alg:'RS256',kid:'test-key'}).setIssuer(`https://login.microsoftonline.com/${tenant}/v2.0`).setAudience('other-app').setExpirationTime('5m').sign(privateKey);}assert.equal((await complete(f)).status,401);}});
test('tampered web session cannot grant HR access',async()=>{globalThis.__msHeaders=new Map([['cookie',auth.HR_COOKIE+'=tampered']]);assert.equal(await hr.canManageCareers(),false);});
test('valid session from a different tenant is rejected',async()=>{const session=await auth.signAuth({oid,tid:'other'},'rpm-hr-session',3600);globalThis.__msHeaders=new Map([['cookie',auth.HR_COOKIE+'='+session]]);assert.equal(await hr.canManageCareers(),false);});
test('removing an object ID revokes access even for an existing valid session',async()=>{const session=await auth.signAuth({oid,tid:tenant},'rpm-hr-session',3600);globalThis.__msHeaders=new Map([['cookie',auth.HR_COOKIE+'='+session]]);process.env.HR_ADMIN_OBJECT_IDS='';assert.equal(await hr.canManageCareers(),false);process.env.HR_ADMIN_OBJECT_IDS=oid;});
test('stored access enables new sign-ins and revokes existing sessions',async()=>{
 const newId='55555555-5555-4555-8555-555555555555';
 accessEntries={[newId]:{role:'hr'}};
 try{
  const f=await flow();
  idToken=await token(f.payload.nonce,{oid:newId});
  const response=await complete(f);
  assert.equal(response.status,302);
  const session=response.headers.getSetCookie().find(c=>c.startsWith(auth.HR_COOKIE+'='));
  globalThis.__msHeaders=new Map([['cookie',session.split(';')[0]]]);
  assert.equal(await hr.canManageCareers(),true);
  accessEntries[newId]={role:'revoked'};
  assert.equal(await hr.canManageCareers(),false);
  accessEntries[oid]={role:'revoked'};
  const oldSession=await auth.signAuth({oid,tid:tenant},'rpm-hr-session',3600);
  globalThis.__msHeaders=new Map([['cookie',auth.HR_COOKIE+'='+oldSession]]);
  assert.equal(await hr.canManageCareers(),false);
 }finally{accessEntries={};}
});
test('a SharePoint outage blocks ordinary HR sessions and preserves owner recovery',async()=>{
 const session=await auth.signAuth({oid,tid:tenant},'rpm-hr-session',3600);
 globalThis.__msHeaders=new Map([['cookie',auth.HR_COOKIE+'='+session]]);
 directoryUnavailable=true;
 try{
  assert.equal(await hr.canManageCareers(),false);
  process.env.M365_SETUP_OBJECT_IDS=oid;
  assert.equal(await hr.canManageCareers(),true);
 }finally{
  directoryUnavailable=false;
  delete process.env.M365_SETUP_OBJECT_IDS;
 }
});
test.after(async()=>{globalThis.fetch=originalFetch;delete globalThis.__msHeaders;await rm(dir,{recursive:true,force:true});});
