import {build} from 'esbuild';
import {mkdtemp,rm} from 'node:fs/promises';
import {tmpdir} from 'node:os';
import {join} from 'node:path';
import {pathToFileURL} from 'node:url';
import assert from 'node:assert/strict';

const names=['Applications','ApplicationDetails','ApplicationDocuments','ApplicationEvents','Jobs','HRNotes','RecruitmentRuntime'];
const now='2026-12-02T00:00:00.000Z';
const graphFailure=(status,code)=>Response.json({error:{code}},{status});

export async function sharePointFixture(entries){
 const dir=await mkdtemp(join(tmpdir(),'rpm-sharepoint-'));
 process.env.M365_TENANT_ID='11111111-1111-4111-8111-111111111111';
 process.env.M365_CLIENT_ID='22222222-2222-4222-8222-222222222222';
 process.env.M365_CLIENT_SECRET='local-test-only';
 process.env.HR_ADMIN_OBJECT_IDS='test-admin,test-hr';
 process.env.M365_SETUP_OBJECT_IDS='test-admin';
 process.env.M365_SENDER_EMAIL='sender@example.invalid';
 process.env.M365_RECEIPT_ENABLED='false';
 const plugin={name:'hr-fixture',setup(b){
  b.onResolve({filter:/hr-auth$/},()=>({path:'hr',namespace:'mock'}));
  b.onLoad({filter:/^hr$/,namespace:'mock'},()=>({contents:`
   export async function getHRUser(){return globalThis.__rpmHR;}
   export async function canManageCareers(){return !!globalThis.__rpmHR;}
  `}));
 }};
 const sources=Object.entries(entries).map(([name,path])=>`export * as ${name} from '${path}';`).join('\n');
 const target=join(dir,'fixture.mjs');
 await build({stdin:{contents:sources,resolveDir:process.cwd()},bundle:true,platform:'node',format:'esm',outfile:target,plugins:[plugin]});
 const api=await import(pathToFileURL(target));
 const rows=new Map(names.map(name=>[name,new Map()]));
 const drive=new Map(),folders=new Map(),sessions=new Map();
 const messages=[];
 let counter=0;
 const fixture={api,rows,drive,messages,mailResponse:202,failCommit:false,failToken:false,failAuditStart:false,failPolicyWrite:false,omitDownloadUrl:false,largestChunk:0,uploadRanges:[]};
 const entry=(fields,id=String(++counter))=>({id,eTag:'"1"',createdDateTime:now,lastModifiedDateTime:now,fields});
 const original=globalThis.fetch;
 globalThis.fetch=async(input,init={})=>{
  const url=new URL(input),method=init.method??'GET';
  const data=()=>JSON.parse(init.body);
  if(url.hostname==='login.microsoftonline.com'){
   return fixture.failToken?graphFailure(401,'TokenRejected'):Response.json({access_token:'mock-token'});
  }
  if(url.hostname==='files.sharepoint.com'){
   if(url.pathname.startsWith('/upload/')){
    assert.equal(method,'PUT');
    const session=sessions.get(url.pathname.split('/').at(-1));
    const range=new Headers(init.headers).get('Content-Range');
    const [,start,end,total]=/^bytes (\d+)-(\d+)\/(\d+)$/.exec(range).map(Number);
    const bytes=new Uint8Array(init.body);
    fixture.largestChunk=Math.max(fixture.largestChunk,bytes.length);
    fixture.uploadRanges.push(range);
    assert.equal(start,session.bytes.length);
    assert.equal(bytes.length,end-start+1);
    session.bytes=Buffer.concat([session.bytes,bytes]);
    if(end+1<total)return Response.json({nextExpectedRanges:[`${end+1}-`]}, {status:202});
    const item={id:'file-'+(++counter),size:total,bytes:session.bytes,file:{mimeType:'application/pdf'},fields:{}};
    drive.set(item.id,item);
    return Response.json({id:item.id,size:total},{status:201});
   }
   const item=drive.get(url.pathname.split('/').at(-1));
   const range=new Headers(init.headers).get('Range');
   if(!range)return new Response(item.bytes,{headers:{'Content-Type':item.file.mimeType}});
   const [,start,last]=/^bytes=(\d+)-(\d+)$/.exec(range).map(Number);
   const end=Math.min(last,item.size-1);
   return new Response(item.bytes.subarray(start,end+1),{status:206,headers:{'Content-Range':`bytes ${start}-${end}/${item.size}`,'Content-Type':item.file.mimeType}});
  }
  assert.equal(url.origin,'https://graph.microsoft.com');
  const path=decodeURIComponent(url.pathname.slice('/v1.0'.length));
  if(path.endsWith('/sendMail')){
   messages.push({path,body:data()});
   if(fixture.mailResponse==='network')throw Error('unknown mail outcome');
   return new Response(null,{status:fixture.mailResponse});
  }
  if(/^\/sites\/[^/]+:\/sites\//.test(path))return Response.json({id:'site'});
  if(path==='/sites/site/lists')return Response.json({value:Array.from(rows.keys(),id=>({id,displayName:id}))});
  if(path==='/sites/site/lists/ApplicationDocuments/drive')return Response.json({id:'drive'});
  const listPath=/^\/sites\/site\/lists\/([^/]+)\/items(?:\/([^/]+))?(\/fields)?$/.exec(path);
  if(listPath){
   const [,name,id]=listPath;
   const list=rows.get(name);
   if(method==='GET'){
    let values=[...list.values()];
    if(name==='ApplicationDocuments')values=[...drive.values()].map(item=>({...entry(item.fields,item.id),driveItem:{id:item.id,size:item.size,file:item.file}}));
    const filter=url.searchParams.get('$filter');
    if(filter){
     const [,key,value]=/^fields\/(\w+) eq '(.*)'$/.exec(filter);
     values=values.filter(row=>row.fields[key]===value.replaceAll("''","'"));
    }
    return Response.json({value:values});
   }
   if(method==='POST'){
    const row=entry(data().fields);
    if(fixture.failAuditStart&&String(row.fields.RecordGroup).startsWith('admin-audit:'))return graphFailure(503,'Unavailable');
    if(fixture.failPolicyWrite&&row.fields.RecordKey==='settings:policy')return graphFailure(503,'Unavailable');
    if(name==='Applications'&&fixture.failCommit)return graphFailure(503,'Unavailable');
    const index={Applications:'ApplicationKey',Jobs:'JobKey',RecruitmentRuntime:'RecordKey'}[name];
    if(index&&[...list.values()].some(other=>other.fields[index]===row.fields[index]))return graphFailure(409,'DuplicateValue');
    list.set(row.id,row);
    return Response.json(row,{status:201});
   }
   const row=list.get(id);
   if(!row)return graphFailure(404,'NotFound');
   if(fixture.failPolicyWrite&&row.fields.RecordKey==='settings:policy')return graphFailure(503,'Unavailable');
   const tag=new Headers(init.headers).get('If-Match');
   if(tag&&tag!==row.eTag)return graphFailure(412,'PreconditionFailed');
   if(method==='DELETE'){list.delete(id);return new Response(null,{status:204});}
   Object.assign(row.fields,data());
   row.eTag='"'+(++counter+1)+'"';
   return Response.json(row.fields);
  }
  if(path==='/drives/drive/root/children'&&method==='GET')return Response.json({value:[]});
  if(path.endsWith('/children')&&method==='POST'){
   const {name}=data(),key=path+'/'+name;
   if(folders.has(key))return graphFailure(409,'nameAlreadyExists');
   const id='folder-'+(++counter);
   folders.set(key,id);
   return Response.json({id},{status:201});
  }
  if(path.endsWith('/createUploadSession')){
   const id=String(++counter);
   sessions.set(id,{bytes:Buffer.alloc(0)});
   return Response.json({uploadUrl:`https://files.sharepoint.com/upload/${id}`,expirationDateTime:new Date(Date.now()+60_000).toISOString()});
  }
  if(path.endsWith(':/content')&&method==='PUT'){
   const existing=[...drive.values()].find(item=>item.path===path);
   const id=existing?.id??'file-'+(++counter),bytes=Buffer.from(init.body);
   drive.set(id,{id,path,bytes,size:bytes.length,file:{mimeType:new Headers(init.headers).get('Content-Type')},fields:{}});
   return Response.json({id,size:bytes.length},{status:201});
  }
  const downloadRedirect=/^\/drives\/drive\/items\/([^/]+)\/content$/.exec(path);
  if(downloadRedirect){
   assert.equal(init.redirect,'manual');
   if(!drive.has(downloadRedirect[1]))return graphFailure(404,'NotFound');
   return Response.redirect('https://files.sharepoint.com/file/'+downloadRedirect[1],302);
  }
  const itemPath=/^\/drives\/drive\/items\/([^/]+)(\/listItem\/fields)?$/.exec(path);
  if(itemPath){
   const item=drive.get(itemPath[1]);
   if(!item)return graphFailure(404,'NotFound');
   if(method==='PATCH'){Object.assign(item.fields,data());return Response.json(item.fields);}
   return Response.json({id:item.id,file:item.file,size:item.size,...(fixture.omitDownloadUrl?{}:{'@microsoft.graph.downloadUrl':`https://files.sharepoint.com/file/${item.id}`})});
  }
  if(path.includes(':/')&&method==='GET'){
   const folder=folders.get(path.replace(':/','/children/'));
   if(folder)return Response.json({id:folder});
  }
  throw Error('Unhandled mock request '+method+' '+path);
 };
 fixture.identity=(userId)=>{globalThis.__rpmHR=userId?{userId,displayName:'Test HR',provider:'microsoft'}:null;};
 fixture.seed=(name,fields)=>{const row=entry(fields);rows.get(name).set(row.id,row);return row;};
 fixture.close=async()=>{globalThis.fetch=original;delete globalThis.__rpmHR;await rm(dir,{recursive:true,force:true});};
 return fixture;
}
