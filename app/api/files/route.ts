import {canManageCareers} from '@/lib/hr-auth';
import {applicantSession} from '@/lib/applicant-session';
import {GraphError} from '@/lib/sharepoint-provision';
import {sharePointContext} from '@/lib/sharepoint-store';
import {documentDownload,documentItemId,documentsDrive,readDocument,sendFileChunk,startFileUpload,verifiedUpload} from '@/lib/sharepoint-files';
import {DOCUMENT_KEY,FILE_CHUNK_BYTES,FILE_TYPES,MAX_FILE_BYTES,UPLOAD_KEY} from '@/lib/upload-limits';

export const dynamic='force-dynamic';
const cache={'Cache-Control':'private, no-store','Referrer-Policy':'no-referrer'};
const json=(data:unknown,status=200)=>Response.json(data,{status,headers:cache});

export async function POST(req:Request){
 if(req.headers.get('origin')!==new URL(req.url).origin)return json({error:'Forbidden'},403);
 try{
  const type=req.headers.get('content-type')||'';
  if(type.includes('application/json')){
   if(Number(req.headers.get('content-length')||0)>4096)return json({error:'ข้อมูลไฟล์ไม่ถูกต้อง'},400);
   const file=await req.json() as {name?:unknown;type?:unknown;size?:unknown};
   if(typeof file.name!=='string'||!file.name.trim()||file.name.length>180||typeof file.type!=='string'||!FILE_TYPES.includes(file.type)||
      typeof file.size!=='number'||!Number.isSafeInteger(file.size)||file.size<=0||file.size>MAX_FILE_BYTES){
    return json({error:'รองรับ JPG, PNG และ PDF ขนาดไม่เกิน 5 MB'},400);
   }
   const session=await applicantSession(req,true);
   const result=await startFileUpload(await sharePointContext(),session.hash!,{name:file.name.trim(),type:file.type,size:file.size});
   const response=json(result,201);
   if(session.cookie)response.headers.set('Set-Cookie',session.cookie);
   return response;
  }
  const url=new URL(req.url),key=url.searchParams.get('key')||'',rawOffset=url.searchParams.get('offset')||'';
  if(type!=='application/octet-stream'||!UPLOAD_KEY.test(key)||!/^\d{1,8}$/.test(rawOffset)||Number(req.headers.get('content-length')||0)>FILE_CHUNK_BYTES){
   return json({error:'ข้อมูลอัปโหลดไม่ถูกต้อง'},400);
  }
  const session=await applicantSession(req);
  if(!session.hash)return json({error:'Forbidden'},403);
  const bytes=await req.arrayBuffer();
  if(bytes.byteLength>FILE_CHUNK_BYTES||!bytes.byteLength)return json({error:'ข้อมูลอัปโหลดไม่ถูกต้อง'},400);
  return json(await sendFileChunk(await sharePointContext(),session.hash,key,Number(rawOffset),bytes));
 }catch(error){
  if(error instanceof GraphError&&error.code==='SharePointSchemaMissing')return json({error:'ระบบจัดเก็บไฟล์ยังตั้งค่าไม่ครบ กรุณาติดต่อฝ่ายบุคคล'},503);
  if(error instanceof GraphError&&[400,404,409].includes(error.status))return json({error:'ไม่สามารถยืนยันไฟล์หรือการอัปโหลด กรุณาเลือกไฟล์ใหม่'},error.status);
  return json({error:'อัปโหลดไป SharePoint ไม่สำเร็จ กรุณาลองใหม่'},502);
 }
}

export async function GET(req:Request){
 const key=new URL(req.url).searchParams.get('key')||'';
 if(!UPLOAD_KEY.test(key)&&!DOCUMENT_KEY.test(key))return new Response('Not found',{status:404,headers:cache});
 try{
  const legacy=DOCUMENT_KEY.test(key);
  const session=await applicantSession(req);
  if(legacy?!await canManageCareers():!session.hash)return new Response('Not found',{status:404,headers:cache});
  const ctx=await sharePointContext(),drive=await documentsDrive(ctx);
  const id=legacy?documentItemId(key):(await verifiedUpload(ctx,key,session.hash!)).itemId;
  const range=req.headers.get('range');
  if(range){
   const match=/^bytes=(\d{1,8})-(\d{1,8})$/.exec(range);
   if(!match||Number(match[2])<Number(match[1])||Number(match[2])-Number(match[1])+1>FILE_CHUNK_BYTES){
    return new Response('Invalid range',{status:416,headers:cache});
   }
   const upstream=await readDocument(ctx,drive,id,range);
   return new Response(upstream.body,{status:206,headers:{
    ...cache,'Content-Range':upstream.headers.get('content-range')||'','Content-Type':upstream.headers.get('content-type')||'application/octet-stream',
    'X-Content-Type-Options':'nosniff'
   }});
  }
  const document=await documentDownload(ctx,drive,id);
  return new Response(null,{status:302,headers:{...cache,Location:document.url}});
 }catch{return new Response('Not found',{status:404,headers:cache});}
}
