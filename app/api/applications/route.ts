import {queueReceipt,processReceipt} from '@/lib/mail-receipts';
import {canManageCareers,getHRUser} from '@/lib/hr-auth';
import {applicantSession} from '@/lib/applicant-session';
import {allocateApplicationNumber,isApplicationNumber} from '@/lib/application-number';
import {validateApplication} from '@/lib/application-validation';
import {GraphError} from '@/lib/sharepoint-provision';
import {createRuntime,findListItem,fieldText,getRuntime,listOwnedRuntime,sharePointContext,updateRuntime,type SharePointContext} from '@/lib/sharepoint-store';
import {verifiedUpload} from '@/lib/sharepoint-files';
import {listSubmittedApplications,sharePointSyncMessage,syncApplicationReviewToSharePoint,syncApplicationToSharePoint} from '@/lib/sharepoint-sync';
import {UPLOAD_KEY} from '@/lib/upload-limits';

export const dynamic='force-dynamic';
export const maxDuration=120;
const json=(data:unknown,status=200)=>Response.json(data,{status,headers:{'Cache-Control':'private, no-store'}});
const statuses=['New','Review','Interview','Offered','Rejected'];
const applicationGroup='applicants';
const lockMs=5*60*1000;
type Data=Record<string,any>;
type ApplicantRecord={
 id:string;owner:string;status:'Draft'|'Submitting'|'New';data:Data;created:string;updated:string;submittedAt?:string;
};
const key=(id:string)=>'application:'+id;
const publicRecord=({id,status,data,created,updated}:ApplicantRecord)=>({id,status:status==='Submitting'?'Draft':status,data,created,updated});

export async function GET(req:Request){
 try{
  if(new URL(req.url).searchParams.get('scope')==='hr'){
   if(!await canManageCareers())return json({error:'Forbidden'},403);
   return json(await listSubmittedApplications(await sharePointContext()));
  }
  const session=await applicantSession(req);
  if(!session.hash)return json([]);
  const records=await listOwnedRuntime<ApplicantRecord>(await sharePointContext(),applicationGroup,session.hash);
  return json(records.map(({value})=>publicRecord(value)).sort((a,b)=>b.updated.localeCompare(a.updated)));
 }catch{return json({error:'ไม่สามารถโหลดใบสมัครได้ กรุณาลองใหม่'},502);}
}

async function complete(ctx:SharePointContext,id:string,data:Data,updated:string){
 const old=await getRuntime<ApplicantRecord>(ctx,key(id));
 if(old&&old.value.status==='Submitting')await updateRuntime(ctx,old,applicationGroup,{...old.value,status:'New',data,updated});
}

export async function POST(req:Request){
 if(req.headers.get('origin')!==new URL(req.url).origin)return json({error:'Forbidden'},403);
 const session=await applicantSession(req,true);
 const respond=(body:unknown,status=200)=>{
  const response=json(body,status);
  if(session.cookie)response.headers.set('Set-Cookie',session.cookie);
  return response;
 };
 let id='';
 try{
  const body=await req.json() as {id?:unknown;data?:unknown;status?:unknown};
  if(!body.data||typeof body.data!=='object'||Array.isArray(body.data)||JSON.stringify(body.data).length>160_000)return respond({error:'ข้อมูลไม่ถูกต้อง'},400);
  const data={...body.data} as Data;
  const draft=body.status==='Draft';
  if(!draft){
   const issues=validateApplication(data);
   if(issues.length)return respond({error:'กรุณากรอกข้อมูลจำเป็นให้ครบก่อนส่งใบสมัคร',issues},400);
   if(data.files.length>8)return respond({error:'แนบ Resume หรือ CV ได้สูงสุด 8 ไฟล์'},400);
  }
  const ctx=await sharePointContext(),now=new Date().toISOString();
  const editing=typeof body.id==='string'&&body.id.length>0;
  if(editing){
   id=String(body.id);
   if(!isApplicationNumber(id))return respond({error:'ไม่พบใบสมัคร'},404);
  }
  const previous=editing?await getRuntime<ApplicantRecord>(ctx,key(id)):null;
  if(editing&&(!previous||previous.value.owner!==session.hash))return respond({error:'ไม่พบใบสมัคร'},404);
  if(previous?.value.status==='New'){
   return draft?respond({error:'ส่งใบสมัครนี้แล้ว'},409):respond({id,status:'New',sharePoint:'synced'});
  }
  if(previous?.value.status==='Submitting'){
   const submitted=await findListItem(ctx,'Applications','ApplicationKey',id);
   if(submitted){
    await complete(ctx,id,previous.value.data,now);
    return respond({id,status:'New',sharePoint:'synced'});
   }
   if(Date.now()-Date.parse(previous.value.updated)<lockMs)return respond({id,error:'กำลังส่งใบสมัครนี้ กรุณารอสักครู่'},409);
  }
  if(draft){
   if(!editing)id=await allocateApplicationNumber(ctx,now);
   const row:ApplicantRecord={id,owner:session.hash!,status:'Draft',data,created:previous?.value.created??now,updated:now};
   if(previous)await updateRuntime(ctx,previous,applicationGroup,row);
   else await createRuntime(ctx,key(id),applicationGroup,row);
   return respond({id,status:'Draft'});
  }
  const fileKeys=(data.files as Array<{key?:unknown}>).map(file=>file?.key);
  if(fileKeys.some(k=>typeof k!=='string'||!UPLOAD_KEY.test(k))||new Set(fileKeys).size!==fileKeys.length||
     (data.photo?.key&&(typeof data.photo.key!=='string'||!UPLOAD_KEY.test(data.photo.key)))){
   return respond({error:'ข้อมูลไฟล์แนบไม่ถูกต้อง'},400);
  }
  const files=await Promise.all((fileKeys as string[]).map(fileKey=>verifiedUpload(ctx,fileKey,session.hash!)));
  const photo=data.photo?.key?await verifiedUpload(ctx,data.photo.key,session.hash!):undefined;
  if(photo&&!['image/jpeg','image/png'].includes(photo.type))return respond({error:'รูปถ่ายรองรับ JPG และ PNG เท่านั้น'},400);
  data.files=files.map(({itemId:_,...file})=>file);
  if(photo){const {itemId:_,...reference}=photo;data.photo=reference;}else delete data.photo;
  if(!editing)id=await allocateApplicationNumber(ctx,now);
  const record:ApplicantRecord={
   id,owner:session.hash!,status:'Submitting',data,created:previous?.value.created??now,updated:now,submittedAt:previous?.value.submittedAt??now
  };
  if(previous)await updateRuntime(ctx,previous,applicationGroup,record);
  else await createRuntime(ctx,key(id),applicationGroup,record);
  try{await syncApplicationToSharePoint(ctx,id,data,record.submittedAt!,files,photo);}
  catch(error){
   // If the write was accepted before a timeout, preserve that submission.
   let submitted=false;
   try{
    submitted=!!await findListItem(ctx,'Applications','ApplicationKey',id);
    if(!submitted){
     const pending=await getRuntime<ApplicantRecord>(ctx,key(id));
     if(pending?.value.updated===record.updated)await updateRuntime(ctx,pending,applicationGroup,{...record,status:'Draft'});
    }
   }catch{/* Keep the lease when the persisted result cannot be confirmed. */}
   if(!submitted)return respond({error:sharePointSyncMessage(error),id,sharePoint:'failed'},502);
  }
  let warning:string|undefined;
  try{await complete(ctx,id,data,now);}
  catch{warning='บันทึก SharePoint สำเร็จ แต่สถานะบนเว็บอาจต้องโหลดใหม่';}
  try{await queueReceipt(ctx,id,data,now);await processReceipt(ctx,'receipt:'+id);}
  catch{warning='บันทึก SharePoint สำเร็จ แต่ยังยืนยันอีเมลตอบรับไม่ได้';}
  return respond({id,status:'New',sharePoint:'synced',warning});
 }catch(error){
  if(error instanceof GraphError&&error.status===412)return respond({error:'ใบสมัครถูกแก้ไขพร้อมกัน กรุณาลองใหม่',id},409);
  if(error instanceof GraphError&&error.code==='StoredFileMissing')return respond({error:sharePointSyncMessage(error)},400);
  return respond({error:sharePointSyncMessage(error)},502);
 }
}

export async function PATCH(req:Request){
 if(!await canManageCareers()||req.headers.get('origin')!==new URL(req.url).origin)return json({error:'Forbidden'},403);
 try{
  const body=await req.json() as {id?:unknown;status?:unknown;note?:unknown};
  if(typeof body.id!=='string'||typeof body.status!=='string'||!statuses.includes(body.status))return json({error:'สถานะไม่ถูกต้อง'},400);
  const user=await getHRUser();
  const ctx=await sharePointContext();
  const note=Object.hasOwn(body,'note')?String(body.note??'').slice(0,10000):undefined;
  await syncApplicationReviewToSharePoint(ctx,body.id,body.status,note,user?.displayName||user?.email||'HR');
  return json({ok:true,sharePoint:'synced'});
 }catch(error){
  return json({error:sharePointSyncMessage(error)},error instanceof GraphError&&[404,412].includes(error.status)?error.status:502);
 }
}
