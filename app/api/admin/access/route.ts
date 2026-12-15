import {getHRUser} from '@/lib/hr-auth';
import {objectIdPattern,readAccessSettings,saveAccess} from '@/lib/recruitment-access';
import {GraphError} from '@/lib/sharepoint-provision';
import {sharePointContext} from '@/lib/sharepoint-store';

export const dynamic='force-dynamic';
const json=(data:unknown,status=200)=>Response.json(data,{status,headers:{'Cache-Control':'private, no-store'}});
const forbidden=()=>json({error:'บัญชีนี้ไม่มีสิทธิ์จัดการการเข้าถึง'},403);

function failure(error:unknown){
 if(error instanceof GraphError){
  if([409,412].includes(error.status)&&error.code!=='SharePointSchemaMissing')return json({error:'รายการสิทธิ์มีการเปลี่ยนแปลง กรุณาโหลดใหม่แล้วลองอีกครั้ง'},409);
  if(error.code==='SharePointSchemaMissing')return json({error:'กรุณาตรวจโครงสร้าง SharePoint ก่อนจัดการสิทธิ์'},503);
 }
 return json({error:'เชื่อมต่อข้อมูลสิทธิ์ใน SharePoint ไม่สำเร็จ กรุณาลองใหม่'},502);
}

export async function GET(){
 const user=await getHRUser();
 if(!user)return forbidden();
 try{
  const settings=await readAccessSettings(await sharePointContext(),user.userId.toLowerCase());
  if(!settings)return forbidden();
  return json({members:settings.members,canAssignAdmin:settings.actor==='owner'});
 }catch(error){return failure(error);}
}

export async function POST(req:Request){
 if(req.headers.get('origin')!==new URL(req.url).origin)return forbidden();
 const user=await getHRUser();
 if(!user)return forbidden();
 const body=await req.json().catch(()=>null) as {id?:unknown;role?:unknown;label?:unknown}|null;
 const id=typeof body?.id==='string'?body.id.trim().toLowerCase():'';
 const role=body?.role;
 const label=typeof body?.label==='string'?body.label.trim():'';
 if(!objectIdPattern.test(id)||label.length>120||(role!=='hr'&&role!=='admin'&&role!=='revoked')){
  return json({error:'กรุณาตรวจ Object ID ของผู้ใช้และสิทธิ์ที่เลือก'},400);
 }
 try{
  const ctx=await sharePointContext();
  const settings=await readAccessSettings(ctx,user.userId.toLowerCase());
  if(!settings||!await saveAccess(ctx,settings,id,role,label,user.displayName))return forbidden();
  return json({ok:true});
 }catch(error){return failure(error);}
}
