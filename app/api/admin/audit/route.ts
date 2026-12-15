import {auditMonth,readAdminAudit} from '@/lib/admin-audit';
import {canManageIntegrations} from '@/lib/integration-admin';
import {sharePointContext} from '@/lib/sharepoint-store';

export const dynamic='force-dynamic';
const json=(data:unknown,status=200)=>Response.json(data,{status,headers:{'Cache-Control':'private, no-store'}});

export async function GET(req:Request){
 if(!await canManageIntegrations())return json({error:'บัญชีนี้ไม่มีสิทธิ์ดู Audit Log'},403);
 const month=new URL(req.url).searchParams.get('month')??auditMonth();
 if(!/^\d{4}-(0[1-9]|1[0-2])$/.test(month))return json({error:'กรุณาเลือกเดือนที่ถูกต้อง'},400);
 try{
  return json({month,events:await readAdminAudit(await sharePointContext(),month)});
 }catch{return json({error:'โหลด Audit Log จาก SharePoint ไม่สำเร็จ กรุณาลองใหม่'},502);}
}
