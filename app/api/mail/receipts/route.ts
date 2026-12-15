import {canManageCareers} from '@/lib/hr-auth';
import {listReceipts,processReceipt,receiptSettings} from '@/lib/mail-receipts';
import {sharePointContext} from '@/lib/sharepoint-store';
export const dynamic='force-dynamic';
const json=(data:unknown,status=200)=>Response.json(data,{status,headers:{'Cache-Control':'no-store'}});
export async function GET(){
 if(!await canManageCareers())return json({error:'Forbidden'},403);
 try{return json({settings:await receiptSettings(),receipts:await listReceipts(await sharePointContext())});}
 catch{return json({error:'Unable to load receipts'},502);}
}
export async function POST(req:Request){
 if(!await canManageCareers()||req.headers.get('origin')!==new URL(req.url).origin)return json({error:'Forbidden'},403);
 if(!(await receiptSettings()).ready)return json({error:'Microsoft 365 is not configured'},503);
 try{
  const body=await req.json() as {id?:string};
  if(typeof body.id!=='string'||!body.id.startsWith('receipt:'))return json({error:'Invalid receipt'},400);
  const status=await processReceipt(await sharePointContext(),body.id);
  if(status==='not-found')return json({error:'Not found'},404);
  if(status==='not-claimed')return json({error:'This receipt cannot be retried automatically'},409);
  return json({status});
 }catch{return json({error:'Unable to process receipt'},502);}
}
