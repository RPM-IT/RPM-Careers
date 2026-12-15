import {canManageCareers} from '@/lib/hr-auth';
import {defaultCompany,parseCompany,parseJob,type CompanyContent} from '@/lib/careers-content';
import {getRuntime,saveRuntime,runtimeList,sharePointContext} from '@/lib/sharepoint-store';
import {GraphError} from '@/lib/sharepoint-provision';
import {deleteJobFromSharePoint,listJobs,sharePointSyncMessage,syncJobToSharePoint} from '@/lib/sharepoint-sync';

export const dynamic='force-dynamic';
const json=(data:unknown,status=200)=>Response.json(data,{status,headers:{'Cache-Control':'no-store'}});
async function authorized(req:Request){
 return await canManageCareers()&&(req.method==='GET'||req.headers.get('origin')===new URL(req.url).origin);
}
function failure(error:unknown){
 return json({error:sharePointSyncMessage(error)},error instanceof GraphError&&[404,412].includes(error.status)?error.status:502);
}

export async function GET(req:Request){
 if(!await authorized(req))return json({error:'Forbidden'},403);
 try{
  const ctx=await sharePointContext();
  const [jobs,company]=await Promise.all([listJobs(ctx),ctx.lists[runtimeList]?getRuntime<CompanyContent>(ctx,'settings:company'):null]);
  return json({jobs,company:company?.value??defaultCompany});
 }catch(error){return failure(error);}
}

async function save(req:Request,edit:boolean){
 if(!await authorized(req))return json({error:'Forbidden'},403);
 try{
  const body=await req.json() as {type?:unknown;data?:unknown;id?:unknown;status?:unknown};
  if(edit&&body.type==='company'){
   const content=parseCompany(body.data);
   if(!content)return json({error:'กรุณากรอกประวัติบริษัททั้งสองภาษา'},400);
   await saveRuntime(await sharePointContext(),'settings:company','settings',content);
   return json({ok:true});
  }
  const data=parseJob(body.data),status=body.status;
  if(!data||(status!=='open'&&status!=='closed')||(edit&&typeof body.id!=='string')){
   return json({error:'กรุณาระบุชื่อตำแหน่งและตรวจสอบข้อมูล'},400);
  }
  const id=edit?String(body.id):crypto.randomUUID();
  await syncJobToSharePoint(await sharePointContext(),id,status,data,edit);
  return json({id,ok:true,sharePoint:'synced'},edit?200:201);
 }catch(error){return failure(error);}
}

export function POST(req:Request){return save(req,false);}
export function PATCH(req:Request){return save(req,true);}
export async function DELETE(req:Request){
 if(!await authorized(req))return json({error:'Forbidden'},403);
 const id=new URL(req.url).searchParams.get('id');
 if(!id)return json({error:'ไม่พบตำแหน่งงาน'},400);
 try{
  await deleteJobFromSharePoint(await sharePointContext(),id);
  return json({ok:true,sharePoint:'synced'});
 }catch(error){return failure(error);}
}
