import {defaultCompany,type CompanyContent} from '@/lib/careers-content';
import {getRuntime,runtimeList,sharePointContext} from '@/lib/sharepoint-store';
import {GraphError} from '@/lib/sharepoint-provision';
import {listJobs} from '@/lib/sharepoint-sync';

export const dynamic='force-dynamic';
export async function GET(){
 try{
  const ctx=await sharePointContext();
  const [jobs,company]=await Promise.all([listJobs(ctx,true),ctx.lists[runtimeList]?getRuntime<CompanyContent>(ctx,'settings:company'):null]);
  return Response.json({jobs,company:company?.value??defaultCompany},{headers:{'Cache-Control':'no-store'}});
 }catch(error){
  console.error('SharePoint careers read failed',error instanceof GraphError?{status:error.status,code:error.code}:{});
  return Response.json({error:'ไม่สามารถโหลดตำแหน่งงานได้'},{status:502});
 }
}
