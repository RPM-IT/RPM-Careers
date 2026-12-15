import {auditAdminMutation} from '@/lib/admin-audit';
import {getHRUser} from '@/lib/hr-auth';
import {canClearApplicationData,canManageIntegrations} from '@/lib/integration-admin';
import {authConfig} from '@/lib/microsoft-auth';
import {getM365Secret} from '@/lib/m365-secret';
import {sendMicrosoftTestMail,testMailSender,validMailAddress} from '@/lib/m365-test-mail';
import {GraphError,provisionSharePoint,sharePointProvisionError,SHAREPOINT_SITE_URL,sharePointToken} from '@/lib/sharepoint-provision';
import {deleteRuntime,invalidateSharePointSchema,listRuntime,sharePointContext} from '@/lib/sharepoint-store';
import {clearSharePointApplicationData,sharePointSyncMessage} from '@/lib/sharepoint-sync';
import {defaultSystemSettings,getSystemSettings,saveSystemSettings} from '@/lib/system-settings';

export const dynamic='force-dynamic';
export const maxDuration=120;
const json=(data:unknown,status=200)=>Response.json(data,{status,headers:{'Cache-Control':'private, no-store'}});

export async function GET(){
 if(!await canManageIntegrations())return json({error:'Forbidden'},403);
 const config=authConfig(),secretConfigured=!!await getM365Secret();
 let systemSettings=defaultSystemSettings,sharePointIssue='';
 if(secretConfigured){
  try{systemSettings=await getSystemSettings();}
  catch(error){sharePointIssue=sharePointSyncMessage(error);}
 }
 return json({
  tenant:config.tenant,client:config.client,secretConfigured,microsoftEnabled:config.microsoft,
  sender:testMailSender(),sharePointSite:SHAREPOINT_SITE_URL,sharePointIssue,systemSettings,canClearData:await canClearApplicationData()
 });
}

export async function POST(req:Request){
 if(req.headers.get('origin')!==new URL(req.url).origin)return json({error:'Forbidden'},403);
 const user=await getHRUser();
 if(!user||!await canManageIntegrations())return json({error:'Forbidden'},403);
 let action='';
 try{
  const body=await req.json() as {action?:string;recipient?:unknown;confirmation?:unknown;settings?:unknown};
  action=body.action||'';
  if(action==='save-system-settings'){
   const settings=await saveSystemSettings(body.settings,user);
   return settings?json({settings}):json({error:'กรุณาตรวจค่าตั้งค่าระบบ'},400);
  }
  if(action==='send-test'){
   if(!validMailAddress(body.recipient))return json({error:'กรุณาระบุอีเมลผู้รับทดสอบให้ถูกต้อง'},400);
   const result=await sendMicrosoftTestMail(body.recipient);
   return json(result.data,result.status);
  }
  if(action==='provision-sharepoint'){
   const result=await provisionSharePoint();
   invalidateSharePointSchema();
   return json(result);
  }
  if(action==='clear-test-data'){
   if(!await canClearApplicationData())return json({error:'Forbidden'},403);
   if(body.confirmation!=='DELETE_TEST_APPLICATIONS')return json({error:'Confirmation required'},400);
   const ctx=await sharePointContext();
   const result=await auditAdminMutation(ctx,user,{action:'clear-applications'},async()=>{
    const runtime=await Promise.all(['applicants','receipts','uploads'].map(group=>listRuntime(ctx,group)));
    const sharePoint=await clearSharePointApplicationData(ctx);
    for(const group of runtime)for(const record of group)await deleteRuntime(ctx,record);
    return {sharePoint,recordCount:runtime.flat().length};
   });
   return json(result);
  }
  if(action==='test'){
   await sharePointToken();
   return json({valid:true,note:'Credentials verified. No email was sent.'});
  }
  return json({error:'Invalid action'},400);
 }catch(error){
  if(action==='provision-sharepoint'){const result=sharePointProvisionError(error);return json(result.data,result.status);}
  if(action==='test')return json({error:'Microsoft rejected the app credentials. Verify the environment variables and the secret expiry.'},400);
  return json({error:sharePointSyncMessage(error)},502);
 }
}
