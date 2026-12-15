import {receiptMessage} from './receipt-template';
import {getM365Secret} from './m365-secret';
import {GraphError,sharePointToken} from './sharepoint-provision';
import {createRuntime,getRuntime,listRuntime,updateRuntime,type SharePointContext} from './sharepoint-store';

export async function receiptSettings(){
 const required=['M365_TENANT_ID','M365_CLIENT_ID','M365_SENDER_EMAIL'];
 const missing=required.filter(key=>!process.env[key]?.trim());
 if(!await getM365Secret())missing.push('M365_CLIENT_SECRET');
 const enabled=process.env.M365_RECEIPT_ENABLED==='true';
 return {enabled,ready:enabled&&!missing.length,missing,sender:process.env.M365_SENDER_EMAIL?.trim()||''};
}
export {receiptMessage} from './receipt-template';

type Receipt = {
 id:string;application_id:string;status:string;attempts:number;error:string;created:string;updated:string;
 payload:Parameters<typeof receiptMessage>[0];
};
const group='receipts';

export async function listReceipts(ctx:SharePointContext){
 return (await listRuntime<Receipt>(ctx,group)).map(({value:{payload:_,...receipt}})=>receipt)
  .sort((a,b)=>b.created.localeCompare(a.created)).slice(0,100);
}

export async function queueReceipt(ctx:SharePointContext,applicationId:string,data:Record<string,any>,now:string){
 if(!(await receiptSettings()).ready)return;
 const id='receipt:'+applicationId;
 if(await getRuntime<Receipt>(ctx,id))return;
 const receipt:Receipt={
  id,application_id:applicationId,status:'pending',attempts:0,error:'',created:now,updated:now,
  payload:{applicationId,email:data.email.trim(),name:data.nameTh.trim(),
   nameEn:typeof data.nameEn==='string'?data.nameEn.trim():'',position:data.position.trim(),language:data.applicationLanguage==='en'?'en':'th'}
 };
 await createRuntime(ctx,id,group,receipt);
}

export async function processReceipt(ctx:SharePointContext,id:string){
 const settings=await receiptSettings();
 if(!settings.ready)return 'disabled';
 const record=await getRuntime<Receipt>(ctx,id);
 if(!record)return 'not-found';
 const row=record.value;
 if(!['pending','failed'].includes(row.status)||row.attempts>=3)return 'not-claimed';
 const claimed={...row,status:'sending',attempts:row.attempts+1,updated:new Date().toISOString()};
 try{await updateRuntime(ctx,record,group,claimed);}
 catch(error){if(error instanceof GraphError&&error.status===412)return 'not-claimed';throw error;}
 const current=await getRuntime<Receipt>(ctx,id);
 if(!current)return 'not-found';
 const result=async(status:string,error='')=>{
  await updateRuntime(ctx,current,group,{...claimed,status,error,updated:new Date().toISOString()});
  return status;
 };
 let sendStarted=false;
 try{
  const token=await sharePointToken();
  const message=receiptMessage(row.payload);
  sendStarted=true;
  const response=await fetch('https://graph.microsoft.com/v1.0/users/'+encodeURIComponent(settings.sender)+'/sendMail',{
   method:'POST',headers:{Authorization:'Bearer '+token,'Content-Type':'application/json'},
   body:JSON.stringify({message,saveToSentItems:true}),signal:AbortSignal.timeout(10_000)
  });
  if(response.status===202)return await result('accepted');
  if(response.status>=400&&response.status<500)return await result('failed','graph-'+response.status);
  return await result('unknown','graph-'+response.status);
 }catch{
  try{return await result(sendStarted?'unknown':'failed',sendStarted?'send-outcome-unknown':'token-unavailable');}catch{return 'unknown';}
 }
}
