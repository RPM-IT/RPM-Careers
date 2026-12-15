import {createRuntime,getRuntime,listRuntime,updateRuntime,type SharePointContext} from './sharepoint-store';
import type {AccessRole,EditableAccess} from './recruitment-access';
import type {SystemSettings} from './system-settings';

type AuditActor={userId:string;displayName?:string};
type AuditChange=
 | {action:'access';targetId:string;targetLabel:string;before:AccessRole|null;after:EditableAccess}
 | {action:'policy';before:SystemSettings;after:SystemSettings}
 | {action:'clear-applications'};

export type AuditEvent=AuditChange&{
 id:string;
 occurredAt:string;
 actorId:string;
 actorName:string;
 outcome:'pending'|'completed'|'failed';
};

const monthFormat=new Intl.DateTimeFormat('sv-SE',{timeZone:'Asia/Bangkok',year:'numeric',month:'2-digit'});
const auditGroup=(month:string)=>'admin-audit:'+month;

export function auditMonth(date=new Date()){
 return monthFormat.format(date);
}

export async function readAdminAudit(ctx:SharePointContext,month:string){
 const records=await listRuntime<AuditEvent>(ctx,auditGroup(month));
 return records.map(record=>record.value).sort((a,b)=>b.occurredAt.localeCompare(a.occurredAt));
}

export async function auditAdminMutation<T>(ctx:SharePointContext,actor:AuditActor,change:AuditChange,run:()=>Promise<T>):Promise<T>{
 const at=new Date();
 const event:AuditEvent={
  ...change,id:crypto.randomUUID(),occurredAt:at.toISOString(),
  actorId:actor.userId,actorName:actor.displayName?.slice(0,120)||'',outcome:'pending'
 };
 const key='admin-audit:'+event.id,group=auditGroup(auditMonth(at));
 await createRuntime(ctx,key,group,event);

 async function finish(outcome:'completed'|'failed'){
  try{
   const previous=await getRuntime<AuditEvent>(ctx,key);
   if(!previous)throw Error('Missing audit event');
   await updateRuntime(ctx,previous,group,{...event,outcome});
  }catch{
   console.error('Could not confirm admin audit outcome',{eventId:event.id,outcome});
  }
 }

 let result:T;
 try{result=await run();}
 catch(error){
  await finish('failed');
  throw error;
 }
 await finish('completed');
 return result;
}
