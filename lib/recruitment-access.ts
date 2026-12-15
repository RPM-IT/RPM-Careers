import {auditAdminMutation} from './admin-audit';
import {authConfig} from './microsoft-auth';
import {createRuntime,getRuntime,sharePointContext,updateRuntime,type SharePointContext} from './sharepoint-store';

export type EditableAccess='hr'|'admin'|'revoked';
export type AccessRole=EditableAccess|'owner';
type AccessEntry={role:EditableAccess;label:string;updatedAt:string;updatedBy:string};
type AccessSettings=Record<string,AccessEntry>;
export type AccessMember={id:string;role:AccessRole;label:string;editable:boolean;updatedAt?:string;updatedBy?:string};
const settingsKey='settings:recruitment-access';
export const objectIdPattern=/^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/;

function baseAccess(){
 const setup=new Set((process.env.M365_SETUP_OBJECT_IDS??'').toLowerCase().split(',').map(id=>id.trim()).filter(Boolean));
 return new Map(authConfig().admins.map(id=>[id,setup.has(id)?'owner' as const:'hr' as const]));
}

export function isAccessOwner(id:string){
 return baseAccess().get(id.toLowerCase())==='owner';
}

function resolveRole(id:string,entries:AccessSettings,base:ReturnType<typeof baseAccess>):AccessRole|null{
 const initial=base.get(id);
 if(initial==='owner')return initial;
 const override=entries[id]?.role;
 if(override==='admin'||override==='hr'||override==='revoked')return override;
 return override===undefined?(initial??null):null;
}

export async function recruitmentRole(id:string):Promise<AccessRole|null>{
 const key=id.toLowerCase(),base=baseAccess();
 if(base.get(key)==='owner')return 'owner';
 if(!objectIdPattern.test(key))return null;
 const settings=await getRuntime<AccessSettings>(await sharePointContext(),settingsKey);
 return resolveRole(key,settings?.value??{},base);
}

function canEdit(actor:AccessRole,target:AccessRole|null,next:EditableAccess){
 return target!=='owner'&&(actor==='owner'||(actor==='admin'&&target!=='admin'&&next!=='admin'));
}

export async function readAccessSettings(ctx:SharePointContext,actorId:string){
 const base=baseAccess();
 const record=await getRuntime<AccessSettings>(ctx,settingsKey);
 const entries=record?.value??{};
 const actor=resolveRole(actorId,entries,base);
 if(actor!=='owner'&&actor!=='admin')return null;

 const members:AccessMember[]=[];
 for(const id of new Set([...base.keys(),...Object.keys(entries)])){
  const role=resolveRole(id,entries,base);
  if(!role)continue;
  members.push({
   id,role,label:entries[id]?.label??'',editable:canEdit(actor,role,'revoked'),
   updatedAt:entries[id]?.updatedAt,updatedBy:entries[id]?.updatedBy
  });
 }
 const order:Record<AccessRole,number>={owner:0,admin:1,hr:2,revoked:3};
 members.sort((a,b)=>order[a.role]-order[b.role]||a.label.localeCompare(b.label)||a.id.localeCompare(b.id));
 return {actor,actorId,members,record,entries,base};
}

export async function saveAccess(ctx:SharePointContext,settings:NonNullable<Awaited<ReturnType<typeof readAccessSettings>>>,id:string,role:EditableAccess,label:string,actorName:string){
 const current=resolveRole(id,settings.entries,settings.base);
 if(!canEdit(settings.actor,current,role)||(!current&&role==='revoked'))return false;
 const entries={...settings.entries,[id]:{role,label,updatedAt:new Date().toISOString(),updatedBy:settings.actorId}};
 await auditAdminMutation(ctx,{userId:settings.actorId,displayName:actorName},{
  action:'access',targetId:id,targetLabel:label||settings.entries[id]?.label||'',before:current,after:role
 },async()=>{
  if(settings.record)await updateRuntime(ctx,settings.record,'settings',entries);
  else await createRuntime(ctx,settingsKey,'settings',entries);
 });
 return true;
}
