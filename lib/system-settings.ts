import {auditAdminMutation} from './admin-audit';
import {createRuntime,getRuntime,sharePointContext,updateRuntime,type SharePointContext} from './sharepoint-store';

export type SystemSettings = {retentionYears:number; privacyNoticeVersion:string};
export const defaultSystemSettings: SystemSettings = {retentionYears:2, privacyNoticeVersion:'2026-11'};

export async function getSystemSettings(ctx?: SharePointContext) {
 const stored = await getRuntime<SystemSettings>(ctx ?? await sharePointContext(), 'settings:policy');
 return stored?.value ?? defaultSystemSettings;
}

export async function saveSystemSettings(value:unknown,actor:{userId:string;displayName:string}) {
 if (!value || typeof value !== 'object' || Array.isArray(value)) return null;
 const input = value as Record<string,unknown>;
 const retentionYears = Number(input.retentionYears);
 const privacyNoticeVersion = String(input.privacyNoticeVersion ?? '').trim();
 if (!Number.isInteger(retentionYears) || retentionYears < 1 || retentionYears > 10 || !/^[a-zA-Z0-9._-]{1,40}$/.test(privacyNoticeVersion)) return null;
 const settings = {retentionYears, privacyNoticeVersion};
 const ctx=await sharePointContext();
 const current=await getRuntime<SystemSettings>(ctx,'settings:policy');
 await auditAdminMutation(ctx,actor,{action:'policy',before:current?.value??defaultSystemSettings,after:settings},async()=>{
  if(current)await updateRuntime(ctx,current,'settings',settings);
  else await createRuntime(ctx,'settings:policy','settings',settings);
 });
 return settings;
}
