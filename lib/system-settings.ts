import {getRuntime, saveRuntime, sharePointContext, type SharePointContext} from './sharepoint-store';

export type SystemSettings = {retentionYears:number; privacyNoticeVersion:string};
export const defaultSystemSettings: SystemSettings = {retentionYears:2, privacyNoticeVersion:'2026-11'};

export async function getSystemSettings(ctx?: SharePointContext) {
 const stored = await getRuntime<SystemSettings>(ctx ?? await sharePointContext(), 'settings:policy');
 return stored?.value ?? defaultSystemSettings;
}

export async function saveSystemSettings(value:unknown) {
 if (!value || typeof value !== 'object' || Array.isArray(value)) throw Error('Invalid settings');
 const input = value as Record<string,unknown>;
 const retentionYears = Number(input.retentionYears);
 const privacyNoticeVersion = String(input.privacyNoticeVersion ?? '').trim();
 if (!Number.isInteger(retentionYears) || retentionYears < 1 || retentionYears > 10 || !/^[a-zA-Z0-9._-]{1,40}$/.test(privacyNoticeVersion)) throw Error('Invalid settings');
 const settings = {retentionYears, privacyNoticeVersion};
 await saveRuntime(await sharePointContext(), 'settings:policy', 'settings', settings);
 return settings;
}
