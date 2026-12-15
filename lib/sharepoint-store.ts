import {GraphError, SHAREPOINT_SITE_HOSTNAME, SHAREPOINT_SITE_PATH, sharePointGraph, sharePointToken} from './sharepoint-provision';

export type Fields = Record<string, unknown>;
export type ListItem = {
 id: string;
 eTag?: string;
 '@odata.etag'?: string;
 createdDateTime: string;
 lastModifiedDateTime: string;
 fields: Fields;
 driveItem?: {id: string; size?: number; file?: {mimeType?: string}};
};
export type SharePointContext = {token: string; siteId: string; lists: Record<string, string>};
type Page<T> = {value: T[]; '@odata.nextLink'?: string};

export const segment = encodeURIComponent;
export const fieldText = (fields: Fields, key: string) => typeof fields[key] === 'string' ? fields[key] as string : '';
export function equalField(name: string, value: string) {
 return `fields/${name} eq '${value.replaceAll("'", "''")}'`;
}

export async function graphPages<T>(token: string, path: string) {
 const items: T[] = [];
 let next: string | undefined = path;
 while (next) {
  const page: Page<T> = await sharePointGraph<Page<T>>(token, next);
  items.push(...page.value);
  const link = page['@odata.nextLink'];
  if (!link) break;
  const url = new URL(link);
  if (url.origin !== 'https://graph.microsoft.com' || !url.pathname.startsWith('/v1.0/')) throw new GraphError(502, 'InvalidGraphPage');
  next = url.pathname.slice('/v1.0'.length) + url.search;
 }
 return items;
}

let schema: {expires: number; value: Promise<Omit<SharePointContext, 'token'>>} | undefined;
export function invalidateSharePointSchema() { schema = undefined; }

export async function sharePointContext(): Promise<SharePointContext> {
 const token = await sharePointToken();
 if (!schema || schema.expires <= Date.now()) {
  const value = (async () => {
   const site = await sharePointGraph<{id: string}>(token, `/sites/${SHAREPOINT_SITE_HOSTNAME}:${SHAREPOINT_SITE_PATH}?$select=id`);
   const lists = await graphPages<{id: string; displayName: string}>(token, `/sites/${segment(site.id)}/lists?$select=id,displayName&$top=200`);
   return {siteId: site.id, lists: Object.fromEntries(lists.map(list => [list.displayName, list.id]))};
  })();
  schema = {expires: Date.now() + 60_000, value};
 }
 const current = schema;
 try { return {token, ...await current.value}; }
 catch (error) { if (schema === current) invalidateSharePointSchema(); throw error; }
}

export function listPath(ctx: SharePointContext, name: string) {
 const id = ctx.lists[name];
 if (!id) throw new GraphError(409, 'SharePointSchemaMissing');
 return `/sites/${segment(ctx.siteId)}/lists/${segment(id)}`;
}

export function listItems(ctx: SharePointContext, name: string, filter?: string, expand = 'fields') {
 const query = new URLSearchParams({'$expand': expand, '$top': '200'});
 if (filter) query.set('$filter', filter);
 return graphPages<ListItem>(ctx.token, `${listPath(ctx, name)}/items?${query}`);
}

export async function findListItem(ctx: SharePointContext, name: string, field: string, value: string) {
 const items = await listItems(ctx, name, equalField(field, value));
 return items[0] ?? null;
}

export function createListItem(ctx: SharePointContext, name: string, fields: Fields) {
 return sharePointGraph<ListItem>(ctx.token, `${listPath(ctx, name)}/items`, {method:'POST', body:JSON.stringify({fields})});
}

export function updateListItem(ctx: SharePointContext, name: string, item: ListItem, fields: Fields, compare = false) {
 const tag = item.eTag ?? item['@odata.etag'];
 if (compare && !tag) throw new GraphError(502, 'MissingItemVersion');
 return sharePointGraph(ctx.token, `${listPath(ctx,name)}/items/${segment(item.id)}/fields`, {
  method:'PATCH', headers:compare ? {'If-Match': tag!} : {}, body:JSON.stringify(fields)
 });
}

export function deleteListItem(ctx: SharePointContext, name: string, id: string) {
 return sharePointGraph(ctx.token, `${listPath(ctx,name)}/items/${segment(id)}`, {method:'DELETE'});
}

export const runtimeList = 'RecruitmentRuntime';
export type RuntimeRecord<T> = {item: ListItem; value: T};

function runtimeFields(key: string, group: string, value: unknown): Fields {
 const json = JSON.stringify(value);
 if (json.length > 200_000) throw new GraphError(400, 'RecordTooLarge');
 const owner = (value as {owner?:string} | null)?.owner;
 const chunks = ['', '', '', ''];
 let offset = 0;
 for (let index = 0; index < chunks.length && offset < json.length; index++) {
  let end = Math.min(offset + 50_001, json.length);
  const last = json.charCodeAt(end - 1);
  if (end < json.length && last >= 0xd800 && last <= 0xdbff) end--;
  chunks[index] = json.slice(offset, end);
  offset = end;
 }
 return {
  Title:key, RecordKey:key, RecordGroup:group,
  ...(owner ? {OwnerKey:group+':'+owner} : {}),
  Payload1:chunks[0], Payload2:chunks[1], Payload3:chunks[2], Payload4:chunks[3]
 };
}

function runtimeRecord<T>(item: ListItem): RuntimeRecord<T> {
 const json = [1,2,3,4].map(index => fieldText(item.fields, `Payload${index}`)).join('');
 return {item, value:JSON.parse(json) as T};
}

export async function getRuntime<T>(ctx: SharePointContext, key: string) {
 const item = await findListItem(ctx, runtimeList, 'RecordKey', key);
 return item ? runtimeRecord<T>(item) : null;
}

export async function listRuntime<T>(ctx: SharePointContext, group: string) {
 return (await listItems(ctx, runtimeList, equalField('RecordGroup', group))).map(runtimeRecord<T>);
}

export async function listOwnedRuntime<T>(ctx:SharePointContext, group:string, owner:string) {
 return (await listItems(ctx,runtimeList,equalField('OwnerKey',group+':'+owner))).map(runtimeRecord<T>);
}

export function createRuntime(ctx: SharePointContext, key: string, group: string, value: unknown) {
 return createListItem(ctx, runtimeList, runtimeFields(key, group, value));
}

export function updateRuntime(ctx: SharePointContext, record: RuntimeRecord<unknown>, group: string, value: unknown) {
 const key = fieldText(record.item.fields, 'RecordKey');
 return updateListItem(ctx, runtimeList, record.item, runtimeFields(key, group, value), true);
}

export async function saveRuntime(ctx: SharePointContext, key: string, group: string, value: unknown) {
 const current = await getRuntime(ctx, key);
 return current ? updateRuntime(ctx, current, group, value) : createRuntime(ctx, key, group, value);
}

export function deleteRuntime(ctx: SharePointContext, record: RuntimeRecord<unknown>) {
 return deleteListItem(ctx, runtimeList, record.item.id);
}
