import {GraphError, sharePointGraph} from './sharepoint-provision';
import {createRuntime, getRuntime, listPath, runtimeList, segment, updateRuntime, type Fields, type SharePointContext} from './sharepoint-store';
import {FILE_CHUNK_BYTES} from './upload-limits';

export type FileReference = {key:string;name:string;type:string;size:number};
type Upload = FileReference & {owner:string;itemId?:string;uploadUrl?:string;nextOffset:number;expires:number};
type DriveItem = {id:string;size:number;file?:{mimeType?:string};'@microsoft.graph.downloadUrl'?:string};
const uploadGroup='uploads';
const recordKey=(key:string)=>'upload:'+key;
export const drivePath=(drive:string)=>'/drives/'+segment(drive);
const itemPath=(drive:string,id:string)=>drivePath(drive)+'/items/'+segment(id);

export async function documentsDrive(ctx:SharePointContext){
 return (await sharePointGraph<{id:string}>(ctx.token,listPath(ctx,'ApplicationDocuments')+'/drive?$select=id')).id;
}

export async function ensureFolder(ctx:SharePointContext,drive:string,parentId:string|null,name:string){
 const parent=parentId?itemPath(drive,parentId):drivePath(drive)+'/root';
 try{
  return await sharePointGraph<{id:string}>(ctx.token,parent+'/children',{
   method:'POST',body:JSON.stringify({name,folder:{},'@microsoft.graph.conflictBehavior':'fail'})
  });
 }catch(error){
  if(!(error instanceof GraphError)||error.status!==409)throw error;
  return sharePointGraph<{id:string}>(ctx.token,parent+':/'+segment(name)+'?$select=id');
 }
}

function trustedFileUrl(value:string){
 const url=new URL(value);
 const accepted=['sharepoint.com','sharepointonline.com','1drv.com','onedrive.com'];
 if(url.protocol!=='https:'||url.username||url.password||url.port||!accepted.some(domain=>url.hostname===domain||url.hostname.endsWith('.'+domain))){
  throw new GraphError(502,'InvalidDocumentUrl');
 }
 return url.href;
}

export async function startFileUpload(ctx:SharePointContext,owner:string,file:Omit<FileReference,'key'>){
 listPath(ctx,runtimeList);
 const drive=await documentsDrive(ctx);
 const folder=await ensureFolder(ctx,drive,null,'PendingUploads');
 const key=crypto.randomUUID();
 const extension=file.type==='application/pdf'?'pdf':file.type==='image/png'?'png':'jpg';
 const session=await sharePointGraph<{uploadUrl:string;expirationDateTime:string}>(
  ctx.token,itemPath(drive,folder.id)+':/'+key+'.'+extension+':/createUploadSession',
  {method:'POST',body:JSON.stringify({item:{'@microsoft.graph.conflictBehavior':'fail'}})}
 );
 const upload:Upload={...file,key,owner,uploadUrl:trustedFileUrl(session.uploadUrl),nextOffset:0,expires:Date.parse(session.expirationDateTime)};
 await createRuntime(ctx,recordKey(key),uploadGroup,upload);
 return {key};
}

function fileSignatureMatches(bytes:Uint8Array,type:string){
 if(type==='application/pdf')return new TextDecoder().decode(bytes.slice(0,5))==='%PDF-';
 if(type==='image/png')return [137,80,78,71,13,10,26,10].every((value,i)=>bytes[i]===value);
 return bytes[0]===255&&bytes[1]===216&&bytes[2]===255;
}

const fileReference=({key,name,type,size}:FileReference):FileReference=>({key,name,type,size});

export async function sendFileChunk(ctx:SharePointContext,owner:string,key:string,offset:number,bytes:ArrayBuffer){
 const record=await getRuntime<Upload>(ctx,recordKey(key));
 if(!record||record.value.owner!==owner)throw new GraphError(404,'UploadNotFound');
 const upload=record.value;
 if(upload.itemId)return {file:fileReference(upload)};
 if(!upload.uploadUrl||upload.expires<=Date.now()||offset!==upload.nextOffset||bytes.byteLength!==Math.min(FILE_CHUNK_BYTES,upload.size-offset)){
  throw new GraphError(409,'InvalidUploadRange');
 }
 if(offset===0&&!fileSignatureMatches(new Uint8Array(bytes),upload.type))throw new GraphError(400,'InvalidFileContent');
 const end=offset+bytes.byteLength;
 const response=await fetch(trustedFileUrl(upload.uploadUrl),{
  method:'PUT',body:bytes,redirect:'error',signal:AbortSignal.timeout(30_000),
  headers:{'Content-Type':'application/octet-stream','Content-Length':String(bytes.byteLength),'Content-Range':'bytes '+offset+'-'+(end-1)+'/'+upload.size}
 });
 if(!response.ok)throw new GraphError(502,'DocumentUploadFailed');
 if(end<upload.size){
  if(response.status!==202)throw new GraphError(502,'InvalidUploadResponse');
  await updateRuntime(ctx,record,uploadGroup,{...upload,nextOffset:end});
  return {nextOffset:end};
 }
 if(response.status!==200&&response.status!==201)throw new GraphError(502,'InvalidUploadResponse');
 const item=await response.json() as DriveItem;
 if(!item.id||item.size!==upload.size)throw new GraphError(502,'InvalidUploadResponse');
 await updateRuntime(ctx,record,uploadGroup,{...upload,uploadUrl:undefined,nextOffset:end,itemId:item.id});
 return {file:fileReference(upload)};
}

export async function verifiedUpload(ctx:SharePointContext,key:string,owner:string){
 const record=await getRuntime<Upload>(ctx,recordKey(key));
 if(!record?.value.itemId||record.value.owner!==owner)throw new GraphError(404,'StoredFileMissing');
 return {...fileReference(record.value),itemId:record.value.itemId};
}

export function documentKey(itemId:string){return 'doc-'+Buffer.from(itemId).toString('base64url');}
export function documentItemId(key:string){return Buffer.from(key.slice(4),'base64url').toString('utf8');}

export async function documentDownload(ctx:SharePointContext,drive:string,itemId:string){
 const path=itemPath(drive,itemId);
 const item=await sharePointGraph<DriveItem>(ctx.token,path+'?$select=id,file,size,@microsoft.graph.downloadUrl');
 let url=item.file?item['@microsoft.graph.downloadUrl']:undefined;
 if(!url){
  const response=await fetch('https://graph.microsoft.com/v1.0'+path+'/content',{
   headers:{Authorization:'Bearer '+ctx.token},redirect:'manual',cache:'no-store',signal:AbortSignal.timeout(20_000)
  });
  if(response.status===404)throw new GraphError(404,'DocumentNotFound');
  url=response.status===302?response.headers.get('Location')??undefined:undefined;
  if(!url){
   await response.body?.cancel();
   throw new GraphError(response.status>=400?response.status:502,'DocumentDownloadFailed');
  }
 }
 return {url:trustedFileUrl(url),size:item.size,type:item.file?.mimeType??'application/octet-stream'};
}

export async function readDocument(ctx:SharePointContext,drive:string,itemId:string,range?:string){
 const document=await documentDownload(ctx,drive,itemId);
 const response=await fetch(document.url,{cache:'no-store',redirect:'error',headers:range?{Range:range}:{},signal:AbortSignal.timeout(30_000)});
 if(!response.ok||(range&&response.status!==206))throw new GraphError(502,'DocumentDownloadFailed');
 return response;
}

export async function saveDocument(ctx:SharePointContext,drive:string,folder:string,name:string,bytes:ArrayBuffer,type:string,fields:Fields){
 const response=await fetch('https://graph.microsoft.com/v1.0'+itemPath(drive,folder)+':/'+segment(name)+':/content',{
  method:'PUT',headers:{Authorization:'Bearer '+ctx.token,'Content-Type':type},body:bytes,signal:AbortSignal.timeout(30_000)
 });
 if(!response.ok)throw new GraphError(response.status,'DocumentUploadFailed');
 const item=await response.json() as DriveItem;
 await sharePointGraph(ctx.token,itemPath(drive,item.id)+'/listItem/fields',{method:'PATCH',body:JSON.stringify(fields)});
 return item.id;
}
