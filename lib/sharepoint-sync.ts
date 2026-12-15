import {readFile} from 'node:fs/promises';
import {join} from 'node:path';
import {generateApplicationPdf} from '@/lib/application-pdf';
import {GraphError,sharePointGraph} from './sharepoint-provision';
import {createListItem,deleteListItem,equalField,fieldText,findListItem,graphPages,listItems,segment,sharePointContext,updateListItem,type Fields,type ListItem,type SharePointContext} from './sharepoint-store';
import {documentKey,documentsDrive,drivePath,ensureFolder,readDocument,saveDocument,type FileReference} from './sharepoint-files';
import type {Job,JobData} from './careers-content';
import {getSystemSettings} from './system-settings';

type Data=Record<string,any>;
type StoredFile=FileReference&{itemId:string};

async function upsert(ctx:SharePointContext,list:string,index:string,key:string,fields:Fields){
 const item=await findListItem(ctx,list,index,key);
 const values=Object.fromEntries(Object.entries(fields).filter(([,value])=>value!==undefined&&value!==null));
 return item ? updateListItem(ctx,list,item,values) : createListItem(ctx,list,values);
}

function details(data:Data){
 const family=['living','marital','registered','spouseIncome','spouse','spouseJob','spousePhone','spouseAddress','children','childrenSchool','father','fatherAge','fatherJob','fatherStatus','fatherPhone','mother','motherAge','motherJob','motherStatus','motherPhone','military'];
 const additional=['computer','fax','typing','otherSkills','shift','guarantor','rotate','relative','relativeRelation','emergency','emergencyRelation','emergencyPhone','noExperience'];
 const confirmation=['certify','acknowledge','sensitiveConsent','signature','signatureDate','applicationLanguage'];
 const omit=new Set(['files','photo','education','languages','employment','references',...family,...additional,...confirmation]);
 const pick=(keys:string[])=>JSON.stringify(Object.fromEntries(keys.filter(key=>data[key]!==undefined).map(key=>[key,data[key]])));
 return {
  PersonalJSON:JSON.stringify(Object.fromEntries(Object.entries(data).filter(([key])=>!omit.has(key)))),
  FamilyJSON:pick(family),EducationJSON:JSON.stringify(data.education||[]),LanguagesJSON:JSON.stringify(data.languages||[]),
  EmploymentJSON:JSON.stringify(data.employment||[]),ReferencesJSON:JSON.stringify(data.references||[]),
  AdditionalJSON:pick(additional),ConfirmationJSON:pick(confirmation)
 };
}

function jsonField(fields:Fields,key:string,fallback:unknown){
 const value=fieldText(fields,key);
 return value?JSON.parse(value):fallback;
}

function submittedApplication(item:ListItem,detail?:ListItem,note?:ListItem,documents:ListItem[]=[]){
 const fields=item.fields,extra=detail?.fields??{};
 const {documentIds,...confirmation}=jsonField(extra,'ConfirmationJSON',{});
 const data:Data={
  nameTh:fieldText(fields,'FullNameTH'),nameEn:fieldText(fields,'FullNameEN'),position:fieldText(fields,'PositionApplied'),
  email:fieldText(fields,'Email'),phone:fieldText(fields,'Phone'),salary:fields.ExpectedSalaryAmount,
  ...jsonField(extra,'PersonalJSON',{}),...jsonField(extra,'FamilyJSON',{}),
  ...jsonField(extra,'AdditionalJSON',{}),...confirmation,
  education:jsonField(extra,'EducationJSON',[]),languages:jsonField(extra,'LanguagesJSON',[]),
  employment:jsonField(extra,'EmploymentJSON',[]),references:jsonField(extra,'ReferencesJSON',[])
 };
 const file=(row:ListItem):FileReference|null=>{
  const drive=row.driveItem;
  if(!drive?.id)return null;
  return {key:documentKey(drive.id),name:fieldText(row.fields,'OriginalFileName'),size:drive.size??0,type:drive.file?.mimeType??'application/octet-stream'};
 };
 const active=Array.isArray(documentIds)?documents.filter(row=>documentIds.includes(row.driveItem?.id)):documents;
 data.files=active.filter(row=>row.fields.DocumentType==='Resume').map(file).filter(Boolean);
 const photo=active.find(row=>row.fields.DocumentType==='Photo');
 if(photo)data.photo=file(photo);
 return {id:fieldText(fields,'ApplicationKey'),status:fieldText(fields,'RecruitmentStatus'),data,created:fieldText(fields,'SubmittedAt')||item.createdDateTime,updated:item.lastModifiedDateTime,note:note?fieldText(note.fields,'NoteText'):''};
}

export async function listSubmittedApplications(ctx:SharePointContext){
 const [applications,extras,notes,files]=await Promise.all([
  listItems(ctx,'Applications'),listItems(ctx,'ApplicationDetails'),listItems(ctx,'HRNotes'),
  listItems(ctx,'ApplicationDocuments',undefined,'fields,driveItem($select=id,size,file)')
 ]);
 const keyed=(rows:ListItem[])=>new Map(rows.map(row=>[fieldText(row.fields,'ApplicationKey'),row]));
 const detailMap=keyed(extras),noteMap=keyed(notes),documentMap=new Map<string,ListItem[]>();
 for(const file of files){
  const id=fieldText(file.fields,'ApplicationKey');
  if(!id||!file.driveItem?.file)continue;
  const existing=documentMap.get(id)??[];
  existing.push(file);
  documentMap.set(id,existing);
 }
 return applications.map(item=>{
  const id=fieldText(item.fields,'ApplicationKey');
  return submittedApplication(item,detailMap.get(id),noteMap.get(id),documentMap.get(id));
 }).sort((a,b)=>b.updated.localeCompare(a.updated));
}

export async function syncApplicationToSharePoint(ctx:SharePointContext,id:string,data:Data,submittedAt:string,files:StoredFile[],photo?:StoredFile){
 const [drive,settings]=await Promise.all([documentsDrive(ctx),getSystemSettings(ctx)]);
 const year=String(new Date(submittedAt).getUTCFullYear());
 const yearFolder=await ensureFolder(ctx,drive,null,year);
 const folder=await ensureFolder(ctx,drive,yearFolder.id,id);
 const retention=new Date(submittedAt);
 retention.setUTCFullYear(retention.getUTCFullYear()+settings.retentionYears);
 const photoBytes=photo?await (await readDocument(ctx,drive,photo.itemId)).arrayBuffer():undefined;
 const pdf=await generateApplicationPdf({id,data,created:submittedAt},async path=>{
  if(path.startsWith('/api/files?key=')&&photoBytes)return photoBytes;
  const asset=await readFile(join(process.cwd(),'public',path));
  return new Uint8Array(asset).buffer;
 });
 // Stable file names allow a failed submission to be retried without duplicating documents.
 const documentIds:string[]=[];
 for(const [index,file] of files.entries()){
  const bytes=await (await readDocument(ctx,drive,file.itemId)).arrayBuffer();
  const extension=file.type==='image/png'?'png':file.type==='image/jpeg'?'jpg':'pdf';
  documentIds.push(await saveDocument(ctx,drive,folder.id,'Resume-'+(index+1)+'.'+extension,bytes,file.type,{
   ApplicationKey:id,ApplicationNumber:id,DocumentType:'Resume',OriginalFileName:file.name,SourceFileKey:file.key
  }));
 }
 if(photo&&photoBytes)documentIds.push(await saveDocument(ctx,drive,folder.id,photo.type==='image/png'?'Photo.png':'Photo.jpg',photoBytes,photo.type,{
  ApplicationKey:id,ApplicationNumber:id,DocumentType:'Photo',OriginalFileName:photo.name,SourceFileKey:photo.key
 }));
 const pdfName='Application-'+id+'.pdf';
 await saveDocument(ctx,drive,folder.id,pdfName,new Uint8Array(pdf).buffer,'application/pdf',{
  ApplicationKey:id,ApplicationNumber:id,DocumentType:'ApplicationPDF',OriginalFileName:pdfName,PDFTemplateVersion:'1'
 });
 const form=details(data);
 form.ConfirmationJSON=JSON.stringify({...JSON.parse(form.ConfirmationJSON),documentIds});
 await upsert(ctx,'ApplicationDetails','ApplicationKey',id,{Title:id,ApplicationKey:id,SchemaVersion:1,...form});
 const eventKey=id+':Submitted';
 await upsert(ctx,'ApplicationEvents','EventKey',eventKey,{
  Title:'Submitted '+id,EventKey:eventKey,ApplicationKey:id,EventType:'Submitted',OccurredAt:submittedAt,
  ActorName:data.nameTh||data.nameEn||'Applicant',ToStatus:'New',ResultCode:'Success',CorrelationID:crypto.randomUUID()
 });
 // The main row is created last so HR sees completed submissions only.
 await createListItem(ctx,'Applications',{
  Title:data.nameTh,ApplicationKey:id,ApplicationNumber:id,SubmittedAt:submittedAt,FullNameTH:data.nameTh,
  FullNameEN:data.nameEn,Email:data.email,Phone:data.phone,PositionApplied:data.position,ExpectedSalaryAmount:Number(data.salary),
  AvailableStartDate:data.startDate,RecruitmentStatus:'New',PreferredLanguage:data.applicationLanguage==='en'?'en':'th',
  PrivacyNoticeVersion:settings.privacyNoticeVersion,AcknowledgedAt:submittedAt,RetentionUntil:retention.toISOString().slice(0,10)
 });
}

export async function syncApplicationReviewToSharePoint(ctx:SharePointContext,id:string,status:string,note:string|undefined,actor:string){
 const item=await findListItem(ctx,'Applications','ApplicationKey',id);
 if(!item)throw new GraphError(404,'ApplicationNotFoundInSharePoint');
 const now=new Date().toISOString(),eventKey=id+':StatusChanged:'+crypto.randomUUID();
 await updateListItem(ctx,'Applications',item,{RecruitmentStatus:status},true);
 if(note!==undefined)await upsert(ctx,'HRNotes','NoteKey',id+':HRNote',{
  Title:'HR note '+id,NoteKey:id+':HRNote',ApplicationKey:id,NoteText:note,UpdatedAt:now,AuthorName:actor
 });
 await createListItem(ctx,'ApplicationEvents',{
  Title:'Status changed '+id,EventKey:eventKey,ApplicationKey:id,EventType:'StatusChanged',OccurredAt:now,
  ActorName:actor,FromStatus:fieldText(item.fields,'RecruitmentStatus'),ToStatus:status,ResultCode:'Success',CorrelationID:crypto.randomUUID()
 });
}

export async function listJobs(ctx:SharePointContext,openOnly=false):Promise<Job[]>{
 const jobs=await listItems(ctx,'Jobs',openOnly?equalField('JobStatus','Open'):undefined);
 return jobs.map<Job>(row=>{
  const f=row.fields;
  return {
   id:fieldText(f,'JobKey'),status:f.JobStatus==='Open'?'open':'closed',created:row.createdDateTime,updated:row.lastModifiedDateTime,
   data:{titleTh:fieldText(f,'Title'),titleEn:fieldText(f,'TitleEN'),department:fieldText(f,'Department'),location:fieldText(f,'Location'),
    salary:fieldText(f,'SalaryRange'),detailsTh:fieldText(f,'DescriptionTH'),detailsEn:fieldText(f,'DescriptionEN')}
  };
 }).sort((a,b)=>b.created.localeCompare(a.created)).slice(0,200);
}

export async function syncJobToSharePoint(ctx:SharePointContext,id:string,status:string,data:JobData,edit=false){
 const fields={
  Title:data.titleTh,JobKey:id,TitleEN:data.titleEn,Department:data.department,Location:data.location,
  SalaryRange:data.salary||null,JobStatus:status==='open'?'Open':'Closed',
  DescriptionTH:data.detailsTh,DescriptionEN:data.detailsEn
 };
 if(!edit)return createListItem(ctx,'Jobs',fields);
 const item=await findListItem(ctx,'Jobs','JobKey',id);
 if(!item)throw new GraphError(404,'JobNotFound');
 return updateListItem(ctx,'Jobs',item,fields,true);
}

export async function deleteJobFromSharePoint(ctx:SharePointContext,id:string){
 const item=await findListItem(ctx,'Jobs','JobKey',id);
 if(!item)throw new GraphError(404,'JobNotFound');
 await deleteListItem(ctx,'Jobs',item.id);
}

export async function clearSharePointApplicationData(ctx:SharePointContext){
 const counts:Record<string,number>={};
 for(const name of ['ApplicationEvents','HRNotes','ApplicationDetails','Applications']){
  const rows=await listItems(ctx,name);
  for(const row of rows)await deleteListItem(ctx,name,row.id);
  counts[name]=rows.length;
 }
 const drive=await documentsDrive(ctx);
 const roots=await graphPages<{id:string;name:string;folder?:object}>(ctx.token,drivePath(drive)+'/root/children?$select=id,name,folder');
 const folders=roots.filter(row=>row.folder&&(row.name==='PendingUploads'||/^20\d{2}$/.test(row.name)));
 for(const row of folders)await sharePointGraph(ctx.token,drivePath(drive)+'/items/'+segment(row.id),{method:'DELETE'});
 counts.ApplicationDocuments=folders.length;
 return counts;
}

export function sharePointSyncMessage(error:unknown){
 if(error instanceof GraphError){
  if(error.code==='SharePointSchemaMissing')return 'โครงสร้าง SharePoint ไม่ครบ กรุณาตรวจฐานข้อมูลที่หน้า /admin';
  if(error.status===403)return 'SharePoint ปฏิเสธสิทธิ์ กรุณาตรวจสิทธิ์ของแอป Microsoft';
  if(error.code==='StoredFileMissing'||error.code==='DocumentNotFound')return 'กรุณาอัปโหลด Resume หรือรูปอีกครั้ง';
  return 'บันทึก SharePoint ไม่สำเร็จ (HTTP '+error.status+' · '+error.code+')';
 }
 return 'เชื่อมต่อ SharePoint ไม่สำเร็จ กรุณาลองใหม่';
}
