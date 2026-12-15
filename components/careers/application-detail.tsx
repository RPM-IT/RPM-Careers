'use client';
import {useEffect,useRef,useState,type ReactNode} from 'react';
import {ArrowLeft,Download,Printer,Save,X} from 'lucide-react';
import {localize} from '@/lib/localize';

type Props={data?:Record<string,any>;created?:string;id:string;language:'th'|'en';backstage:boolean;review:ReactNode;status:string;note:string;statuses:Record<string,string>;busy:boolean;onClose:()=>void;onStatus:(value:string)=>void;onNote:(value:string)=>void;onSave:()=>void};

function PrintPreview({pdf,id,language,onBack}: {pdf:Blob;id:string;language:Props['language'];onBack:()=>void}){
 const [url,setUrl]=useState('');
 const [ready,setReady]=useState(false);
 const [printError,setPrintError]=useState(false);
 const frame=useRef<HTMLIFrameElement>(null);
 const back=useRef<HTMLButtonElement>(null);

 useEffect(()=>{
  const objectUrl=URL.createObjectURL(pdf);
  setUrl(objectUrl);
  back.current?.focus();
  return ()=>URL.revokeObjectURL(objectUrl);
 },[pdf]);

 function print(){
  try{
   const viewer=frame.current?.contentWindow;
   if(!viewer)throw Error('PDF viewer is unavailable');
   viewer.focus();
   viewer.print();
  }catch{setPrintError(true);}
 }

 return localize(<>
  <div className="detail-toolbar print-preview-toolbar">
   <div><b>ตัวอย่างก่อนพิมพ์</b></div>
   <div>
    <button type="button" className="secondary" ref={back} onClick={onBack}><ArrowLeft size={16}/> กลับ</button>
    <button type="button" className="primary" disabled={!ready} onClick={print}><Printer size={16}/> พิมพ์</button>
    {url&&<a className="secondary" href={url} download={'Application-'+id.replace(/[^a-zA-Z0-9-]/g,'')+'.pdf'}><Download size={16}/> ดาวน์โหลด PDF</a>}
   </div>
  </div>
  {printError&&<p className="manage-message" role="alert">พิมพ์จากตัวอย่างไม่ได้ กรุณาดาวน์โหลด PDF แล้วเปิดไฟล์เพื่อพิมพ์</p>}
  {url&&<iframe className="application-print-frame" ref={frame} src={url} title="แบบฟอร์มใบสมัครสำหรับพิมพ์" onLoad={()=>setReady(true)}/>}
 </>,language);
}

export function ApplicationDetail({data,created,id,language,backstage,review,status,note,statuses,busy,onClose,onStatus,onNote,onSave}:Props){
 const [exporting,setExporting]=useState<'download'|'print'|null>(null);
 const [exportError,setExportError]=useState('');
 const [printPdf,setPrintPdf]=useState<Blob|null>(null);

 async function exportPdf(mode:'download'|'print'){
  if(!data||exporting)return;
  setExporting(mode);
  setExportError('');
  try{
   const pdf=await import('@/lib/application-pdf');
   const application={id,data,created};
   if(mode==='print')setPrintPdf(await pdf.createApplicationPdfBlob(application));
   else await pdf.downloadApplicationPdf(application);
  }catch{
   setExportError(language==='en'?'Unable to create PDF. Please try again.':'สร้าง PDF ไม่สำเร็จ กรุณาลองใหม่');
  }finally{
   setExporting(null);
  }
 }

 return localize(
  <div className="modal-backdrop detail-backdrop">
   <div className={'detail-modal'+(printPdf?' application-print-modal':'')} role="dialog" aria-modal="true" aria-label={printPdf?'ตัวอย่างก่อนพิมพ์':'รายละเอียดใบสมัคร'}>
    {printPdf?<PrintPreview pdf={printPdf} id={id} language={language} onBack={()=>setPrintPdf(null)}/>:<>
     <div className="detail-toolbar">
      <div><b>รายละเอียดใบสมัคร</b><small>{id}</small></div>
      <div>
       {data&&<button className="primary" disabled={!!exporting} onClick={()=>exportPdf('download')}>
        <Download size={16}/>{exporting==='download'?'กำลังสร้าง PDF…':'ดาวน์โหลด PDF ตามแบบฟอร์ม'}
       </button>}
       <button className="secondary" disabled={!!exporting||!data} onClick={()=>exportPdf('print')}>
        <Printer size={16}/>{exporting==='print'?'กำลังสร้าง PDF…':'พิมพ์แบบฟอร์ม'}
       </button>
       <button className="icon-btn" aria-label="ปิดรายละเอียด" onClick={onClose}><X size={22}/></button>
      </div>
     </div>
     <div className="detail-body">
      {exportError&&<p role="alert" className="manage-message">{exportError}</p>}
      {review}
      {backstage&&<div className="hr-review">
       <h3>การพิจารณาโดย HR</h3>
       <div className="fields">
        <label className="field"><span>สถานะใบสมัคร</span><select value={status} onChange={e=>onStatus(e.target.value)}>
         {Object.entries(statuses).filter(([key])=>key!=='Draft').map(([key,label])=><option key={key} value={key}>{label}</option>)}
        </select></label>
        <label className="field wide"><span>บันทึกภายใน HR</span><textarea value={note} onChange={e=>onNote(e.target.value)} rows={3} placeholder="เช่น วันที่สัมภาษณ์ ผลการพิจารณา หรือข้อสังเกต"/></label>
       </div>
       <button className="primary" disabled={busy} onClick={onSave}><Save size={16}/> บันทึกการพิจารณา</button>
      </div>}
     </div>
    </>}
   </div>
  </div>,language
 );
}
