'use client';
import {useEffect,useState,type FormEvent} from 'react';
import {History} from 'lucide-react';
import type {AuditEvent} from '@/lib/admin-audit';

type AuditResponse={month:string;events:AuditEvent[]};
const actions={access:'เปลี่ยนสิทธิ์',policy:'แก้นโยบายใบสมัคร','clear-applications':'ล้างข้อมูลใบสมัคร'};
const outcomes={pending:'ยังไม่ยืนยันผล',completed:'สำเร็จ',failed:'ทำรายการไม่ครบ'};
const roles={owner:'เจ้าของระบบ',admin:'Admin',hr:'HR',revoked:'ถอนสิทธิ์'};
const formatTime=new Intl.DateTimeFormat('th-TH',{timeZone:'Asia/Bangkok',dateStyle:'short',timeStyle:'medium'});
const pageSize=20;

function AuditChange({event}:{event:AuditEvent}){
 if(event.action==='access'){
  return <>
   {event.targetLabel&&<b>{event.targetLabel}</b>}
   <small>{event.targetId}</small>
   <span>{event.before?roles[event.before]:'ยังไม่มีสิทธิ์'} → {roles[event.after]}</span>
  </>;
 }
 if(event.action==='policy'){
  return <>
   <span>ระยะเก็บข้อมูล {event.before.retentionYears} → {event.after.retentionYears} ปี</span>
   <span>เวอร์ชันประกาศ {event.before.privacyNoticeVersion} → {event.after.privacyNoticeVersion}</span>
  </>;
 }
 return <span>รายการใบสมัครและเอกสารใน SharePoint</span>;
}

export function AdminAuditLog(){
 const [month,setMonth]=useState('');
 const [data,setData]=useState<AuditResponse|null>(null);
 const [page,setPage]=useState(0);
 const [busy,setBusy]=useState(false);
 const [error,setError]=useState('');

 async function load(selected?:string){
  setBusy(true);
  setError('');
  try{
   const response=await fetch('/api/admin/audit'+(selected?'?month='+encodeURIComponent(selected):''));
   const result=await response.json();
   if(!response.ok)throw Error(result.error);
   setData(result as AuditResponse);
   setMonth(result.month);
   setPage(0);
  }catch(problem){setError(problem instanceof Error?problem.message:'โหลด Audit Log ไม่สำเร็จ');}
  finally{setBusy(false);}
 }

 useEffect(()=>{void load();},[]);
 const events=data?.events??[];
 const pageCount=Math.ceil(events.length/pageSize);
 const visible=events.slice(page*pageSize,(page+1)*pageSize);

 function submit(event:FormEvent<HTMLFormElement>){
  event.preventDefault();
  void load(month);
 }

 return <section className="settings-card settings-wide" id="audit">
  <div className="settings-card-title"><History/><div><h2>ประวัติการจัดการระบบ</h2><p>Audit Log</p></div></div>
  <form className="audit-filter" onSubmit={submit}>
   <label className="field"><span>เดือน (เวลาไทย)</span><input type="month" value={month} onChange={e=>setMonth(e.target.value)} disabled={busy}/></label>
   <button className="secondary" disabled={busy}>แสดงประวัติ</button>
  </form>
  {busy&&<p role="status">กำลังโหลดประวัติ…</p>}
  {error&&<p className="settings-result danger-result" role="alert">{error}</p>}
  {data&&!busy&&events.length===0&&<p>เดือน {data.month} ยังไม่มีประวัติการจัดการระบบ</p>}
  {data&&events.length>0&&<>
   <p className="muted">เดือน {data.month} · {events.length} รายการ</p>
   <div className="table-scroll audit-table">
    <table>
     <thead><tr><th scope="col">วันและเวลา</th><th scope="col">ผู้ดำเนินการ</th><th scope="col">รายการ</th><th scope="col">ผล</th></tr></thead>
     <tbody>{visible.map(event=><tr key={event.id}>
      <td><time dateTime={event.occurredAt}>{formatTime.format(new Date(event.occurredAt))}</time></td>
      <td>{event.actorName&&<b>{event.actorName}</b>}<small>{event.actorId}</small></td>
      <td><b>{actions[event.action]}</b><AuditChange event={event}/></td>
      <td><span className="audit-outcome" data-result={event.outcome}>{outcomes[event.outcome]}</span></td>
     </tr>)}</tbody>
    </table>
   </div>
   {pageCount>1&&<div className="audit-pages">
    <button type="button" className="secondary" disabled={page===0||busy} onClick={()=>setPage(page-1)}>ก่อนหน้า</button>
    <span>หน้า {page+1} / {pageCount}</span>
    <button type="button" className="secondary" disabled={page+1===pageCount||busy} onClick={()=>setPage(page+1)}>ถัดไป</button>
   </div>}
  </>}
 </section>;
}
