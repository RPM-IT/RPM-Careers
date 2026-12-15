'use client';
import {useEffect,useState,type FormEvent} from 'react';
import {ShieldCheck,UserPlus} from 'lucide-react';
import type {AccessMember,EditableAccess} from '@/lib/recruitment-access';

type AccessList={members:AccessMember[];canAssignAdmin:boolean};
const labels={owner:'เจ้าของระบบ',admin:'Admin',hr:'HR',revoked:'ถอนสิทธิ์แล้ว'};
const empty={id:'',label:'',role:'hr' as 'hr'|'admin'};

async function requestAccess(init?:RequestInit){
 const response=await fetch('/api/admin/access',init);
 const body=await response.json();
 if(!response.ok)throw Error(body.error||'จัดการสิทธิ์ไม่สำเร็จ');
 return body;
}

export function AccessSettings(){
 const [list,setList]=useState<AccessList|null>(null);
 const [draft,setDraft]=useState(empty);
 const [editing,setEditing]=useState(false);
 const [busy,setBusy]=useState(false);
 const [notice,setNotice]=useState('');
 const [error,setError]=useState('');

 async function load(){
  setError('');
  try{setList(await requestAccess());}
  catch(problem){setError(problem instanceof Error?problem.message:'โหลดสิทธิ์ไม่สำเร็จ');}
 }

 useEffect(()=>{void load();},[]);

 function reset(){
  setDraft(empty);
  setEditing(false);
 }

 async function save(id:string,label:string,role:EditableAccess){
  if(busy)return;
  setError('');
  setNotice('');
  setBusy(true);
  try{
   await requestAccess({method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({id,label,role})});
   setNotice(role==='revoked'?'ถอนสิทธิ์แล้ว':'บันทึกสิทธิ์แล้ว');
   reset();
   await load();
  }catch(problem){setError(problem instanceof Error?problem.message:'บันทึกสิทธิ์ไม่สำเร็จ');}
  finally{setBusy(false);}
 }

 function submit(event:FormEvent<HTMLFormElement>){
  event.preventDefault();
  void save(draft.id,draft.label,draft.role);
 }

 function edit(member:AccessMember){
  setDraft({id:member.id,label:member.label,role:member.role==='admin'?'admin':'hr'});
  setEditing(true);
  document.getElementById('access-form')?.scrollIntoView({block:'nearest'});
 }

 return <section className="settings-card settings-wide" id="access">
  <div className="settings-card-title">
   <ShieldCheck/><div><h2>สิทธิ์การเข้าถึง</h2><p>Access management</p></div>
  </div>
  <p><b>HR</b> จัดการใบสมัครและตำแหน่งงาน <b>Admin</b> จัดการการตั้งค่าและบัญชี HR ส่วน <b>เจ้าของระบบ</b> จัดการบัญชี Admin ได้ด้วย</p>
  {error&&<p className="settings-result danger-result" role="alert">{error} <button type="button" className="text-link" onClick={load}>โหลดใหม่</button></p>}
  {notice&&<p className="settings-result" role="status">{notice}</p>}
  {!list&&!error&&<p role="status">กำลังโหลดสิทธิ์…</p>}
  {list&&<>
   <form id="access-form" onSubmit={submit}>
    <div className="fields three">
     <label className="field">
      <span>Object ID ของผู้ใช้ใน Microsoft Entra <b>*</b></span>
      <input value={draft.id} required readOnly={editing} maxLength={36} disabled={busy} onChange={e=>setDraft({...draft,id:e.target.value})} autoComplete="off"/>
     </label>
     <label className="field">
      <span>ชื่อหรืออีเมลสำหรับแสดงในรายการ</span>
      <input value={draft.label} maxLength={120} disabled={busy} onChange={e=>setDraft({...draft,label:e.target.value})}/>
     </label>
     <label className="field">
      <span>สิทธิ์</span>
      <select value={draft.role} disabled={busy} onChange={e=>setDraft({...draft,role:e.target.value as 'hr'|'admin'})}>
       <option value="hr">HR</option>
       {list.canAssignAdmin&&<option value="admin">Admin</option>}
      </select>
     </label>
    </div>
    <div className="action-row">
     <button className="primary" disabled={busy}><UserPlus size={16}/>{editing?'บันทึกสิทธิ์':'เพิ่มสิทธิ์'}</button>
     {editing&&<button type="button" className="secondary" disabled={busy} onClick={reset}>ยกเลิก</button>}
    </div>
   </form>
   <div className="table-scroll access-members">
    <table>
     <thead><tr><th scope="col">บัญชี / Object ID</th><th scope="col">สิทธิ์</th><th scope="col">จัดการ</th></tr></thead>
     <tbody>{list.members.map(member=><tr key={member.id}>
      <td>{member.label&&<b>{member.label}</b>}<small>{member.id}</small></td>
      <td>{labels[member.role]}</td>
      <td>{member.editable&&<div className="access-actions">
       <button type="button" className="secondary" disabled={busy} onClick={()=>edit(member)}>{member.role==='revoked'?'ให้สิทธิ์อีกครั้ง':'แก้ไข'}</button>
       {member.role!=='revoked'&&<button type="button" className="secondary" disabled={busy} onClick={()=>{
        if(window.confirm('ถอนสิทธิ์ '+(member.label||member.id)+'?'))void save(member.id,member.label,'revoked');
       }}>ถอนสิทธิ์</button>}
      </div>}</td>
     </tr>)}</tbody>
    </table>
   </div>
  </>}
 </section>;
}
