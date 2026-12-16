'use client';
import {salaryLabel} from '@/lib/salary-options';
import {useEffect,useState} from 'react';
import {RpmLogo} from '@/components/careers/rpm-logo';
import {ArrowRight,BriefcaseBusiness,MapPin,Search,Building2,Anchor,ArrowUpRight} from 'lucide-react';
import {type CompanyContent,type Job} from '@/lib/careers-content';
export function CareersHome({language,onApply}:{language:'th'|'en';onApply:(position?:string)=>void}){
 const t=(th:string,en:string)=>language==='en'?en:th;
 const [jobs,setJobs]=useState<Job[]>([]),[company,setCompany]=useState<CompanyContent|null>(null),[state,setState]=useState('loading'),[query,setQuery]=useState('');
 async function load(){setState('loading');try{const r=await fetch('/api/careers');if(!r.ok)throw Error();const data=await r.json() as {jobs:Job[];company:CompanyContent};setJobs(data.jobs);setCompany(data.company);setState('ready');}catch{setState('error');}}
 useEffect(()=>{load()},[]);
 const visible=jobs.filter(j=>[j.data.titleTh,j.data.titleEn,j.data.department,j.data.location].join(' ').toLowerCase().includes(query.toLowerCase()));
 const paragraphs=company?t(company.aboutTh,company.aboutEn).trim().split(/\r?\n\s*\r?\n/):[];
 const facts=[
  [Anchor,t('ท่าจอดเรือและการบริการ','Marina & hospitality')],
  [Building2,t('ชุมชนริมน้ำ','Waterfront community')],
  [MapPin,t('ภูเก็ต ประเทศไทย','Phuket, Thailand')],
 ] as const;
 return <div className="careers-home"><section className="careers-hero"><div className="hero-copy"><span className="eyebrow">CAREERS AT ROYAL PHUKET MARINA</span><h1>{t('ร่วมสร้างประสบการณ์','Create extraordinary')}<br/>{t('ที่พิเศษไปด้วยกัน','experiences together.')}</h1><p>{t('ก้าวต่อไปของคุณ เริ่มต้นที่ Royal Phuket Marina','Your next chapter starts at Royal Phuket Marina.')}</p><a className="primary" href="#open-positions">{t('ดูตำแหน่งงานว่าง','Explore open positions')} <ArrowRight size={18}/></a></div><div className="marina-mark" aria-hidden="true"><RpmLogo height={82} tone="gold"/><span>PHUKET · THAILAND</span><div className="marina-waves"/></div></section><section className="company-intro" aria-labelledby="company-intro-title">
  <div className="company-intro-heading">
   <h2 id="company-intro-title">{t('รู้จัก Royal Phuket Marina','About Royal Phuket Marina')}</h2>
   <a className="secondary" href="https://www.royalphuketmarina.com/" target="_blank" rel="noreferrer">
    {t('เว็บไซต์บริษัท','Company website')} <ArrowUpRight size={16} aria-hidden="true"/>
   </a>
  </div>
  <div className="company-intro-body">
   <div className="company-story">
    {company?paragraphs.map((paragraph,index)=><p key={index}>{paragraph.trim()}</p>):
     state==='error'?<div className="company-load-state" role="alert">
      <p>{t('โหลดข้อมูลบริษัทไม่สำเร็จ','Unable to load company information.')}</p>
      <button type="button" className="secondary" onClick={load}>{t('ลองใหม่','Try again')}</button>
     </div>:<p className="company-load-state" role="status">{t('กำลังโหลดข้อมูลบริษัท…','Loading company information…')}</p>}
   </div>
   <ul className="company-facts">
    {facts.map(([Icon,label])=><li key={label}><Icon size={17} aria-hidden="true"/>{label}</li>)}
   </ul>
  </div>
 </section><section id="open-positions" className="open-positions"><div className="vacancies-heading"><div><span className="eyebrow">FIND YOUR NEXT OPPORTUNITY</span><h2>{t('ตำแหน่งงานที่เปิดรับ','Open positions')}</h2><p>{t('ค้นหาโอกาสที่เหมาะกับคุณ แล้วสมัครผ่านแบบฟอร์มออนไลน์','Find the right opportunity and apply online.')}</p></div><label className="search"><Search size={19}/><input aria-label={t('ค้นหาตำแหน่งงาน','Search positions')} placeholder={t('ชื่อตำแหน่ง แผนก หรือสถานที่','Position, department or location')} value={query} onChange={e=>setQuery(e.target.value)}/></label></div>{state==='loading'?<div className="empty" role="status">{t('กำลังโหลดตำแหน่งงาน…','Loading open positions…')}</div>:state==='error'?<div className="empty" role="alert"><p>{t('โหลดตำแหน่งงานไม่สำเร็จ','Unable to load open positions.')}</p><button className="secondary" onClick={load}>{t('ลองใหม่','Try again')}</button></div>:!visible.length?<div className="vacancy-empty"><BriefcaseBusiness size={34}/><h3>{query?t('ไม่พบตำแหน่งที่ค้นหา','No matching positions'):t('ขณะนี้ยังไม่มีตำแหน่งที่เปิดรับ','No positions are currently open')}</h3><p>{t('สามารถฝากประวัติไว้ให้ทีม HR พิจารณาโอกาสในอนาคตได้','You can leave your application with HR for future opportunities.')}</p><button className="secondary" onClick={()=>onApply()}>{t('ฝากประวัติ / สมัครงานทั่วไป','Submit a general application')}<ArrowRight size={16}/></button></div>:<div className="job-grid">{visible.map(job=><article className="job-card" key={job.id}><div className="job-meta"><span>{job.data.department||t('Royal Phuket Marina','Royal Phuket Marina')}</span><span className="open-badge">{t('เปิดรับสมัคร','Now hiring')}</span></div><h3>{language==='en'?(job.data.titleEn||job.data.titleTh):job.data.titleTh}</h3><p className="job-location"><MapPin size={16}/>{job.data.location||t('ภูเก็ต ประเทศไทย','Phuket, Thailand')}</p>{job.data.salary&&<p className="job-salary">{t('เงินเดือน: ','Salary: ')}{salaryLabel(job.data.salary,language)}</p>}{(job.data.detailsTh||job.data.detailsEn)&&<details className="job-description"><summary>{t('รายละเอียดและคุณสมบัติ','Responsibilities & qualifications')}</summary><p>{language==='en'?(job.data.detailsEn||job.data.detailsTh):(job.data.detailsTh||job.data.detailsEn)}</p></details>}<button className="primary" onClick={()=>onApply(language==='en'?(job.data.titleEn||job.data.titleTh):job.data.titleTh)}>{t('สมัครตำแหน่งนี้','Apply for this position')}<ArrowRight size={17}/></button></article>)}</div>}</section></div>;
}
