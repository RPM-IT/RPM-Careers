import {CheckCircle2, CircleAlert, LoaderCircle} from 'lucide-react';
import {localize} from '@/lib/localize';

export type FileUploadStatus = {
 name: string;
 stage: 'preparing' | 'uploading' | 'verifying' | 'done' | 'error';
 percent: number;
 error?: string;
};

const labels = {
 preparing: 'กำลังเตรียมอัปโหลด',
 uploading: 'กำลังอัปโหลดไฟล์',
 verifying: 'กำลังตรวจสอบและบันทึกไฟล์',
 done: 'อัปโหลดไฟล์เรียบร้อยแล้ว',
 error: 'อัปโหลดไม่สำเร็จ',
};

export function UploadStatus({status, language}: {status: FileUploadStatus; language: 'th' | 'en'}) {
 const {stage, name, percent, error} = status;
 const failed = stage === 'error';
 const done = stage === 'done';
 const Icon = failed ? CircleAlert : done ? CheckCircle2 : LoaderCircle;
 return localize(
  <div className="file-upload-status" data-stage={stage}>
   <Icon size={20} className={failed || done ? undefined : 'spin'} aria-hidden="true"/>
   <div className="file-upload-detail">
    <div className="file-upload-heading">
     <strong role={failed ? 'alert' : 'status'}>{labels[stage]}</strong>
     {stage !== 'preparing' && !failed && <span>{percent}%</span>}
    </div>
    <span className="file-upload-name" title={name} translate="no">{name}</span>
    {!failed && !done && <progress max={100} value={stage === 'preparing' ? undefined : percent} aria-label="ความคืบหน้าการอัปโหลดไฟล์"/>}
    {failed && error && error !== labels.error && <small>{error}</small>}
   </div>
  </div>,
  language
 );
}
