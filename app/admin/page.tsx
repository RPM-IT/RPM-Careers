import {HRGate} from '@/components/careers/hr-gate';
import {MicrosoftSettings} from '@/components/careers/microsoft-settings';

export const dynamic = 'force-dynamic';

export default function AdminPage() {
 return <HRGate returnTo="/admin" adminOnly><MicrosoftSettings/></HRGate>;
}
