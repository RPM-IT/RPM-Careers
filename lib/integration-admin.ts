import {authConfig} from './microsoft-auth';
import {getHRUser} from './hr-auth';

export async function canManageIntegrations(){
 const user=await getHRUser();
 if(!user)return false;
 const id=user.userId.toLowerCase();
 const admins=(process.env.M365_SETUP_OBJECT_IDS??'').split(',').map(value=>value.trim().toLowerCase());
 return authConfig().admins.includes(id)&&admins.includes(id);
}
