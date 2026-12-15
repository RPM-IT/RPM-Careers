import {headers} from 'next/headers';
import {authConfig,microsoftUser} from './microsoft-auth';

export async function getHRUser(){
 return microsoftUser((await headers()).get('cookie'));
}

export async function canManageCareers(){
 const user=await getHRUser();
 return !!user&&authConfig().admins.includes(user.userId.toLowerCase());
}
