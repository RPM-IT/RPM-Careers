import {headers} from 'next/headers';
import {microsoftUser} from './microsoft-auth';
import {recruitmentRole} from './recruitment-access';

export async function getHRUser(){
 return microsoftUser((await headers()).get('cookie'));
}

export async function canManageCareers(){
 const user=await getHRUser();
 if(!user)return false;
 try{
  const role=await recruitmentRole(user.userId);
  return role!==null&&role!=='revoked';
 }catch{return false;}
}
