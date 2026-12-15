import {getHRUser} from './hr-auth';
import {isAccessOwner,recruitmentRole} from './recruitment-access';

export async function canManageIntegrations(){
 const user=await getHRUser();
 if(!user)return false;
 try{
  const role=await recruitmentRole(user.userId);
  return role==='owner'||role==='admin';
 }catch{return false;}
}

export async function canClearApplicationData(){
 const user=await getHRUser();
 return !!user&&isAccessOwner(user.userId);
}
