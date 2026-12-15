import {GraphError} from './sharepoint-provision';
import {createRuntime,findListItem,getRuntime,updateRuntime,type SharePointContext} from './sharepoint-store';

const dateFormat=new Intl.DateTimeFormat('en-GB',{timeZone:'Asia/Bangkok',year:'2-digit',month:'2-digit',day:'2-digit'});
const sequenceGroup='application-sequences';

export function isApplicationNumber(value:string){
 return /^\d{6}-(?:\d{3,}|[0-9A-F]{4,8})$/.test(value);
}

async function nextSequence(ctx:SharePointContext,day:string){
 const key='application-sequence:'+day;
 for(let attempt=0;attempt<12;attempt++){
  const previous=await getRuntime<{number:number}>(ctx,key);
  if(!previous){
   try{
    await createRuntime(ctx,key,sequenceGroup,{number:1});
    return 1;
   }catch(error){
    // Graph can report a unique-column conflict with different status codes.
    if(!await getRuntime(ctx,key))throw error;
   }
  }else{
   const number=previous.value.number+1;
   if(!Number.isSafeInteger(number)||number<2)throw new GraphError(502,'InvalidApplicationSequence');
   try{
    await updateRuntime(ctx,previous,sequenceGroup,{number});
    return number;
   }catch(error){
    if(!(error instanceof GraphError)||![409,412].includes(error.status))throw error;
   }
  }
 }
 throw new GraphError(503,'ApplicationSequenceBusy');
}

export async function allocateApplicationNumber(ctx:SharePointContext,created:string){
 const date=dateFormat.formatToParts(new Date(created));
 const part=(type:string)=>date.find(value=>value.type===type)?.value;
 const day=part('year')!+part('month')!+part('day')!;
 for(let attempt=0;attempt<12;attempt++){
  const number=await nextSequence(ctx,day);
  const id=day+'-'+String(number).padStart(3,'0');
  // Older IDs had at least four characters and can consist entirely of digits.
  if(number<1000||!await getRuntime(ctx,'application:'+id)&&!await findListItem(ctx,'Applications','ApplicationNumber',id))return id;
 }
 throw new GraphError(503,'ApplicationSequenceBusy');
}
