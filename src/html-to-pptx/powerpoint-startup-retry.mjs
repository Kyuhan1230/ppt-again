import {setTimeout as delay} from 'node:timers/promises';

// This marker is emitted only by the pre-activation process check. A busy
// guard after COM activation is never retried, because a user may have joined.
export const STARTUP_BUSY_MARKER='PPT_AGAIN_POWERPOINT_BUSY_BEFORE_OPEN';

export async function withPowerPointStartupRetry(run,{attempts=7,wait=()=>delay(500)}={}){
 for(let n=0;n<attempts;n++){
  try{return await run();}
  catch(error){
   if(n===attempts-1||!String(error?.stderr??'').includes(STARTUP_BUSY_MARKER))throw error;
   await wait();
  }
 }
 throw new Error('PowerPoint startup attempt count is invalid');
}
