// Load the official SDK without blocking the task pane's first paint.
export function loadOffice({document=globalThis.document,getOffice=()=>globalThis.Office,timeout=20000}={}){
 if(getOffice()?.onReady)return Promise.resolve(getOffice());
 return new Promise((resolve,reject)=>{
  const script=document.createElement('script');
  let settled=false;
  const finish=error=>{
   if(settled)return;settled=true;clearTimeout(timer);
   script.onload=null;script.onerror=null;
   if(error){script.remove();reject(new Error(error));}else resolve(getOffice());
  };
  const timer=setTimeout(()=>finish('Microsoft’s connection service is taking too long. Check your network, then choose Retry connection.'),timeout);
  script.src='https://appsforoffice.microsoft.com/lib/1/hosted/office.js';script.async=true;
  script.onload=()=>finish(getOffice()?.onReady?null:'Microsoft’s connection service did not initialize. Choose Retry connection.');
  script.onerror=()=>finish('Microsoft’s connection service could not load. Check your network, then choose Retry connection.');
  document.head.append(script);
 });
}
