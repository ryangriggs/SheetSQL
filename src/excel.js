export const EXCEL_BRIDGE_URL='http://127.0.0.1:55443';
const SESSION_KEY='sheetsql.excel.session.v1';

export class ExcelBridgeError extends Error {
 constructor(message,{code='bridge_error',status=0,cause}={}){super(message,{cause});this.name='ExcelBridgeError';this.code=code;this.status=status;}
}

function browserSessionStorage(){try{return globalThis.sessionStorage;}catch{return null;}}
async function loopbackPermissionDenied(){
 if(globalThis.location?.protocol!=='https:'||!globalThis.navigator?.permissions?.query)return false;
 try{return (await globalThis.navigator.permissions.query({name:'loopback-network'})).state==='denied';}catch{}
 try{return (await globalThis.navigator.permissions.query({name:'local-network-access'})).state==='denied';}catch{}
 return false;
}

export class ExcelBridgeClient {
 constructor({endpoint=EXCEL_BRIDGE_URL,fetchImpl=globalThis.fetch?.bind(globalThis),storage=browserSessionStorage(),timeoutMs=12000}={}){
  if(typeof fetchImpl!=='function')throw Error('A fetch implementation is required.');
  this.endpoint=endpoint.replace(/\/$/,'');this.fetchImpl=fetchImpl;this.storage=storage;this.timeoutMs=timeoutMs;this.session=this.#restore();
 }
 get paired(){return !!this.session&&Date.parse(this.session.expiresAt)>Date.now();}
 async health(){return this.#request('/v1/health',{operation:'health'});}
 async pair(code){
  code=String(code??'').replace(/\s/g,'');
  if(code&&!/^\d{8}$/.test(code))throw new ExcelBridgeError('Enter the eight-digit fallback code shown by the connector.',{code:'invalid_pairing_code'});
  let paired=await this.#request('/v1/pair',{operation:'connection request',method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(code?{code}:{})});
  if(paired.status==='pending')paired=await this.#awaitApproval(paired);
  if(paired.protocolVersion!=='1'||paired.tokenType!=='Bearer'||!paired.accessToken)throw new ExcelBridgeError('The connector returned an unsupported pairing response.',{code:'invalid_response'});
  this.session={instanceId:paired.instanceId,accessToken:paired.accessToken,expiresAt:paired.expiresAt};this.#save();
  return paired;
 }
 async validate(){
  if(!this.paired){this.disconnect();throw new ExcelBridgeError('This browser tab is not paired with the connector.',{code:'not_paired'});}
  try{return await this.#request('/v1/session',{operation:'session',headers:{Authorization:`Bearer ${this.session.accessToken}`}});}
  catch(error){if(error.status===401)this.disconnect();throw error;}
 }
 async workbooks(){
  if(!this.paired){this.disconnect();throw new ExcelBridgeError('This browser tab is not paired with the connector.',{code:'not_paired'});}
  try{return await this.#request('/v1/workbooks',{operation:'workbook discovery',headers:{Authorization:`Bearer ${this.session.accessToken}`}});}
  catch(error){if(error.status===401)this.disconnect();throw error;}
 }
 async snapshot(workbookId,worksheetIds,{allowLarge=false,sparse=null}={}){
  if(!this.paired){this.disconnect();throw new ExcelBridgeError('This browser tab is not paired with the connector.',{code:'not_paired'});}
  if(!/^[a-f0-9]{32}$/i.test(String(workbookId??'')))throw new ExcelBridgeError('Select an open Excel workbook first.',{code:'invalid_workbook'});
  if(!Array.isArray(worksheetIds)||!worksheetIds.length||worksheetIds.some(id=>!/^[a-f0-9]{32}$/i.test(String(id??''))))throw new ExcelBridgeError('Select one or more Excel worksheets first.',{code:'invalid_worksheet'});
  if(sparse!==null){if(!Array.isArray(sparse)||sparse.length!==worksheetIds.length||sparse.some(item=>!item||!worksheetIds.includes(item.worksheetId)||!Number.isInteger(item.headerRow)||item.headerRow<1||!Number.isInteger(item.dataStartRow)||item.dataStartRow<1||!Array.isArray(item.detectorColumns)||!item.detectorColumns.length||item.detectorColumns.some(column=>!Number.isInteger(column)||column<1||column>16384)||(item.templateRowLimit!==undefined&&(!Number.isInteger(item.templateRowLimit)||item.templateRowLimit<0||item.templateRowLimit>1048576))))throw new ExcelBridgeError('Sparse worksheet settings are invalid. Reload the table schema.',{code:'invalid_worksheet'});try{return await this.#request(`/v1/workbooks/${encodeURIComponent(workbookId)}/snapshot`,{operation:'sparse worksheet snapshot',method:'POST',headers:{Authorization:`Bearer ${this.session.accessToken}`,'Content-Type':'application/json'},body:JSON.stringify({worksheets:sparse,allowLarge}),timeoutMs:Math.max(this.timeoutMs,75000)});}catch(error){if(error.status===401)this.disconnect();throw error;}}
  let query=new URLSearchParams();for(const id of [...new Set(worksheetIds)])query.append('worksheetId',id);
  if(allowLarge)query.set('allowLarge','true');
  try{return await this.#request(`/v1/workbooks/${encodeURIComponent(workbookId)}/snapshot?${query}`,{operation:'worksheet snapshot',headers:{Authorization:`Bearer ${this.session.accessToken}`},timeoutMs:Math.max(this.timeoutMs,75000)});}
  catch(error){if(error.status===401)this.disconnect();throw error;}
 }
 async apply(workbookId,worksheetId,changes,guards=[],templateRows=null){
  if(!this.paired){this.disconnect();throw new ExcelBridgeError('This browser tab is not paired with the connector.',{code:'not_paired'});}
  if(!/^[a-f0-9]{32}$/i.test(String(workbookId??'')))throw new ExcelBridgeError('Select an open Excel workbook first.',{code:'invalid_workbook'});
  if(!/^[a-f0-9]{32}$/i.test(String(worksheetId??'')))throw new ExcelBridgeError('The Excel worksheet identity is invalid. Refresh and preview again.',{code:'invalid_worksheet'});
  if(!Array.isArray(changes)||!changes.length)throw new ExcelBridgeError('At least one Excel cell change is required.',{code:'invalid_write'});
  if(!Array.isArray(guards))throw new ExcelBridgeError('Excel cell guards are invalid.',{code:'invalid_write'});
  try{return await this.#request(`/v1/workbooks/${encodeURIComponent(workbookId)}/apply`,{operation:'Excel write',method:'POST',headers:{Authorization:`Bearer ${this.session.accessToken}`,'Content-Type':'application/json'},body:JSON.stringify({worksheetId,changes,guards,...(templateRows?{templateRows}:{})}),timeoutMs:Math.max(this.timeoutMs,120000)});}
  catch(error){if(error.status===401)this.disconnect();throw error;}
 }
 async probe(){
  const health=await this.health();
  if(this.session&&health.instanceId!==this.session.instanceId)this.disconnect();
  let session=null;if(this.paired)session=await this.validate();
  return {health,session};
 }
 disconnect(){this.session=null;try{this.storage?.removeItem(SESSION_KEY);}catch{}}
 async #awaitApproval(pending){
  if(!/^[A-Za-z0-9_-]{32,64}$/.test(String(pending.requestId??''))||!Number.isFinite(Date.parse(pending.expiresAt)))throw new ExcelBridgeError('The connector returned an invalid approval request.',{code:'invalid_response'});
  while(Date.now()<Date.parse(pending.expiresAt)){
   await new Promise(resolve=>setTimeout(resolve,400));
   const result=await this.#request(`/v1/pair/${encodeURIComponent(pending.requestId)}`,{operation:'connection approval'});
   if(result.status!=='pending')return result;
  }
  throw new ExcelBridgeError('The local connection request expired. Try again.',{code:'connection_expired',status:410});
 }
 async #request(path,{operation,method='GET',headers={},body,timeoutMs=this.timeoutMs}={}){
  const controller=new AbortController(),timer=setTimeout(()=>controller.abort(),timeoutMs);
  let response;
  try{
   response=await this.fetchImpl(this.endpoint+path,{method,headers,body,mode:'cors',cache:'no-store',credentials:'omit',targetAddressSpace:'loopback',signal:controller.signal});
  }catch(cause){
   const timedOut=cause?.name==='AbortError';
   const denied=!timedOut&&await loopbackPermissionDenied();
   throw new ExcelBridgeError(timedOut?'The Excel connector did not respond in time.':denied?'This site is blocked from reaching the connector. Allow loopback or local network access in the browser site settings, then try again.':'Cannot reach the Excel connector. Start it, then allow loopback network access if your browser asks.',{code:timedOut?'bridge_timeout':denied?'loopback_permission_denied':'bridge_unreachable',cause});
  }finally{clearTimeout(timer);}
  let payload=null;try{payload=await response.json();}catch{}
  if(!response.ok){let detail=payload?.error;throw new ExcelBridgeError(detail?.message||`The Excel connector rejected ${operation||'the request'} (${response.status}).`,{code:detail?.code||`http_${response.status}`,status:response.status});}
  if(!payload||payload.protocolVersion!=='1')throw new ExcelBridgeError('The connector returned an unsupported response.',{code:'invalid_response',status:response.status});
  return payload;
 }
 #restore(){
  try{let value=JSON.parse(this.storage?.getItem(SESSION_KEY)||'null');if(value?.endpoint===this.endpoint&&value.instanceId&&value.accessToken&&Date.parse(value.expiresAt)>Date.now())return value;}catch{}
  try{this.storage?.removeItem(SESSION_KEY);}catch{}return null;
 }
 #save(){try{this.storage?.setItem(SESSION_KEY,JSON.stringify({...this.session,endpoint:this.endpoint}));}catch{}}
}
