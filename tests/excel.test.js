import assert from 'node:assert/strict';
import test from 'node:test';
import {ExcelBridgeClient,ExcelBridgeError} from '../src/excel.js';

const endpoint='http://127.0.0.1:55443';
const future='2999-01-01T00:00:00Z';
const response=(body,status=200)=>new Response(JSON.stringify(body),{status,headers:{'Content-Type':'application/json'}});
class MemoryStorage {
 constructor(){this.values=new Map();}
 getItem(key){return this.values.get(key)??null;}
 setItem(key,value){this.values.set(key,String(value));}
 removeItem(key){this.values.delete(key);}
}

test('Excel bridge requests explicitly target loopback and omit credentials',async()=>{
 let request;
 let client=new ExcelBridgeClient({fetchImpl:async(url,options)=>{request={url,options};return response({protocolVersion:'1',connectorVersion:'1.0.0',instanceId:'one',excelStatus:'not-implemented'});},storage:new MemoryStorage()});
 let health=await client.health();
 assert.equal(health.instanceId,'one');
 assert.equal(request.url,endpoint+'/v1/health');
 assert.equal(request.options.targetAddressSpace,'loopback');
 assert.equal(request.options.credentials,'omit');
 assert.equal(request.options.mode,'cors');
});

test('Excel bridge pairing persists only the session and validates its bearer token',async()=>{
 let storage=new MemoryStorage(),requests=[];
 let client=new ExcelBridgeClient({storage,fetchImpl:async(url,options)=>{
  requests.push({url,options});
  if(url.endsWith('/pair'))return response({protocolVersion:'1',instanceId:'one',tokenType:'Bearer',accessToken:'secret-token',expiresAt:future});
  return response({protocolVersion:'1',instanceId:'one',origin:'https://app.example',expiresAt:future});
 }});
 await client.pair('1234 5678');
 let session=await client.validate();
 assert.equal(session.origin,'https://app.example');
 assert.equal(requests[1].options.headers.Authorization,'Bearer secret-token');
 let stored=[...storage.values.values()].join(' ');
 assert.match(stored,/secret-token/);
 assert.doesNotMatch(stored,/12345678/);
 assert.equal(new ExcelBridgeClient({storage,fetchImpl:async()=>response({})}).paired,true);
});

test('Excel bridge waits for explicit local approval without sending a pairing code',async()=>{
 let storage=new MemoryStorage(),requests=[],polls=0;
 let client=new ExcelBridgeClient({storage,fetchImpl:async(url,options)=>{
  requests.push({url,options});
  if(url.endsWith('/pair'))return response({protocolVersion:'1',instanceId:'one',requestId:'a'.repeat(43),status:'pending',expiresAt:future},202);
  if(url.includes('/pair/')){
   polls++;
   if(polls===1)return response({protocolVersion:'1',instanceId:'one',requestId:'a'.repeat(43),status:'pending',expiresAt:future},202);
   return response({protocolVersion:'1',instanceId:'one',tokenType:'Bearer',accessToken:'approved-token',expiresAt:future});
  }
  throw Error('unexpected request');
 }});
 await client.pair();
 assert.deepEqual(JSON.parse(requests[0].options.body),{});
 assert.equal(requests[1].options.method,'GET');
 assert.equal(client.session.accessToken,'approved-token');
});

test('Excel bridge probe forgets a session when the connector instance changes',async()=>{
 let storage=new MemoryStorage();
 let first=new ExcelBridgeClient({storage,fetchImpl:async()=>response({protocolVersion:'1',instanceId:'old',tokenType:'Bearer',accessToken:'token',expiresAt:future})});
 await first.pair('12345678');
 let calls=0,newClient=new ExcelBridgeClient({storage,fetchImpl:async()=>{calls++;return response({protocolVersion:'1',connectorVersion:'1.0.0',instanceId:'new',excelStatus:'not-implemented'});}});
 let result=await newClient.probe();
 assert.equal(result.session,null);
 assert.equal(newClient.paired,false);
 assert.equal(calls,1);
});

test('Excel bridge retrieves workbook discovery only with the paired bearer session',async()=>{
 let storage=new MemoryStorage(),requests=[];
 let client=new ExcelBridgeClient({storage,fetchImpl:async(url,options)=>{
  requests.push({url,options});
  if(url.endsWith('/pair'))return response({protocolVersion:'1',instanceId:'one',tokenType:'Bearer',accessToken:'workbook-token',expiresAt:future});
  return response({protocolVersion:'1',instanceId:'one',excelStatus:'ready',workbooks:[{id:'opaque',name:'Book1',worksheets:[]}]});
 }});
 await assert.rejects(()=>client.workbooks(),error=>error.code==='not_paired');
 await client.pair('12345678');
 let discovery=await client.workbooks();
 assert.equal(discovery.workbooks[0].id,'opaque');
 assert.equal(requests.at(-1).url,endpoint+'/v1/workbooks');
 assert.equal(requests.at(-1).options.headers.Authorization,'Bearer workbook-token');
});

test('Excel bridge retrieves selected worksheet snapshots with bearer authorization',async()=>{
 let storage=new MemoryStorage(),requests=[],id='a'.repeat(32),first='b'.repeat(32),second='c'.repeat(32);
 let client=new ExcelBridgeClient({storage,fetchImpl:async(url,options)=>{
  requests.push({url,options});
  if(url.endsWith('/pair'))return response({protocolVersion:'1',instanceId:'one',tokenType:'Bearer',accessToken:'snapshot-token',expiresAt:future});
  return response({protocolVersion:'1',instanceId:'one',workbookId:id,name:'Book.xlsx',dateSystem:'1900',worksheets:[]});
 }});
 await client.pair('12345678');
 let snapshot=await client.snapshot(id,[first,second]);
 assert.equal(snapshot.name,'Book.xlsx');
 assert.equal(requests.at(-1).url,endpoint+`/v1/workbooks/${id}/snapshot?worksheetId=${first}&worksheetId=${second}`);
 assert.equal(requests.at(-1).options.headers.Authorization,'Bearer snapshot-token');
 await client.snapshot(id,[first],{allowLarge:true});
 assert.equal(requests.at(-1).url,endpoint+`/v1/workbooks/${id}/snapshot?worksheetId=${first}&allowLarge=true`);
 await client.snapshot(id,[first],{sparse:[{worksheetId:first,headerRow:4,dataStartRow:5,detectorColumns:[2,4],templateRowLimit:2}]});
 assert.equal(requests.at(-1).url,endpoint+`/v1/workbooks/${id}/snapshot`);
 assert.equal(requests.at(-1).options.method,'POST');
 assert.deepEqual(JSON.parse(requests.at(-1).options.body),{worksheets:[{worksheetId:first,headerRow:4,dataStartRow:5,detectorColumns:[2,4],templateRowLimit:2}],allowLarge:false});
 await assert.rejects(()=>client.snapshot('../path',[first]),error=>error.code==='invalid_workbook');
 await assert.rejects(()=>client.snapshot(id,[]),error=>error.code==='invalid_worksheet');
 await assert.rejects(()=>client.snapshot(id,[first],{sparse:[]}),error=>error.code==='invalid_worksheet');
 await assert.rejects(()=>client.snapshot(id,[first],{sparse:[{worksheetId:first,headerRow:4,dataStartRow:5,detectorColumns:[2],templateRowLimit:1048577}]}),error=>error.code==='invalid_worksheet');
});

test('Excel bridge submits bounded typed cell changes with bearer authorization',async()=>{
 let storage=new MemoryStorage(),requests=[],workbookId='a'.repeat(32),worksheetId='b'.repeat(32);
 let client=new ExcelBridgeClient({storage,fetchImpl:async(url,options)=>{
  requests.push({url,options});
  if(url.endsWith('/pair'))return response({protocolVersion:'1',instanceId:'one',tokenType:'Bearer',accessToken:'write-token',expiresAt:future});
  return response({protocolVersion:'1',instanceId:'one',workbookId,worksheetId,cellsWritten:1});
 }});
 await client.pair('12345678');
 let changes=[{row:2,column:3,expected:{stringValue:'old'},value:{formulaValue:'=A2*2'}}],guards=[{row:2,column:4,expected:null}];
 let result=await client.apply(workbookId,worksheetId,changes,guards),request=requests.at(-1);
 assert.equal(result.cellsWritten,1);
 assert.equal(request.url,endpoint+`/v1/workbooks/${workbookId}/apply`);
 assert.equal(request.options.method,'POST');
 assert.equal(request.options.headers.Authorization,'Bearer write-token');
 assert.deepEqual(JSON.parse(request.options.body),{worksheetId,changes,guards});
 await assert.rejects(()=>client.apply(workbookId,'bad',changes),error=>error.code==='invalid_worksheet');
 await assert.rejects(()=>client.apply(workbookId,worksheetId,[]),error=>error.code==='invalid_write');
});

test('Excel bridge exposes structured connector errors and readable reachability errors',async()=>{
 let rejected=new ExcelBridgeClient({storage:new MemoryStorage(),fetchImpl:async()=>response({protocolVersion:'1',error:{code:'pairing_failed',message:'The pairing code is invalid.'}},401)});
 await assert.rejects(()=>rejected.pair('12345678'),error=>error instanceof ExcelBridgeError&&error.code==='pairing_failed'&&error.status===401);
 let unreachable=new ExcelBridgeClient({storage:new MemoryStorage(),fetchImpl:async()=>{throw new TypeError('fetch failed');}});
 await assert.rejects(()=>unreachable.health(),error=>error.code==='bridge_unreachable'&&/loopback network access/.test(error.message));
});
