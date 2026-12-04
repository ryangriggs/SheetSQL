const sameName=(left,right)=>String(left??'').localeCompare(String(right??''),undefined,{sensitivity:'base'})===0;

function selectedWorksheetNames(connection){
 const selected=new Set((connection.worksheetIds||[]).map(String));
 const sheets=[...(connection.availableSheets||[]),...(connection.sheets||[])];
 const names=[];
 for(const sheet of sheets){
  if(selected.has(String(sheet.id))&&!names.some(name=>sameName(name,sheet.name)))names.push(sheet.name);
 }
 return names;
}

function matchingWorkbooks(connection,workbooks,names){
 return workbooks.filter(workbook=>sameName(workbook.name,connection.title)&&names.every(name=>workbook.worksheets?.some(sheet=>sameName(sheet.name,name))));
}

function reboundConnection(connection,workbook,connectorInstanceId,names){
 const oldSheets=[...(connection.availableSheets||[]),...(connection.sheets||[])],oldNameById=new Map(oldSheets.map(sheet=>[String(sheet.id),sheet.name])),newByName=new Map((workbook.worksheets||[]).map(sheet=>[sheet.name.toLocaleLowerCase(),sheet])),options={};
 for(const [oldId,value] of Object.entries(connection.options||{})){
  const name=oldNameById.get(String(oldId)),sheet=name&&newByName.get(String(name).toLocaleLowerCase());
  if(sheet)options[String(sheet.id)]=value;
 }
 const selected=names.map(name=>newByName.get(String(name).toLocaleLowerCase())).filter(Boolean);
 return {...connection,id:workbook.id,title:workbook.name,readOnly:!!workbook.isReadOnly,connectorInstanceId,workbookInstanceId:workbook.instanceId,workbookInstanceLabel:workbook.instanceLabel,worksheetIds:selected.map(sheet=>sheet.id),availableSheets:(workbook.worksheets||[]).map(sheet=>({id:sheet.id,name:sheet.name,visibility:sheet.visibility})),sheets:selected.map(sheet=>({id:sheet.id,name:sheet.name,visibility:sheet.visibility})),options};
}

export function reconcileExcelConnections(connections,discovery,connectorInstanceId){
 const workbooks=discovery?.workbooks||[],rebound=[],issues=[];
 const updated=connections.map(connection=>{
  if(connection.provider!=='excel')return connection;
  const currentWorkbook=workbooks.find(workbook=>workbook.id===connection.id),selectedIds=new Set((connection.worksheetIds||[]).map(String));
  const current=currentWorkbook&&[...selectedIds].every(id=>currentWorkbook.worksheets?.some(sheet=>String(sheet.id)===id));
  if(current&&connection.connectorInstanceId===connectorInstanceId)return connection;
  const names=selectedWorksheetNames(connection),matches=matchingWorkbooks(connection,workbooks,names);
  if(matches.length!==1){
   issues.push({alias:connection.alias,reason:matches.length?'ambiguous':'not-found',workbook:connection.title});
   return connection;
  }
  rebound.push(connection.alias);
  return reboundConnection(connection,matches[0],connectorInstanceId,names);
 });
 return {connections:updated,rebound,issues};
}

export function reconnectIssueMessage(issues){
 if(!issues?.length)return '';
 return issues.map(issue=>issue.reason==='ambiguous'
  ? `Saved source ${issue.alias} matches multiple open workbooks named ${issue.workbook}. Close the duplicate or reconnect that source manually.`
  : `Saved source ${issue.alias} could not find an open workbook named ${issue.workbook}. Open it and refresh discovery.`).join('\n');
}
