const quoteSheet=title=>"'"+String(title).replaceAll("'","''")+"'";

export function a1Column(column){
 let value=Math.trunc(Number(column));
 if(value<1)throw Error('Google Sheets columns are one-based.');
 let out='';
 while(value){value--;out=String.fromCharCode(65+value%26)+out;value=Math.floor(value/26);}
 return out;
}

export function sparseProbeRanges(configs){
 let ranges=[];
 for(const config of configs){
  const sheet=quoteSheet(config.title),lastColumn=a1Column(config.width),lastRow=Math.max(config.dataStartRow,config.gridRows);
  ranges.push(`${sheet}!A${config.headerRow}:${lastColumn}${config.headerRow}`);
  for(const column of config.detectorColumns)ranges.push(`${sheet}!${a1Column(column)}${config.dataStartRow}:${a1Column(column)}${lastRow}`);
 }
 return ranges;
}

function occupiedDetectorRows(sheet,config){
 let occupied=new Set(),detectors=new Set(config.detectorColumns.map(column=>column-1));
 for(const block of sheet?.data||[])for(const [rowOffset,row] of (block.rowData||[]).entries())for(const [columnOffset,cell] of (row.values||[]).entries()){
  let rowNumber=(block.startRow||0)+rowOffset+1,column=(block.startColumn||0)+columnOffset;
  if(rowNumber>=config.dataStartRow&&rowNumber<=config.gridRows&&detectors.has(column)&&(cell.userEnteredValue||cell.effectiveValue))occupied.add(rowNumber);
 }
 return occupied;
}

export function sparseRowSelections(probe,configs,templateLimits=new Map()){
 let byId=new Map((probe.sheets||[]).map(sheet=>[sheet.properties?.sheetId,sheet])),selections=[];
 for(const config of configs){
  let occupied=occupiedDetectorRows(byId.get(config.sheetId),config),rows=[...occupied].sort((a,b)=>a-b),limit=Math.max(0,Math.trunc(Number(templateLimits.get(config.key))||0));
  if(limit)for(let row=config.dataStartRow;row<=config.gridRows&&limit;row++)if(!occupied.has(row)){rows.push(row);limit--;}
  rows.sort((a,b)=>a-b);selections.push({...config,rows});
 }
 return selections;
}

function reduceRuns(runs,maximum){
 while(runs.length>maximum){
  let best=0,gap=Infinity;
  for(let index=0;index<runs.length-1;index++){let candidate=runs[index+1][0]-runs[index][1]-1;if(candidate<gap){gap=candidate;best=index;}}
  runs.splice(best,2,[runs[best][0],runs[best+1][1]]);
 }
 return runs;
}

export function sparseDataRanges(selections,maximumRanges=100){
 let entries=[];
 for(const selection of selections){
  let runs=[];
  for(const row of selection.rows){let last=runs.at(-1);if(last&&row===last[1]+1)last[1]=row;else runs.push([row,row]);}
  for(const run of runs)entries.push({selection,run});
 }
 if(entries.length>maximumRanges){
  entries=[];
  let allowance=Math.max(1,Math.floor(maximumRanges/Math.max(1,selections.length)));
  for(const selection of selections){let runs=[];for(const row of selection.rows){let last=runs.at(-1);if(last&&row===last[1]+1)last[1]=row;else runs.push([row,row]);}for(const run of reduceRuns(runs,allowance))entries.push({selection,run});}
 }
 return entries.map(({selection,run})=>`${quoteSheet(selection.title)}!A${run[0]}:${a1Column(selection.width)}${run[1]}`);
}

export function mergeSparseGoogleSheets(probe,data,selections){
 let probeById=new Map((probe.sheets||[]).map(sheet=>[sheet.properties?.sheetId,sheet])),dataById=new Map((data?.sheets||[]).map(sheet=>[sheet.properties?.sheetId,sheet]));
 return selections.map(selection=>{
  let first=probeById.get(selection.sheetId),second=dataById.get(selection.sheetId);
  return {properties:first?.properties||second?.properties||selection.properties,data:[...(first?.data||[]),...(second?.data||[])],sparse:true,sparseRows:[...selection.rows]};
 });
}
