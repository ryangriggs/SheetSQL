import assert from 'node:assert/strict';
import test from 'node:test';
import {reconcileExcelConnections,reconnectIssueMessage} from '../src/excel-reconnect.js';

const saved={provider:'excel',id:'old-book',alias:'excel1',title:'Book.xlsx',connectorInstanceId:'old-instance',workbookInstanceLabel:'Excel instance 1',worksheetIds:['old-data'],availableSheets:[{id:'old-data',name:'Data',visibility:'visible'},{id:'old-other',name:'Other',visibility:'visible'}],sheets:[{id:'old-data',name:'Data',visibility:'visible',rowCount:20}],options:{'old-data':{header:true,headerRow:4,dataStartRow:5,templateConfigured:true,templateColumns:['id']},'old-other':{header:false}}};
const workbook={id:'new-book',instanceId:'new-excel',instanceLabel:'Excel instance 1',name:'Book.xlsx',isReadOnly:false,worksheets:[{id:'new-data',name:'Data',visibility:'visible'},{id:'new-other',name:'Other',visibility:'hidden'}]};

test('saved Excel sources rebind opaque workbook and worksheet IDs without losing table configuration',()=>{
 const result=reconcileExcelConnections([saved,{provider:'google',id:'g',alias:'google1'}],{workbooks:[workbook]},'new-instance');
 assert.deepEqual(result.rebound,['excel1']);
 assert.deepEqual(result.issues,[]);
 const rebound=result.connections[0];
 assert.equal(rebound.id,'new-book');
 assert.equal(rebound.connectorInstanceId,'new-instance');
 assert.equal(rebound.workbookInstanceId,'new-excel');
 assert.deepEqual(rebound.worksheetIds,['new-data']);
 assert.deepEqual(rebound.options['new-data'],saved.options['old-data']);
 assert.equal(rebound.options['old-data'],undefined);
 assert.deepEqual(rebound.sheets,[{id:'new-data',name:'Data',visibility:'visible'}]);
 assert.equal(result.connections[1].alias,'google1');
});

test('current saved Excel IDs remain unchanged',()=>{
 const current={...saved,id:'new-book',connectorInstanceId:'new-instance',worksheetIds:['new-data'],availableSheets:workbook.worksheets};
 const result=reconcileExcelConnections([current],{workbooks:[workbook]},'new-instance');
 assert.equal(result.connections[0],current);
 assert.deepEqual(result.rebound,[]);
});

test('ambiguous and missing workbooks are not rebound silently',()=>{
 const duplicate={...workbook,id:'another-book',instanceId:'another-excel'};
 const ambiguous=reconcileExcelConnections([saved],{workbooks:[workbook,duplicate]},'new-instance');
 assert.equal(ambiguous.connections[0].id,'old-book');
 assert.equal(ambiguous.issues[0].reason,'ambiguous');
 assert.match(reconnectIssueMessage(ambiguous.issues),/multiple open workbooks/);
 const missing=reconcileExcelConnections([saved],{workbooks:[]},'new-instance');
 assert.equal(missing.issues[0].reason,'not-found');
 assert.match(reconnectIssueMessage(missing.issues),/Open it and refresh discovery/);
});
