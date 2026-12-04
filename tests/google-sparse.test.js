import test from 'node:test';
import assert from 'node:assert/strict';
import {a1Column,sparseProbeRanges,sparseRowSelections,sparseDataRanges,mergeSparseGoogleSheets} from '../src/google-sparse.js';
import {sheetModel} from '../src/core.js';

const value=stringValue=>({userEnteredValue:{stringValue},effectiveValue:{stringValue}});
const number=numberValue=>({userEnteredValue:{numberValue},effectiveValue:{numberValue}});
const formula=(formulaValue,effective='')=>({userEnteredValue:{formulaValue},effectiveValue:{stringValue:effective}});

test('Google sparse probes quote sheet names and use configured physical columns',()=>{
 assert.equal(a1Column(1),'A');assert.equal(a1Column(27),'AA');assert.equal(a1Column(16384),'XFD');
 let ranges=sparseProbeRanges([{title:"O'Brien",headerRow:4,dataStartRow:5,gridRows:10005,width:31,detectorColumns:[1,4]}]);
 assert.deepEqual(ranges,["'O''Brien'!A4:AE4","'O''Brien'!A5:A10005","'O''Brien'!D5:D10005"]);
});

test('Google sparse selection distinguishes physical formulas from truly blank detector cells',()=>{
 let config={key:'google1\0Templates',sheetId:7,title:'Templates',headerRow:4,dataStartRow:5,gridRows:10,width:3,detectorColumns:[1]},probe={sheets:[{properties:{sheetId:7,title:'Templates',gridProperties:{rowCount:10,columnCount:3}},data:[{startRow:3,startColumn:0,rowData:[{values:[value('id'),value('total'),value('note')]}]},{startRow:4,startColumn:0,rowData:[{values:[number(1)]},{values:[]},{values:[number(2)]},{values:[]},{values:[formula('=""')]}]}]}]},limits=new Map([[config.key,2]]),selection=sparseRowSelections(probe,[config],limits)[0];
 assert.deepEqual(selection.rows,[5,6,7,8,9]);
 assert.deepEqual(sparseDataRanges([selection]),["'Templates'!A5:C9"]);
 let data={sheets:[{properties:probe.sheets[0].properties,data:[{startRow:4,startColumn:0,rowData:[{values:[number(1),formula('=A5*2','2')]},{values:[{},formula('=A6*2'),value('preset')]},{values:[number(2),formula('=A7*2','4')]},{values:[]},{values:[formula('=""'),formula('=A9*2')]}]}]}]},raw=mergeSparseGoogleSheets(probe,data,[selection])[0],model=sheetModel('google1',raw,{headerRow:4,dataStartRow:5,templateColumns:['id']});
 assert.equal(model.sparse,true);assert.equal(model.last,10);
 assert.deepEqual(model.rows.map(row=>row.id),[5,7,9]);
 assert.deepEqual(model.templateRows.map(row=>row.id),[6,8]);
 assert.equal(model.templateRows[0].cells[1].formula,'=A6*2');
 assert.equal(model.templateRows[0].values[2],'preset');
});

test('Google sparse row ranges remain bounded for fragmented data',()=>{
 let selection={title:'Data',width:2,rows:Array.from({length:250},(_,index)=>index*2+2)},ranges=sparseDataRanges([selection],100);
 assert.ok(ranges.length<=100);assert.equal(ranges[0].startsWith("'Data'!A"),true);assert.equal(ranges.at(-1).endsWith(':B500'),true);
});
