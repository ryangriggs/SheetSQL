import test from 'node:test';
import assert from 'node:assert/strict';
import {readFile,readdir,stat} from 'node:fs/promises';
import {resolve,dirname,extname} from 'node:path';
import {fileURLToPath} from 'node:url';

const root=resolve(dirname(fileURLToPath(import.meta.url)),'..');
const docs=resolve(root,'docs');
const expected=['index.html','getting-started.html','sql.html','formulas.html','javascript.html','excel.html','safety.html'];

test('documentation contains every published guide and honest Excel write scope',async()=>{
 const files=await readdir(docs);
 for(const name of expected)assert.ok(files.includes(name),`missing docs/${name}`);
 for(const name of ['excel.html']){
  const html=await readFile(resolve(docs,name),'utf8');
  assert.match(html,/Excel queries and previewed SQL and JavaScript writes are available/i,`${name} must identify available Excel features`);
  assert.match(html,/JavaScript cell assignments, formula writes, insertions and logical deletions/i,`${name} must identify available Excel JavaScript writes`);
  assert.match(html,/connector-owned Windows Allow\/Deny prompt/i,`${name} must explain local connector approval`);
  assert.match(html,/never calls Save, SaveAs or Close/i,`${name} must explain no-save behavior`);
 }
});

test('JavaScript documentation marks query and staged-write execution available',async()=>{
 const html=await readFile(resolve(docs,'javascript.html'),'utf8');
 assert.match(html,/Queries and staged writes available/);
 assert.match(html,/tables\.inventory\.Main/);
 assert.match(html,/main\.\$columns/);
 assert.match(html,/resultColumns/);
 assert.match(html,/formulaAt/);
 assert.match(html,/new Formula/);
 assert.match(html,/new CellValue/);
 assert.match(html,/orders\.\$insert/);
 assert.match(html,/orders\.\$delete/);
 assert.match(html,/one destination table/);
 assert.match(html,/Google Sheets and Excel are untouched/);
 assert.doesNotMatch(html,/Not available in the current build/);
});

test('local documentation links resolve to files or directories',async()=>{
 for(const name of expected){
  const file=resolve(docs,name),html=await readFile(file,'utf8');
  assert.match(html,/<!doctype html>/i);
  assert.match(html,/href="\.\/docs\.css"/);
  for(const [,href] of html.matchAll(/href="([^"]+)"/g)){
   if(href.startsWith('#')||/^(?:https?:|mailto:)/.test(href))continue;
   const target=resolve(dirname(file),href.split('#')[0]);
   const info=await stat(target).catch(()=>null);
   assert.ok(info,`${name} has broken link ${href}`);
   if(href.endsWith('/'))assert.ok(info.isDirectory(),`${href} should be a directory`);
   else if(extname(target))assert.ok(info.isFile(),`${href} should be a file`);
  }
 }
});

test('application and README link to the documentation site',async()=>{
 const app=await readFile(resolve(root,'index.html'),'utf8');
 const readme=await readFile(resolve(root,'README.md'),'utf8');
 assert.match(app,/href="\.\/docs\/"/);
 assert.match(readme,/docs\/index\.html/);
});

test('formula documentation marks SQL inspection and writes as available',async()=>{
 const formulas=await readFile(resolve(docs,'formulas.html'),'utf8');
 const sql=await readFile(resolve(docs,'sql.html'),'utf8');
 assert.match(formulas,/id="sql-inspection"/);
 assert.match(formulas,/formula_at\(Total\)/);
 assert.match(formulas,/id="sql-write"/);
 assert.match(formulas,/cell_value\(79\.9375\)/);
 assert.doesNotMatch(formulas,/Planned SQL formula writing/);
 assert.match(sql,/has_formula/);
 assert.match(sql,/formula\('\=B2\*C2'\)/);
});
