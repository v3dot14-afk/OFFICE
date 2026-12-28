import {test} from 'node:test';
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {runInNewContext} from 'node:vm';
const read=p=>readFileSync(new URL(p,import.meta.url),'utf8');
const source=read('../build/parts/formula.js')+'\n'+read('../build/parts/sheets.js')
  .replace('return {init};','return {init,recalc,setState:v=>{state=v}};')
  .replace("if(typeof document!=='undefined'){","globalThis.__testS=S;if(false){")
  .replace('if(typeof module!==','if(false && typeof module!==');
const context={};runInNewContext(source,context);const S=context.__testS;
test('sparse rows from ordinary XLSX do not crash recalculation',()=>{
  const sh={name:'Данные',rows:[[null,{v:'2'}],[null,{v:'=B1+3'}]]};
  S.setState({sheets:[sh],active:0,sel:{r:0,c:0}});
  assert.doesNotThrow(()=>S.recalc());
  assert.equal(sh.rows[1][1]._val,5);
});
