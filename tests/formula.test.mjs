import {test} from 'node:test';
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {runInNewContext} from 'node:vm';
const source=readFileSync(new URL('../build/parts/formula.js',import.meta.url),'utf8');
const FX=runInNewContext(source+'\nFX');
const sheet=[[1,2,3],[4,5,6],[7,8,9]];
const ctx={getVal:(sh,c,r)=>{if(sh&&sh!=='Sheet 1')throw FX.err('#REF!');return sheet[r]?.[c]??null}};
function value(formula){return FX.evaluate(formula.replace(/^=/,''),ctx)}
for(const [formula,expected] of [
  ['=SUM(A1:A3)',12],['=AVERAGE(A1:A3)',4],['=COUNT(A1:C3)',9],
  ['=COUNTIF(A1:A3,">2")',2],['=SUMIF(A1:A3,">2",B1:B3)',13],
  ['=COUNTIFS(A1:A3,">2",B1:B3,"<8")',1],
  ['=SUMIFS(C1:C3,A1:A3,">2",B1:B3,"<8")',6],
  ['=IF(1,42,1/0)',42],['=IFERROR(1/0,99)',99],
  ['=IFNA(7,2)',7],['=IFS(0,1,1,2)',2],
  ['=-2^2',-4],['=2^3^2',512],['=50%',0.5],
  ['=ROUND(-1.25,1)',-1.3],['=MOD(-3,2)',1],
  ['=VLOOKUP(4,A1:C3,2,FALSE)',5],['=INDEX(A1:C3,2,3)',6],
  ['=MATCH(7,A1:A3,0)',3],['=XMATCH(7,A1:A3)',3],
  ['=XLOOKUP(7,A1:A3,C1:C3)',9],['=LET(x,5,x*3)',15],
  ["='Sheet 1'!A1",1],['=$A$1+B2',6],
  ['=LEN("a""b")',3],['=TRIM("  a   b  ")','a b'],
  ['=TEXTJOIN("-",TRUE,"a","", "b")','a-b'],
])test(formula,()=>assert.equal(value(formula),expected));
for(const [formula,code] of [
  ['=1/0','#DIV/0!'],['=FOOBAR(1)','#NAME?'],
  ['=IF(0,42,1/0)','#DIV/0!'],['=SQRT(-1)','#NUM!'],
  ['=XLOOKUP(99,A1:A3,C1:C3)','#N/A'],
  ['=IFERROR(5,1/0)',null],
])test(formula,()=>{
  if(code)assert.throws(()=>value(formula),e=>e.fxErr===code);
  else assert.equal(value(formula),5);
});
