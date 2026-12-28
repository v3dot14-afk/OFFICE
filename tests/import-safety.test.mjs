import {test} from 'node:test';
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {runInNewContext} from 'node:vm';
const src=readFileSync(new URL('../build/parts/base.js',import.meta.url),'utf8');
const start=src.indexOf('function atlAnalyzePackage(');
const end=src.indexOf('function atlConfirmImportSave(',start);
assert.ok(start>0&&end>start);
const detect=runInNewContext(src.slice(start,end)+'\natlAnalyzePackage',{ATL:{str:b=>new TextDecoder().decode(b)}});
const bytes=s=>new TextEncoder().encode(s);
test('DOCX with drawing and media is flagged',()=>{
  const files=new Map([['word/document.xml',bytes('<w:document><w:drawing /></w:document>')],['word/media/image1.png',bytes('raw')]]);
  assert.ok(detect(files,'docx').length>=1);
});
test('ordinary DOCX without extra objects has no structural warnings',()=>{
  const files=new Map([['word/document.xml',bytes('<w:document><w:p><w:r><w:t>Hello</w:t></w:r></w:p></w:document>')]]);
  assert.deepEqual(Array.from(detect(files,'docx')),[]);
});
test('XLSX chart detected',()=>assert.ok(detect(new Map([['xl/charts/chart1.xml',bytes('')]]),'xlsx').length));
test('PPTX group and notes detected',()=>{
  const files=new Map([['ppt/slides/slide1.xml',bytes('<p:sld><p:grpSp /></p:sld>')],['ppt/notesSlides/notesSlide1.xml',bytes('')]]);
  assert.ok(detect(files,'pptx').length>=2);
});
