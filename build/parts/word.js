/* ============ Atlantis Office — Текст: DOCX + ODT ============ */
(function(){
'use strict';
const W = (()=>{

/* ---------- Модель ---------- */
const FONTS=['Segoe UI','Arial','Calibri','Times New Roman','Courier New','Georgia','Verdana','Tahoma'];
const SIZES=[8,9,10,11,12,14,16,18,22,28,36];
const DEF_SIZE=11;

let model=[];
let fileName='Без имени';
let fileExt=null;        // 'docx' | 'odt' | null
let dirty=false;
let importRisks=null;
let sourcePackage=null, sourceDocMeta=null;
let opaqueBlocks=new Map();
let pendingBlock=null;   // стиль абзаца для кнопки «Обычный/Заголовок»
function markDirty(value){dirty=!!value}

function R(t,ex){return Object.assign({t:t||'',b:0,i:0,u:0,s:0,color:'',size:0,font:'',hi:''},ex||{})}
function emptyBlock(type){return {type:type||'p',align:'left',size:0,runs:[R('')]}}

function sampleModel(){
  return [
    {type:'h1',align:'left',size:0,runs:[R('Atlantis Office — Текст')]},
    {type:'p',align:'left',size:0,runs:[R('Это автономный редактор документов из состава компактного офисного пакета Atlantis Office. Он открывает и сохраняет файлы '),R('DOCX',{b:1}),R(' и '),R('ODT',{i:1}),R(' без единой внешней зависимости: форматы — это ZIP-контейнеры с XML, а весь код работает прямо в браузере.')]},
    {type:'h2',align:'left',size:0,runs:[R('Что умеет редактор')]},
    {type:'li',align:'left',size:0,runs:[R('Полужирный, курсив, подчёркнутый и зачёркнутый текст, цвет и выделение')]},
    {type:'li',align:'left',size:0,runs:[R('Заголовки двух уровней, выравнивание абзацев, маркированный список')]},
    {type:'li',align:'left',size:0,runs:[R('Собственный ZIP-движок: сжатие Deflate через CompressionStream браузера')]},
    {type:'li',align:'left',size:0,runs:[R('Файл можно просто перетащить в окно')]},
    {type:'p',align:'left',size:0,runs:[R('')]},
    {type:'p',align:'center',size:0,runs:[R('Ctrl+S — сохранить',{b:1}),R('  ·  Ctrl+O — открыть  ·  Ctrl+P — печать')]},
    {type:'p',align:'left',size:0,runs:[R('Попробуйте выделить этот текст и изменить начертание на ленте — как и в Atlantis Word Processor, здесь ничего лишнего, только документ.')]},
  ];
}

/* ---------- Модель ↔ DOM ---------- */
function runToEl(r){
  const s=document.createElement('span');
  if(r.b)s.style.fontWeight='700';
  if(r.i)s.style.fontStyle='italic';
  const dec=[]; if(r.u)dec.push('underline'); if(r.s)dec.push('line-through');
  if(dec.length)s.style.textDecorationLine=dec.join(' ');
  if(r.color)s.style.color=r.color;
  if(r.hi)s.style.backgroundColor=r.hi;
  const sz=r.size||0;
  s.style.fontSize=(sz?sz:DEF_SIZE)+'pt';
  if(r.font)s.style.fontFamily=r.font;
  s.textContent=r.t;
  return s;
}
function blockToEl(b){
  if(b.type==='opaque'){
    const box=document.createElement('div');box.className='atl-opaque';box.contentEditable='false';
    box.dataset.opaque=b.id;box.textContent='▧ '+b.label+' — сохраняется без редактирования';return box;
  }
  const el=document.createElement(b.type==='h1'?'h1':b.type==='h2'?'h2':'p');
  if(b.type==='li')el.classList.add('atl-li');
  if(b.align&&b.align!=='left')el.style.textAlign=b.align;
  if(b.size)el.style.fontSize=b.size+'pt';
  if(!b.runs.length||!b.runs.some(r=>r.t)){el.appendChild(document.createElement('br'));return el}
  b.runs.forEach(r=>el.appendChild(runToEl(r)));
  return el;
}
function render(){
  const page=atl$('#atl-page');
  page.innerHTML='';
  model.forEach(b=>page.appendChild(blockToEl(b)));
  markDirty(false);
  updateStatus();
}

function runKey(r){return [r.b,r.i,r.u,r.s,r.color,r.size,r.font,r.hi].join('|')}
function domRuns(el,block){
  const out=[];
  const push=(text,st)=>{
    if(!text)return;
    const last=out[out.length-1];
    const key=[st.b,st.i,st.u,st.s,st.color,st.size,st.font,st.hi].join('|');
    if(last&&last._key===key){last.t+=text}
    else out.push(Object.assign(R(text),st,{_key:key}));
  };
  const walk=(node,st)=>{
    for(const n of node.childNodes){
      if(n.nodeType===3){push(n.nodeValue,st)}
      else if(n.nodeType===1){
        if(n.localName==='br'){push('\n',st);continue}
        const ns=Object.assign({},st);
        applyDomStyle(n,ns,block);
        walk(n,ns);
      }
    }
  };
  walk(el,{b:0,i:0,u:0,s:0,color:'',size:0,font:'',hi:''});
  out.forEach(r=>delete r._key);
  if(!out.length)out.push(R(''));
  return out;
}
function applyDomStyle(el,st,block){
  const tag=(el.localName||'').toLowerCase();
  if(tag==='b'||tag==='strong')st.b=1;
  if(tag==='i'||tag==='em')st.i=1;
  if(tag==='u')st.u=1;
  if(tag==='s'||tag==='strike'||tag==='del')st.s=1;
  const cs=el.style||{};
  if(cs.fontWeight&&(cs.fontWeight==='bold'||parseFloat(cs.fontWeight)>=600))st.b=1;
  if(cs.fontStyle==='italic')st.i=1;
  if(cs.textDecorationLine){
    if(cs.textDecorationLine.includes('underline'))st.u=1;
    if(cs.textDecorationLine.includes('line-through'))st.s=1;
  }
  if(cs.color)st.color=ATL.normColor(cs.color);
  if(cs.backgroundColor)st.hi=ATL.normColor(cs.backgroundColor);
  if(cs.fontSize)st.size=pxToPt(parseFloat(cs.fontSize));
  if(cs.fontFamily)st.font=String(cs.fontFamily).replace(/["']/g,'').split(',')[0].trim();
  if(tag==='font'){
    const sz=el.getAttribute('size');
    if(sz&&!st.size){const map={'1':8,'2':10,'3':12,'4':14,'5':18,'6':24,'7':36};st.size=map[sz]||0}
    const c=el.getAttribute('color'); if(c&&!st.color)st.color=ATL.normColor(c);
    const f=el.getAttribute('face'); if(f&&!st.font)st.font=f;
  }
}
function pxToPt(px){return Math.round(px*72/96*100)/100}
function blockFromEl(el){
  const tag=(el.localName||'').toLowerCase();
  const b=emptyBlock(tag==='h1'?'h1':tag==='h2'?'h2':(tag==='li'||el.classList.contains('atl-li')?'li':'p'));
  const al=(el.style&&el.style.textAlign)||'';
  if(al==='center'||al==='right'||al==='justify')b.align=al;
  if(el.style&&el.style.fontSize)b.size=pxToPt(parseFloat(el.style.fontSize));
  b.runs=domRuns(el,b);
  return b;
}
function domToModel(){
  const page=atl$('#atl-page');
  model=[];
  const consume=(el)=>{
    if(el.dataset?.opaque){const original=opaqueBlocks.get(el.dataset.opaque);if(original)model.push(original);return}
    if((el.localName||'').toLowerCase()==='ul'||(el.localName||'').toLowerCase()==='ol'){
      Array.from(el.children).forEach(li=>{if((li.localName||'').toLowerCase()==='li'){model.push(blockFromEl(li));model[model.length-1].type='li'}});
      return;
    }
    const tag=(el.localName||'').toLowerCase();
    if(['p','h1','h2','div','li'].includes(tag))model.push(blockFromEl(el));
  };
  Array.from(page.children).forEach(consume);
  if(!model.length)model=[emptyBlock('p')];
  markDirty(true);
  updateStatus();
}

/* ---------- Статус ---------- */
function docText(){return model.map(b=>b.runs?.map(r=>r.t).join('')||'').join('\n')}
function updateStatus(){
  const t=docText();
  const words=t.split(/\s+/).filter(Boolean).length;
  const pages=Math.max(1,Math.ceil(words/420));
  atl$('#st-words').textContent='Слов: '+words;
  atl$('#st-chars').textContent='Знаков: '+t.length;
  atl$('#st-pages').textContent='Стр.: '+pages;
}

/* ---------- Панель инструментов ---------- */
function focusPage(){const p=atl$('#atl-page');if(!p.contains(window.getSelection().anchorNode))p.focus()}
function exec(cmd,val){focusPage();try{document.execCommand(cmd,false,val||null)}catch(e){}}
function wrapSelection(style){
  const sel=window.getSelection();
  if(!sel.rangeCount)return false;
  const r=sel.getRangeAt(0);
  if(!atl$('#atl-page').contains(r.commonAncestorContainer))return false;
  if(r.collapsed)return false;
  const span=document.createElement('span');
  Object.assign(span.style,style);
  try{r.surroundContents(span)}
  catch(e){try{const frag=r.extractContents();span.appendChild(frag);r.insertNode(span)}catch(e2){return false}}
  sel.removeAllRanges();sel.addRange(r);
  return true;
}
function applyBlock(tag){
  const sel=window.getSelection();
  if(!sel.rangeCount)return;
  let el=sel.anchorNode;
  if(el.nodeType===3)el=el.parentElement;
  const page=atl$('#atl-page');
  while(el&&el!==page&&!['P','H1','H2','LI'].includes(el.tagName))el=el.parentElement;
  if(!el||el===page)return;
  const cur=(el.tagName==='H1'&&tag==='h1')||(el.tagName==='H2'&&tag==='h2')||((el.tagName==='LI'||el.classList.contains('atl-li'))&&tag==='li');
  const target=cur?'p':tag;
  if(target==='li'){
    el.classList.add('atl-li');
    el.style.textAlign=el.style.textAlign||'left';
    domToModel();return;
  }
  el.classList.remove('atl-li');
  const neu=document.createElement(target);
  if(el.style.textAlign)neu.style.textAlign=el.style.textAlign;
  if(el.style.fontSize)neu.style.fontSize=el.style.fontSize;
  while(el.firstChild)neu.appendChild(el.firstChild);
  el.replaceWith(neu);
  const r=document.createRange();r.setStart(neu,0);r.collapse(true);
  sel.removeAllRanges();sel.addRange(r);
  neu.focus();
  domToModel();
}
function toggleBullet(){applyBlock('li')}

function setFontSize(pt){
  const sel=window.getSelection();
  if(!sel.rangeCount)return;
  const r=sel.getRangeAt(0);
  if(!atl$('#atl-page').contains(r.commonAncestorContainer))return;
  if(r.collapsed){
    // применяем к текущему абзацу
    let el=sel.anchorNode; if(el&&el.nodeType===3)el=el.parentElement;
    while(el&&el!==atl$('#atl-page')&&!['P','H1','H2'].includes(el.tagName))el=el.parentElement;
    if(el&&el!==atl$('#atl-page')){el.style.fontSize=pt+'pt';domToModel()}
    return;
  }
  wrapSelection({fontSize:pt+'pt'});
  domToModel();
}
function setFontName(f){exec('fontName',f);domToModel()}
function setColor(c){wrapSelection({color:c});domToModel()}
function setHi(c){wrapSelection({backgroundColor:c});domToModel()}
function clearFormat(){exec('removeFormat');domToModel()}

function updateToolbar(){
  try{
    atl$$('#atl-ribbon [data-cmd]').forEach(b=>{
      const cmd=b.getAttribute('data-cmd');
      if(['bold','italic','underline','strikeThrough'].includes(cmd)){
        let on=false;try{on=document.queryCommandState(cmd)}catch(e){}
        b.classList.toggle('on',!!on);
      }
    });
  }catch(e){}
  const sel=window.getSelection();
  if(sel&&sel.rangeCount){
    let el=sel.anchorNode; if(el&&el.nodeType===3)el=el.parentElement;
    const page=atl$('#atl-page');
    while(el&&el!==page&&!['P','H1','H2','LI'].includes(el.tagName))el=el.parentElement;
    const bs=atl$('#w-block');
    if(bs&&el&&el!==page){
      const tag=el.tagName;
      bs.value=tag==='H1'?'h1':tag==='H2'?'h2':((tag==='LI'||el.classList.contains('atl-li'))?'li':'p');
    }
  }
}

/* ---------- DOCX ---------- */
function docxRunContent(t){
  let buf='';const out=[];
  for(const ch of t){
    if(ch==='\n'||ch==='\t'){
      if(buf){out.push('<w:t xml:space="preserve">'+ATL.escXml(buf)+'</w:t>');buf=''}
      out.push(ch==='\n'?'<w:br/>':'<w:tab/>');
    }else buf+=ch;
  }
  if(buf)out.push('<w:t xml:space="preserve">'+ATL.escXml(buf)+'</w:t>');
  return out.join('');
}
function docxRun(r){
  const pr=[];
  if(r.b)pr.push('<w:b/>');
  if(r.i)pr.push('<w:i/>');
  if(r.u)pr.push('<w:u w:val="single"/>');
  if(r.s)pr.push('<w:strike/>');
  if(r.font)pr.push('<w:rFonts w:ascii="'+ATL.escXml(r.font)+'" w:hAnsi="'+ATL.escXml(r.font)+'" w:cs="'+ATL.escXml(r.font)+'"/>');
  const sz=r.size||DEF_SIZE;
  pr.push('<w:sz w:val="'+Math.round(sz*2)+'"/><w:szCs w:val="'+Math.round(sz*2)+'"/>');
  if(r.color)pr.push('<w:color w:val="'+r.color.replace('#','')+'"/>');
  if(r.hi)pr.push('<w:shd w:val="clear" w:color="auto" w:fill="'+r.hi.replace('#','')+'"/>');
  return '<w:r>'+(pr.length?'<w:rPr>'+pr.join('')+'</w:rPr>':'')+docxRunContent(r.t)+'</w:r>';
}
function docxBlock(b){
  if(b.type==='opaque')return b.xml;
  const pPr=[];
  if(b.type==='h1')pPr.push('<w:pStyle w:val="Heading1"/>');
  else if(b.type==='h2')pPr.push('<w:pStyle w:val="Heading2"/>');
  const al=(b.align||'left').replace('justify','both');
  if(al!=='left')pPr.push('<w:jc w:val="'+al+'"/>');
  if(b.size&&b.size!==DEF_SIZE)pPr.push('<w:spacing w:after="120"/>');
  let inner='';
  if(b.type==='li')inner+='<w:r><w:t xml:space="preserve">• </w:t></w:r>';
  inner+=b.runs.map(docxRun).join('');
  return '<w:p>'+(pPr.length?'<w:pPr>'+pPr.join('')+'</w:pPr>':'')+inner+'</w:p>';
}
const DOCX_STYLES='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
+'<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
+'<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Segoe UI" w:hAnsi="Segoe UI"/><w:sz w:val="'+(DEF_SIZE*2)+'"/><w:szCs w:val="'+(DEF_SIZE*2)+'"/></w:rPr></w:rPrDefault>'
+'<w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="276" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>'
+'<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>'
+'<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="240" w:after="120"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:color w:val="0B3A52"/><w:sz w:val="54"/><w:szCs w:val="54"/></w:rPr></w:style>'
+'<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="200" w:after="100"/><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:color w:val="0E5566"/><w:sz w:val="42"/><w:szCs w:val="42"/></w:rPr></w:style>'
+'</w:styles>';
const DOCX_CONTENT_TYPES='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
+'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
+'<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
+'<Default Extension="xml" ContentType="application/xml"/>'
+'<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
+'<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
+'</Types>';
const DOCX_RELS='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
+'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
+'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
+'</Relationships>';
const DOCX_DOC_RELS='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
+'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
+'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
+'</Relationships>';

function buildDocx(mdl,meta=null){
  const root=meta?.namespaces||'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
  const section=meta?.section||'<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>';
  const xml='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
   +'<w:document '+root+'><w:body>'
   +mdl.map(docxBlock).join('')
   +section
   +'</w:body></w:document>';
  return [
    {name:'[Content_Types].xml',data:ATL.u8(DOCX_CONTENT_TYPES)},
    {name:'_rels/.rels',data:ATL.u8(DOCX_RELS)},
    {name:'word/document.xml',data:ATL.u8(xml)},
    {name:'word/_rels/document.xml.rels',data:ATL.u8(DOCX_DOC_RELS)},
    {name:'word/styles.xml',data:ATL.u8(DOCX_STYLES)},
  ];
}

function docxMeta(doc){
  const attrs=Array.from(doc.documentElement.attributes).filter(a=>a.name==='xmlns'||a.name.startsWith('xmlns:'));
  const namespaces=attrs.map(a=>a.name+'="'+ATL.escXml(a.value)+'"').join(' ');
  const body=byLocal(doc,'body')[0];
  const section=body?kidsLocal(body,'sectPr')[0]:null;
  return {namespaces,section:section?new XMLSerializer().serializeToString(section):null};
}
function opaqueDocx(node,label){
  const block={id:ATL.uid('block'),type:'opaque',label,xml:new XMLSerializer().serializeToString(node),runs:[R('')]};
  opaqueBlocks.set(block.id,block);
  return block;
}
function mergeDocx(source,generated){
  const xml=generated.find(f=>f.name==='word/document.xml');
  const files=[];
  for(const [name,data] of source)files.push({name,data:name===xml.name?xml.data:data});
  if(!source.has(xml.name))files.push(xml);
  return files;
}
function parseDocx(files){
  const doc=atlXmlParse(ATL.str(files.get('word/document.xml')));
  sourceDocMeta=docxMeta(doc);opaqueBlocks=new Map();
  const body=byLocal(doc,'body')[0]||doc.documentElement;
  const mdl=[];
  const HL={yellow:'#ffff00',green:'#00ff00',cyan:'#00ffff',magenta:'#ff00ff',blue:'#0000ff',red:'#ff0000',darkblue:'#00008b',darkcyan:'#008b8b',darkred:'#8b0000',darkyellow:'#8b8b00',darkgray:'#a9a9a9',lightgray:'#d3d3d3',black:'#000000',white:'#ffffff'};
  const paraFromEl=(p)=>{
    const b=emptyBlock('p');
    const pPr=kidsLocal(p,'pPr')[0];
    let isLi=false,align='left';
    if(pPr){
      const st=kidsLocal(pPr,'pStyle')[0]; if(st){const v=st.getAttribute('w:val')||'';if(v==='Heading1')b.type='h1';else if(v==='Heading2')b.type='h2'}
      const jc=kidsLocal(pPr,'jc')[0]; if(jc){const v=jc.getAttribute('w:val')||'';if(['center','right','both'].includes(v))align=v==='both'?'justify':v}
      if(kidsLocal(pPr,'numPr').length)isLi=true;
    }
    b.align=align;
    if(isLi)b.type='li';
    // runs
    const runs=[];
    byLocal(p,'r').forEach(r=>{
      const st={b:0,i:0,u:0,s:0,color:'',size:0,font:'',hi:''};
      const rPr=kidsLocal(r,'rPr')[0];
      if(rPr){
        if(kidsLocal(rPr,'b').length)st.b=1;
        if(kidsLocal(rPr,'i').length)st.i=1;
        const u=kidsLocal(rPr,'u')[0]; if(u){const v=u.getAttribute('w:val');if(!v||v==='single'||v==='1')st.u=1}
        if(kidsLocal(rPr,'strike').length)st.s=1;
        const sz=kidsLocal(rPr,'sz')[0]; if(sz)st.size=parseFloat(sz.getAttribute('w:val'))/2;
        const col=kidsLocal(rPr,'color')[0]; if(col){const v=col.getAttribute('w:val');if(v&&v!=='auto')st.color='#'+v.toLowerCase()}
        const rf=kidsLocal(rPr,'rFonts')[0]; if(rf){const f=rf.getAttribute('w:ascii');if(f)st.font=f}
        const hl=kidsLocal(rPr,'highlight')[0]; if(hl){const v=hl.getAttribute('w:val');if(v&&HL[v])st.hi=HL[v]}
      }
      let t='';
      const walk=(n)=>{
        for(const c of n.childNodes){
          if(c.nodeType===3||c.nodeType===4){if(n.localName!=='t')t+=c.nodeValue}
          else if(c.nodeType===1){
            if(c.localName==='t')t+=c.textContent;
            else if(c.localName==='tab')t+='\t';
            else if(c.localName==='br'||c.localName==='cr')t+='\n';
            else walk(c);
          }
        }
      };
      walk(r);
      if(t)runs.push(R(t,st));
    });
    if(!runs.length)runs.push(R(''));
    // склеиваем соседние одинаковые фрагменты
    b.runs=[];
    runs.forEach(r=>{
      const key=runKey(r);const last=b.runs[b.runs.length-1];
      if(last&&runKey(last)===key)last.t+=r.t;else b.runs.push(r);
    });
    if(!b.runs.length)b.runs.push(R(''));
    return b;
  };
  Array.from(body.children).forEach(child=>{
    if(child.localName==='sectPr')return;
    if(child.localName==='p'){
      const special=byLocal(child,'drawing').length||byLocal(child,'pict').length||byLocal(child,'object').length||byLocal(child,'sdt').length||byLocal(child,'hyperlink').length||byLocal(child,'ins').length||byLocal(child,'del').length;
      mdl.push(special?opaqueDocx(child,'Абзац с объектом или ссылкой'):paraFromEl(child));
    }else mdl.push(opaqueDocx(child,child.localName==='tbl'?'Таблица':'Элемент документа'));
  });
  if(!mdl.length)mdl.push(emptyBlock('p'));
  return mdl;
}

/* ---------- ODT ---------- */
const ODT_NS='xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"';
const ODT_STYLES='<?xml version="1.0" encoding="UTF-8"?>'
+'<office:document-styles '+ODT_NS+' office:version="1.2"><office:font-face-decls>'
+'<style:font-face style:name="Segoe UI" svg:font-family="Segoe UI"/>'
+'</office:font-face-decls><office:styles>'
+'<style:default-style style:family="paragraph"><style:paragraph-properties fo:orphans="2" fo:widows="2" fo:hyphenate="false"/><style:text-properties style:font-name="Segoe UI" fo:font-size="11pt" fo:language="ru" fo:country="RU"/></style:default-style>'
+'<style:style style:name="Standard" style:family="paragraph" style:class="text"/>'
+'<style:style style:name="Heading_20_1" style:display-name="Heading 1" style:family="paragraph" style:parent-style-name="Standard" style:next-style-name="Standard"><style:paragraph-properties fo:margin-top="0.42cm" fo:margin-bottom="0.21cm"/><style:text-properties fo:font-size="20pt" fo:font-weight="bold"/></style:style>'
+'<style:style style:name="Heading_20_2" style:display-name="Heading 2" style:family="paragraph" style:parent-style-name="Standard" style:next-style-name="Standard"><style:paragraph-properties fo:margin-top="0.3cm" fo:margin-bottom="0.15cm"/><style:text-properties fo:font-size="14pt" fo:font-weight="bold"/></style:style>'
+'<style:style style:name="P_bullet" style:family="paragraph" style:parent-style-name="Standard"><style:paragraph-properties fo:margin-left="0.65cm" fo:text-indent="-0.4cm"/></style:style>'
+'</office:styles><office:automatic-styles>'
+'<style:page-layout style:name="pm1"><style:page-layout-properties fo:page-width="21.001cm" fo:page-height="29.7cm" fo:margin-top="2cm" fo:margin-bottom="2cm" fo:margin-left="2cm" fo:margin-right="2cm" style:print-orientation="portrait"/></style:page-layout>'
+'</office:automatic-styles><office:master-styles><style:master-page style:name="Standard" style:page-layout-name="pm1"/></office:master-styles>'
+'</office:document-styles>';
const ODT_MANIFEST='<?xml version="1.0" encoding="UTF-8"?>'
+'<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.2">'
+'<manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.text" manifest:version="1.2"/>'
+'<manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>'
+'<manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/>'
+'</manifest:manifest>';

function buildOdt(mdl){
  const textStyles=new Map(), paraStyles=new Map();
  let tN=0,pN=0;
  function textStyleId(r){
    const key=[r.b,r.i,r.u,r.s,r.color,r.size||0,r.font,r.hi].join('|');
    if(textStyles.has(key))return textStyles.get(key);
    const name='T'+(++tN);
    const p=[];
    if(r.b)p.push('fo:font-weight="bold"');
    if(r.i)p.push('fo:font-style="italic"');
    if(r.u)p.push('style:text-underline-style="solid"');
    if(r.s)p.push('style:text-line-through-style="solid"');
    if(r.color)p.push('fo:color="'+r.color+'"');
    if(r.hi)p.push('fo:background-color="'+r.hi+'"');
    if(r.font)p.push('style:font-name="'+ATL.escXml(r.font)+'"');
    if(r.size&&r.size!==DEF_SIZE)p.push('fo:font-size="'+r.size+'pt"');
    textStyles.set(key,{name,props:p.join(' ')});
    return name;
  }
  function paraStyleId(b){
    const key=(b.align||'left')+'|'+(b.size||0);
    if(paraStyles.has(key))return paraStyles.get(key);
    const name='P'+(++pN);
    const p=[];
    const al=b.align||'left';
    if(al!=='left')p.push('fo:text-align="'+(al==='justify'?'justify':al)+'"');
    if(b.size)p.push('fo:font-size="'+b.size+'pt"');
    paraStyles.set(key,{name,props:p.join(' '),parent:b.type==='li'?'P_bullet':'Standard'});
    return name;
  }
  function spanXml(r){
    const content=odtEscaped(r.t);
    const name=textStyleId(r);
    return '<text:span text:style-name="'+name+'">'+content+'</text:span>';
  }
  function odtEscaped(t){
    let buf='';const out=[];
    for(const ch of t){
      if(ch==='\n'||ch==='\t'){
        if(buf){out.push(ATL.escXml(buf));buf=''}
        out.push(ch==='\n'?'<text:line-break/>':'<text:tab/>');
      }else buf+=ch;
    }
    if(buf)out.push(ATL.escXml(buf));
    return out.join('');
  }
  function blockXml(b){
    if(b.type==='opaque')return '<text:p>'+ATL.escXml('[Неподдерживаемый объект DOCX: '+b.label+']')+'</text:p>';
    const runs=b.runs.map(spanXml).join('');
    if(b.type==='li'){
      return '<text:list text:style-name="L_bullet"><text:list-item><text:p text:style-name="P_bullet">'+runs+'</text:p></text:list-item></text:list>';
    }
    if(b.type==='h1'||b.type==='h2'){
      const st=b.type==='h1'?'Heading_20_1':'Heading_20_2';
      const lvl=b.type==='h1'?'1':'2';
      return '<text:h text:style-name="'+st+'" text:outline-level="'+lvl+'">'+runs+'</text:h>';
    }
    const st=paraStyleId(b);
    return '<text:p text:style-name="'+st+'">'+runs+'</text:p>';
  }
  let auto='';
  paraStyles.forEach(v=>{
    auto+='<style:style style:name="'+v.name+'" style:family="paragraph" style:parent-style-name="'+v.parent+'">'+(v.props?'<style:paragraph-properties '+v.props+'/>':'')+'</style:style>';
  });
  textStyles.forEach(v=>{
    auto+='<style:style style:name="'+v.name+'" style:family="text">'+(v.props?'<style:text-properties '+v.props+'/>':'')+'</style:style>';
  });
  const xml='<?xml version="1.0" encoding="UTF-8"?>'
   +'<office:document-content '+ODT_NS+' office:version="1.2">'
   +'<office:automatic-styles>'
   +'<text:list-style style:name="L_bullet"><text:list-level-style-bullet text:level="1" text:bullet-char="•"><style:list-level-properties text:space-before="0.45cm" text:min-label-width="0.4cm"/></text:list-level-style-bullet></text:list-style>'
   +auto+'</office:automatic-styles>'
   +'<office:body><office:text>'+mdl.map(blockXml).join('')+'</office:text></office:body></office:document-content>';
  return [
    {name:'mimetype',data:ATL.u8('application/vnd.oasis.opendocument.text'),store:true},
    {name:'META-INF/manifest.xml',data:ATL.u8(ODT_MANIFEST)},
    {name:'content.xml',data:ATL.u8(xml)},
    {name:'styles.xml',data:ATL.u8(ODT_STYLES)},
  ];
}

function parseLength(v){
  if(!v)return 0;
  const m=String(v).match(/^([\d.]+)\s*(pt|cm|mm|in|px)?$/);
  if(!m)return 0;
  const n=parseFloat(m[1]);const u=m[2]||'pt';
  return n*(u==='cm'?28.3465:u==='mm'?2.83465:u==='in'?72:u==='px'?0.75:1);
}
function parseOdt(files){
  const content=atlXmlParse(ATL.str(files.get('content.xml')));
  let stylesDoc=null;
  try{stylesDoc=atlXmlParse(ATL.str(files.get('styles.xml')))}catch(e){}
  // карта стилей: имя -> {parent, textProps, paraProps}
  const smap={};
  const collect=(doc)=>{
    if(!doc)return;
    byLocal(doc,'style').forEach(st=>{
      const nm=st.getAttribute('style:name');if(!nm)return;
      const rec={parent:st.getAttribute('style:parent-style-name')||'',text:{},para:{}};
      const tp=kidsLocal(st,'text-properties')[0];
      if(tp){const o={};for(const a of tp.attributes){
        if(a.localName==='font-weight')o.b=a.value;
        if(a.localName==='font-style')o.i=a.value;
        if(a.localName==='color')o.color=a.value;
        if(a.localName==='font-size')o.size=parseLength(a.value);
        if(a.localName==='background-color')o.hi=a.value;
        if(a.localName==='text-underline-style'&&a.value!=='none')o.u='1';
        if(a.localName==='text-line-through-style'&&a.value!=='none')o.s='1';
        if(a.localName==='font-name')o.font=a.value;
      }rec.text=o}
      const pp=kidsLocal(st,'paragraph-properties')[0];
      if(pp){for(const a of pp.attributes){
        if(a.localName==='text-align')rec.para.align=a.value;
      }}
      smap[nm]=rec;
    });
    // default-style
    byLocal(doc,'default-style').forEach(st=>{
      const fam=st.getAttribute('style:family')||'';
      const rec=smap['#default-'+fam]||(smap['#default-'+fam]={parent:'',text:{},para:{}});
      const tp=kidsLocal(st,'text-properties')[0];
      if(tp){for(const a of tp.attributes){
        if(a.localName==='font-size')rec.text.size=parseLength(a.value);
        if(a.localName==='font-name')rec.text.font=a.value;
      }}
    });
  };
  collect(content);collect(stylesDoc);
  function resolveText(name){
    const out={b:0,i:0,u:0,s:0,color:'',size:0,font:'',hi:''};
    let cur=name,guard=0;
    const def=smap['#default-paragraph'];
    if(def){if(def.text.size)out.size=def.text.size;if(def.text.font)out.font=def.text.font}
    while(cur&&smap[cur]&&guard++<20){
      const r=smap[cur];
      if(r.text.b==='bold')out.b=1;
      if(r.text.i==='italic')out.i=1;
      if(r.text.u)out.u=1;
      if(r.text.s)out.s=1;
      if(r.text.color)out.color=ATL.normColor(r.text.color);
      if(r.text.hi&&r.text.hi!=='transparent')out.hi=ATL.normColor(r.text.hi);
      if(r.text.size)out.size=r.text.size;
      if(r.text.font)out.font=r.text.font;
      cur=r.parent;
    }
    return out;
  }
  function resolvePara(name){
    let align='left',cur=name,guard=0;
    while(cur&&smap[cur]&&guard++<20){
      const r=smap[cur];
      if(r.para.align)align=r.para.align==='justify'?'justify':r.para.align;
      cur=r.parent;
    }
    return align;
  }
  const mdl=[];
  const runsFrom=(node,base,out)=>{
    for(const n of node.childNodes){
      if(n.nodeType===3||n.nodeType===4){out.push(R(n.nodeValue,base));continue}
      if(n.nodeType!==1)continue;
      const ln=n.localName;
      if(ln==='span'){
        const st=Object.assign({},base,resolveText(n.getAttribute('text:style-name')||''));
        runsFrom(n,st,out);
      }else if(ln==='line-break'){out.push(R('\n',base))}
      else if(ln==='tab'){out.push(R('\t',base))}
      else if(ln==='s'){const c=parseInt(n.getAttribute('text:c')||'1');out.push(R(' '.repeat(c),base))}
      else if(ln==='a'){runsFrom(n,base,out)}
      else if(ln==='p'||ln==='h'){/* вложенные — пропускаем обёртку, текст уже в модели */}
      else runsFrom(n,base,out);
    }
  };
  const paraFrom=(el,kind)=>{
    const b=emptyBlock(kind==='h1'||kind==='h2'?kind:'p');
    const sn=el.getAttribute('text:style-name')||'';
    b.align=resolvePara(sn);
    if(kind==='li')b.type='li';
    if(el.localName==='h'){
      const lvl=parseInt(el.getAttribute('text:outline-level')||'1');
      const parentStyle=(smap[sn]&&smap[sn].parent)||sn;
      if(lvl===2||/Heading_20_2|Heading 2/.test(sn+' '+parentStyle))b.type='h2';
      else b.type='h1';
    }
    const out=[];
    runsFrom(el,{b:0,i:0,u:0,s:0,color:'',size:0,font:'',hi:''},out);
    b.runs=[];
    out.forEach(r=>{const last=b.runs[b.runs.length-1];if(last&&runKey(last)===runKey(r))last.t+=r.t;else b.runs.push(r)});
    if(!b.runs.length)b.runs.push(R(''));
    return b;
  };
  const walk=(el)=>{
    for(const n of el.children){
      const ln=n.localName;
      if(ln==='p')mdl.push(paraFrom(n,'p'));
      else if(ln==='h')mdl.push(paraFrom(n,'h'));
      else if(ln==='list'){
        Array.from(n.children).forEach(li=>{
          if(li.localName==='list-item'){
            Array.from(li.children).forEach(c=>{
              if(c.localName==='p')mdl.push(paraFrom(c,'li'));
              else if(c.localName==='list')walk(c);
            });
          }else if(li.localName==='list')walk(li);
        });
      }
      else if(ln==='section')walk(n);
    }
  };
  const text=byLocal(content,'text')[0];
  if(text)walk(text);
  if(!mdl.length)mdl.push(emptyBlock('p'));
  return mdl;
}

/* ---------- Вспомогательные XML ---------- */
function kidsLocal(el,name){return Array.from(el.children||[]).filter(c=>c.localName===name)}
function byLocal(root,name){
  const out=[];
  const walk=e=>{
    for(const c of e.children||[]){
      if(c.localName===name)out.push(c);
      walk(c);
    }
  };
  if(root&&root.children)walk(root);else if(root&&root.documentElement)walk(root.documentElement);
  return out;
}

/* ---------- Сохранение / открытие ---------- */
async function saveAs(ext){
  try{
    domToModel();
    if(importRisks!==null&&!await atlConfirmImportSave(importRisks))return;
    const base=(fileName||'Документ').replace(/\.(docx|odt)$/i,'').replace(/-копия$/,'');
    const name=base+(importRisks!==null?'-копия':'')+'.'+ext;
    const generated=ext==='docx'?buildDocx(model,sourcePackage?.kind==='docx'?sourceDocMeta:null):buildOdt(model);
    const files=ext==='docx'&&sourcePackage?.kind==='docx'?mergeDocx(sourcePackage.files,generated):generated;
    const zip=await ATLZip.write(files);
    atlDownload(name,zip);
    fileName=name;fileExt=ext;dirty=false;
    atl$('#atl-filename').textContent=name;
    atlToast('Сохранено: '+name+' ('+ATL.fmtBytes(zip.length)+')');
  }catch(e){console.error(e);atlToast('Ошибка сохранения: '+e.message,true)}
}
async function openFile(file){
  try{
    if(!file)return;
    const bytes=await atlReadBytes(file);
    const files=await ATLZip.read(bytes);
    let mdl=null,ext=null;
    if(files.has('word/document.xml')){mdl=parseDocx(files);ext='docx'}
    else if(files.has('content.xml')&&(files.get('mimetype')?ATL.str(files.get('mimetype')).includes('opendocument.text'):true)){mdl=parseOdt(files);ext='odt'}
    else throw new Error('Файл не похож на DOCX или ODT');
    model=mdl;fileName=file.name;fileExt=ext;dirty=false;
    sourcePackage={kind:ext,files};
    if(ext!=='docx'){sourceDocMeta=null;opaqueBlocks=new Map()}
    importRisks=atlAnalyzePackage(files,ext);
    atl$('#atl-filename').textContent=file.name;
    render();
    atlToast('Открыто: '+file.name+' — сохранение только отдельной копией');
  }catch(e){console.error(e);atlToast('Не удалось открыть файл: '+e.message,true)}
}
function newDoc(){
  model=[{type:'h1',align:'left',size:0,runs:[R('Без заголовка')]},{type:'p',align:'left',size:0,runs:[R('')] }];
  fileName='Без имени';fileExt=null;dirty=false;importRisks=null;
  sourcePackage=null;sourceDocMeta=null;opaqueBlocks=new Map();
  atl$('#atl-filename').textContent=fileName;
  render();
  atl$('#atl-page').focus();
}

/* ---------- Инициализация ---------- */
function init(){
  model=sampleModel();
  render();
  atl$('#atl-filename').textContent=fileName;

  // лента
  atl$$('#atl-ribbon [data-cmd]').forEach(b=>{
    b.addEventListener('mousedown',e=>e.preventDefault());
    b.addEventListener('click',()=>{exec(b.getAttribute('data-cmd'));domToModel()});
  });
  atl$$('#atl-ribbon [data-act]').forEach(b=>{
    b.addEventListener('mousedown',e=>e.preventDefault());
    b.addEventListener('click',()=>{
      const act=b.getAttribute('data-act');
      if(act==='undo'){exec('undo');domToModel()}
      else if(act==='redo'){exec('redo');domToModel()}
      else if(act==='bullet'){toggleBullet()}
      else if(act==='clear'){clearFormat()}
      else if(act==='print'){window.print()}
    });
  });
  const fs=atl$('#w-font');
  if(fs)FONTS.forEach(f=>{const o=document.createElement('option');o.value=f;o.textContent=f;fs.appendChild(o)});
  if(fs)fs.addEventListener('change',()=>{setFontName(fs.value)});
  const sz=atl$('#w-size');
  if(sz){SIZES.forEach(s=>{const o=document.createElement('option');o.value=s;o.textContent=s+' пт';sz.appendChild(o)});
    sz.value=String(DEF_SIZE);
    sz.addEventListener('change',()=>{setFontSize(parseFloat(sz.value))});
  }
  const wc=atl$('#w-color');if(wc)wc.addEventListener('input',()=>setColor(wc.value));
  const wh=atl$('#w-hi');if(wh)wh.addEventListener('input',()=>setHi(wh.value));
  const wb=atl$('#w-block');if(wb)wb.addEventListener('change',()=>applyBlock(wb.value==='li'?'li':wb.value));
  const zoom=atl$('#w-zoom');
  if(zoom)zoom.addEventListener('change',()=>{
    atl$('.atl-page-scale').style.transform='scale('+(parseFloat(zoom.value)/100)+')';
  });

  // клавиатура
  atlKeys({
    'Ctrl+B':()=>{exec('bold');domToModel()},
    'Ctrl+I':()=>{exec('italic');domToModel()},
    'Ctrl+U':()=>{exec('underline');domToModel()},
    'Ctrl+S':()=>{fileExt?saveAs(fileExt):atl$('#save-menu').classList.toggle('show')},
    'Ctrl+O':()=>atlPickFile('.docx,.odt').then(openFile),
    'Ctrl+P':()=>window.print(),
    'Ctrl+Z':()=>{exec('undo');domToModel()},
    'Ctrl+Y':()=>{exec('redo');domToModel()},
  });

  // кнопки шапки
  atl$('#btn-new').addEventListener('click',newDoc);
  atl$('#btn-open').addEventListener('click',()=>atlPickFile('.docx,.odt').then(openFile));
  atl$('#btn-save').addEventListener('click',()=>{
    if(fileExt)saveAs(fileExt);else atl$('#save-menu').classList.toggle('show');
  });
  atl$$('#save-menu [data-fmt]').forEach(b=>b.addEventListener('click',()=>{
    atl$('#save-menu').classList.remove('show');saveAs(b.getAttribute('data-fmt'));
  }));
  document.addEventListener('click',e=>{
    const m=atl$('#save-menu');
    if(m&&!e.target.closest('.atl-drop'))m.classList.remove('show');
  });
  document.addEventListener('mousedown',()=>updateToolbar());
  document.addEventListener('keyup',()=>updateToolbar());
  document.addEventListener('selectionchange',()=>updateToolbar());
  atl$('#atl-page').addEventListener('input',ATL.debounce(()=>{domToModel()},400));
  atlDnD(openFile);

  // подсказка на пустой странице
  atlToast('Atlantis Office — Текст: документ готов. Перетащите сюда .docx или .odt');
}

return {init};
})();
if(typeof document!=='undefined'){
  if(document.readyState==='loading')document.addEventListener('DOMContentLoaded',W.init);
  else W.init();
}
if(typeof module!=='undefined'&&module.exports){module.exports={W}}
})();
