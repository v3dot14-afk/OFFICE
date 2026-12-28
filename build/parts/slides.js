/* ============ Atlantis Office — Слайды: PPTX ============ */
(function(){
'use strict';
const P=(()=>{

const PX2EMU=12700; // 960px ↔ 12192000 EMU
let state={slides:[],active:0,sel:null,editing:null};
let fileName='Без имени',fileExt=null,importRisks=null;

/* ---------- Модель ---------- */
function blankRun(t,ex){return Object.assign({t:t||'',b:0,i:0,u:0,sz:0,color:'',font:''},ex||{})}
function newSlide(){return {bg:'#ffffff',shapes:[]}}
function sample(){
  const s1=newSlide();
  s1.bg='#0b3043';
  s1.shapes.push({id:ATL.uid('sh'),type:'rect',x:0,y:0,w:960,h:540,fill:'#0b3043',paras:[]});
  s1.shapes.push({id:ATL.uid('sh'),type:'rect',x:0,y:430,w:960,h:110,fill:'#0e7490',paras:[]});
  s1.shapes.push({id:ATL.uid('sh'),type:'text',x:70,y:150,w:820,h:120,fill:'',paras:[{align:'center',runs:[{t:'Atlantis Office',b:1,i:0,u:0,sz:54,color:'#ffffff',font:'Segoe UI'}]}]});
  s1.shapes.push({id:ATL.uid('sh'),type:'text',x:70,y:280,w:820,h:70,fill:'',paras:[{align:'center',runs:[{t:'Пакет презентаций',b:0,i:1,u:0,sz:28,color:'#a5e8f5',font:'Segoe UI'}]}]});
  s1.shapes.push({id:ATL.uid('sh'),type:'text',x:70,y:455,w:820,h:50,fill:'',paras:[{align:'center',runs:[{t:'Три модуля · один стиль · без зависимостей',b:0,i:0,u:0,sz:16,color:'#dff3f8',font:'Segoe UI'}]}]});
  const s2=newSlide();
  s2.shapes.push({id:ATL.uid('sh'),type:'rect',x:0,y:0,w:960,h:90,fill:'#0e7490',paras:[]});
  s2.shapes.push({id:ATL.uid('sh'),type:'text',x:50,y:20,w:860,h:55,fill:'',paras:[{align:'left',runs:[{t:'Новый слайд',b:1,i:0,u:0,sz:30,color:'#ffffff',font:'Segoe UI'}]}]});
  s2.shapes.push({id:ATL.uid('sh'),type:'ellipse',x:70,y:150,w:150,h:150,fill:'#f59e0b',paras:[{align:'center',runs:[{t:'1',b:1,i:0,u:0,sz:40,color:'#ffffff',font:'Segoe UI'}]}]});
  s2.shapes.push({id:ATL.uid('sh'),type:'text',x:250,y:160,w:640,h:140,fill:'',paras:[
    {align:'left',runs:[{t:'Добавляйте текст, фигуры и изображения',b:1,i:0,u:0,sz:22,color:'#0b3043',font:'Segoe UI'}]},
    {align:'left',runs:[{t:'Щелчок — выбрать, двойной щелчок — редактировать текст, перетаскивание — переместить.',b:0,i:0,u:0,sz:15,color:'#3d5566',font:'Segoe UI'}]},
  ]});
  s2.shapes.push({id:ATL.uid('sh'),type:'text',x:250,y:320,w:640,h:120,fill:'',paras:[
    {align:'left',runs:[{t:'Сохраняется в PPTX',b:1,i:0,u:0,sz:22,color:'#0b3043',font:'Segoe UI'}]},
    {align:'left',runs:[{t:'Файл открывается и правится в PowerPoint, LibreOffice и Google Slides.',b:0,i:0,u:0,sz:15,color:'#3d5566',font:'Segoe UI'}]},
  ]});
  return {slides:[s1,s2],active:0,sel:null,editing:null};
}

/* ---------- Рендер слайда ---------- */
function runToEl(r){
  const s=document.createElement('span');
  if(r.b)s.style.fontWeight='700';
  if(r.i)s.style.fontStyle='italic';
  if(r.u)s.style.textDecoration='underline';
  if(r.color)s.style.color=r.color;
  if(r.sz)s.style.fontSize=r.sz+'pt';
  if(r.font)s.style.fontFamily=r.font;
  s.textContent=r.t;
  return s;
}
function textToEl(shape){
  const box=atlEl('<div class="shape-text"></div>');
  shape.paras.forEach(p=>{
    const div=document.createElement('div');
    if(p.align==='center'||p.align==='right')div.style.textAlign=p.align;
    if(!p.runs.length||!p.runs.some(r=>r.t))div.appendChild(document.createElement('br'));
    p.runs.forEach(r=>div.appendChild(runToEl(r)));
    box.appendChild(div);
  });
  return box;
}
function shapeToEl(sh,interactive){
  const el=document.createElement('div');
  el.className='atl-shape';
  el.dataset.id=sh.id;
  el.style.left=sh.x+'px';el.style.top=sh.y+'px';el.style.width=sh.w+'px';el.style.height=sh.h+'px';
  if(sh.type==='ellipse'){el.style.borderRadius='50%';if(sh.fill)el.style.background=sh.fill}
  else if(sh.type==='rect'){if(sh.fill)el.style.background=sh.fill}
  else if(sh.type==='image'){
    const img=document.createElement('img');
    img.src='data:'+(sh.img.mime||'image/png')+';base64,'+sh.img.data;img.alt='';
    el.appendChild(img);return el;
  }
  else{ el.style.background=sh.fill||'transparent'; }
  if(sh.type!=='rect'||sh.paras.length||interactive)el.appendChild(textToEl(sh));
  if(!interactive)return el;
  if(state.sel===sh.id)el.classList.add('sel');
  if(state.editing===sh.id)el.querySelector('.shape-text').setAttribute('contenteditable','true');
  return el;
}
function renderCanvas(){
  const cv=atl$('#sl-canvas');
  cv.innerHTML='';
  cv.style.background=slide().bg||'#ffffff';
  slide().shapes.forEach(sh=>cv.appendChild(shapeToEl(sh,true)));
  // миниатюры
  const th=atl$('#sl-thumbs');
  th.innerHTML='';
  state.slides.forEach((s,i)=>{
    const item=atlEl('<div class="atl-slide-item'+(i===state.active?' on':'')+'"><span class="num">'+(i+1)+'</span><div class="atl-slide-thumb"></div></div>');
    const mini=atlEl('<div class="atl-slide-canvas" style="box-shadow:none;transform:scale('+(150/960)+');transform-origin:top left;position:absolute;left:0;top:0"></div>');
    mini.style.background=s.bg||'#fff';
    s.shapes.forEach(sh=>{
      const el=shapeToEl(sh,false);
      el.style.pointerEvents='none';
      mini.appendChild(el);
    });
    item.querySelector('.atl-slide-thumb').appendChild(mini);
    item.addEventListener('click',()=>{state.active=i;state.sel=null;renderCanvas();});
    th.appendChild(item);
  });
  updatePosPanel();
  atl$('#st-shapes').textContent='Фигур: '+slide().shapes.length;
  atl$('#st-slides').textContent='Слайдов: '+state.slides.length;
}
function slide(){return state.slides[state.active]}
function selShape(){return slide().shapes.find(s=>s.id===state.sel)||null}

/* ---------- Позиционная панель ---------- */
function updatePosPanel(){
  const sh=selShape();
  const g=atl$('#pos-group');
  if(!g)return;
  g.classList.toggle('atl-disabled',!sh);
  if(!sh)return;
  atl$('#sl-x').value=Math.round(sh.x);atl$('#sl-y').value=Math.round(sh.y);
  atl$('#sl-w').value=Math.round(sh.w);atl$('#sl-h').value=Math.round(sh.h);
  const fill=atl$('#sl-fill');
  fill.disabled=!(sh.type==='rect'||sh.type==='ellipse');
  fill.value=(sh.fill&&/^#[0-9a-f]{6}$/i.test(sh.fill))?sh.fill.toLowerCase():'#0e7490';
  const fmt=atl$('#sl-format');
  fmt.classList.toggle('atl-disabled',sh.type==='image');
  const fs=atl$('#sl-size');
  if(document.activeElement!==fs){
    const first=sh.paras[0]&&sh.paras[0].runs[0];
    fs.value=first&&first.sz?String(first.sz):'18';
  }
}

/* ---------- Редактирование текста фигуры ---------- */
function blankStyle(){return {b:0,i:0,u:0,sz:0,color:'',font:''}}
function applyInlineStyle(el,st){
  const tag=(el.localName||'').toLowerCase();
  if(tag==='b'||tag==='strong')st.b=1;
  if(tag==='i'||tag==='em')st.i=1;
  if(tag==='u')st.u=1;
  const cs=el.style||{};
  if(cs.fontWeight==='bold'||parseFloat(cs.fontWeight)>=600)st.b=1;
  if(cs.fontStyle==='italic')st.i=1;
  if(cs.textDecoration&&cs.textDecoration.includes('underline'))st.u=1;
  if(cs.color)st.color=ATL.normColor(cs.color);
  if(cs.fontSize)st.sz=Math.round(parseFloat(cs.fontSize)*72/96*10)/10;
  if(cs.fontFamily)st.font=String(cs.fontFamily).replace(/["']/g,'').split(',')[0].trim();
  if(tag==='font'){
    const c=el.getAttribute('color');if(c&&!st.color)st.color=ATL.normColor(c);
    const sz=el.getAttribute('size');if(sz&&!st.sz){const m={'1':8,'2':10,'3':12,'4':14,'5':18,'6':24,'7':36};st.sz=m[sz]||0}
    const f=el.getAttribute('face');if(f&&!st.font)st.font=f;
  }
}
function parseShapeText(box){
  const paras=[];
  const divs=Array.from(box.children).filter(c=>c.tagName==='DIV');
  const list=divs.length?divs:[box];
  list.forEach(div=>{
    const p={align:(div.style.textAlign==='center'||div.style.textAlign==='right')?div.style.textAlign:'left',runs:[]};
    const push=(t,st)=>{
      if(!t)return;
      const key=[st.b,st.i,st.u,st.sz,st.color,st.font].join('|');
      const last=p.runs[p.runs.length-1];
      if(last&&last._key===key)last.t+=t;
      else p.runs.push(Object.assign(blankRun(t),st,{_key:key}));
    };
    const walk=(node,st)=>{
      for(const n of node.childNodes){
        if(n.nodeType===3)push(n.nodeValue,st);
        else if(n.nodeType===1){
          if(n.localName==='br'){push('\n',st);continue}
          const ns=Object.assign({},st);applyInlineStyle(n,ns);walk(n,ns);
        }
      }
    };
    walk(div,blankStyle());
    p.runs.forEach(r=>delete r._key);
    if(!p.runs.length)p.runs.push(blankRun(''));
    paras.push(p);
  });
  return paras;
}
function commitShapeText(){
  if(!state.editing)return;
  const sh=slide().shapes.find(s=>s.id===state.editing);
  const box=atl$(`#sl-canvas .atl-shape[data-id="${state.editing}"] .shape-text`);
  if(sh&&box){sh.paras=parseShapeText(box);box.removeAttribute('contenteditable')}
  state.editing=null;
}
function startShapeEdit(id){
  if(state.editing===id)return;
  commitShapeText();
  state.editing=id;
  renderCanvas();
  const box=atl$(`#sl-canvas .atl-shape[data-id="${id}"] .shape-text`);
  if(box){box.focus();}
}
function stopEditing(){commitShapeText();renderCanvas()}

/* ---------- Выделение и перетаскивание ---------- */
let drag=null;
function select(id){
  if(state.editing&&state.editing!==id){stopEditing();return}
  state.sel=id;renderCanvas();
}
function bindCanvas(){
  const cv=atl$('#sl-canvas');
  cv.addEventListener('mousedown',e=>{
    const shEl=e.target.closest('.atl-shape');
    if(!shEl){state.sel=null;renderCanvas();return}
    const id=shEl.dataset.id;
    if(state.editing===id){
      // текстовое редактирование — не трогаем
      if(!e.target.closest('.shape-text'))select(id);
      return;
    }
    select(id);
    const sh=selShape();if(!sh)return;
    drag={id,startX:e.clientX,startY:e.clientY,origX:sh.x,origY:sh.y};
    e.preventDefault();
  });
  document.addEventListener('mousemove',e=>{
    if(!drag)return;
    const sh=slide().shapes.find(s=>s.id===drag.id);if(!sh)return;
    const scale=currentScale();
    sh.x=Math.round(ATL.clamp(drag.origX+(e.clientX-drag.startX)/scale,0,959));
    sh.y=Math.round(ATL.clamp(drag.origY+(e.clientY-drag.startY)/scale,0,539));
    const el=atl$(`#sl-canvas .atl-shape[data-id="${sh.id}"]`);
    if(el){el.style.left=sh.x+'px';el.style.top=sh.y+'px'}
    atl$('#sl-x').value=sh.x;atl$('#sl-y').value=sh.y;
  });
  document.addEventListener('mouseup',()=>{drag=null});
  cv.addEventListener('dblclick',e=>{
    const shEl=e.target.closest('.atl-shape');if(!shEl)return;
    const sh=slide().shapes.find(s=>s.id===shEl.dataset.id);
    if(sh&&sh.type!=='image')startShapeEdit(sh.id);
  });
}
function currentScale(){
  const el=atl$('.atl-slide-canvas');
  const m=/scale\(([\d.]+)\)/.exec(el?el.style.transform||'':'');
  return m?parseFloat(m[1]):1;
}

/* ---------- Операции с фигурами ---------- */
function addShape(type){
  const sh={id:ATL.uid('sh'),type,x:120,y:150,w:420,h:140,fill:'',paras:[{align:'left',runs:[blankRun(type==='text'?'Двойной щелчок — редактировать текст':'',{sz:20})]}]};
  if(type==='rect'){sh.fill='#0e7490';sh.paras=[{align:'center',runs:[blankRun('Прямоугольник',{b:1,sz:20,color:'#ffffff'})]}]}
  if(type==='ellipse'){sh.fill='#f59e0b';sh.paras=[{align:'center',runs:[blankRun('Эллипс',{b:1,sz:20,color:'#ffffff'})]}]}
  if(type==='text'){sh.h=80}
  slide().shapes.push(sh);
  state.sel=sh.id;
  renderCanvas();
  if(type!=='rect'&&type!=='ellipse')startShapeEdit(sh.id);
}
async function addImage(){
  const f=await atlPickFile('image/png,image/jpeg,image/gif,image/webp');
  if(!f)return;
  const bytes=await atlReadBytes(f);
  let bin='';const chunk=0x8000;
  for(let i=0;i<bytes.length;i+=chunk)bin+=String.fromCharCode.apply(null,bytes.subarray(i,i+chunk));
  const data=btoa(bin);
  const img=new Image();
  img.onload=()=>{
    const maxW=420,scale=Math.min(1,maxW/img.naturalWidth,320/img.naturalHeight);
    const sh={id:ATL.uid('sh'),type:'image',x:270,y:140,w:Math.round(img.naturalWidth*scale),h:Math.round(img.naturalHeight*scale),fill:'',paras:[],img:{mime:f.type||'image/png',data}};
    slide().shapes.push(sh);state.sel=sh.id;renderCanvas();
    atlToast('Изображение добавлено');
  };
  img.onerror=()=>atlToast('Не удалось загрузить изображение',true);
  img.src='data:'+(f.type||'image/png')+';base64,'+data;
}
function deleteShape(){
  const sh=selShape();if(!sh)return;
  slide().shapes=slide().shapes.filter(s=>s.id!==sh.id);
  state.sel=null;state.editing=null;renderCanvas();
}
function duplicateShape(){
  const sh=selShape();if(!sh)return;
  const cp=JSON.parse(JSON.stringify(sh));
  cp.id=ATL.uid('sh');cp.x+=24;cp.y+=24;
  slide().shapes.push(cp);state.sel=cp.id;renderCanvas();
}
function applyTextProp(patch){
  const sh=selShape();if(!sh||sh.type==='image')return;
  // если идёт текстовое редактирование — применяем через выделение
  if(state.editing===sh.id){
    const sel=window.getSelection();
    if(sel.rangeCount&&sel.toString()){
      const cmd=patch.__cmd;
      if(cmd){document.execCommand(cmd,false,null);return}
    }
  }
  sh.paras.forEach(p=>p.runs.forEach(r=>Object.assign(r,patch)));
  renderCanvas();
  if(state.editing===sh.id)startShapeEdit(sh.id);
}
function applyTextSize(pt){
  const sh=selShape();if(!sh||sh.type==='image')return;
  if(state.editing===sh.id){
    const sel=window.getSelection();
    if(sel.rangeCount&&sel.toString()){
      const span=document.createElement('span');span.style.fontSize=pt+'pt';
      try{sel.getRangeAt(0).surroundContents(span)}catch(e){try{const f=sel.getRangeAt(0).extractContents();span.appendChild(f);sel.getRangeAt(0).insertNode(span)}catch(e2){}}
      return;
    }
  }
  sh.paras.forEach(p=>p.runs.forEach(r=>r.sz=pt));
  renderCanvas();if(state.editing===sh.id)startShapeEdit(sh.id);
}

/* ---------- Слайды ---------- */
function addSlide(){
  const s=newSlide();
  state.slides.splice(state.active+1,0,s);
  state.active++;state.sel=null;state.editing=null;renderCanvas();
}
function duplicateSlide(){
  const cp=JSON.parse(JSON.stringify(slide()));
  cp.shapes.forEach(s=>s.id=ATL.uid('sh'));
  state.slides.splice(state.active+1,0,cp);
  state.active++;state.sel=null;renderCanvas();
}
function deleteSlide(){
  if(state.slides.length<=1){atlToast('Нельзя удалить единственный слайд',true);return}
  state.slides.splice(state.active,1);
  state.active=Math.max(0,state.active-1);state.sel=null;renderCanvas();
}
function moveSlide(dir){
  const i=state.active,j=i+dir;
  if(j<0||j>=state.slides.length)return;
  const t=state.slides[i];state.slides[i]=state.slides[j];state.slides[j]=t;
  state.active=j;renderCanvas();
}
function setBg(color){slide().bg=color;renderCanvas()}

/* ---------- PPTX ---------- */
const PPT_NS='xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const THEME='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
 +'<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Atlantis"><a:themeElements>'
 +'<a:clrScheme name="Atlantis"><a:dk1><a:srgbClr val="0B3043"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>'
 +'<a:dk2><a:srgbClr val="0E5566"/></a:dk2><a:lt2><a:srgbClr val="E7F3F7"/></a:lt2>'
 +'<a:accent1><a:srgbClr val="0E7490"/></a:accent1><a:accent2><a:srgbClr val="F59E0B"/></a:accent2>'
 +'<a:accent3><a:srgbClr val="8B5CF6"/></a:accent3><a:accent4><a:srgbClr val="10B981"/></a:accent4>'
 +'<a:accent5><a:srgbClr val="EF4444"/></a:accent5><a:accent6><a:srgbClr val="3B82F6"/></a:accent6>'
 +'<a:hlink><a:srgbClr val="0E7490"/></a:hlink><a:folHlink><a:srgbClr val="5F7482"/></a:folHlink></a:clrScheme>'
 +'<a:fontScheme name="Atlantis"><a:majorFont><a:latin typeface="Segoe UI"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Segoe UI"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>'
 +'<a:fmtScheme name="Atlantis">'
 +'<a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>'
 +'<a:lnStyleLst><a:ln w="6350" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln><a:ln w="12700" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln><a:ln w="19050" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln></a:lnStyleLst>'
 +'<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>'
 +'<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>'
 +'</a:fmtScheme></a:themeElements></a:theme>';
const MASTER='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
 +'<p:sldMaster '+PPt_NS_STR()+'><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>'
 +'<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld>'
 +'<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
 +'<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>'
 +'<p:txStyles><p:titleStyle><a:lvl1pPr><a:defRPr sz="4400" b="1"/></a:lvl1pPr></p:titleStyle><p:bodyStyle><a:lvl1pPr><a:defRPr sz="2400"/></a:lvl1pPr></p:bodyStyle><p:otherStyle><a:lvl1pPr><a:defRPr sz="1800"/></a:lvl1pPr></p:otherStyle></p:txStyles></p:sldMaster>';
function PPt_NS_STR(){return PPT_NS}
const LAYOUT='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
 +'<p:sldLayout '+PPT_NS+' type="blank" preserve="1"><p:cSld name="Пустой"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld>'
 +'<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>';
const MASTER_RELS='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
 +'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
 +'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
 +'<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>'
 +'</Relationships>';
const LAYOUT_RELS='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
 +'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
 +'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>'
 +'</Relationships>';
const LAYOUT_RELS_FULL='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
 +'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
 +'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
 +'</Relationships>';

function pptxRun(r){
  const sz=r.sz?Math.round(r.sz*100):1800;
  let pr='<a:rPr lang="ru-RU" sz="'+sz+'"'+(r.b?' b="1"':'')+(r.i?' i="1"':'')+(r.u?' u="sng"':'')+'>';
  const col=r.color||'#1B2A35';
  pr+='<a:solidFill><a:srgbClr val="'+col.replace('#','')+'"/></a:solidFill>';
  if(r.font)pr+='<a:latin typeface="'+ATL.escXml(r.font)+'"/>';
  pr+='</a:rPr>';
  return '<a:r>'+pr+'<a:t>'+ATL.escXml(r.t)+'</a:t></a:r>';
}
function pptxPara(p){
  const al=p.align==='center'?'ctr':p.align==='right'?'r':'l';
  const runs=(p.runs||[]).map(pptxRun).join('');
  return '<a:p><a:pPr algn="'+al+'"/>'+runs+'</a:p>';
}
function pptxShape(sh,ids){
  const x=Math.round(sh.x*PX2EMU),y=Math.round(sh.y*PX2EMU),cx=Math.round(sh.w*PX2EMU),cy=Math.round(sh.h*PX2EMU);
  const prst=sh.type==='ellipse'?'ellipse':'rect';
  let body='';
  if(sh.type==='image'){
    const rid='rIdImg'+(ids.img++);
    ids.map[rid]={mime:sh.img.mime||'image/png',data:sh.img.data};
    body='<p:pic><p:nvPicPr><p:cNvPr id="'+ids.id+'" name="Рисунок '+ids.id+'"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>'
      +'<p:blipFill><a:blip r:embed="'+rid+'"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
      +'<p:spPr><a:xfrm><a:off x="'+x+'" y="'+y+'"/><a:ext cx="'+cx+'" cy="'+cy+'"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>';
    return body;
  }
  const fill=sh.fill?'<a:solidFill><a:srgbClr val="'+sh.fill.replace('#','')+'"/></a:solidFill>':'<a:noFill/>';
  const paras=(sh.paras||[]).map(pptxPara).join('');
  body='<p:sp><p:nvSpPr><p:cNvPr id="'+ids.id+'" name="Фигура '+ids.id+'"/><p:cNvSpPr'+(sh.type==='text'?' txBox="1"':'')+'/><p:nvPr/></p:nvSpPr>'
    +'<p:spPr><a:xfrm><a:off x="'+x+'" y="'+y+'"/><a:ext cx="'+cx+'" cy="'+cy+'"/></a:xfrm>'
    +'<a:prstGeom prst="'+prst+'"><a:avLst/></a:prstGeom>'+fill+'<a:ln><a:noFill/></a:ln></p:spPr>'
    +'<p:txBody><a:bodyPr wrap="square" rtlCol="0" anchor="t"><a:spAutoFit/></a:bodyPr><a:lstStyle/>'+paras+'</p:txBody></p:sp>';
  return body;
}
function buildPptx(){
  const ids={id:2,img:1,map:{},slideMaps:[]};
  const slideBodies=state.slides.map(s=>{
    ids.id=2;ids.map={};
    const bg='<p:bg><p:bgPr><a:solidFill><a:srgbClr val="'+(s.bg||'#ffffff').replace('#','')+'"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>';
    const shapes=s.shapes.map(sh=>{const xml=pptxShape(sh,ids);ids.id++;return xml}).join('');
    ids.slideMaps.push(ids.map);
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
      +'<p:sld '+PPT_NS+'><p:cSld>'+bg
      +'<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
      +shapes+'</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>';
  });
  // файлы
  const files=[
    {name:'[Content_Types].xml',data:ATL.u8(pptxContentTypes(state.slides.length,ids.slideMaps))},
    {name:'_rels/.rels',data:ATL.u8('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
      +'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      +'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>'
      +'</Relationships>')},
    {name:'ppt/presentation.xml',data:ATL.u8(pptxPresentation(state.slides.length))},
    {name:'ppt/_rels/presentation.xml.rels',data:ATL.u8(pptxPresentationRels(state.slides.length))},
    {name:'ppt/slideMasters/slideMaster1.xml',data:ATL.u8(MASTER)},
    {name:'ppt/slideMasters/_rels/slideMaster1.xml.rels',data:ATL.u8(MASTER_RELS)},
    {name:'ppt/slideLayouts/slideLayout1.xml',data:ATL.u8(LAYOUT)},
    {name:'ppt/slideLayouts/_rels/slideLayout1.xml.rels',data:ATL.u8(LAYOUT_RELS)},
    {name:'ppt/theme/theme1.xml',data:ATL.u8(THEME)},
  ];
  state.slides.forEach((s,i)=>{
    files.push({name:'ppt/slides/slide'+(i+1)+'.xml',data:ATL.u8(slideBodies[i])});
    files.push({name:'ppt/slides/_rels/slide'+(i+1)+'.xml.rels',data:ATL.u8(slideRels(i,ids.slideMaps[i]))});
  });
  ids.slideMaps.forEach(map=>Object.keys(map).forEach(rid=>{
    const m=map[rid];
    const ext=(m.mime||'').includes('jpeg')?'jpg':(m.mime||'').split('/')[1]||'png';
    files.push({name:'ppt/media/image_'+rid.replace(/\D/g,'')+'.'+ext,data:base64ToU8(m.data)});
  }));
  return files;
}
function pptxContentTypes(nSlides,imgMap){
  let ct='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
   +'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
   +'<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
   +'<Default Extension="xml" ContentType="application/xml"/>'
   +'<Default Extension="png" ContentType="image/png"/><Default Extension="jpg" ContentType="image/jpeg"/><Default Extension="gif" ContentType="image/gif"/><Default Extension="webp" ContentType="image/webp"/>'
   +'<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>'
   +'<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>'
   +'<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>'
   +'<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>';
  for(let i=1;i<=nSlides;i++)ct+='<Override PartName="/ppt/slides/slide'+i+'.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>';
  ct+='</Types>';
  return ct;
}
function pptxPresentation(n){
  let s='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
   +'<p:presentation '+PPT_NS+'><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rIdM"/></p:sldMasterIdLst><p:sldIdLst>';
  for(let i=1;i<=n;i++)s+='<p:sldId id="'+(255+i)+'" r:id="rId'+i+'"/>';
  s+='</p:sldIdLst><p:sldSz cx="12192000" cy="6858000" type="screen16x9"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>';
  return s;
}
function pptxPresentationRels(n){
  let r='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
   +'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">';
  for(let i=1;i<=n;i++)r+='<Relationship Id="rId'+i+'" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide'+i+'.xml"/>';
  r+='<Relationship Id="rIdM" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>';
  r+='</Relationships>';
  return r;
}
function slideRels(i,imgMap){
  let r='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
   +'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
   +'<Relationship Id="rIdL" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>';
  Object.keys(imgMap||{}).forEach(rid=>{
    const m=imgMap[rid];
    const ext=(m.mime||'').includes('jpeg')?'jpg':(m.mime||'').split('/')[1]||'png';
    r+='<Relationship Id="'+rid+'" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image_'+rid.replace(/\D/g,'')+'.'+ext+'"/>';
  });
  r+='</Relationships>';
  return r;
}
function base64ToU8(b64){
  const bin=atob(b64);const u8=new Uint8Array(bin.length);
  for(let i=0;i<bin.length;i++)u8[i]=bin.charCodeAt(i);
  return u8;
}

/* ---------- Парсинг PPTX ---------- */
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
function parsePptx(files){
  const pres=atlXmlParse(ATL.str(files.get('ppt/presentation.xml')));
  const prels=atlXmlParse(ATL.str(files.get('ppt/_rels/presentation.xml.rels')));
  const relMap=new Map();
  byLocal(prels,'Relationship').forEach(r=>relMap.set(r.getAttribute('Id'),r.getAttribute('Target')));
  const sldIdLst=kidsLocal(pres.documentElement,'sldIdLst')[0];
  const order=[];
  if(sldIdLst)Array.from(sldIdLst.children).forEach(el=>{
    const rid=el.getAttribute('r:id');
    let t=relMap.get(rid)||'';
    t=t.replace(/^\.\.\//,'').replace(/^\//,'');
    if(t.startsWith('ppt/slides/'))order.push(t);
    else if(t.startsWith('slides/'))order.push('ppt/'+t);
  });
  if(!order.length){
    // запасной вариант — все slideN.xml по порядку
    Array.from(files.keys()).filter(k=>/^ppt\/slides\/slide\d+\.xml$/.test(k)).sort((a,b)=>parseInt(a.match(/\d+/)[0])-parseInt(b.match(/\d+/)[0])).forEach(k=>order.push(k));
  }
  const slides=order.map(idx=>{
    const data=files.get(idx);if(!data)return null;
    const doc=atlXmlParse(ATL.str(data));
    const sld=newSlide();
    const bgEl=kidsLocal(doc.documentElement,'bg')[0]||byLocal(doc,'bgPr')[0];
    const bgP=byLocal(doc,'bg')[0];
    if(bgP){const clr=byLocal(bgP,'srgbClr')[0];if(clr)sld.bg='#'+(clr.getAttribute('val')||'ffffff').toLowerCase()}
    // rels слайда
    const slidePath=idx.replace(/^\//,'');
    const relPath=slidePath.replace('slides/','slides/_rels/')+'.rels';
    const imgMap=new Map();
    if(files.has(relPath)){
      const rd=atlXmlParse(ATL.str(files.get(relPath)));
      byLocal(rd,'Relationship').forEach(r=>{
        if((r.getAttribute('Type')||'').endsWith('/image'))imgMap.set(r.getAttribute('Id'),r.getAttribute('Target'));
      });
    }
    const spTree=byLocal(doc,'spTree')[0];
    if(spTree){
      Array.from(spTree.children).forEach(el=>{
        if(el.localName==='sp'){
          const sh={id:ATL.uid('sh'),type:'text',x:0,y:0,w:200,h:60,fill:'',paras:[]};
          const xfrm=byLocal(el,'xfrm')[0];
          if(xfrm){
            const off=kidsLocal(xfrm,'off')[0],ext=kidsLocal(xfrm,'ext')[0];
            if(off){sh.x=Math.round((parseInt(off.getAttribute('x'))||0)/PX2EMU);sh.y=Math.round((parseInt(off.getAttribute('y'))||0)/PX2EMU)}
            if(ext){sh.w=Math.round((parseInt(ext.getAttribute('cx'))||0)/PX2EMU);sh.h=Math.round((parseInt(ext.getAttribute('cy'))||0)/PX2EMU)}
          }
          const geom=byLocal(el,'prstGeom')[0];
          if(geom){const p=geom.getAttribute('prst')||'rect';sh.type=p==='ellipse'?'ellipse':'rect'}
          const spPr=kidsLocal(el,'spPr')[0];
          const fillEl=spPr?kidsLocal(spPr,'solidFill')[0]:null;
          if(fillEl){const c=kidsLocal(fillEl,'srgbClr')[0];if(c)sh.fill='#'+(c.getAttribute('val')||'').toLowerCase()}
          else if(sh.type==='rect'||sh.type==='ellipse'){
            const ln=kidsLocal(el,'ln')[0];
            if(ln){const lc=kidsLocal(ln,'solidFill')[0];if(lc){const c=kidsLocal(lc,'srgbClr')[0];if(c)sh.fill='#'+(c.getAttribute('val')||'').toLowerCase()}}
          }
          const tx=byLocal(el,'txBody')[0];
          if(tx){
            const paras=[];
            kidsLocal(tx,'p').forEach(pEl=>{
              const p={align:'left',runs:[]};
              const pPr=kidsLocal(pEl,'pPr')[0];
              if(pPr){const a=pPr.getAttribute('algn');if(a==='ctr')p.align='center';else if(a==='r')p.align='right'}
              const pushRun=(t,st)=>{if(!t)return;const last=p.runs[p.runs.length-1];const key=[st.b,st.i,st.u,st.sz,st.color,st.font].join('|');if(last&&last._key===key)last.t+=t;else p.runs.push(Object.assign(blankRun(t),st,{_key:key}))};
              const walk=(n,st)=>{
                for(const c of n.childNodes){
                  if(c.nodeType===3)pushRun(c.nodeValue,st);
                  else if(c.nodeType===1){
                    if(c.localName==='br'){pushRun('\n',st);continue}
                    if(c.localName==='r'){
                      const rPr=kidsLocal(c,'rPr')[0];
                      const ns=Object.assign({},st);
                      if(rPr){
                        if(rPr.getAttribute('b')==='1')ns.b=1;
                        if(rPr.getAttribute('i')==='1')ns.i=1;
                        if(rPr.getAttribute('u'))ns.u=1;
                        const sz=rPr.getAttribute('sz');if(sz)ns.sz=Math.round(parseInt(sz)/100*10)/10;
                        const sf=kidsLocal(rPr,'solidFill')[0];
                        if(sf){const cc=kidsLocal(sf,'srgbClr')[0];if(cc)ns.color='#'+(cc.getAttribute('val')||'1b2a35').toLowerCase()}
                        const lat=kidsLocal(rPr,'latin')[0];if(lat)ns.font=lat.getAttribute('typeface')||'';
                      }
                      kidsLocal(c,'t').forEach(tEl=>pushRun(tEl.textContent,ns));
                    }else walk(c,st);
                  }
                }
              };
              walk(pEl,blankStyle());
              p.runs.forEach(r=>delete r._key);
              if(!p.runs.length)p.runs.push(blankRun(''));
              paras.push(p);
            });
            if(paras.length)sh.paras=paras;
          }
          sld.shapes.push(sh);
        }else if(el.localName==='pic'){
          const sh={id:ATL.uid('sh'),type:'image',x:0,y:0,w:200,h:150,fill:'',paras:[]};
          const xfrm=byLocal(el,'xfrm')[0];
          if(xfrm){
            const off=kidsLocal(xfrm,'off')[0],ext=kidsLocal(xfrm,'ext')[0];
            if(off){sh.x=Math.round((parseInt(off.getAttribute('x'))||0)/PX2EMU);sh.y=Math.round((parseInt(off.getAttribute('y'))||0)/PX2EMU)}
            if(ext){sh.w=Math.round((parseInt(ext.getAttribute('cx'))||0)/PX2EMU);sh.h=Math.round((parseInt(ext.getAttribute('cy'))||0)/PX2EMU)}
          }
          const blip=byLocal(el,'blip')[0];
          if(blip){
            const rid=blip.getAttribute('r:embed');
            let target=imgMap.get(rid);
            if(target){
              target=target.replace(/^\.\.\//,'');
              const path=target.startsWith('ppt/')?target:'ppt/'+target;
              const data=files.get(path);
              if(data){
                let bin='';const chunk=0x8000;
                for(let i=0;i<data.length;i+=chunk)bin+=String.fromCharCode.apply(null,data.subarray(i,i+chunk));
                sh.img={mime:path.endsWith('.png')?'image/png':path.endsWith('.gif')?'image/gif':path.endsWith('.webp')?'image/webp':'image/jpeg',data:btoa(bin)};
              }
            }
          }
          sld.shapes.push(sh);
        }
      });
    }
    return sld;
  }).filter(Boolean);
  if(!slides.length)slides.push(newSlide());
  return slides;
}

/* ---------- Сохранение / открытие ---------- */
async function saveAs(ext){
  try{
    stopEditing();
    if(importRisks!==null&&!await atlConfirmImportSave(importRisks))return;
    const base=(fileName||'Презентация').replace(/\.pptx$/i,'').replace(/-копия$/,'');
    const name=base+(importRisks!==null?'-копия':'')+'.'+ext;
    const zip=await ATLZip.write(buildPptx());
    atlDownload(name,zip);
    fileName=name;fileExt=ext;
    atl$('#atl-filename').textContent=name;
    atlToast('Сохранено: '+name+' ('+ATL.fmtBytes(zip.length)+')');
  }catch(e){console.error(e);atlToast('Ошибка сохранения: '+e.message,true)}
}
async function openFile(file){
  try{
    if(!file)return;
    const bytes=await atlReadBytes(file);
    const files=await ATLZip.read(bytes);
    if(!files.has('ppt/presentation.xml'))throw new Error('Файл не похож на PPTX');
    const slides=parsePptx(files);
    state={slides,active:0,sel:null,editing:null};
    importRisks=atlAnalyzePackage(files,'pptx');
    fileName=file.name;fileExt='pptx';
    atl$('#atl-filename').textContent=file.name;
    renderCanvas();
    atlToast('Открыто: '+file.name+' — сохранение только отдельной копией');
  }catch(e){console.error(e);atlToast('Не удалось открыть файл: '+e.message,true)}
}
function newPres(){
  state=sample();fileName='Без имени';fileExt=null;importRisks=null;
  atl$('#atl-filename').textContent=fileName;
  renderCanvas();
}

/* ---------- Показ: без редактирования исходного слайда ---------- */
let presenting=false;
function fitPresentation(){
  const frame=atl$('#sl-present-frame');if(!frame)return;
  const scale=Math.min(window.innerWidth/960,window.innerHeight/540);
  frame.style.transform='translate(-50%,-50%) scale('+scale+')';
}
function renderPresentation(){
  const frame=atl$('#sl-present-frame');if(!frame)return;
  const s=slide();frame.innerHTML='';frame.style.background=s.bg||'#fff';
  s.shapes.forEach(sh=>frame.appendChild(shapeToEl(sh,false)));
  atl$('#sl-present-counter').textContent=(state.active+1)+' / '+state.slides.length;
  fitPresentation();
}
function stopPresentation(){
  if(!presenting)return;
  presenting=false;atl$('#sl-present-overlay')?.remove();
  window.removeEventListener('resize',fitPresentation);
  renderCanvas();
}
function showPresentation(){
  if(presenting)return;
  commitShapeText();renderCanvas();presenting=true;
  const overlay=atlEl('<div class="atl-present" id="sl-present-overlay" role="dialog" aria-label="Показ слайдов" tabindex="-1"><div class="atl-present-view" id="sl-present-frame"></div><div class="atl-present-controls"><button type="button" data-nav="prev" title="Предыдущий слайд">←</button><span id="sl-present-counter"></span><button type="button" data-nav="next" title="Следующий слайд">→</button><button type="button" data-nav="close" title="Завершить показ">✕</button></div></div>');
  document.body.appendChild(overlay);
  overlay.addEventListener('click',e=>{
    const nav=e.target.closest('[data-nav]')?.dataset.nav;
    if(nav==='close')stopPresentation();
    else if(nav==='prev')presentMove(-1);
    else if(nav==='next')presentMove(1);
    else if(e.target===overlay)presentMove(1);
  });
  window.addEventListener('resize',fitPresentation);
  renderPresentation();overlay.focus();
}
function presentMove(delta){
  if(!presenting)return;
  state.active=ATL.clamp(state.active+delta,0,state.slides.length-1);
  state.sel=null;renderPresentation();
}

/* ---------- Масштаб холста ---------- */
function fitCanvas(){
  const stage=atl$('#sl-stage');
  const cv=atl$('#sl-canvas');
  if(!stage||!cv)return;
  const avail=stage.clientWidth-52;
  const scale=Math.min(1,avail/960);
  cv.style.transform='scale('+scale+')';
  cv.style.marginBottom=(540*(scale-1))+'px'; // компенсация высоты при масштабе
}

/* ---------- Инициализация ---------- */
function init(){
  state=sample();
  renderCanvas();
  fitCanvas();
  atl$('#atl-filename').textContent=fileName;
  window.addEventListener('resize',fitCanvas);

  bindCanvas();
  atl$('#sl-present').addEventListener('click',showPresentation);
  document.addEventListener('keydown',e=>{
    if(e.key==='F5'){e.preventDefault();showPresentation();return}
    if(!presenting)return;
    if(['Escape','Esc'].includes(e.key)){e.preventDefault();stopPresentation()}
    else if(['ArrowRight','ArrowDown','PageDown',' ','Enter'].includes(e.key)){e.preventDefault();presentMove(1)}
    else if(['ArrowLeft','ArrowUp','PageUp','Backspace'].includes(e.key)){e.preventDefault();presentMove(-1)}
  });

  // Лента: слайды
  atl$$('#atl-ribbon [data-slide]').forEach(b=>b.addEventListener('click',()=>{
    const a=b.getAttribute('data-slide');
    if(a==='add')addSlide();
    else if(a==='dup')duplicateSlide();
    else if(a==='del')deleteSlide();
    else if(a==='up')moveSlide(-1);
    else if(a==='down')moveSlide(1);
  }));
  // Лента: фигуры
  atl$$('#atl-ribbon [data-add]').forEach(b=>b.addEventListener('click',()=>{
    const t=b.getAttribute('data-add');
    if(t==='image')addImage();else addShape(t);
  }));
  // Лента: формат
  atl$$('#atl-ribbon [data-fmt]').forEach(b=>b.addEventListener('mousedown',e=>e.preventDefault()));
  atl$$('#atl-ribbon [data-fmt]').forEach(b=>b.addEventListener('click',()=>{
    const k=b.getAttribute('data-fmt');
    if(k==='bold')applyTextProp({b:1,__cmd:'bold'});
    else if(k==='italic')applyTextProp({i:1,__cmd:'italic'});
    else if(k==='underline')applyTextProp({u:1,__cmd:'underline'});
  }));
  const fc=atl$('#sl-color');if(fc)fc.addEventListener('input',()=>applyTextProp({color:fc.value}));
  const fs=atl$('#sl-size');if(fs)fs.addEventListener('change',()=>applyTextSize(parseFloat(fs.value)));
  const fill=atl$('#sl-fill');if(fill)fill.addEventListener('input',()=>{
    const sh=selShape();if(!sh)return;sh.fill=fill.value;renderCanvas();
  });
  // позиция
  ['sl-x','sl-y','sl-w','sl-h'].forEach((id,i)=>{
    const inp=atl$('#'+id);if(!inp)return;
    inp.addEventListener('change',()=>{
      const sh=selShape();if(!sh)return;
      const v=parseFloat(inp.value)||0;
      if(i===0)sh.x=ATL.clamp(Math.round(v),0,959);
      else if(i===1)sh.y=ATL.clamp(Math.round(v),0,539);
      else if(i===2)sh.w=ATL.clamp(Math.round(v),20,2000);
      else sh.h=ATL.clamp(Math.round(v),20,2000);
      renderCanvas();
    });
  });
  atl$('#sl-del').addEventListener('click',deleteShape);
  atl$('#sl-dup').addEventListener('click',duplicateShape);
  // фон
  const bg=atl$('#sl-bg');if(bg){bg.value='#ffffff';bg.addEventListener('input',()=>setBg(bg.value))}
  // клавиатура
  atlKeys({
    'Ctrl+S':()=>{fileExt?saveAs(fileExt):atl$('#save-menu').classList.toggle('show')},
    'Ctrl+O':()=>atlPickFile('.pptx').then(openFile),
    'Delete':()=>{if(state.editing)return;deleteShape()},
  });
  // шапка
  atl$('#btn-new').addEventListener('click',newPres);
  atl$('#btn-open').addEventListener('click',()=>atlPickFile('.pptx').then(openFile));
  atl$('#btn-save').addEventListener('click',()=>{if(fileExt)saveAs(fileExt);else atl$('#save-menu').classList.toggle('show')});
  atl$$('#save-menu [data-fmt]').forEach(b=>b.addEventListener('click',()=>{atl$('#save-menu').classList.remove('show');saveAs(b.getAttribute('data-fmt'))}));
  document.addEventListener('click',e=>{const m=atl$('#save-menu');if(m&&!e.target.closest('.atl-drop'))m.classList.remove('show')});
  atlDnD(openFile);

  atlToast('Atlantis Office — Слайды: презентация готова. Перетащите сюда .pptx');
}

return {init};
})();
if(typeof document!=='undefined'){
  if(document.readyState==='loading')document.addEventListener('DOMContentLoaded',P.init);
  else P.init();
}
if(typeof module!=='undefined'&&module.exports){module.exports={P}}
})();
