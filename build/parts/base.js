/* ============ Atlantis Office — общий движок (без внешних зависимостей) ============ */
'use strict';

/* ---------- Утилиты ---------- */
const ATL = (() => {
  const TE = new TextEncoder(), TD = new TextDecoder();
  function escXml(s){return String(s).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&apos;'}[c]))}
  function escHtml(s){return String(s).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]))}
  function u8(s){return TE.encode(s)}
  function str(b){return TD.decode(b)}
  function hexToRgb(h){h=String(h||'').replace('#','');if(h.length===3)h=h.split('').map(c=>c+c).join('');const n=parseInt(h,16);return {r:(n>>16)&255,g:(n>>8)&255,b:n&255}}
  function rgbToHex(r,g,b){const p=v=>Math.max(0,Math.min(255,Math.round(v))).toString(16).padStart(2,'0');return '#'+p(r)+p(g)+p(b)}
  function normColor(c){ // приводит css-цвет к #rrggbb
    if(!c) return '';
    if(/^#[0-9a-fA-F]{6}$/.test(c)) return c.toLowerCase();
    if(/^#[0-9a-fA-F]{3}$/.test(c)) return rgbToHex(...('0x'+c.slice(1)).toString(16).padStart(6,'0').match(/../g).map(x=>parseInt(x,16)));
    const m=String(c).match(/rgba?\(([^)]+)\)/);
    if(m){const p=m[1].split(',').map(x=>parseFloat(x));return rgbToHex(p[0],p[1],p[2])}
    return '';
  }
  function fmtBytes(n){if(n<1024)return n+' Б';if(n<1048576)return (n/1024).toFixed(1)+' КБ';return (n/1048576).toFixed(2)+' МБ'}
  function debounce(fn,ms){let t;return(...a)=>{clearTimeout(t);t=setTimeout(()=>fn(...a),ms)}}
  function uid(p){return (p||'id')+Math.random().toString(36).slice(2,9)}
  function clamp(v,a,b){return Math.max(a,Math.min(b,v))}
  return {escXml,escHtml,u8,str,hexToRgb,rgbToHex,normColor,fmtBytes,debounce,uid,clamp,TE,TD};
})();

function atl$ (s,r){return (r||document).querySelector(s)}
function atl$$ (s,r){return Array.from((r||document).querySelectorAll(s))}
function atlEl(html){const t=document.createElement('template');t.innerHTML=String(html).trim();return t.content.firstElementChild}

/* ---------- Тосты ---------- */
let _atlToastTimer=null;
function atlToast(msg,isErr){
  let t=atl$('#atl-toast');
  if(!t){t=atlEl('<div class="atl-toast" id="atl-toast"></div>');document.body.appendChild(t)}
  t.textContent=msg;t.classList.toggle('err',!!isErr);t.classList.add('show');
  clearTimeout(_atlToastTimer);_atlToastTimer=setTimeout(()=>t.classList.remove('show'),2600);
}

/* ---------- Модалка ---------- */
function atlModal({title,body,buttons}){
  const ov=atlEl('<div class="atl-modal-ov"><div class="atl-modal">'+
    '<div class="m-head"><span></span><button class="m-close" title="Закрыть">×</button></div>'+
    '<div class="m-body"></div><div class="m-foot"></div></div></div>');
  ov.querySelector('.m-head span').textContent=title;
  const bd=ov.querySelector('.m-body');
  if(typeof body==='string')bd.innerHTML=body;else bd.appendChild(body);
  const ft=ov.querySelector('.m-foot');
  (buttons||[{label:'Закрыть'}]).forEach(b=>{
    const btn=atlEl('<button class="atl-btn'+(b.primary?' primary':'')+'"></button>');
    btn.textContent=b.label;
    btn.onclick=()=>{if(b.onClick)b.onClick();if(b.keep!==true)close()};
    ft.appendChild(btn);
  });
  ov.querySelector('.m-close').onclick=close;
  ov.addEventListener('mousedown',e=>{if(e.target===ov)close()});
  document.body.appendChild(ov);requestAnimationFrame(()=>ov.classList.add('show'));
  function close(){ov.classList.remove('show');setTimeout(()=>ov.remove(),160)}
  return {el:ov,close};
}

/* ---------- Безопасность импорта ---------- */
function atlAnalyzePackage(files,kind){
  const reasons=[];
  const paths=[...files.keys()];
  const check=(label,pattern)=>{if(paths.some(p=>pattern.test(p)))reasons.push(label)};
  if(kind==='docx'){
    check('изображения и вложения',/^word\/(media|embeddings)\//);
    check('примечания и сноски',/^word\/(comments|footnotes|endnotes)/);
    const xml=files.get('word/document.xml');
    if(xml){const text=ATL.str(xml);if(/<w:tbl(?:\s|>)/.test(text))reasons.push('таблицы');
      if(/<(?:w:drawing|w:pict|w:object|w:sdt|w:hyperlink|w:ins|w:del)(?:\s|>)/.test(text))reasons.push('объекты, ссылки или исправления')}
  }else if(kind==='odt'){
    check('изображения и вложения',/^(Pictures|Object|Thumbnails)\//);
    const xml=files.get('content.xml');if(xml&&/<(?:table:table|draw:frame|text:note|text:tracked-changes)(?:\s|>)/.test(ATL.str(xml)))reasons.push('таблицы, иллюстрации или примечания');
  }else if(kind==='xlsx'){
    check('диаграммы и сводные таблицы',/^xl\/(charts|pivot|drawings)\//);
    check('макросы или подключения',/^xl\/(vbaProject|connections|externalLinks)/);
    if(paths.some(p=>/^xl\/worksheets\/sheet\d+\.xml$/.test(p)&&/<(?:mergeCell|conditionalFormatting|dataValidation|autoFilter)(?:\s|>)/.test(ATL.str(files.get(p)))))reasons.push('объединения, правила или фильтры');
  }else if(kind==='ods'){
    check('графика или объекты',/^(Pictures|Object)\//);
    const xml=files.get('content.xml');if(xml&&/<(?:draw:frame|table:database-range|table:covered-table-cell)(?:\s|>)/.test(ATL.str(xml)))reasons.push('объекты, фильтры или объединения');
  }else if(kind==='pptx'){
    check('анимации, заметки или медиафайлы',/^ppt\/(notesSlides|media|comments)\//);
    if(paths.some(p=>/^ppt\/slides\/slide\d+\.xml$/.test(p)&&/<(?:p:graphicFrame|p:grpSp|p:cxnSp|p:timing)(?:\s|>)/.test(ATL.str(files.get(p)))))reasons.push('таблицы, группы или анимации');
  }
  return reasons;
}
function atlConfirmImportSave(reasons){
  return new Promise(resolve=>{
    let settled=false;
    const done=value=>{if(settled)return;settled=true;resolve(value)};
    const details=reasons.length?'Не поддерживаются: '+reasons.join(', ')+'. ':'Некоторые стили или свойства могут измениться. ';
    const m=atlModal({title:'Сохранение импортированного файла',
      body:ATL.escHtml(details+'Этот редактор пока не сохраняет исходный документ без потерь. Будет скачана отдельная копия; исходный файл не изменится.'),
      buttons:[{label:'Отмена',onClick:()=>done(false)},{label:'Скачать копию',primary:true,onClick:()=>done(true)}]});
    m.el.querySelector('.m-close').addEventListener('click',()=>done(false));
    m.el.addEventListener('mousedown',e=>{if(e.target===m.el)done(false)});
  });
}

/* ---------- Файлы ---------- */
function atlDownload(name,data){
  const blob=data instanceof Blob?data:new Blob([data],{type:'application/octet-stream'});
  const a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download=name;
  document.body.appendChild(a);a.click();setTimeout(()=>{URL.revokeObjectURL(a.href);a.remove()},800);
}
function atlPickFile(accept,multiple){
  return new Promise(res=>{
    const i=document.createElement('input');i.type='file';i.accept=accept||'';if(multiple)i.multiple=true;
    i.onchange=()=>res(multiple?Array.from(i.files):i.files[0]||null);
    i.click();
  });
}
async function atlReadBytes(file){return new Uint8Array(await file.arrayBuffer())}

/* ---------- ZIP (Deflate через встроенные CompressionStream/DecompressionStream) ---------- */
const ATLZip=(()=>{
  const T=new Int32Array(256);
  for(let n=0;n<256;n++){let c=n;for(let k=0;k<8;k++)c=(c&1)?(0xEDB88320^(c>>>1)):(c>>>1);T[n]=c}
  function crc32(b){let c=0xFFFFFFFF;for(let i=0;i<b.length;i++)c=T[(c^b[i])&255]^(c>>>8);return (c^0xFFFFFFFF)>>>0}
  async function deflateRaw(b){
    const cs=new CompressionStream('deflate-raw');
    const s=new Blob([b]).stream().pipeThrough(cs);
    return new Uint8Array(await new Response(s).arrayBuffer());
  }
  async function inflateRaw(b){
    const ds=new DecompressionStream('deflate-raw');
    const s=new Blob([b]).stream().pipeThrough(ds);
    return new Uint8Array(await new Response(s).arrayBuffer());
  }
  const u16=v=>new Uint8Array([v&255,(v>>8)&255]);
  const u32=v=>new Uint8Array([v&255,(v>>8)&255,(v>>16)&255,(v>>>24)&255]);
  async function write(files){ // [{name,data:Uint8Array,store?:bool}] — порядок сохраняется
    const out=[],central=[];let offset=0;
    for(const f of files){
      const name=ATL.u8(f.name);let data=f.data,method=0;
      if(!f.store){
        try{const c=await deflateRaw(data);if(c.length<data.length){data=c;method=8}}catch(e){data=f.data;method=0}
      }
      const crc=crc32(f.data);
      [u32(0x04034b50),u16(20),u16(0x0800),u16(method),u16(0),u16(0),u32(crc),u32(data.length),u32(f.data.length),u16(name.length),u16(0),name,data]
        .forEach(x=>out.push(x));
      central.push({name,method,crc,size:f.data.length,csize:data.length,offset});
      offset+=30+name.length+data.length;
    }
    const cdStart=offset;let cdSize=0;
    for(const c of central){
      [u32(0x02014b50),u16(20),u16(20),u16(0x0800),u16(c.method),u16(0),u16(0),u32(c.crc),u32(c.csize),u32(c.size),
       u16(c.name.length),u16(0),u16(0),u16(0),u16(0),u32(0),u32(c.offset),c.name].forEach(x=>out.push(x));
      cdSize+=46+c.name.length;
    }
    [u32(0x06054b50),u16(0),u16(0),u16(central.length),u16(central.length),u32(cdSize),u32(cdStart),u16(0)]
      .forEach(x=>out.push(x));
    let total=0;out.forEach(x=>total+=x.length);
    const res=new Uint8Array(total);let p=0;for(const x of out){res.set(x,p);p+=x.length}
    return res;
  }
  async function read(bytes){
    const dv=new DataView(bytes.buffer,bytes.byteOffset,bytes.byteLength);
    let eo=-1;
    for(let i=bytes.length-22;i>=0&&i>=bytes.length-22-65536;i--){if(dv.getUint32(i,true)===0x06054b50){eo=i;break}}
    if(eo<0)throw new Error('Не найдена структура ZIP (EOCD)');
    const count=dv.getUint16(eo+10,true),cdOff=dv.getUint32(eo+16,true);
    const files=new Map();let p=cdOff;
    for(let k=0;k<count;k++){
      if(dv.getUint32(p,true)!==0x02014b50)break;
      const method=dv.getUint16(p+10,true),csize=dv.getUint32(p+20,true),nlen=dv.getUint16(p+28,true),
            elen=dv.getUint16(p+30,true),clen=dv.getUint16(p+32,true),loff=dv.getUint32(p+42,true);
      const name=ATL.TD.decode(bytes.subarray(p+46,p+46+nlen));
      p+=46+nlen+elen+clen;
      const lnlen=dv.getUint16(loff+26,true),lexlen=dv.getUint16(loff+28,true);
      const start=loff+30+lnlen+lexlen;
      let data=bytes.subarray(start,start+csize);
      if(method===8)data=await inflateRaw(data);
      else if(method!==0)throw new Error('Неподдерживаемый метод сжатия ZIP: '+method);
      files.set(name,data);
    }
    return files;
  }
  return {write,read,crc32};
})();

/* ---------- XML-парсер (DOMParser есть во всех браузерах) ---------- */
function atlXmlParse(xmlText){
  const doc=new DOMParser().parseFromString(xmlText,'application/xml');
  if(doc.getElementsByTagName('parsererror').length)throw new Error('Ошибка разбора XML');
  return doc;
}
function atlXmlText(el){return el?el.textContent:''}

/* ---------- Перетаскивание файлов в окно ---------- */
function atlDnD(onFiles){
  ['dragover','dragenter'].forEach(ev=>window.addEventListener(ev,e=>{e.preventDefault()}));
  window.addEventListener('drop',async e=>{
    e.preventDefault();
    if(e.dataTransfer&&e.dataTransfer.files&&e.dataTransfer.files.length){
      const f=Array.from(e.dataTransfer.files)[0];
      onFiles(f);
    }
  });
}

/* ---------- Горячие клавиши ---------- */
function atlKeys(map){ // map: {'Ctrl+S':fn,...}
  document.addEventListener('keydown',e=>{
    const k=[e.ctrlKey||e.metaKey?'Ctrl':'',e.shiftKey?'Shift':'',e.altKey?'Alt':'',e.key.length===1?e.key.toLowerCase():e.key].filter(Boolean).join('+');
    const fn=map[k]||Object.entries(map).find(([key])=>key.toLowerCase()===k.toLowerCase())?.[1];
    if(fn){e.preventDefault();fn(e)}
  });
}
