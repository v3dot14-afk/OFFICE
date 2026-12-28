/* ============ Atlantis Office — Таблицы: XLSX + ODS + движок формул ============ */
(function(){
'use strict';

/* ================= Движок формул (Excel-подобный) ================= */
const FX=(()=>{
  function colToNum(l){let n=0;for(const ch of l.toUpperCase())n=n*26+(ch.charCodeAt(0)-64);return n-1}
  function numToCol(n){let s='';n=n+1;while(n>0){const m=(n-1)%26;s=String.fromCharCode(65+m)+s;n=Math.floor((n-1)/26)}return s}
  function parseRef(s){const m=String(s).replace(/\$/g,'').match(/^([A-Za-z]{1,3})([0-9]{1,7})$/);if(!m)return null;return {c:colToNum(m[1]),r:parseInt(m[2],10)-1}}
  function err(msg){const e=new Error(msg);e.fxErr=msg;return e}

  function tokenize(s){
    const t=[];let i=0;
    while(i<s.length){
      const ch=s[i];
      if(ch===' '||ch==='\t'||ch==='\n'){i++;continue}
      if(ch==='"'){
        let j=i+1,v='';
        while(j<s.length&&s[j]!=='"'){v+=s[j++]}
        if(s[j]!=='"')throw err('#ИМЯ?');
        t.push({k:'str',v});i=j+1;continue;
      }
      if(ch==="'"){
        let j=i+1,v='';
        while(j<s.length&&s[j]!=="'"){v+=s[j++]}
        if(s[j]==="'"&&s[j+1]==='!'){t.push({k:'sheet',v});i=j+2;continue}
        if(s[j]==="'"){t.push({k:'str',v});i=j+1;continue}
        throw err('#ИМЯ?');
      }
      if(/[0-9]/.test(ch)||(ch==='.'&&/[0-9]/.test(s[i+1]||''))){
        const m=s.slice(i).match(/^\d*\.?\d+(?:[eE][+-]?\d+)?/);
        t.push({k:'num',v:parseFloat(m[0])});i+=m[0].length;continue;
      }
      if(/[A-Za-zА-Яа-я_$]/.test(ch)){
        const m=s.slice(i).match(/^\$?[A-Za-z_А-Яа-я][A-Za-z0-9_А-Яа-я.]*\d*/);
        const name=m[0];
        if(/^\$?[A-Za-z]{1,3}\$?[0-9]{1,7}$/.test(name)){
          t.push({k:'ref',v:name.replace(/\$/g,'')});i+=name.length;continue;
        }
        t.push({k:'name',v:name});i+=name.length;continue;
      }
      if(ch===':'||ch==='!'||ch==='('||ch===')'||ch===','){
        t.push({k:ch===':'?'colon':ch==='!'?'bang':ch==='('?'lp':ch===')'?'rp':'comma'});i++;continue;
      }
      if('+-*/%^&<>='.includes(ch)){
        const two=s.slice(i,i+2);
        if(['<=','>=','<>'].includes(two)){t.push({k:'op',v:two});i+=2;continue}
        t.push({k:'op',v:ch});i++;continue;
      }
      throw err('#ИМЯ?');
    }
    return t;
  }

  /* Парсер: рекурсивный спуск */
  function parse(tokens){
    let pos=0;
    const peek=()=>tokens[pos];
    const next=()=>tokens[pos++];
    function parseExpr(){ // сравнение
      let left=parseAdd();
      while(peek()&&peek().k==='op'&&['=','<>','<','>','<=','>='].includes(peek().v)){
        const op=next().v;const right=parseAdd();
        left={t:'cmp',op,l:left,r:right};
      }
      return left;
    }
    function parseAdd(){
      let left=parseMul();
      while(peek()&&peek().k==='op'&&['+','-','&'].includes(peek().v)){
        const op=next().v;const right=parseMul();
        left={t:'bin',op,l:left,r:right};
      }
      return left;
    }
    function parseMul(){
      let left=parsePow();
      while(peek()&&peek().k==='op'&&['*','/','%'].includes(peek().v)){
        const op=next().v;const right=parsePow();
        left={t:'bin',op,l:left,r:right};
      }
      return left;
    }
    function parsePow(){
      let left=parseUnary();
      while(peek()&&peek().k==='op'&&peek().v==='^'){next();left={t:'bin',op:'^',l:left,r:parseUnary()}}
      return left;
    }
    function parseUnary(){
      if(peek()&&peek().k==='op'&&(peek().v==='-'||peek().v==='+')){const op=next().v;return {t:'un',op,e:parseUnary()}}
      return parsePostfix();
    }
    function parsePostfix(){
      let e=parsePrimary();
      while(peek()&&peek().k==='op'&&peek().v==='%'){next();e={t:'un',op:'%',e}}
      return e;
    }
    function parsePrimary(){
      const tk=peek();
      if(!tk)throw err('#ИМЯ?');
      if(tk.k==='num'){next();return {t:'num',v:tk.v}}
      if(tk.k==='str'){next();return {t:'str',v:tk.v}}
      if(tk.k==='lp'){next();const e=parseExpr();if(!peek()||peek().k!=='rp')throw err('#ИМЯ?');next();return e}
      if(tk.k==='sheet'){
        next();
        return parseRefMaybe(tk.v);
      }
      if(tk.k==='ref'){
        next();
        const ref=parseRef(tk.v);
        if(peek()&&peek().k==='colon'){
          next();const tk2=peek();
          if(!tk2||tk2.k!=='ref')throw err('#ИМЯ?');
          next();
          const ref2=parseRef(tk2.v);
          return {t:'range',a:ref,b:ref2,sheet:null};
        }
        return {t:'ref',ref,sheet:null};
      }
      if(tk.k==='name'){
        next();
        const up=tk.v.toUpperCase();
        if(up==='TRUE'||up==='FALSE')return {t:'bool',v:up==='TRUE'};
        if(peek()&&peek().k==='lp'){
          next();const args=[];
          if(peek()&&peek().k==='rp'){next();return {t:'call',name:up,args}}
          while(true){args.push(parseExpr());if(peek()&&peek().k==='comma'){next();continue}break}
          if(!peek()||peek().k!=='rp')throw err('#ИМЯ?');
          next();return {t:'call',name:up,args};
        }
        if(up==='TRUE'||up==='FALSE')return {t:'bool',v:up==='TRUE'};
        throw err('#ИМЯ?');
      }
      throw err('#ИМЯ?');
    }
    function parseRefMaybe(sheetName){ // после 'Лист'! — ссылка
      const tk=next();
      if(!tk||tk.k!=='ref')throw err('#ИМЯ?');
      const ref=parseRef(tk.v);
      if(peek()&&peek().k==='colon'){
        next();const tk2=next();if(!tk2||tk2.k!=='ref')throw err('#ИМЯ?');
        return {t:'range',a:ref,b:parseRef(tk2.v),sheet:sheetName};
      }
      return {t:'ref',ref,sheet:sheetName};
    }
    const ast=parseExpr();
    if(pos<tokens.length)throw err('#ИМЯ?');
    return ast;
  }

  /* Вычисление */
  const FUNCS={
    SUM(a){let s=0;flat(a).forEach(v=>{const n=num(v);if(n!==null)s+=n});return s},
    AVERAGE(a){const ns=flat(a).map(num).filter(v=>v!==null);if(!ns.length)throw err('#ДЕЛ/0!');return ns.reduce((x,y)=>x+y,0)/ns.length},
    AVG(a){return FUNCS.AVERAGE(a)},
    MIN(a){const ns=flat(a).map(num).filter(v=>v!==null);return ns.length?Math.min(...ns):0},
    MAX(a){const ns=flat(a).map(num).filter(v=>v!==null);return ns.length?Math.max(...ns):0},
    COUNT(a){return flat(a).map(num).filter(v=>v!==null).length},
    COUNTA(a){return flat(a).filter(v=>v!==null&&v!=='').length},
    IF(a){if(a.length<2)throw err('#ИМЯ?');return truth(a[0])?a[1]:a.length>2?a[2]:false},
    ROUND(a){const n=num(a[0]),d=Math.trunc(num(a[1])||0);if(n===null)throw err('#ЗНАЧ!');const p=Math.pow(10,d);return Math.round(n*p)/p},
    ABS(a){const n=num(a[0]);return n===null?err('#ЗНАЧ!'):Math.abs(n)},
    SQRT(a){const n=num(a[0]);if(n===null)throw err('#ЗНАЧ!');if(n<0)throw err('#ЧИСЛО!');return Math.sqrt(n)},
    POWER(a){const n=num(a[0]),p=num(a[1]);if(n===null||p===null)throw err('#ЗНАЧ!');return Math.pow(n,p)},
    MOD(a){const n=num(a[0]),d=num(a[1]);if(n===null||d===null)throw err('#ЗНАЧ!');if(d===0)throw err('#ДЕЛ/0!');return n%d},
    CONCAT(a){return flat(a).map(v=>str(v)).join('')},
    CONCATENATE(a){return flat(a).map(v=>str(v)).join('')},
    LEN(a){return str(a[0]??'').length},
    UPPER(a){return str(a[0]??'').toUpperCase()},
    LOWER(a){return str(a[0]??'').toLowerCase()},
    LEFT(a){const s=str(a[0]??'');const n=a.length>1?Math.trunc(num(a[1])||0):1;return s.slice(0,Math.max(0,n))},
    RIGHT(a){const s=str(a[0]??'');const n=a.length>1?Math.trunc(num(a[1])||0):1;return n<=0?'':s.slice(-n)},
    MID(a){const s=str(a[0]??'');const st=Math.trunc(num(a[1])||0),n=Math.trunc(num(a[2])||0);if(st<1||n<0)throw err('#ЧИСЛО!');return s.slice(st-1,st-1+n)},
    AND(a){return flat(a).every(v=>truth(v))},
    OR(a){return flat(a).some(v=>truth(v))},
    NOT(a){return !truth(a[0])},
  };
  function flat(args){const out=[];const rec=v=>{if(Array.isArray(v))v.forEach(rec);else out.push(v)};args.forEach(rec);return out}
  function num(v){if(v===null||v===undefined||v==='')return null;if(typeof v==='number')return v;if(typeof v==='boolean')return v?1:0;if(typeof v==='string'){const n=parseFloat(v);return isNaN(n)?null:n}return null}
  function str(v){if(v===null||v===undefined)return '';if(typeof v==='boolean')return v?'ИСТИНА':'ЛОЖЬ';return String(v)}
  function truth(v){if(typeof v==='boolean')return v;const n=num(v);if(n!==null)return n!==0;if(typeof v==='string')return v.toLowerCase()==='истина'||v.toLowerCase()==='true';return false}

  function evalNode(node,ctx){
    switch(node.t){
      case 'num':return node.v;
      case 'str':return node.v;
      case 'bool':return node.v;
      case 'un':{
        const v=evalNode(node.e,ctx);
        if(node.op==='%'){const n=num(v);if(n===null)throw err('#ЗНАЧ!');return n/100}
        const n=num(v);if(n===null)throw err('#ЗНАЧ!');
        return node.op==='-'?-n:n;
      }
      case 'bin':{
        const l=evalNode(node.l,ctx),r=evalNode(node.r,ctx);
        if(node.op==='&')return str(l)+str(r);
        const ln=num(l),rn=num(r);
        if(ln===null||rn===null)throw err('#ЗНАЧ!');
        switch(node.op){
          case '+':return ln+rn;case '-':return ln-rn;case '*':return ln*rn;
          case '/':if(rn===0)throw err('#ДЕЛ/0!');return ln/rn;
          case '^':return Math.pow(ln,rn);
        }
      }
      case 'cmp':{
        const l=evalNode(node.l,ctx),r=evalNode(node.r,ctx);
        let cmp;
        const ln=num(l),rn=num(r);
        if(ln!==null&&rn!==null)cmp=ln<rn?-1:ln>rn?1:0;
        else if(typeof l==='string'&&typeof r==='string')cmp=l.toLowerCase()<r.toLowerCase()?-1:l.toLowerCase()>r.toLowerCase()?1:0;
        else cmp=String(l)<String(r)?-1:String(l)>String(r)?1:0;
        switch(node.op){
          case '=':return cmp===0;case '<>':return cmp!==0;
          case '<':return cmp<0;case '>':return cmp>0;
          case '<=':return cmp<=0;case '>=':return cmp>=0;
        }
      }
      case 'ref':return ctx.getVal(node.sheet,node.ref.c,node.ref.r);
      case 'range':{
        const a=node.a,b=node.b;
        const c1=Math.min(a.c,b.c),c2=Math.max(a.c,b.c),r1=Math.min(a.r,b.r),r2=Math.max(a.r,b.r);
        const out=[];
        for(let r=r1;r<=r2;r++)for(let c=c1;c<=c2;c++)out.push(ctx.getVal(node.sheet,c,r));
        return out;
      }
      case 'call':{
        const fn=FUNCS[node.name];
        if(!fn)throw err('#ИМЯ?');
        const args=node.args.map(a=>evalNode(a,ctx));
        return fn(args);
      }
    }
    throw err('#ИМЯ?');
  }

  function evaluate(formula,ctx,visiting){
    const tokens=tokenize(formula);
    const ast=parse(tokens);
    ctx.visiting=visiting;
    return evalNode(ast,ctx);
  }
  return {evaluate,tokenize,parse,parseRef,numToCol,colToNum,err,str,num,truth};
})();

/* ================= Приложение «Таблицы» ================= */
const S=(()=>{
  const ROWS=80,COLS=26;
  let state={sheets:[],active:0,sel:{r:0,c:0}};
  let editing=false;

  /* ---------- Модель ---------- */
  function newSheet(name){return {name:name||'Лист1',rows:[]}}
  function ensure(sheet,r,c){while(sheet.rows.length<=r)sheet.rows.push([]);const row=sheet.rows[r];while(row.length<=c)row.push(null);return row}
  function getCell(sheet,r,c){const row=sheet.rows[r];return row&&row[c]?row[c]:null}
  function setCell(sheet,r,c,cell){ensure(sheet,r,c)[c]=cell}
  function isNumStr(v){return /^-?\d+(\.\d+)?$/.test(String(v).trim())}
  function fmtNum(n){if(!isFinite(n))return '#ЧИСЛО!';const r=parseFloat(n.toPrecision(12));return String(r)}

  function sample(){
    const sh=newSheet('Лист1');
    const put=(r,c,v,st)=>setCell(sh,r,c,Object.assign({v:String(v),b:0,i:0,color:'',align:'',_val:null},st||{}));
    put(0,0,'Статья',{b:1,align:'left'});put(0,1,'Сумма',{b:1,align:'right'});put(0,2,'Дата',{b:1,align:'center'});
    const data=[['Кофе офисный',1250],['Бумага А4',860],['Картриджи',2400],['Мебель',18500],['Офисные принадлежности',940]];
    data.forEach((row,i)=>{put(i+1,0,row[0]);put(i+1,1,row[1],{align:'right'})});
    put(7,0,'Итого',{b:1});put(7,1,'=SUM(B2:B6)',{b:1,align:'right'});
    put(8,0,'Среднее',{i:1});put(8,1,'=AVERAGE(B2:B6)',{align:'right'});
    put(9,0,'Максимум',{i:1});put(9,1,'=MAX(B2:B6)',{align:'right'});
    put(10,0,'Проверка бюджета',{b:1});put(10,1,'=IF(B8<20000,"В пределах","Превышен")',{align:'right'});
    put(12,0,'Это демонстрация табличного модуля Atlantis Office.',{});
    put(13,0,'Двойной щелчок — редактировать, Enter — подтвердить, Delete — очистить.',{i:1});
    const sh2=newSheet('Отчёт');
    setCell(sh2,0,0,Object.assign({v:'Отчёт по листу 1',b:1,align:'center',i:0,color:'',_val:null},{}));
    setCell(sh2,1,0,{v:'Итого:',b:1});
    setCell(sh2,1,1,{v:"='Лист1'!B8",b:1,align:'right',i:0,color:'',_val:null});
    return {sheets:[sh,sh2],active:0,sel:{r:0,c:0}};
  }

  /* ---------- Вычисление ---------- */
  function cellVal(sheet,r,c,visiting){
    const cell=getCell(sheet,r,c);
    if(!cell)return null;
    if(cell.v.startsWith('=')){
      const key=sheet.name+'!'+r+','+c;
      if(visiting.has(key))throw FX.err('#ЦИКЛ!');
      const ctx={getVal:(sheetName,cc,rr)=>{
        let sh=sheet;
        if(sheetName){sh=state.sheets.find(s=>s.name===sheetName);if(!sh)throw FX.err('#ССЫЛКА!')}
        return cellVal(sh,rr,cc,visiting);
      },visiting};
      visiting.add(key);
      try{return FX.evaluate(cell.v.slice(1),ctx,visiting)}
      finally{visiting.delete(key)}
    }
    if(isNumStr(cell.v))return parseFloat(cell.v.trim());
    return cell.v;
  }
  function recalc(){
    state.sheets.forEach(sh=>{
      sh.rows.forEach((row,r)=>row.forEach((cell,c)=>{
        if(cell&&cell.v.startsWith('=')){
          try{const v=cellVal(sh,r,c,new Set());cell._val=(typeof v==='number')?v:v}
          catch(e){cell._val={err:e.fxErr||'#ОШИБКА!'}}
        }else cell._val=null;
      }));
    });
  }
  function disp(cell){
    if(!cell)return '';
    if(cell.v.startsWith('=')){
      const v=cell._val;
      if(v&&typeof v==='object'&&v.err)return v.err;
      if(typeof v==='number')return fmtNum(v);
      if(typeof v==='boolean')return v?'ИСТИНА':'ЛОЖЬ';
      return v==null?'':String(v);
    }
    return cell.v;
  }

  /* ---------- Рендер ---------- */
  function render(){
    recalc();
    const grid=atl$('#sh-grid');
    grid.innerHTML='';
    const sheet=state.sheets[state.active];
    const thead=document.createElement('thead');
    const hr=document.createElement('tr');
    hr.appendChild(atlEl('<th class="corner">'+sheet.name+'</th>'));
    for(let c=0;c<COLS;c++)hr.appendChild(atlEl('<th>'+FX.numToCol(c)+'</th>'));
    thead.appendChild(hr);grid.appendChild(thead);
    const tb=document.createElement('tbody');
    for(let r=0;r<ROWS;r++){
      const tr=document.createElement('tr');
      tr.appendChild(atlEl('<th>'+(r+1)+'</th>'));
      for(let c=0;c<COLS;c++){
        const cell=getCell(sheet,r,c);
        const td=document.createElement('td');
        if(state.sel.r===r&&state.sel.c===c)td.classList.add('sel');
        const d=cell?disp(cell):'';
        if(cell&&cell.v.startsWith('=')&&cell._val&&typeof cell._val==='object'&&cell._val.err)td.classList.add('err');
        if(cell){
          if(cell.b)td.style.fontWeight='700';
          if(cell.i)td.style.fontStyle='italic';
          if(cell.color)td.style.color=cell.color;
          if(cell.align==='center'||cell.align==='right')td.style.textAlign=cell.align;
          if(isNumStr(cell.v))td.classList.add('num');
        }
        td.textContent=d;
        td.dataset.r=r;td.dataset.c=c;
        tr.appendChild(td);
      }
      tb.appendChild(tr);
    }
    grid.appendChild(tb);
    updateNamebox();
    updateFx();
    const tabs=atl$('#sh-tabs');
    if(tabs){
      tabs.innerHTML='';
      state.sheets.forEach((s,i)=>{
        const t=document.createElement('button');
        t.className='atl-tab'+(i===state.active?' on':'');
        t.textContent=s.name;t.dataset.i=i;
        tabs.appendChild(t);
      });
    }
    atl$('#st-cells').textContent='Листов: '+state.sheets.length;
  }
  function updateNamebox(){
    atl$('#sh-namebox').textContent=FX.numToCol(state.sel.c)+(state.sel.r+1);
    const cell=getCell(state.sheets[state.active],state.sel.r,state.sel.c);
    const st=atl$('#st-val');
    st.textContent='Значение: '+(cell?disp(cell):'—');
  }
  function updateFx(){
    const inp=atl$('#sh-fxinput');
    if(document.activeElement===inp)return;
    const cell=getCell(state.sheets[state.active],state.sel.r,state.sel.c);
    inp.value=cell?cell.v:'';
  }

  /* ---------- Выбор и редактирование ---------- */
  function select(r,c){
    state.sel={r:ATL.clamp(r,0,ROWS-1),c:ATL.clamp(c,0,COLS-1)};
    render();
    const td=atl$(`#sh-grid td[data-r="${state.sel.r}"][data-c="${state.sel.c}"]`);
    if(td)td.scrollIntoView({block:'nearest'});
  }
  function commitEdit(td,value){
    const r=+td.dataset.r,c=+td.dataset.c;
    const sheet=state.sheets[state.active];
    if(value==='')setCell(sheet,r,c,null);
    else setCell(sheet,r,c,{v:String(value),b:0,i:0,color:'',align:'',_val:null});
    editing=false;render();
  }
  function startEdit(td,initial){
    if(editing)return;
    editing=true;
    const r=+td.dataset.r,c=+td.dataset.c;
    const cell=getCell(state.sheets[state.active],r,c);
    td.classList.add('edit');
    const inp=document.createElement('input');
    inp.value=initial!==undefined?initial:(cell?cell.v:'');
    td.textContent='';td.appendChild(inp);
    inp.focus();
    if(initial===undefined){inp.setSelectionRange(inp.value.length,inp.value.length)}
    else inp.setSelectionRange(inp.value.length,inp.value.length);
    let done=false;
    const finish=ok=>{
      if(done)return;done=true;editing=false;
      commitEdit(td,ok?inp.value:(cell?cell.v:''));
      if(ok){
        if(inp.value.startsWith('='))return;
        if(state.sel.r<ROWS-1)select(state.sel.r+1,state.sel.c);
      }
    };
    inp.addEventListener('keydown',e=>{
      if(e.key==='Enter'){e.preventDefault();finish(true)}
      else if(e.key==='Tab'){e.preventDefault();finish(true);const nr=state.sel.r,nc=Math.min(COLS-1,state.sel.c+1);select(nr,nc)}
      else if(e.key==='Escape'){e.preventDefault();finish(false)}
      e.stopPropagation();
    });
    inp.addEventListener('blur',()=>finish(true));
    inp.addEventListener('mousedown',e=>e.stopPropagation());
  }
  function clearCell(){
    const sheet=state.sheets[state.active];
    setCell(sheet,state.sel.r,state.sel.c,null);render();
  }

  /* ---------- Лента ---------- */
  function applyStyle(patch){
    const sheet=state.sheets[state.active];
    let cell=getCell(sheet,state.sel.r,state.sel.c);
    if(!cell){cell={v:'',b:0,i:0,color:'',align:'',_val:null};setCell(sheet,state.sel.r,state.sel.c,cell)}
    Object.assign(cell,patch);render();
  }
  function addSheet(){
    const n=state.sheets.length+1;
    let name='Лист'+n;
    while(state.sheets.some(s=>s.name===name))name+='.';
    state.sheets.push(newSheet(name));
    state.active=state.sheets.length-1;
    state.sel={r:0,c:0};
    render();
  }
  function renameSheet(){
    const sh=state.sheets[state.active];
    const nm=prompt('Название листа:',sh.name);
    if(nm&&nm.trim()){sh.name=nm.trim().slice(0,31);render()}
  }
  function deleteSheet(){
    if(state.sheets.length<=1){atlToast('Нельзя удалить единственный лист',true);return}
    if(!confirm('Удалить лист «'+state.sheets[state.active].name+'»?'))return;
    state.sheets.splice(state.active,1);
    state.active=Math.max(0,state.active-1);
    render();
  }

  /* ---------- XLSX ---------- */
  const XLSX_CT='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
   +'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
   +'<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
   +'<Default Extension="xml" ContentType="application/xml"/>'
   +'<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
   +'<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
   +'__SHEETCT__</Types>';
  const XLSX_RELS='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
   +'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
   +'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
   +'</Relationships>';

  function styleIndexMap(){
    const map=new Map();
    state.sheets.forEach(sh=>sh.rows.forEach(row=>row.forEach(cell=>{
      if(!cell)return;
      const key=(cell.b?1:0)+'|'+(cell.i?1:0)+'|'+(cell.align||'');
      if(!map.has(key))map.set(key,map.size+1);
    })));
    return map;
  }
  function stylesXml(map){
    let xfs='<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>';
    map.forEach((idx,key)=>{
      const [b,i,al]=key.split('|');
      const fontId=(b==='1'?1:0)+(i==='1'?2:0);
      let align='';
      if(al==='center')align='<alignment horizontal="center" vertical="center"/>';
      else if(al==='right')align='<alignment horizontal="right"/>';
      else if(al==='left')align='<alignment horizontal="left"/>';
      xfs+='<xf numFmtId="0" fontId="'+fontId+'" fillId="0" borderId="0" xfId="0" applyFont="'+(fontId?'1':'0')+'"'+(align?' applyAlignment="1"':'')+'>'+align+'</xf>';
    });
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
     +'<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
     +'<fonts count="4">'
     +'<font><sz val="11"/><name val="Segoe UI"/></font>'
     +'<font><b/><sz val="11"/><name val="Segoe UI"/></font>'
     +'<font><i/><sz val="11"/><name val="Segoe UI"/></font>'
     +'<font><b/><i/><sz val="11"/><name val="Segoe UI"/></font>'
     +'</fonts>'
     +'<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>'
     +'<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
     +'<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
     +'<cellXfs count="'+(map.size+1)+'">'+xfs+'</cellXfs>'
     +'<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
     +'</styleSheet>';
  }
  function sheetXml(sh,map){
    let maxR=-1,maxC=-1;
    sh.rows.forEach((row,r)=>row.forEach((cell,c)=>{if(cell){if(r>maxR)maxR=r;if(c>maxC)maxC=c}}));
    if(maxR<0)maxR=0;if(maxC<0)maxC=0;
    const dim='A1:'+FX.numToCol(maxC)+(maxR+1);
    let rows='';
    for(let r=0;r<=maxR;r++){
      const cells=[];
      for(let c=0;c<=maxC;c++){
        const cell=sh.rows[r]&&sh.rows[r][c];
        if(!cell)continue;
        const ref=FX.numToCol(c)+(r+1);
        const s=map.has((cell.b?1:0)+'|'+(cell.i?1:0)+'|'+(cell.align||''))?map.get((cell.b?1:0)+'|'+(cell.i?1:0)+'|'+(cell.align||'')):0;
        const sattr=s?' s="'+s+'"':'';
        if(cell.v.startsWith('=')){
          const f=cell.v.slice(1);
          let v='';
          const val=cell._val;
          if(typeof val==='number'&&isFinite(val))v='<v>'+val+'</v>';
          else if(val&&typeof val==='string')v='<v>'+ATL.escXml(val)+'</v>';
          if(v&&typeof val==='string')cells.push('<c r="'+ref+'"'+sattr+' t="str"><f>'+ATL.escXml(f)+'</f>'+v+'</c>');
          else cells.push('<c r="'+ref+'"'+sattr+'><f>'+ATL.escXml(f)+'</f>'+v+'</c>');
        }else if(isNumStr(cell.v)){
          cells.push('<c r="'+ref+'"'+sattr+'><v>'+cell.v.trim()+'</v></c>');
        }else{
          cells.push('<c r="'+ref+'"'+sattr+' t="inlineStr"><is><t xml:space="preserve">'+ATL.escXml(cell.v)+'</t></is></c>');
        }
      }
      rows+='<row r="'+(r+1)+'">'+cells.join('')+'</row>';
    }
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
     +'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
     +'<dimension ref="'+dim+'"/><sheetViews><sheetView tabSelected="'+(state.sheets.indexOf(sh)===state.active?1:0)+'" workbookViewId="0"/></sheetViews>'
     +'<sheetFormatPr defaultRowHeight="15"/>'
     +'<cols><col min="1" max="'+Math.max(1,maxC+1)+'" width="14.5" customWidth="1"/></cols>'
     +'<sheetData>'+rows+'</sheetData></worksheet>';
  }
  function buildXlsx(){
    const map=styleIndexMap();
    const ct=XLSX_CT.replace('__SHEETCT__',state.sheets.map((s,i)=>'<Override PartName="/xl/worksheets/sheet'+(i+1)+'.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>').join(''));
    const wb='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
     +'<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
     +'<sheets>'+state.sheets.map((s,i)=>'<sheet name="'+ATL.escXml(s.name)+'" sheetId="'+(i+1)+'" r:id="rId'+(i+1)+'"/>').join('')+'</sheets>'
     +'<calcPr calcId="171027" fullCalcOnLoad="1"/></workbook>';
    const rels='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
     +'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
     +state.sheets.map((s,i)=>'<Relationship Id="rId'+(i+1)+'" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet'+(i+1)+'.xml"/>').join('')
     +'<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
     +'</Relationships>';
    const files=[
      {name:'[Content_Types].xml',data:ATL.u8(ct)},
      {name:'_rels/.rels',data:ATL.u8(XLSX_RELS)},
      {name:'xl/workbook.xml',data:ATL.u8(wb)},
      {name:'xl/_rels/workbook.xml.rels',data:ATL.u8(rels)},
      {name:'xl/styles.xml',data:ATL.u8(stylesXml(map))},
    ];
    state.sheets.forEach((s,i)=>files.push({name:'xl/worksheets/sheet'+(i+1)+'.xml',data:ATL.u8(sheetXml(s,map))}));
    return files;
  }
  function parseXlsx(files){
    // shared strings
    let shared=[];
    if(files.has('xl/sharedStrings.xml')){
      const d=atlXmlParse(ATL.str(files.get('xl/sharedStrings.xml')));
      byLocal(d,'si').forEach(si=>shared.push(byLocal(si,'t').map(t=>t.textContent).join('')));
    }
    // styles
    const boldItalic=new Set(),alignMap=new Map();
    if(files.has('xl/styles.xml')){
      const d=atlXmlParse(ATL.str(files.get('xl/styles.xml')));
      const fonts=byLocal(d,'font');
      const cellXfs=byLocal(d,'cellXfs')[0];
      const xfs=cellXfs?kidsLocal(cellXfs,'xf'):[];
      xfs.forEach((xf,i)=>{
        const fid=parseInt(xf.getAttribute('fontId')||'0',10);
        const f=fonts[fid];
        if(f){
          if(byLocal(f,'b').length)boldItalic.add(i);
          if(byLocal(f,'i').length)boldItalic.add(-i-1000); // кодируем: >0 bold, < -1000 italic
        }
        const al=kidsLocal(xf,'alignment')[0];
        if(al){const h=al.getAttribute('horizontal');if(h)alignMap.set(i,h)}
      });
    }
    const wb=atlXmlParse(ATL.str(files.get('xl/workbook.xml')));
    const relsD=atlXmlParse(ATL.str(files.get('xl/_rels/workbook.xml.rels')));
    const relMap=new Map();
    byLocal(relsD,'Relationship').forEach(r=>{
      relMap.set(r.getAttribute('Id'),r.getAttribute('Target'));
    });
    const sheets=[];
    byLocal(wb,'sheet').forEach(shEl=>{
      const name=shEl.getAttribute('name');
      const rid=shEl.getAttribute('r:id')||shEl.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships','id');
      const target=relMap.get(rid);
      if(!target)return;
      let t=target.replace(/^\//,'');
      if(!t.startsWith('xl/'))t='xl/'+t;
      const data=files.get(t);
      if(!data)return;
      const sd=atlXmlParse(ATL.str(data));
      const sheet=newSheet(name);
      byLocal(sd,'row').forEach(rowEl=>{
        const r=parseInt(rowEl.getAttribute('r')||'0',10)-1;
        byLocal(rowEl,'c').forEach(cEl=>{
          const ref=cEl.getAttribute('r')||'';
          const m=ref.match(/^([A-Z]+)([0-9]+)$/);
          if(!m)return;
          const c=FX.colToNum(m[1]);
          const t=cEl.getAttribute('t');
          let v='';
          const fEl=kidsLocal(cEl,'f')[0];
          if(fEl)v='='+fEl.textContent;
          else if(t==='inlineStr'){const is=kidsLocal(cEl,'is')[0];v=is?is.textContent:''}
          else if(t==='s'){const vEl=kidsLocal(cEl,'v')[0];const idx=parseInt(vEl?vEl.textContent:'0',10);v=shared[idx]||''}
          else if(t==='str'){const vEl=kidsLocal(cEl,'v')[0];v=vEl?vEl.textContent:''}
          else if(t==='b'){const vEl=kidsLocal(cEl,'v')[0];v=vEl&&vEl.textContent==='1'?'ИСТИНА':'ЛОЖЬ'}
          else{const vEl=kidsLocal(cEl,'v')[0];v=vEl?vEl.textContent:''}
          const sIdx=parseInt(cEl.getAttribute('s')||'0',10);
          const cell={v,b:0,i:0,color:'',align:'',_val:null};
          if(boldItalic.has(sIdx))cell.b=1;
          if(boldItalic.has(-sIdx-1000))cell.i=1;
          const al=alignMap.get(sIdx);if(al)cell.align=al==='center'||al==='right'?al:'left';
          ensure(sheet,r,c)[c]=cell;
        });
      });
      sheets.push(sheet);
    });
    if(!sheets.length)sheets.push(newSheet('Лист1'));
    return sheets;
  }

  /* ---------- ODS ---------- */
  const ODS_NS='xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0" office:version="1.2"';
  function buildOds(){
    const cellStyles=new Map();
    state.sheets.forEach(sh=>sh.rows.forEach(row=>row.forEach(cell=>{
      if(!cell)return;
      const key=(cell.b?1:0)+'|'+(cell.i?1:0)+'|'+(cell.color||'')+'|'+(cell.align||'');
      if(!cellStyles.has(key))cellStyles.set(key,'ce'+(cellStyles.size+1));
    })));
    let auto='';
    auto+='<style:style style:name="co1" style:family="table-column"><style:table-column-properties fo:break-before="auto" style:column-width="2.3cm"/></style:style>';
    auto+='<style:style style:name="ro1" style:family="table-row"><style:table-row-properties fo:break-before="auto" style:row-height="0.45cm"/></style:style>';
    cellStyles.forEach((name,key)=>{
      const [b,i,color,al]=key.split('|');
      const props=[];
      if(b==='1')props.push('fo:font-weight="bold"');
      if(i==='1')props.push('fo:font-style="italic"');
      if(color)props.push('fo:color="'+color+'"');
      const para=[];
      if(al==='center')para.push('fo:text-align="center"');
      else if(al==='right')para.push('fo:text-align="end"');
      auto+='<style:style style:name="'+name+'" style:family="table-cell">'+(para.length?'<style:paragraph-properties '+para.join(' ')+'/>':'')+(props.length?'<style:text-properties '+props.join(' ')+'/>':'')+'</style:style>';
    });
    const tables=state.sheets.map(sh=>{
      let maxR=-1,maxC=-1;
      sh.rows.forEach((row,r)=>row.forEach((cell,c)=>{if(cell){if(r>maxR)maxR=r;if(c>maxC)maxC=c}}));
      if(maxR<0)maxR=0;if(maxC<0)maxC=0;
      const cols='<table:table-column table:style-name="co1" table:number-columns-repeated="'+Math.max(1,maxC+1)+'"/>';
      let rows='';
      for(let r=0;r<=maxR;r++){
        const cells=[];
        for(let c=0;c<=maxC;c++){
          const cell=sh.rows[r]&&sh.rows[r][c];
          if(!cell)continue;
          const key=(cell.b?1:0)+'|'+(cell.i?1:0)+'|'+(cell.color||'')+'|'+(cell.align||'');
          const st=cellStyles.get(key);
          let sattr=st?' table:style-name="'+st+'"':'';
          if(cell.v.startsWith('=')){
            const ff=ATL.escXml(toOdfFormula(cell.v.slice(1)));
            const val=cell._val;
            let attrs='';
            if(typeof val==='number'&&isFinite(val))attrs=' office:value-type="float" office:value="'+val+'"';
            else if(val&&typeof val==='string')attrs=' office:value-type="string" office:string-value="'+ATL.escXml(val)+'"';
            cells.push('<table:table-cell'+sattr+' table:formula="of:='+ff+'"'+attrs+'><text:p>'+ATL.escXml(disp(cell))+'</text:p></table:table-cell>');
            continue;
          }
          if(isNumStr(cell.v)){
            cells.push('<table:table-cell'+sattr+' office:value-type="float" office:value="'+cell.v.trim()+'"><text:p>'+ATL.escXml(cell.v)+'</text:p></table:table-cell>');
          }else{
            cells.push('<table:table-cell'+sattr+' office:value-type="string"><text:p>'+ATL.escXml(cell.v)+'</text:p></table:table-cell>');
          }
        }
        if(!cells.length){
          // пустая строка — пропускаем (повтор обрабатывается при чтении)
          rows+='<table:table-row table:style-name="ro1" table:number-rows-repeated="1"/>';
        }else{
          rows+='<table:table-row table:style-name="ro1">'+cells.join('')+'</table:table-row>';
        }
      }
      return '<table:table table:name="'+ATL.escXml(sh.name)+'" table:style-name="ta1">'+cols+rows+'</table:table>';
    }).join('');
    const xml='<?xml version="1.0" encoding="UTF-8"?>'
     +'<office:document-content '+ODS_NS+'><office:automatic-styles>'
     +'<style:style style:name="ta1" style:family="table"><style:table-properties table:display="true" style:writing-mode="lr-tb"/></style:style>'
     +auto+'</office:automatic-styles>'
     +'<office:body><office:spreadsheet>'+tables+'</office:spreadsheet></office:body></office:document-content>';
    const styles='<?xml version="1.0" encoding="UTF-8"?>'
     +'<office:document-styles '+ODS_NS+'><office:styles>'
     +'<style:default-style style:family="table-cell"><style:text-properties style:font-name="Segoe UI" fo:font-size="11pt"/></style:default-style>'
     +'</office:styles></office:document-styles>';
    const manifest='<?xml version="1.0" encoding="UTF-8"?>'
     +'<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.2">'
     +'<manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet" manifest:version="1.2"/>'
     +'<manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>'
     +'<manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/>'
     +'</manifest:manifest>';
    return [
      {name:'mimetype',data:ATL.u8('application/vnd.oasis.opendocument.spreadsheet'),store:true},
      {name:'META-INF/manifest.xml',data:ATL.u8(manifest)},
      {name:'content.xml',data:ATL.u8(xml)},
      {name:'styles.xml',data:ATL.u8(styles)},
    ];
  }
  function toOdfFormula(f){
    // A1 → [A1], A1:B2 → [A1:B2], 'Лист'!A1 → ['Лист'.A1]
    let s=f;
    s=s.replace(/'([^']+)'!(\$?[A-Za-z]{1,3}\$?[0-9]{1,7}):(\$?[A-Za-z]{1,3}\$?[0-9]{1,7})/g,"['$1'.$2:$3]");
    s=s.replace(/'([^']+)'!(\$?[A-Za-z]{1,3}\$?[0-9]{1,7})/g,"['$1'.$2]");
    s=s.replace(/(\$?[A-Za-z]{1,3}\$?[0-9]{1,7}):(\$?[A-Za-z]{1,3}\$?[0-9]{1,7})/g,'[$1:$2]');
    let out='',i=0;
    while(i<s.length){
      if(s[i]==='['){const j=s.indexOf(']',i);if(j<0){out+=s.slice(i);break}out+=s.slice(i,j+1);i=j+1;continue}
      const m=s.slice(i).match(/^\$?[A-Za-z]{1,3}\$?[0-9]{1,7}/);
      if(m&&!/^[0-9A-Za-z_(]/.test(s.slice(i+m[0].length))){out+='['+m[0]+']';i+=m[0].length}
      else{out+=s[i];i++}
    }
    return out;
  }
  function fromOdfFormula(f){
    let s=String(f||'').replace(/^of:=/,'');
    s=s.replace(/\[([^\]]+)\]/g,(m,inner)=>{
      const parts=inner.split(':');
      const conv=p=>{
        p=p.trim();
        let mm=p.match(/^'([^']+)'\.(\$?[A-Za-z]{1,3}\$?[0-9]{1,7})$/);
        if(mm)return "'"+mm[1]+"'!"+mm[2];
        mm=p.match(/^\.(\$?[A-Za-z]{1,3}\$?[0-9]{1,7})$/);
        if(mm)return mm[1];
        return p.replace(/\./g,'');
      };
      if(parts.length===2)return conv(parts[0])+':'+conv(parts[1]);
      return conv(inner);
    });
    return s;
  }
  function parseOds(files){
    const content=atlXmlParse(ATL.str(files.get('content.xml')));
    let stylesDoc=null;try{stylesDoc=atlXmlParse(ATL.str(files.get('styles.xml')))}catch(e){}
    const smap={};
    const collect=doc=>{
      if(!doc)return;
      byLocal(doc,'style').forEach(st=>{
        const nm=st.getAttribute('style:name');if(!nm)return;
        if((st.getAttribute('style:family')||'')!=='table-cell')return;
        const rec={text:{},para:{}};
        const tp=kidsLocal(st,'text-properties')[0];
        if(tp){for(const a of tp.attributes){
          if(a.localName==='font-weight')rec.text.b=a.value;
          if(a.localName==='font-style')rec.text.i=a.value;
          if(a.localName==='color')rec.text.color=a.value;
        }}
        const pp=kidsLocal(st,'paragraph-properties')[0];
        if(pp){for(const a of pp.attributes){if(a.localName==='text-align')rec.para.align=a.value}}
        smap[nm]=rec;
      });
    };
    collect(content);collect(stylesDoc);
    const sheets=[];
    byLocal(content,'table').forEach(tbl=>{
      const name=tbl.getAttribute('table:name')||('Лист'+(sheets.length+1));
      const sheet=newSheet(name);
      let r=-1;
      const rows=byLocal(tbl,'table-row');
      for(const rowEl of rows){
        const rep=parseInt(rowEl.getAttribute('table:number-rows-repeated')||'1',10);
        r++;
        let c=-1;
        const cells=rowEl.children?Array.from(rowEl.children).filter(ch=>ch.localName==='table-cell'||ch.localName==='covered-table-cell'):[];
        for(const cellEl of cells){
          const crep=parseInt(cellEl.getAttribute('table:number-columns-repeated')||'1',10);
          for(let k=0;k<crep&&c+1<1000;k++){
            c++;
            const vt=cellEl.getAttribute('office:value-type');
            let v='';
            const f=cellEl.getAttribute('table:formula');
            if(f)v='='+fromOdfFormula(f);
            else if(vt==='float'){const val=cellEl.getAttribute('office:value');v=val==null?'':val}
            else if(vt==='string'){const ps=byLocal(cellEl,'p');v=ps.map(p=>p.textContent).join('\n')}
            else if(vt==='boolean'){v=cellEl.getAttribute('office:boolean-value')==='true'?'ИСТИНА':'ЛОЖЬ'}
            if(v!==''||f){
              const cell={v,b:0,i:0,color:'',align:'',_val:null};
              const st=smap[cellEl.getAttribute('table:style-name')];
              if(st){
                if(st.text.b==='bold')cell.b=1;
                if(st.text.i==='italic')cell.i=1;
                if(st.text.color)cell.color=st.text.color;
                if(st.para.align)cell.align=st.para.align==='center'?'center':st.para.align==='end'?'right':'left';
              }
              ensure(sheet,r,c)[c]=cell;
            }
          }
          if(rep>1&&cells.length===0){/* пустая строка — учтено индексом */}
        }
        if(rep>1){r+=rep-1}
      }
      sheets.push(sheet);
    });
    if(!sheets.length)sheets.push(newSheet('Лист1'));
    return sheets;
  }

  /* ---------- Вспомогательные ---------- */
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
      recalc();
      const base=(fileName||'Книга').replace(/\.(xlsx|ods)$/i,'');
      const name=base+'.'+ext;
      const files=ext==='xlsx'?buildXlsx():buildOds();
      const zip=await ATLZip.write(files);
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
      let sheets=null,ext=null;
      if(files.has('xl/workbook.xml')){sheets=parseXlsx(files);ext='xlsx'}
      else if(files.has('content.xml')&&(files.get('mimetype')?ATL.str(files.get('mimetype')).includes('opendocument.spreadsheet'):true)){sheets=parseOds(files);ext='ods'}
      else throw new Error('Файл не похож на XLSX или ODS');
      state={sheets,active:0,sel:{r:0,c:0}};
      fileName=file.name;fileExt=ext;
      atl$('#atl-filename').textContent=file.name;
      render();
      atlToast('Открыто: '+file.name);
    }catch(e){console.error(e);atlToast('Не удалось открыть файл: '+e.message,true)}
  }
  function newBook(){
    state=sample();
    fileName='Без имени';fileExt=null;
    atl$('#atl-filename').textContent=fileName;
    render();
  }

  /* ---------- Инициализация ---------- */
  function init(){
    state=sample();
    render();
    atl$('#atl-filename').textContent=fileName;

    atl$('#sh-grid').addEventListener('mousedown',e=>{
      const td=e.target.closest('td');
      if(!td)return;
      e.preventDefault();
      if(editing){const inp=document.activeElement;if(inp&&inp.tagName==='INPUT')inp.blur();return}
      select(+td.dataset.r,+td.dataset.c);
    });
    atl$('#sh-grid').addEventListener('dblclick',e=>{
      const td=e.target.closest('td');
      if(!td)return;
      select(+td.dataset.r,+td.dataset.c);
      startEdit(atl$(`#sh-grid td[data-r="${state.sel.r}"][data-c="${state.sel.c}"]`));
    });
    atl$('#sh-grid').addEventListener('contextmenu',e=>e.preventDefault());

    document.addEventListener('keydown',e=>{
      if(editing)return;
      const tag=(e.target.tagName||'').toLowerCase();
      if(tag==='input'||tag==='select'||tag==='textarea')return;
      const fx=atl$('#sh-fxinput');
      if(document.activeElement===fx)return;
      const k=e.key;
      if(k==='Enter'){e.preventDefault();select(Math.min(ROWS-1,state.sel.r+1),state.sel.c)}
      else if(k==='Tab'){e.preventDefault();select(state.sel.r,Math.min(COLS-1,state.sel.c+1))}
      else if(k==='Delete'||k==='Backspace'){e.preventDefault();clearCell()}
      else if(k==='F2'){e.preventDefault();const td=atl$(`#sh-grid td[data-r="${state.sel.r}"][data-c="${state.sel.c}"]`);if(td)startEdit(td)}
      else if(k==='ArrowUp'){e.preventDefault();select(state.sel.r-1,state.sel.c)}
      else if(k==='ArrowDown'){e.preventDefault();select(state.sel.r+1,state.sel.c)}
      else if(k==='ArrowLeft'){e.preventDefault();select(state.sel.r,state.sel.c-1)}
      else if(k==='ArrowRight'){e.preventDefault();select(state.sel.r,state.sel.c+1)}
      else if(k.length===1&&!e.ctrlKey&&!e.metaKey&&!e.altKey){const td=atl$(`#sh-grid td[data-r="${state.sel.r}"][data-c="${state.sel.c}"]`);if(td)startEdit(td,k)}
    });

    atl$('#sh-fxinput').addEventListener('keydown',e=>{
      if(e.key==='Enter'){e.preventDefault();const sheet=state.sheets[state.active];const v=e.target.value;const {r,c}=state.sel;if(v==='')setCell(sheet,r,c,null);else setCell(sheet,r,c,{v,b:0,i:0,color:'',align:'',_val:null});render();e.target.blur()}
      e.stopPropagation();
    });
    atl$('#sh-fxinput').addEventListener('input',ATL.debounce(()=>{
      const sheet=state.sheets[state.active];const {r,c}=state.sel;const v=atl$('#sh-fxinput').value;
      if(v==='')setCell(sheet,r,c,null);else setCell(sheet,r,c,{v,b:0,i:0,color:'',align:'',_val:null});
      render();
    },500));

    // Лента
    atl$$('#atl-ribbon [data-cmd]').forEach(b=>b.addEventListener('click',()=>{
      const cmd=b.getAttribute('data-cmd');
      if(cmd==='bold'||cmd==='italic'){
        const key=cmd==='bold'?'b':'i';
        const sheet=state.sheets[state.active];
        let cell=getCell(sheet,state.sel.r,state.sel.c);
        if(!cell){cell={v:'',b:0,i:0,color:'',align:'',_val:null};setCell(sheet,state.sel.r,state.sel.c,cell)}
        cell[key]=cell[key]?0:1;
        render();
      }
    }));
    atl$$('#atl-ribbon [data-align]').forEach(b=>b.addEventListener('click',()=>applyStyle({align:b.getAttribute('data-align')})));
    atl$$('#atl-ribbon [data-act]').forEach(b=>b.addEventListener('click',()=>{
      const act=b.getAttribute('data-act');
      if(act==='sum'){const inp=atl$('#sh-fxinput');inp.value='=SUM(';inp.focus();inp.setSelectionRange(5,5)}
      else if(act==='avg'){const inp=atl$('#sh-fxinput');inp.value='=AVERAGE(';inp.focus();inp.setSelectionRange(9,9)}
      else if(act==='add-sheet')addSheet();
      else if(act==='rename-sheet')renameSheet();
      else if(act==='del-sheet')deleteSheet();
    }));
    const fc=atl$('#sh-color');if(fc)fc.addEventListener('input',()=>applyStyle({color:fc.value}));

    // Листы
    atl$('#sh-tabs').addEventListener('click',e=>{
      const t=e.target.closest('.atl-tab');if(!t)return;
      state.active=+t.dataset.i;state.sel={r:0,c:0};render();
    });
    atl$('#btn-add-sheet').addEventListener('click',addSheet);

    // Клавиатура файла
    atlKeys({
      'Ctrl+S':()=>{fileExt?saveAs(fileExt):atl$('#save-menu').classList.toggle('show')},
      'Ctrl+O':()=>atlPickFile('.xlsx,.ods').then(openFile),
    });

    // Шапка
    atl$('#btn-new').addEventListener('click',newBook);
    atl$('#btn-open').addEventListener('click',()=>atlPickFile('.xlsx,.ods').then(openFile));
    atl$('#btn-save').addEventListener('click',()=>{if(fileExt)saveAs(fileExt);else atl$('#save-menu').classList.toggle('show')});
    atl$$('#save-menu [data-fmt]').forEach(b=>b.addEventListener('click',()=>{atl$('#save-menu').classList.remove('show');saveAs(b.getAttribute('data-fmt'))}));
    document.addEventListener('click',e=>{const m=atl$('#save-menu');if(m&&!e.target.closest('.atl-drop'))m.classList.remove('show')});
    atlDnD(openFile);

    atlToast('Atlantis Office — Таблицы: книга готова. Перетащите сюда .xlsx или .ods');
  }

  let fileName='Без имени',fileExt=null;

  return {init};
})();
if(typeof document!=='undefined'){
  if(document.readyState==='loading')document.addEventListener('DOMContentLoaded',S.init);
  else S.init();
}
if(typeof module!=='undefined'&&module.exports){module.exports={S,FX}}
})();
