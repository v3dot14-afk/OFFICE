/* Atlantis formula engine — Excel A1 subset; no external runtime dependencies. */
const FX=(()=>{
  function colToNum(l){let n=0;for(const ch of l.toUpperCase())n=n*26+(ch.charCodeAt(0)-64);return n-1}
  function numToCol(n){let s='';n=n+1;while(n>0){const m=(n-1)%26;s=String.fromCharCode(65+m)+s;n=Math.floor((n-1)/26)}return s}
  function parseRef(s){const m=String(s).replace(/\$/g,'').match(/^([A-Za-z]{1,3})([0-9]{1,7})$/);if(!m)return null;return {c:colToNum(m[1]),r:parseInt(m[2],10)-1}}
  function err(msg){const e=new Error(msg);e.fxErr=msg;return e}

  function tokenize(s){
    const t=[];let i=0;
    while(i<s.length){
      const ch=s[i];
      if(/\s/.test(ch)){i++;continue}
      if(ch==='"'){
        let v='',closed=false;i++;
        while(i<s.length){if(s[i]==='"'){i++;if(s[i]==='"'){v+='"';i++;continue}closed=true;break}v+=s[i++]}
        if(!closed)throw err('#NAME?');
        t.push({k:'str',v});continue;
      }
      if(ch==="'"){
        let v='';i++;
        while(i<s.length){if(s[i]==="'"){i++;if(s[i]==="'"){v+="'";i++;continue}break}v+=s[i++]}
        if(s[i]!=='!')throw err('#NAME?');i++;
        t.push({k:'sheet',v});continue;
      }
      const number=s.slice(i).match(/^(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?/);
      if(number){t.push({k:'num',v:Number(number[0])});i+=number[0].length;continue}
      const ref=s.slice(i).match(/^\$?[A-Za-z]{1,3}\$?[1-9][0-9]{0,6}(?![A-Za-z0-9_.])/);
      if(ref){t.push({k:'ref',v:ref[0].replace(/\$/g,'')});i+=ref[0].length;continue}
      const name=s.slice(i).match(/^[A-Za-z_А-Яа-я][A-Za-z0-9_А-Яа-я.]*/);
      if(name){t.push({k:'name',v:name[0]});i+=name[0].length;continue}
      if('():!,;'.includes(ch)){t.push({k:({':':'colon','!':'bang','(':'lp',')':'rp',',':'comma',';':'comma'})[ch]});i++;continue}
      if('+-*/%^&<>='.includes(ch)){
        const two=s.slice(i,i+2);
        if(['<=','>=','<>'].includes(two)){t.push({k:'op',v:two});i+=2;continue}
        t.push({k:'op',v:ch});i++;continue
      }
      throw err('#NAME?');
    }
    return t;
  }

  /* Парсер: рекурсивный спуск */
  function parse(tokens){
    let pos=0;
    const peek=()=>tokens[pos];
    const next=()=>tokens[pos++];
    function parseExpr(){ // сравнение
      let left=parseConcat();
      while(peek()&&peek().k==='op'&&['=','<>','<','>','<=','>='].includes(peek().v)){
        const op=next().v;const right=parseConcat();
        left={t:'cmp',op,l:left,r:right};
      }
      return left;
    }
    function parseConcat(){
      let left=parseAdd();
      while(peek()?.v==='&'){next();left={t:'bin',op:'&',l:left,r:parseAdd()}}
      return left;
    }
    function parseAdd(){
      let left=parseMul();
      while(peek()?.k==='op'&&['+','-'].includes(peek().v)){
        const op=next().v;left={t:'bin',op,l:left,r:parseMul()};
      }
      return left;
    }
    function parseMul(){
      let left=parseUnary();
      while(peek()&&peek().k==='op'&&['*','/'].includes(peek().v)){
        const op=next().v;const right=parseUnary();
        left={t:'bin',op,l:left,r:right};
      }
      return left;
    }
    function parsePow(){
      let left=parsePostfix();
      if(peek()?.v==='^'){next();left={t:'bin',op:'^',l:left,r:parseUnary()}}
      return left;
    }
    function parseUnary(){
      if(peek()?.k==='op'&&['-','+'].includes(peek().v)){const op=next().v;return {t:'un',op,e:parseUnary()}}
      return parsePow();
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
        if(peek()&&peek().k==='bang'){next();return parseRefMaybe(tk.v)}
        if(peek()&&peek().k==='lp'){
          next();const args=[];
          if(peek()&&peek().k==='rp'){next();return {t:'call',name:up,args}}
          while(true){args.push(parseExpr());if(peek()&&peek().k==='comma'){next();continue}break}
          if(!peek()||peek().k!=='rp')throw err('#ИМЯ?');
          next();return {t:'call',name:up,args};
        }
        if(up==='TRUE'||up==='FALSE')return {t:'bool',v:up==='TRUE'};
        return {t:'name',v:up};
      }
      throw err('#NAME?');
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

  /* Evaluator: errors are exceptions, never numeric values. Ranges remain rectangular. */
  function flat(xs){return xs.flatMap(x=>Array.isArray(x)?flat(x):[x])}
  function num(x){if(x==null||x==='')return null;if(typeof x==='number')return x;if(typeof x==='boolean')return x?1:0;if(typeof x==='string'&&/^\s*[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?\s*$/i.test(x))return Number(x);return null}
  function number(x){const n=num(x);if(n!==null)return n;if(x==null||x==='')return 0;throw err('#VALUE!')}
  function str(x){return x==null?'':typeof x==='boolean'?(x?'TRUE':'FALSE'):String(x)}
  function truth(x){if(typeof x==='boolean')return x;if(x==null||x==='')return false;if(typeof x==='string'&&!/^\s*[+-]?(?:\d+\.?\d*|\.\d+)\s*$/.test(x))throw err('#VALUE!');return number(x)!==0}
  function scalar(x){return Array.isArray(x)?scalar(x[0]):x}
  function compare(a,b){a=scalar(a);b=scalar(b);const an=num(a),bn=num(b);if(an!==null&&bn!==null)return Math.sign(an-bn);return String(a??'').toLowerCase().localeCompare(String(b??'').toLowerCase())}
  function criteria(value,criterion){
    const match=String(criterion??'').match(/^(<=|>=|<>|=|<|>)(.*)$/);
    const op=match?match[1]:'=',target=match?match[2]:criterion;
    if(typeof target==='string'&&/[?*]/.test(target)&&['=','<>'].includes(op)){
      const pat='^'+target.split(/(~[?*]|[?*])/).map(x=>x==='*'?'.*':x==='?'?'.':x.startsWith('~')?x.slice(1).replace(/[.*+?^${}()|[\]\\]/g,'\\$&'):x.replace(/[.*+?^${}()|[\]\\]/g,'\\$&')).join('')+'$';
      const ok=new RegExp(pat,'i').test(str(value));return op==='='?ok:!ok;
    }
    const c=compare(value,target);return ({'=':c===0,'<>':c!==0,'<':c<0,'>':c>0,'<=':c<=0,'>=':c>=0})[op]
  }
  function need(args,n){if(args.length<n)throw err('#VALUE!')}
  function lookup(v,arr,exact=true,reverse=false){
    const xs=flat([arr]);const positions=[...xs.keys()];if(reverse)positions.reverse();
    let candidate=-1;
    for(const i of positions){if(compare(xs[i],v)===0)return i;if(!exact&&compare(xs[i],v)<0)candidate=i}
    return candidate;
  }
  const F={
    SUM:a=>flat(a).reduce((s,v)=>s+(typeof v==='number'?v:0),0),
    AVERAGE:a=>{const ns=flat(a).filter(v=>typeof v==='number');if(!ns.length)throw err('#DIV/0!');return ns.reduce((s,n)=>s+n,0)/ns.length},
    MIN:a=>{const v=flat(a).filter(x=>typeof x==='number');return v.length?Math.min(...v):0},
    MAX:a=>{const v=flat(a).filter(x=>typeof x==='number');return v.length?Math.max(...v):0},
    COUNT:a=>flat(a).filter(x=>typeof x==='number').length,
    COUNTA:a=>flat(a).filter(x=>x!==null&&x!=='').length,
    PRODUCT:a=>flat(a).filter(x=>typeof x==='number').reduce((s,n)=>s*n,1),
    ROUND:a=>{need(a,2);const p=10**number(a[1]),v=number(a[0])*p;return (v<0?-Math.round(-v):Math.round(v))/p},
    ROUNDUP:a=>{need(a,2);const p=10**number(a[1]),v=number(a[0])*p;return Math.sign(v)*Math.ceil(Math.abs(v))/p},
    ROUNDDOWN:a=>{need(a,2);const p=10**number(a[1]),v=number(a[0])*p;return Math.trunc(v)/p},
    INT:a=>Math.floor(number(a[0])),ABS:a=>Math.abs(number(a[0])),
    SQRT:a=>{const n=number(a[0]);if(n<0)throw err('#NUM!');return Math.sqrt(n)},
    POWER:a=>number(a[0])**number(a[1]),
    MOD:a=>{const d=number(a[1]);if(!d)throw err('#DIV/0!');return number(a[0])-d*Math.floor(number(a[0])/d)},
    LEN:a=>str(a[0]).length,UPPER:a=>str(a[0]).toUpperCase(),LOWER:a=>str(a[0]).toLowerCase(),
    TRIM:a=>str(a[0]).trim().replace(/ +/g,' '),
    LEFT:a=>{const n=a.length>1?number(a[1]):1;if(n<0)throw err('#VALUE!');return str(a[0]).slice(0,n)},
    RIGHT:a=>{const n=a.length>1?number(a[1]):1;if(n<0)throw err('#VALUE!');return n?str(a[0]).slice(-n):''},
    MID:a=>{need(a,3);const st=number(a[1]),n=number(a[2]);if(st<1||n<0)throw err('#VALUE!');return str(a[0]).slice(st-1,st-1+n)},
    SUBSTITUTE:a=>{need(a,3);return str(a[0]).split(str(a[1])).join(str(a[2]))},
    CONCAT:a=>flat(a).map(str).join(''),CONCATENATE:a=>flat(a).map(str).join(''),
    TEXTJOIN:a=>{need(a,3);const vals=flat(a.slice(2)).map(str);return (truth(a[1])?vals.filter(Boolean):vals).join(str(a[0]))},
    AND:a=>flat(a).every(truth),OR:a=>flat(a).some(truth),NOT:a=>!truth(a[0]),
    COUNTIF:a=>{need(a,2);return flat([a[0]]).filter(x=>criteria(x,scalar(a[1]))).length},
    SUMIF:a=>{need(a,2);const test=flat([a[0]]),values=flat([a[2]??a[0]]);return test.reduce((sum,v,i)=>sum+(criteria(v,scalar(a[1]))?(num(values[i])??0):0),0)},
    AVERAGEIF:a=>{need(a,2);const test=flat([a[0]]),values=flat([a[2]??a[0]]);const nums=test.flatMap((v,i)=>criteria(v,scalar(a[1]))&&typeof values[i]==='number'?[values[i]]:[]);if(!nums.length)throw err('#DIV/0!');return nums.reduce((x,y)=>x+y,0)/nums.length},
    COUNTIFS:a=>{if(a.length<2||a.length%2)throw err('#VALUE!');const ranges=a.filter((_,i)=>i%2===0).map(v=>flat([v]));if(ranges.some(r=>r.length!==ranges[0].length))throw err('#VALUE!');return ranges[0].filter((_,i)=>ranges.every((range,j)=>criteria(range[i],scalar(a[j*2+1])))).length},
    SUMIFS:a=>{if(a.length<3||a.length%2!==1)throw err('#VALUE!');const values=flat([a[0]]);const ranges=a.slice(1).filter((_,i)=>i%2===0).map(v=>flat([v]));if(ranges.some(r=>r.length!==values.length))throw err('#VALUE!');return values.reduce((sum,v,i)=>sum+(ranges.every((range,j)=>criteria(range[i],scalar(a[j*2+2])))?(num(v)??0):0),0)},
    MATCH:a=>{need(a,2);const mode=a.length>2?number(a[2]):1;const ix=lookup(scalar(a[0]),a[1],mode===0);if(ix<0)throw err('#N/A');return ix+1},
    XMATCH:a=>{need(a,2);const ix=lookup(scalar(a[0]),a[1],a.length<3||number(a[2])===0,a.length>3&&number(a[3])===-1);if(ix<0)throw err('#N/A');return ix+1},
    INDEX:a=>{need(a,2);const rows=Array.isArray(a[0])?a[0]:[a[0]],r=number(a[1]),c=a.length>2?number(a[2]):1;const row=rows[r-1];const result=Array.isArray(row)?row[c-1]:c===1?row:null;if(result===undefined||result===null)throw err('#REF!');return result},
    VLOOKUP:a=>{need(a,3);const rows=a[1];if(!Array.isArray(rows))throw err('#VALUE!');const c=number(a[2])-1;if(c<0||!Number.isInteger(c))throw err('#VALUE!');const ix=lookup(scalar(a[0]),rows.map(r=>Array.isArray(r)?r[0]:r),a.length>3&&!truth(a[3]));if(ix<0)throw err('#N/A');if(c>= (Array.isArray(rows[ix])?rows[ix].length:1))throw err('#REF!');return Array.isArray(rows[ix])?rows[ix][c]:rows[ix]},
    XLOOKUP:a=>{need(a,3);const mode=a.length<5?0:number(a[4]);if(![0,-1].includes(mode))throw err('#VALUE!');const ix=lookup(scalar(a[0]),a[1],mode===0,a.length>5&&number(a[5])===-1);if(ix<0){if(a.length>3)return a[3];throw err('#N/A')}const ret=flat([a[2]]);if(ix>=ret.length)throw err('#VALUE!');return ret[ix]},
  };
  function evalNode(node,ctx){
    switch(node.t){
      case 'num':case 'str':case 'bool':return node.v;
      case 'name':{const v=ctx.names?.[node.v];if(v===undefined)throw err('#NAME?');return v}
      case 'un':{const v=number(scalar(evalNode(node.e,ctx)));return node.op==='-'?-v:node.op==='%'?v/100:v}
      case 'bin':{
        const l=scalar(evalNode(node.l,ctx)),r=scalar(evalNode(node.r,ctx));
        if(node.op==='&')return str(l)+str(r);
        const x=number(l),y=number(r);
        switch(node.op){case '+':return x+y;case '-':return x-y;case '*':return x*y;
          case '/':if(y===0)throw err('#DIV/0!');return x/y;
          case '^':return x**y}
        throw err('#VALUE!');
      }
      case 'cmp':{const c=compare(evalNode(node.l,ctx),evalNode(node.r,ctx));return ({'=':c===0,'<>':c!==0,'<':c<0,'>':c>0,'<=':c<=0,'>=':c>=0})[node.op]}
      case 'ref':return ctx.getVal(node.sheet,node.ref.c,node.ref.r);
      case 'range':{
        const a=node.a,b=node.b,out=[];
        const r1=Math.min(a.r,b.r),r2=Math.max(a.r,b.r),c1=Math.min(a.c,b.c),c2=Math.max(a.c,b.c);
        if((r2-r1+1)*(c2-c1+1)>100000)throw err('#NUM!');
        for(let r=r1;r<=r2;r++){const row=[];for(let c=c1;c<=c2;c++)row.push(ctx.getVal(node.sheet,c,r));out.push(row)}return out;
      }
      case 'call':{
        const n=node.name.replace(/^_XLFN\.(?:_XLWS\.)?/,'');
        const args=node.args;
        if(n==='IF'){need(args,2);return truth(evalNode(args[0],ctx))?evalNode(args[1],ctx):args[2]?evalNode(args[2],ctx):false}
        if(n==='IFERROR'||n==='IFNA'){need(args,2);try{return evalNode(args[0],ctx)}catch(e){if(e.fxErr&&(n==='IFERROR'||e.fxErr==='#N/A'))return evalNode(args[1],ctx);throw e}}
        if(n==='IFS'){for(let i=0;i<args.length;i+=2){if(i+1>=args.length)throw err('#VALUE!');if(truth(evalNode(args[i],ctx)))return evalNode(args[i+1],ctx)}throw err('#N/A')}
        if(n==='LET'){
          if(args.length<3||args.length%2!==1)throw err('#VALUE!');const names=Object.create(ctx.names||null);
          for(let i=0;i<args.length-1;i+=2){if(args[i].t!=='name')throw err('#NAME?');names[args[i].v]=evalNode(args[i+1],{...ctx,names})}
          return evalNode(args.at(-1),{...ctx,names});
        }
        const fn=Object.hasOwn(F,n)?F[n]:null;if(!fn)throw err('#NAME?');
        return fn(args.map(a=>evalNode(a,ctx)));
      }
    }
    throw err('#NAME?');
  }
  function evaluate(formula,ctx){return evalNode(parse(tokenize(formula)),ctx)}
  return {evaluate,tokenize,parse,parseRef,numToCol,colToNum,err,str,num,truth};
})();
