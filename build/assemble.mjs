import {readFile,writeFile} from 'node:fs/promises';
const root=new URL('../',import.meta.url),parts=new URL('./parts/',import.meta.url);
const read=n=>readFile(new URL(n,parts),'utf8');
const btn=(label,attrs='',cls='atl-btn sm')=>`<button class="${cls}" ${attrs}>${label}</button>`;
const group=(name,body)=>`<div class="atl-group"><div class="g-btns">${body}</div><div class="g-lbl">${name}</div></div>`;
const color=(id,val,title)=>`<input class="atl-color" id="${id}" type="color" value="${val}" title="${title}">`;
const writer={title:'Текст',formats:['docx','odt'],ribbon:
 group('Буфер',btn('↶','data-act="undo" title="Отменить"')+btn('↷','data-act="redo" title="Повторить"')+btn('🖨','data-act="print" title="Печать"'))+
 group('Шрифт',`<select class="atl-select" id="w-font"></select><select class="atl-select" id="w-size"></select>`+btn('<b>B</b>','data-cmd="bold" title="Полужирный"')+btn('<i>I</i>','data-cmd="italic" title="Курсив"')+btn('<u>U</u>','data-cmd="underline" title="Подчёркнутый"')+color('w-color','#1b2a35','Цвет текста')+color('w-hi','#ffff00','Выделение'))+
 group('Абзац',`<select class="atl-select" id="w-block"><option value="p">Обычный</option><option value="h1">Заголовок 1</option><option value="h2">Заголовок 2</option><option value="li">Список</option></select>`+btn('• Список','data-act="bullet"')+btn('Очистить','data-act="clear"'))+
 group('Выравнивание',btn('☰','data-cmd="justifyLeft" title="Слева"')+btn('≡','data-cmd="justifyCenter" title="По центру"')+btn('☷','data-cmd="justifyRight" title="Справа"')+btn('▤','data-cmd="justifyFull" title="По ширине"'))+
 group('Вид',`<select id="w-zoom" class="atl-select"><option value="75">75%</option><option value="100" selected>100%</option><option value="125">125%</option><option value="150">150%</option></select>`),
 work:`<main class="atl-work atl-work-word"><div class="atl-page-outer"><div class="atl-page-scale"><article id="atl-page" class="atl-page" contenteditable="true" spellcheck="true" aria-label="Текст документа"></article></div></div></main>`,
 status:'<span class="st-item" id="st-words">Слов: 0</span><span class="st-item" id="st-chars">Знаков: 0</span><span class="st-item" id="st-pages">Стр.: 1</span>',file:'atlantis-writer.html',css:'word.css',js:'word.js'};
const sheets={title:'Таблицы',formats:['xlsx','ods'],ribbon:
 group('Шрифт',btn('<b>B</b>','data-cmd="bold"')+btn('<i>I</i>','data-cmd="italic"')+color('sh-color','#1b2a35','Цвет текста'))+
 group('Выравнивание',btn('☰','data-align="left" title="Слева"')+btn('≡','data-align="center" title="По центру"')+btn('☷','data-align="right" title="Справа"'))+
 group('Функции',btn('∑ Сумма','data-act="sum"')+btn('x̄ Среднее','data-act="avg"'))+
 group('Листы',btn('＋ Лист','data-act="add-sheet"')+btn('✎ Имя','data-act="rename-sheet"')+btn('✕ Удалить','data-act="del-sheet"')),
 work:`<main class="atl-work atl-work-sheets"><div class="atl-sb-wrap"><div class="atl-fxbar"><span id="sh-namebox" class="atl-namebox">A1</span><span class="atl-fx">fx</span><input id="sh-fxinput" class="atl-input atl-fxinput" aria-label="Строка формул" placeholder="Значение или формула, например =SUM(B2:B6)"></div><div class="atl-grid-scroll"><table class="atl-grid" id="sh-grid" aria-label="Таблица"></table></div><div class="atl-sheets-bar"><div id="sh-tabs" style="display:flex;gap:6px"></div><button id="btn-add-sheet" class="atl-btn sm" title="Добавить лист">＋</button></div></div></main>`,
 status:'<span class="st-item" id="st-cells">Листов: 1</span><span class="st-item" id="st-val">Значение: —</span>',file:'atlantis-sheets.html',css:'sheets.css',js:'sheets.js'};
const slides={title:'Слайды',formats:['pptx'],ribbon:
 group('Слайды',btn('＋ Новый','data-slide="add"')+btn('⧉ Копия','data-slide="dup"')+btn('✕','data-slide="del" title="Удалить"')+btn('↑','data-slide="up" title="Выше"')+btn('↓','data-slide="down" title="Ниже"'))+
 group('Вставка',btn('Текст','data-add="text"')+btn('▭','data-add="rect" title="Прямоугольник"')+btn('◯','data-add="ellipse" title="Эллипс"')+btn('▧ Фото','data-add="image"'))+
 group('Формат',`<span id="sl-format" style="display:flex;align-items:center;gap:4px">`+btn('<b>B</b>','data-fmt="bold"')+btn('<i>I</i>','data-fmt="italic"')+btn('<u>U</u>','data-fmt="underline"')+`<input id="sl-size" class="atl-input atl-num" type="number" min="6" max="96" value="18" title="Кегль">`+color('sl-color','#1b2a35','Цвет текста')+`</span>`)+
 group('Фигура',`<span id="pos-group" class="atl-pos-grid">`+['x','y','w','h'].map(k=>`<label>${k.toUpperCase()} <input class="atl-input" id="sl-${k}" type="number" value="0"></label>`).join('')+`</span>`+color('sl-fill','#0e7490','Заливка')+btn('⧉','id="sl-dup" title="Дублировать фигуру"')+btn('✕','id="sl-del" title="Удалить фигуру"'))+
 group('Слайд',color('sl-bg','#ffffff','Цвет фона')+btn('▶ Показ','id="sl-present" title="Начать показ (F5)"')),
 work:`<main class="atl-work atl-work-slides"><aside class="atl-slides-side"><div class="atl-side-head">Слайды</div><div id="sl-thumbs"></div></aside><div id="sl-stage" class="atl-stage"><div id="sl-canvas" class="atl-slide-canvas" aria-label="Слайд"></div></div></main>`,
 status:'<span class="st-item" id="st-slides">Слайдов: 0</span><span class="st-item" id="st-shapes">Фигур: 0</span>',file:'atlantis-slides.html',css:'slides.css',js:'slides.js'};
for(const app of [writer,sheets,slides]){
 const css=(await read('base.css'))+'\n'+(await read(app.css));
 const js=(await read('base.js'))+'\n'+(app.js==='sheets.js'?(await read('formula.js'))+'\n':'')+(await read(app.js));
 const menu=app.formats.map(f=>`<button data-fmt="${f}"><span class="fmt">${f.toUpperCase()}</span> Сохранить как .${f}</button>`).join('');
 const html=`<!doctype html><html lang="ru"><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Atlantis Office — ${app.title}</title><style>${css}</style></head><body><header class="atl-header"><div class="atl-logo" aria-label="Логотип Atlantis">✦</div><div class="atl-brand">Atlantis<small>Office</small></div><span class="atl-module-chip">${app.title}</span><span class="atl-filename" id="atl-filename">Без имени</span><div class="spacer"></div>${btn('＋ Новый','id="btn-new"','atl-btn hdr')}${btn('↥ Открыть','id="btn-open"','atl-btn hdr')}<div class="atl-drop">${btn('↧ Сохранить','id="btn-save"','atl-btn hdr primary')}<div class="atl-drop-menu" id="save-menu"><div class="dd-title">Формат файла</div>${menu}</div></div></header><nav class="atl-ribbon" id="atl-ribbon" aria-label="Панель инструментов">${app.ribbon}</nav>${app.work}<footer class="atl-status">${app.status}<div class="spacer"></div><span class="brand-mark">Atlantis Office · ${app.title}</span></footer><script>${js.replace(/<\/script/gi,'<\\/script')}</script></body></html>`;
 await writeFile(new URL(app.file,root),html);
 console.log(app.file,Buffer.byteLength(html),'bytes');
}
