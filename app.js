const CDN='https://cdn.jsdelivr.net/npm/';
const SUP={'Taylor Winch':['KE','Kenya','Washed'],'Dormans':['KE','Kenya','Washed'],'Tracon':['ET','Ethiopia','Natural']};
const PASS=['Сухой','8 мин','12+ мин'],ST=['В финал','Повторить','Резерв','Отклонить'],RU={Kenya:'Кения',Ethiopia:'Эфиопия',Washed:'Мытая',Natural:'Натуральная'};
const GROUPS=[['Фрукты и ягоды','','ягоды,смородина,клубника,малина,черника,вишня,цитрус,лимон,апельсин,грейпфрут,персик,абрикос,яблоко,тропические,сухофрукты,изюм'],
['Цветы и чай','','цветы,жасмин,роза,бергамот,чёрный чай'],['Сладость, шоколад, орехи','','мёд,карамель,тростниковый сахар,ваниль,молочный шоколад,тёмный шоколад,какао,орехи,миндаль,фундук'],
['Специи, травы, фермент','','корица,гвоздика,перец,травяной,томат,винный,ферментированный'],['Дефекты и чистота','','чистый,дефект,землистый,плесень,фенол,бумажный,затхлый,дымный,незрелый'],
['Кислотность','кислотность','яркая,сочная,винная,мягкая,низкая,резкая'],['Тело','тело','лёгкое,среднее,плотное,сливочное,маслянистое,водянистое'],
['Баланс','баланс','отличный,хороший,доминирует кислотность,доминирует горечь,плоский'],['Послевкусие','послевкусие','долгое,среднее,короткое,чистое,сладкое,сухое,горькое']];
const opened=new Set();
let db,lots=[],view='list',cur,draft,ocr='',F={g:'',q:'',s:'',sort:'score'},pass=+localStorage.pass||0,auto=localStorage.auto!=='0';
let W=JSON.parse(localStorage.w||'[20,40,40]');
const $=s=>document.querySelector(s),esc=s=>String(s??'').replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const req=r=>new Promise((ok,no)=>{r.onsuccess=()=>ok(r.result);r.onerror=()=>no(r.error)});
const store=m=>db.transaction('lots',m).objectStore('lots');
function save(l){l.updated=Date.now();const t=db.transaction('lots','readwrite');t.objectStore('lots').put(l);t.onerror=t.onabort=()=>alert('НЕ СОХРАНЕНО: проверьте свободное место')}
const score=l=>{let s=0,w=0;l.p.forEach((p,i)=>{if(p.s){s+=p.s*W[i];w+=W[i]}});return w?s/w:null};
const fmt=l=>score(l)?.toFixed(2)??'—';
const lib=(url,name)=>window[name]?Promise.resolve():new Promise((ok,no)=>{const s=document.createElement('script');s.src=url;s.onload=ok;s.onerror=()=>{s.remove();no(Error('нет сети и библиотека не сохранена'))};document.head.append(s)});
const XL=()=>lib(CDN+'exceljs@4.4.0/dist/exceljs.min.js','ExcelJS');
let worker;
function getOCR(){return worker||=lib(CDN+'tesseract.js@5.1.1/dist/tesseract.min.js','Tesseract').then(()=>Tesseract.createWorker('eng',1,{workerPath:'ocr-worker.js',workerBlobURL:false,corePath:CDN+'tesseract.js-core@5.1.1',langPath:CDN+'@tesseract.js-data/eng@1.0.0/4.0.0_best_int'})).catch(e=>{worker=null;throw e})}
async function shrink(file){const u=URL.createObjectURL(file),i=new Image();i.src=u;await i.decode();const k=Math.min(1,1600/Math.max(i.width,i.height)),c=document.createElement('canvas');c.width=i.width*k;c.height=i.height*k;c.getContext('2d').drawImage(i,0,0,c.width,c.height);URL.revokeObjectURL(u);return c.toDataURL('image/jpeg',.82)}
async function prep(src){const i=new Image();i.src=src;await i.decode();
 const k=Math.min(1,1000/Math.max(i.width,i.height)),W2=Math.round(i.width*k),H=Math.round(i.height*k),c=document.createElement('canvas');c.width=W2;c.height=H;
 const x=c.getContext('2d');x.drawImage(i,0,0,W2,H);const img=x.getImageData(0,0,W2,H),d=img.data,S=new Float64Array((W2+1)*(H+1));
 for(let y=0;y<H;y++){let row=0;for(let u=0;u<W2;u++){const j=(y*W2+u)*4;row+=.3*d[j]+.59*d[j+1]+.11*d[j+2];S[(y+1)*(W2+1)+u+1]=S[y*(W2+1)+u+1]+row}}
 const mean=(u,y,r)=>{const a=Math.max(0,u-r),b=Math.min(W2,u+r+1),t=Math.max(0,y-r),e=Math.min(H,y+r+1);return(S[e*(W2+1)+b]-S[t*(W2+1)+b]-S[e*(W2+1)+a]+S[t*(W2+1)+a])/((b-a)*(e-t))};
 const R=Math.max(8,Math.round(W2/30));
 for(let y=0;y<H;y++)for(let u=0;u<W2;u++){const j=(y*W2+u)*4;d[j]=d[j+1]=d[j+2]=mean(u,y,1)<mean(u,y,R)*.82?0:255}
 x.putImageData(img,0,0);return c}
const proc=d=>d.process||(d.country==='Ethiopia'?'Natural':'Washed');
function parse(t,d){const was=d.country;
 if(/ethiopia/i.test(t))d.country='Ethiopia';else if(/kenya/i.test(t))d.country='Kenya';
 const sup=Object.keys(SUP).find(s=>t.toLowerCase().includes(s.split(' ')[0].toLowerCase()));if(sup){d.supplier=sup;d.country=SUP[sup][1]}
 const g=t.match(/\bAB\s?\+|\bAB\s?TOP\b|\bAB\b|\bAA\b|\bPB\b|\b(?:GRADE|G)\s?-?1\b/i);if(g)d.grade=/1$/.test(g[0])?'G1':g[0].toUpperCase();
 const r=t.match(/Nyeri|Kirinyaga|Kiambu|Murang.?a|Embu|Meru|Yirgacheffe|Sidam[ao]|Guji|Limm?u|Jimm?ah?|Gedeo|Bensa|Uraga/i),st=t.split('\n').find(x=>/station|factory|washing|FCS/i.test(x));
 d.region=d.region||[r?.[0],st?.trim()].filter(Boolean).join(' / ');if(d.picked)d.country=was}
async function photo(file){if(!file)return;
 const d=draft={supplier:'',country:localStorage.country||'Kenya',grade:'',region:'',name:'',raw:'',photo:''};
 try{d.photo=await shrink(file)}catch{alert('Не удалось открыть фото')}
 view='new';ocr='Распознаю…';render();
 if(!d.photo)return;
 try{const w=await getOCR();await w.setParameters({tessedit_pageseg_mode:'3'});const {data}=await w.recognize(await prep(d.photo));if(draft!==d)return;d.raw=data.text.trim();const good=data.lines.map(l=>l.words.filter(q=>q.confidence>=55&&/[A-Za-z0-9]/.test(q.text)).map(q=>q.text).join(' ')).filter(Boolean).join('\n');if(!d.name)d.name=good.replace(/\n/g,' ');parse(good,d);ocr='Проверьте название ('+Math.round(data.confidence)+'% уверенности)'}
 catch(e){ocr='OCR недоступен: '+e.message+'. Введите или надиктуйте название.'}
 if(draft===d&&view==='new')render()}
function create(ok){const d=draft,country=d.country==='other'?(d.countryOther||'').trim()||'Другая':d.country,process=proc(d)==='other'?(d.processOther||'').trim()||'Другая':proc(d),cc={Kenya:'KE',Ethiopia:'ET'}[country]||'OT',n=Math.max(0,...lots.filter(l=>l.code.startsWith(cc)).map(l=>+l.code.slice(3)))+1;
 const l={...d,id:crypto.randomUUID(),code:cc+'-'+String(n).padStart(3,'0'),process,supplier:country==='Ethiopia'?'Tracon':SUP[d.supplier]?.[1]===country?d.supplier:'',confirmed:ok,status:'',blend:'',created:Date.now(),p:[0,1,2].map(()=>({s:0,n:''}))};
 lots.push(l);save(l);localStorage.country=d.country==='other'?'Kenya':d.country;draft=null;cur=l.id;view='lot';render()}
const group=(l,g)=>!g||l.country===g;
function shown(){const q=F.q.toLowerCase();return lots.filter(l=>group(l,F.g)&&(!F.s||l.status===F.s)&&[l.code,l.name,l.country,l.supplier,l.region].join(' ').toLowerCase().includes(q)).sort((a,b)=>F.sort==='score'?(score(b)??0)-(score(a)??0):a.created-b.created)}
function rows(){return shown().map(l=>`<div class="card" data-a="open" data-v="${l.id}">${l.photo?`<img src="${esc(l.photo)}">`:''}<div style="flex:1;min-width:0"><b>${l.code}</b> ${l.confirmed?'':'⚠️'} <small>${esc(RU[l.country]||l.country)} ${esc(l.grade)} · ${l.p.map(p=>p.s||'·').join(' ')}<br>${esc(l.status)}</small><div>${esc(l.name)}</div></div><b>${fmt(l)}</b><button data-a="del" data-v="${l.id}" style="align-self:center">🗑</button></div>`).join('')||'<p>Нет лотов</p>'}
const opt=(a,v,first)=>(first?`<option value="">${first}</option>`:'')+a.map(x=>`<option ${x===v?'selected':''}>${x}</option>`).join('');
const btns=(a,sel,act)=>a.map(([v,t])=>`<button data-a="${act}" data-v="${v}" class="${v===sel?'on':''}">${t}</button>`).join('');
const cam=t=>`<label class="btn on" style="display:block;text-align:center">${t}<input type="file" accept="image/*" capture="environment" hidden id="cam"></label>`;
function render(){let h='';
 if(view==='list')h=`<div class="row">${btns([['','Все'],['Kenya','Кения'],['Ethiopia','Эфиопия']],F.g,'group')}</div>
 <input id="q" placeholder="Поиск: код, название…" value="${esc(F.q)}"><div class="row"><select id="fs">${opt(ST,F.s,'Все статусы')}</select><button data-a="sort">${F.sort==='score'?'По баллу':'По порядку'}</button><button data-a="go" data-v="set">⚙️</button></div>
 <div id="rows">${rows()}</div><div class="bar">${cam('📷 Новый лот')}<div class="row"><button data-a="manual">Без фото</button></div></div>`;
 if(view==='new')h=`<button data-a="go" data-v="list">✕ Отмена</button>${draft.photo?`<img class="photo" src="${draft.photo}">`:''}<p>${esc(ocr)}</p><div>Страна</div><div class="row">${btns([['Kenya','Кения'],['Ethiopia','Эфиопия'],['other','Другая']],draft.country,'country')}</div>${draft.country==='other'?`<input data-d="countryOther" placeholder="Введите страну" value="${esc(draft.countryOther)}">`:''}
 <div>Обработка</div><div class="row">${btns([['Washed','Мытая'],['Natural','Натуральная'],['other','Другая']],proc(draft),'process')}</div>${proc(draft)==='other'?`<input data-d="processOther" placeholder="Введите обработку" value="${esc(draft.processOther)}">`:''}
 <textarea rows="4" data-d="name" placeholder="Название лота">${esc(draft.name)}</textarea><div class="row"><input data-d="grade" placeholder="Грейд" value="${esc(draft.grade)}"><input data-d="region" placeholder="Регион / станция" value="${esc(draft.region)}"></div>
 <div class="bar"><div class="row"><button data-a="create" data-v="0">Проверить позже</button><button class="on" data-a="create" data-v="1">✓ Название верно</button></div></div>`;
 if(view==='lot'){const l=lots.find(x=>x.id===cur),p=l.p[pass];h=`<div class="row"><button data-a="go" data-v="list">← Список</button><button data-a="auto" class="${auto?'on':''}">Автопереход</button><button data-a="del">🗑 Удалить</button></div>
 <h2>${l.code} · ${fmt(l)}</h2><div>${esc(l.name)}</div><small>${esc(l.supplier)} · ${esc(l.grade)} · ${esc(RU[l.process]||l.process)} ${esc(l.region)}</small><div class="row">${btns(PASS.map((t,i)=>[i,t+' '+(l.p[i].s||'')]),pass,'pass')}</div>
 <textarea id="note" rows="3" placeholder="Заметка (можно диктовать с клавиатуры)">${esc(p.n)}</textarea>${GROUPS.map(([t,pre,w])=>`<details data-g="${t}" ${opened.has(t)?'open':''}><summary style="padding:8px 0">${t}</summary><div class="row">${w.split(',').map(c=>`<button data-a="chip" data-v="${pre?pre+': ':''}${c}" style="flex:0 0 auto">${c}</button>`).join('')}</div></details>`).join('')}
 <div class="row">${btns(ST.map(s=>[s,s]),l.status,'status')}</div>
 <details ${l.confirmed?'':'open'}><summary>${l.confirmed?'':'⚠️ '}Данные, фото, бленд</summary>${l.photo?`<img class="photo" src="${esc(l.photo)}">`:''}<textarea data-l="name" rows="3">${esc(l.name)}</textarea><input data-l="grade" placeholder="Грейд" value="${esc(l.grade)}"><input data-l="region" placeholder="Регион / станция" value="${esc(l.region)}"><textarea data-l="blend" placeholder="Проба бленда 50/50: с каким лотом, результат">${esc(l.blend)}</textarea><div class="row"><button data-a="confirm">✓ Название верно</button><button data-a="del">Удалить лот</button></div>${l.raw?`<small>OCR: ${esc(l.raw)}</small>`:''}</details>
 <div class="bar"><div class="row">${[1,2,3,4,5].map(n=>`<button class="big ${p.s===n?'on':''}" data-a="score" data-v="${n}">${n}</button>`).join('')}</div><div class="row"><button data-a="step" data-v="-1">‹ Пред.</button><button data-a="step" data-v="1">След. ›</button></div></div>`}
 if(view==='set')h=`<button data-a="go" data-v="list">← Список</button><h3>Веса проходов</h3><div class="row">${W.map((w,i)=>`<label>${PASS[i]}<input type="number" min="0" data-w="${i}" value="${w}"></label>`).join('')}</div>
 <div class="row"><button data-a="offline">Подготовить офлайн</button></div><p id="msg"></p><div class="row"><button data-a="xlsx">Excel с фото</button><button data-a="csv">CSV</button></div><div class="row"><button data-a="backup">Резервная копия</button><label class="btn">Восстановить<input type="file" id="imp" accept=".json" hidden></label></div>`;
 $('#app').innerHTML=h}
function step(d){const a=lots.filter(l=>group(l,F.g)).sort((a,b)=>a.created-b.created),i=a.findIndex(l=>l.id===cur),n=a[i+d];if(n){cur=n.id;render();scrollTo(0,0)}else alert(d>0?'Это последний лот':'Это первый лот')}
function dl(data,name){const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([data]));a.download=name;a.click()}
const day=()=>new Date().toISOString().slice(0,10);
const HEAD=['Код','Страна','Поставщик','Название','Грейд','Обработка','Регион/станция','Оценка сух.','Заметка сух.','Оценка 8 мин','Заметка 8 мин','Оценка 12+','Заметка 12+','Итог','Статус','Бленд','Название проверено','Дата'];
const line=l=>[l.code,RU[l.country]||l.country,l.supplier,l.name,l.grade,RU[l.process]||l.process,l.region,...l.p.flatMap(p=>[p.s||'',p.n]),score(l)?+score(l).toFixed(2):'',l.status,l.blend,l.confirmed?'да':'нет',new Date(l.created).toLocaleDateString('ru')];
async function xlsx(){await XL();const b=new ExcelJS.Workbook();
 for(const [t,g] of [['Все',''],['Кения','Kenya'],['Эфиопия','Ethiopia']]){const s=b.addWorksheet(t,{views:[{state:'frozen',ySplit:1,xSplit:1}]});s.addRow([...HEAD,'Фото']).font={bold:true};s.columns.forEach((c,i)=>{c.width=[3,8,10,12,15].includes(i)?35:14;c.alignment={wrapText:true,vertical:'top'}});
 lots.filter(l=>group(l,g)).sort((a,b)=>(score(b)??0)-(score(a)??0)).forEach(l=>{const r=s.addRow(line(l));if(l.photo){r.height=90;s.addImage(b.addImage({base64:l.photo,extension:'jpeg'}),{tl:{col:HEAD.length,row:r.number-1},ext:{width:110,height:110}})}})}
 dl(await b.xlsx.writeBuffer(),`cupping_${day()}.xlsx`)}
const A={open:v=>{cur=v;view='lot'},go:v=>{view=v;draft=null},group:v=>{F.g=v},sort:()=>{F.sort=F.sort==='score'?'order':'score'},manual:()=>{draft={supplier:'',country:localStorage.country||'Kenya',grade:'',region:'',name:'',raw:'',photo:''};ocr='Ручной / голосовой ввод';view='new'},
 country:v=>{draft.country=v;draft.picked=true},process:v=>{draft.process=v},create:v=>{if(!draft.name.trim()&&!draft.photo)return alert('Нужно название или фото');create(v==='1')},auto:()=>{auto=!auto;localStorage.auto=+auto},pass:v=>{pass=+v;localStorage.pass=pass}};
const lotA={chip:(l,v)=>{const p=l.p[pass],a=p.n.split(', ').filter(Boolean),i=a.indexOf(v);i<0?a.push(v):a.splice(i,1);p.n=a.join(', ')},status:(l,v)=>{l.status=l.status===v?'':v},confirm:l=>{l.confirmed=true},score:(l,v)=>{const p=l.p[pass];p.s=p.s===+v?0:+v;if(p.s&&auto)setTimeout(()=>{if(view==='lot'&&cur===l.id)step(1)},350)}};
document.onclick=async e=>{const b=e.target.closest('[data-a]');if(!b)return;const {a,v}=b.dataset,l=lots.find(x=>x.id===(a==='del'&&v||cur));
 try{if(A[a])A[a](v);else if(a==='chip'){lotA.chip(l,v);save(l);$('#note').value=l.p[pass].n;return}
 else if(lotA[a]){lotA[a](l,v);save(l)}
 else if(a==='step')return step(+v);
 else if(a==='del'){if(!confirm('Удалить '+l.code+'?'))return;store('readwrite').delete(l.id);lots=lots.filter(x=>x!==l);view='list'}
 else if(a==='xlsx')return await xlsx();
 else if(a==='csv')return dl('\ufeff'+[HEAD,...lots.map(line)].map(r=>r.map(x=>{let s=String(x??'');if(/^[=+\-@]/.test(s))s="'"+s;return '"'+s.replace(/"/g,'""')+'"'}).join(';')).join('\r\n'),`cupping_${day()}.csv`);
 else if(a==='backup')return dl(JSON.stringify({W,lots}),`cupping_backup_${day()}.json`);
 else if(a==='offline'){const m=$('#msg');m.textContent='Загружаю…';if(!navigator.serviceWorker?.controller)throw Error('откройте по HTTPS и перезагрузите страницу');await XL();await getOCR();m.textContent='✓ Загружено. Проверьте в авиарежиме.';return}
 render()}catch(err){alert('Ошибка: '+err.message)}};
document.addEventListener('toggle',e=>{const g=e.target.dataset?.g;if(g)e.target.open?opened.add(g):opened.delete(g)},true);
document.oninput=e=>{const t=e.target,l=lots.find(x=>x.id===cur);
 if(t.id==='q'){F.q=t.value;$('#rows').innerHTML=rows()}
 else if(t.dataset.d)draft[t.dataset.d]=t.value;
 else if(t.dataset.l){l[t.dataset.l]=t.value;save(l)}
 else if(t.id==='note'){l.p[pass].n=t.value;save(l)}
 else if(t.dataset.w){W[t.dataset.w]=Math.max(0,+t.value);localStorage.w=JSON.stringify(W)}};
document.onchange=async e=>{const t=e.target;
 if(t.id==='cam')photo(t.files[0]);
 if(t.id==='fs'){F.s=t.value;render()}
 if(t.id==='imp')try{const j=JSON.parse(await t.files[0].text());let n=0;for(const l of j.lots){const old=lots.find(x=>x.id===l.id);if(old&&old.updated>=l.updated)continue;if(typeof l.country!=='string'||!/^(KE|ET|OT)-\d+$/.test(l.code)||!/^[\w-]+$/.test(l.id))continue;save(l);lots=lots.filter(x=>x.id!==l.id).concat(l);n++}alert('Восстановлено: '+n)}catch{alert('Неверный файл копии')}};
(async()=>{const r=indexedDB.open('cupping',1);r.onupgradeneeded=()=>r.result.createObjectStore('lots',{keyPath:'id'});db=await req(r);lots=await req(store('readonly').getAll());render();navigator.storage?.persist?.();navigator.serviceWorker?.register('sw.js')})().catch(e=>alert('Хранилище недоступно: '+e.message));
