/* «Готовый отчёт»: второй режим вкладки «Проверка».
   Шаги: 1) выгрузка Record без ошибок → 2) сверка с Breakdown → 3) готовый Excel, который совпадает с выгрузкой.
   Проверки те же, что в обычном режиме (render() и checkDay() в app.js), отличаются подсказки, порядок и кнопка внизу.
   Подключается раньше app.js: здесь только объявления, работать они начинают, когда их вызывает app.js.
   Данные живут вместе с файлами дня в браузере (IndexedDB, ключ day:…), на сервер не уходят. */
let REP=false,JOBSET=false,RSTEP=1,RBD=null,RAUX=[],RDONE=null,RNOTE=null,REPWHY='';        /* REPWHY: почему с первого шага ещё нельзя дальше, ставит render() */
window._AL=window._AL||{};                    /* пары компаний под кнопками «Считать одинаковыми» и «В исключения» */
try{REP=localStorage.getItem('meals-report')==='1'}catch(e){}

/* ---------- что взять из выгрузки, чтобы готовый файл был таким же ---------- */
/* шапка над таблицей, названия столбцов и логотип (он лежит в самой выгрузке) */
function repSource(A,h,ix,meals,bytes){
  const t=i=>i>=0?String(A[h][i]??'').trim():'',top=[];
  for(const r of A.slice(0,h)){const x=r.find(c=>typeof c==='string'&&c.trim());if(x)top.push(x.trim())}
  let logo=null;
  try{const f=XLSX.CFB.read(new Uint8Array(bytes),{type:'array'}).FileIndex.find(f=>/\.(png|jpe?g)$/i.test(f.name)&&f.content&&f.content.length);
    if(f)logo={ext:/png$/i.test(f.name)?'png':'jpeg',data:new Uint8Array(f.content)}}catch(e){}
  return{top:top.slice(0,3),hd:{nm:t(ix.nm),o:t(ix.o),c:t(ix.c),d:t(ix.d),n:t(ix.n)},cols:meals.map(([k,i])=>({k,t:t(i)})),logo}
}

/* сообщение рядом с кнопкой, а не вверху страницы: at — top (под шагами), bd (под Breakdown), end (у кнопки «Скачать») */
const rnote=(at,t,c='er')=>{RNOTE=t?{at,t,c}:null},noteH=(...at)=>RNOTE&&at.includes(RNOTE.at)?`<div class="note ${RNOTE.c}" role="alert">${esc(RNOTE.t)}</div>`:'';

/* на телефоне сообщение может оказаться за краем: подвигаем страницу, только если его не видно */
const showNote=()=>{const n=document.querySelector('#rep2 .note[role=alert]');if(n)n.scrollIntoView({block:'nearest'})};

/* ---------- переключатель «Проверить день / Собрать готовый отчёт» ---------- */
function setJob(rep){
  if(rep===REP)return;
  if(rep&&(FL.R.length>1||FL.P.length>1)){
    if(!confirm('Готовый отчёт собирается за один день. Останется по одному файлу каждого типа (последний загруженный). Продолжить?'))return;
    FL.R=FL.R.slice(-1);FL.P=FL.P.slice(-1);rebuildFiles()}
  REP=rep;JOBSET=true;RSTEP=1;DAYSEL='';RNOTE=null;
  try{localStorage.setItem('meals-report',rep?'1':'0');MULTI=!rep&&localStorage.getItem('multi')==='1'}catch(e){MULTI=false}
  msg('');render();if(FL.R.length||FL.P.length)saveDay()       /* файлов на экране нет: копию в памяти браузера не трогаем */
}

/* ---------- шаг 1: подсказки под карточками и кнопка внизу ---------- */
const FIXR='Исправьте это в сайте Record, выгрузите файл заново с сервера отчётов и загрузите его сюда.',FIXP='Строки из Report исправьте в самом файле Report и загрузите его снова.';
/* who — из каких файлов пришли замечания: R, P или оба */
function repHint(id,who){
  const r=who.has('R'),p=who.has('P');
  const t=id==='ck1'?'Пара верная: нажмите «Добавить в справочник». Компания или кост-код неверны: исправьте их в сайте Record (или в самом файле) и загрузите файл снова.'
    :id==='ck4'?'Строки или итоги в файле не сходятся. Обычно так бывает, когда файл правили руками: выгрузите его заново и загрузите, ничего в нём не меняя.'
    :[r||!p?FIXR:'',p?FIXP:''].filter(Boolean).join(' ');
  return`<p class="fix">${t}</p>`}
/* очистили файлы или вышли: имён не остаётся и в скрытой части страницы */
function repClear(){RDONE=null;RNOTE=null;REPWHY='';['#rres','#rwho','#rbi','#rxi'].forEach(x=>{$(x).innerHTML=''});Object.keys(window._AL).forEach(k=>{if(k.startsWith('r|'))delete window._AL[k]})}
/* где исправлять: R — сайт Record, P — файл Report */
const fixT=(r,p)=>r&&p?'Исправьте это в сайте Record и в файле Report':p?'Исправьте это в файле Report':'Исправьте это в сайте Record',
  noP='<button class="bt" data-a="rdelp">Убрать Report</button>',noPt='Для готового Record файл Report не нужен, его можно убрать.';
const QO=['ck3','ck2','ck5','ck1'];                 /* порядок причин внизу: сначала количество, потом коды, остальное в конце */
function repBar(WL,why,R){
  WL=[...WL].sort((a,b)=>(QO.indexOf(a.go)+9)%9-(QO.indexOf(b.go)+9)%9);
  if(!why)return`<div class="bar"><button class="bt pr" data-a="rnext">Перейти к сверке с Breakdown</button><span class="ok">Ошибок нет: людей ${new Set(R.persons.map(p=>p.k)).size}, питаний ${repSum(R)}</span></div>`;
  const only=WL.every(x=>x.go==='ck1'),old=WL.every(x=>x.w==='L'),inP=x=>x.w&&(x.w==='P'||(x.w.has&&x.w.has('P'))),inR=x=>x.go!=='ck1'&&x.w!=='D'&&x.w!=='L'&&(!x.w||x.w==='R'||(x.w.has&&x.w.has('R'))),
    r=WL.some(inR),p=WL.some(inP),days=!r&&!p&&WL.some(x=>x.w==='D'),li=WL.map(x=>`<li>${x.t}${x.go?` <button class="lnk" data-go="${x.go}">Показать</button>`:''}</li>`).join('');
  if(!R)return`<div class="bar"><button class="bt pr" disabled>Перейти к сверке с Breakdown</button><span class="wr">Для готового отчёта нужен Record</span></div><ul class="rl whyl">${li}</ul>`;
  return`<div class="fixit"><h3>${only?'Проверьте компании и кост-коды':days?'Record и Report за разные дни':old?'Загрузите Record ещё раз':fixT(r,p)}</h3><ul class="rl">${li}</ul>
    <p>${only?'Верные пары добавьте в справочник, неверные исправьте и загрузите файл снова.':days?'Загрузите Report за тот же день.':old?'Сайт обновился, и для готового файла ему нужны ещё шапка и логотип из выгрузки.':r?'Потом выгрузите файл заново с сервера отчётов и загрузите его сюда.':'Потом загрузите исправленный Report сюда.'} Новый файл заменит прежний.${p||days?' '+noPt:''}</p>
    <div class="bar"><button class="bt pr" data-a="pick">${days?'Загрузить другой файл':old?'Загрузить Record':'Загрузить исправленный файл'}</button>${p||days?noP:''}<button class="bt" disabled>Перейти к сверке с Breakdown</button></div></div>`}
const repSum=R=>R.persons.reduce((a,p)=>a+F.reduce((b,k)=>b+(p[k]||0),0),0);

/* ---------- шаг 2: сверка с Breakdown ---------- */
/* та же сверка, что на вкладке «Сверка», но на своих файлах: её файлы и сеанс не трогаем */
const withRep=fn=>{const s=[MF,BD,AUX];MF=new Map([FILES.R,FILES.P].filter(Boolean).map(o=>[o.kind,o]));BD=RBD;AUX=RAUX;try{return fn()}finally{[MF,BD,AUX]=s}};
async function loadRepBD(files,aux){
  const er=[];rnote();
  for(const f of files){try{const X=await readBD(f);if(aux){RAUX=RAUX.filter(a=>a.name!==X.name);RAUX.push(X)}else RBD=X}
    catch(e){
      /* сюда по ошибке положили исправленный Record или Report: принимаем его как файл питания и говорим об этом */
      let o=null;if(!aux&&/не найдена строка заголовков/.test(e.message||''))try{o=await parse(f,true)}catch(x){}
      if(o){await load([f]);if(RSTEP===2&&!RNOTE)rnote('bd',`«${f.name}» — это ${LBL[o.kind]}, а не Breakdown. Он заменил прежний ${LBL[o.kind]}.`,'wr');drawRep();showNote();return}
      er.push(`${f.name}: ${e.message||e}`)}}
  if(er.length)rnote('bd','Breakdown не прочитан. '+er.join(' | '));msg('');drawRep();showNote();saveDay()}
const rck=(id,st,title,sub,n,unit,body)=>`<section class="ck ${st}" id="${id}"><header><div class="ct"><h2>${title}</h2><p>${sub}</p></div>${n?`<span class="cn"><b>${n}</b>${unit}</span>`:'<span class="cn ok">нет</span>'}</header>${n?body:''}</section>`;
function repNf(r){
  /* скорее всего опечатка: такого имени в питании нет, и оно отличается на одну букву, на лишнее слово или записано в той же компании.
     Просто похожие фамилии сюда не попадают. Такие люди идут первыми */
  const have=new Set([FILES.R,FILES.P].filter(Boolean).flatMap(f=>f.persons.map(p=>p.k))),words=s=>nk(s).split(' '),inside=(a,b)=>a.length>1&&a.every(w=>b.includes(w)),
    same=(p,s)=>!have.has(pkey(s))&&(lev(p.k,nk(s))<2||inside(words(p.nm),words(s))||inside(words(s),words(p.nm))||(RBD.byName.get(s)||[]).some(l=>loose(l.o)===loose(p.o)||ALI.has(p.o+'\u0001'+l.o))),
    L=r.nf.map(x=>({...x,sug:x.sug.filter(s=>same(x.p,s))})),typo=L.filter(x=>x.sug.length),g={};
  L.filter(x=>!x.sug.length).forEach(x=>(g[x.p.o]=g[x.p.o]||[]).push(x));
  return(typo.length?`<h3 class="sub3">Похоже на опечатку в имени: ${typo.length}</h3><div class="sc"><table><tr><th>Имя в файле питания</th><th>Похожее имя в Breakdown</th><th>Компания</th><th>Кост-код</th></tr>${typo.map(x=>{const[a,b]=hl(x.p.nm,bconv(x.sug[0]));return`<tr><td><code>${a}</code></td><td><code>${b}</code>${x.sug.length>1?` <span class="mu">ещё: ${x.sug.slice(1).map(esc).join('; ')}</span>`:''}</td><td>${esc(x.p.o)}</td><td><code>${esc(x.p.c)}</code></td></tr>`}).join('')}</table></div>`:'')+
    (Object.keys(g).length?`<p class="mu hint">Живёт не у нас, но питается здесь: нажмите на имя, и человек попадёт в список «Не проживающие».</p>`:'')+
    Object.entries(g).map(([o,M])=>`<div class="gr"><div class="gh"><span class="gname">${esc(o||'компания не указана')}</span><span class="cnt n">${M.length}</span></div><div class="chips">${M.map(x=>vchn(x.p)).join('')}</div></div>`).join('')}
function drawRep(){
  const sec=$('#p-c');sec.dataset.job=REP?'rep':'day';
  document.querySelectorAll('[data-a="job"]').forEach(b=>{const on=(b.dataset.v==='rep')===REP;b.classList.toggle('on',on);b.setAttribute('aria-checked',on?'true':'false');b.tabIndex=on?0:-1});
  const R=FILES.R,two=REP&&RSTEP===2&&!!R;
  $('#rep2').classList.toggle('hid',!two);$('#dz').classList.toggle('hid',two);$('#res').classList.toggle('hid',two);
  $('#rmsg').innerHTML=REP?noteH('top'):'';
  if(!REP)return;
  const bdt=$('#rtake');bdt.classList.toggle('hid',!BD||BD===RBD);if(BD)bdt.textContent=`Взять из вкладки «Сверка»: ${BD.name}`;
  let clean=false;
  if(two){
    const d=R.dates[0],all=[R,FILES.P].filter(Boolean);
    $('#rwho').innerHTML=all.map(f=>`${tag(f.kind)} ${esc(f.name)}, ${dmy(d)}: людей <b>${new Set(f.persons.map(p=>p.k)).size}</b>, питаний <b>${repSum(f)}</b>`).join(' &nbsp; ');
    $('#rbi').innerHTML=RBD?`<b>${esc(RBD.name)}</b>: людей ${RBD.ppl}, компаний ${RBD.orgs.size}`:'Файл ещё не загружен';
    $('#rxi').innerHTML=RAUX.map((a,i)=>`<span class="chip"><b>${esc(a.name)}</b>: людей ${a.ppl}<button type="button" class="chipx" data-a="rdelx" data-i="${i}" aria-label="Убрать файл">✕</button></span>`).join(' ');
    if(!RBD)$('#rres').innerHTML=noteH('bd','end')+'<div class="note">Загрузите Breakdown by Company: сайт сверит имена, компании и кост-коды людей из Record.</div>';
    else{
      const[r,s]=withRep(()=>{const r=checkDay(d);return[r,daySecs(r,'r|')]}),off=r.ab.length+r.oa.length,bad=r.nv.length+r.cntOrg+r.cc.length,
        okd=s.s7+s.s9+s.s10+s.s13+s.s14+s.s12+s.s11+s.s6,src=new Set([...r.nv,...r.cc].map(x=>x.p.s).concat([...r.org.values()].flatMap(g=>g.ppl.map(p=>p.s)))),inR=src.has('R'),inP=src.has('P');clean=!bad&&!REPWHY;
      if(RDONE&&RDONE.at!==R.at)RDONE=null;
      $('#rres').innerHTML=noteH('bd')+(REPWHY?'<div class="note er"><b>В Record есть ошибки.</b> Нажмите «К проверке Record» и исправьте их: до этого готовый файл не скачать.</div>':'')+
        (R.old?`<div class="note wr"><b>Файл изменился после загрузки:</b> ${esc(R.name)}. На сайте прежняя версия. Загрузите его снова.</div>`:'')+(r.nodate?`<div class="note wr"><b>В этом Breakdown нет ${dmy(d)}.</b> Проверьте, тот ли это файл. Имена, компании и кост-коды сверены, а жил ли человек в этот день, проверить нельзя.</div>`:'')+
        rck('rv0',r.nf.length?'in':'ok','Нет в Breakdown','Это не ошибка, собрать отчёт не мешает. Посмотрите, нет ли здесь опечатки в имени',r.nf.length,'чел.',repNf(r))+
        (off?rck('rv2','in','Не на вахте в этот день','Человек есть в Breakdown, но ни в этот день, ни за день до или после отметки нет. Собрать отчёт не мешает',off,'чел.',s.s5+s.s8):'')+
        rck('rv1',bad?'er':'ok','Расхождения с Breakdown','Имя, компания или кост-код записаны не так, как в Breakdown',bad,'замеч.',s.s2+s.s3+s.s4+`<p class="fix">${inR?'Исправьте это в сайте Record и выгрузите файл заново с сервера отчётов. ':''}${inP?FIXP+' ':''}Если так и должно быть, нажмите «В исключения».</p>`)+
        (okd?`<section class="ck in"><header><div class="ct"><h2>Для справки</h2><p>Принято или не относится к ошибкам</p></div></header>${okd}</section>`:'')+
        `<section class="sumry" id="rend"><header><h2>Готовый отчёт</h2><p>Record за ${dmy(d)}: те же люди, коды и числа, что в выгрузке</p></header>${bad?
          `<div class="fixit"><h3>${fixT(inR,inP)}</h3><ul class="rl">${[['Имя записано иначе',r.nv.length],['Компания не совпадает',r.cntOrg],['Кост-код не совпадает',r.cc.length]].filter(x=>x[1]).map(([t,n])=>`<li>${t}: ${n} чел. <button class="lnk" data-go="rv1">Показать</button></li>`).join('')}</ul>
            <p>${inR?'Потом выгрузите файл заново с сервера отчётов и загрузите его сюда.':'Потом загрузите исправленный Report сюда.'} Новый файл заменит прежний, Breakdown загружать ещё раз не нужно.${inP?' '+noPt:''}</p>
            <div class="bar"><button class="bt pr" data-a="pick">Загрузить исправленный файл</button>${inP?noP:''}<button class="bt" disabled>Скачать готовый Record</button></div></div>`
          :`<div class="bar"><button class="bt pr" data-a="rxl" ${REPWHY?'disabled':''}>Скачать готовый Record</button><span class="ok">Расхождений нет${r.nf.length?`, нет в Breakdown: ${r.nf.length} чел.`:''}</span></div>`}${noteH('end')}${RDONE&&clean?`<div class="note okn" role="status">${RDONE.html}</div>`:''}${FILES.P?'<div class="note">Report здесь проверен и сверен. Готовый файл Report сайт пока не собирает.</div>':''}</section>`}}
  const now=!two?1:clean&&RBD?3:2;
  document.querySelectorAll('#rsteps li').forEach((li,i)=>{const n=i+1;li.classList.toggle('on',n===now);li.classList.toggle('done',n<now||(n===3&&!!RDONE&&now===3));if(n===now)li.setAttribute('aria-current','step');else li.removeAttribute('aria-current')})
}

/* ---------- шаг 3: готовый Excel ---------- */
/* вид как у файла Meals Sheet Record, который раньше делали руками: Arial, чёрная шапка, серые итоги компаний, чёрный Grand Total */
async function repBook(R){
  const S=R.src,FN='Arial',ln={style:'thin',color:{argb:'FF000000'}},box={top:ln,left:ln,bottom:ln,right:ln},fill=c=>({type:'pattern',pattern:'solid',fgColor:{argb:c}}),[y,m,d]=R.dates[0].split('-').map(Number),day=new Date(Date.UTC(y,m-1,d));
  /* take away ставим сразу после завтрака, остальное по порядку выгрузки */
  const I=S.cols.map((c,i)=>i),rank=i=>S.cols[i].k==='b'?0:S.cols[i].k==='t'?1:2;I.sort((a,b)=>rank(a)-rank(b)||a-b);
  const wb=new ExcelJS.Workbook(),ws=wb.addWorksheet('Details',{views:[{state:'frozen',ySplit:8,showGridLines:false}],pageSetup:{paperSize:9,orientation:'portrait',fitToPage:true,fitToWidth:1,fitToHeight:0,margins:{left:.19685,right:.11811,top:.19685,bottom:.19685,header:.19685,footer:.19685}}});
  ws.columns=[27.11,28.55,17.55,17.55,17.55,...I.map(()=>17.55)].map(width=>({width}));
  Object.entries({1:3.75,3:20.25,4:2.85,5:18,6:7.2,7:.6,8:18,9:14.4,10:20.4}).forEach(([r,h])=>{ws.getRow(+r).height=h});
  ws.mergeCells('A3:B6');
  [['C2:F3',14,true],['C5:F5',11,false],['C8:F8',10,false]].forEach(([a,size,bold],i)=>{ws.mergeCells(a);if(!S.top[i])return;const c=ws.getCell(a.split(':')[0]);c.value=S.top[i];c.font={name:FN,size,bold};c.alignment={horizontal:'center',vertical:'middle'}});
  if(S.logo)ws.addImage(wb.addImage({buffer:S.logo.data,extension:S.logo.ext}),{tl:{nativeCol:0,nativeColOff:0,nativeRow:2,nativeRowOff:0},br:{nativeCol:1,nativeColOff:304800,nativeRow:5,nativeRowOff:76365},editAs:'twoCell'});
  let row=10;
  const put=(vals,o)=>{const r=ws.getRow(row++);vals.forEach((v,i)=>{const c=r.getCell(i+1);c.value=v;c.font={name:FN,size:o.sz||7,bold:!!o.b,color:{argb:o.w?'FFFFFFFF':'FF000000'}};c.border=box;if(o.bg)c.fill=fill(o.bg);c.alignment={vertical:'top',wrapText:true,...(i>1||o.hd?{horizontal:'center'}:{})};if(i===3&&!o.hd)c.numFmt=o.b?'mm-dd-yy':'[$-10409]m/d/yyyy'})},
    zero=()=>({n:0,q:S.cols.map(()=>0)}),plus=(t,p)=>{t.n+=p.n;p.q.forEach((v,i)=>{t.q[i]+=v})},nums=t=>[t.n,...I.map(i=>t.q[i])],all=zero();
  put([S.hd.nm,S.hd.o,S.hd.c,S.hd.d,S.hd.n||'Nb Meals',...I.map(i=>S.cols[i].t)],{hd:1,b:1,w:1,sz:8,bg:'FF000000'});
  /* люди идут как в выгрузке; сменилась компания — строка Total */
  let org=null,t=null;const total=()=>{if(t)put([org,'Total','',day,...nums(t)],{b:1,bg:'FFD9D9D9'})};
  for(const p of R.persons){if(p.o!==org){total();org=p.o;t=zero()}plus(t,p);plus(all,p);put([p.rn??p.nm,p.o,p.c,day,...nums(p)],{})}
  total();put(['','Grand Total','',day,...nums(all)],{b:1,w:1,bg:'FF000000'});
  ws.autoFilter={from:{row:10,column:1},to:{row:row-1,column:5+I.length}};
  return new Uint8Array(await wb.xlsx.writeBuffer())}
/* готовый файл читаем заново и сравниваем с выгрузкой: каждого человека, код, дату и каждое число. Не совпало — не отдаём */
async function repSame(R,buf,name){
  const N=await parse({name,arrayBuffer:async()=>buf.buffer.slice(buf.byteOffset,buf.byteOffset+buf.byteLength),lastModified:0},true),sig=p=>JSON.stringify([p.rn??p.nm,p.o,p.c,p.dt,...COLS.map(([k])=>p[k]||0)]),er=[];
  if(N.persons.length!==R.persons.length)er.push(`строк с людьми ${N.persons.length}, в выгрузке ${R.persons.length}`);
  R.persons.forEach((p,i)=>{if(er.length<5&&(!N.persons[i]||sig(N.persons[i])!==sig(p)))er.push(`строка ${p.r}, ${p.nm}`)});
  COLS.forEach(([k,n])=>{if((N.gt[k]||0)!==(R.gt[k]||0)&&er.length<8)er.push(`${n}: ${N.gt[k]||0}, в выгрузке ${R.gt[k]||0}`)});
  N.iss.slice(0,3).forEach(x=>er.push(x));return er}
async function repExcel(btn){
  const R=FILES.R;if(!R)return;const no=(t,c)=>{RDONE=null;rnote('end',t,c);drawRep();showNote();const b=$('#rend [data-a=rxl]');if(b){b.disabled=false;b.focus({preventScroll:true})}};rnote();
  if(!window.ExcelJS)return no('Библиотека ExcelJS не загрузилась. Проверьте интернет и обновите страницу');
  if(!R.src)return no('Этот Record загружен до обновления сайта. Загрузите его ещё раз, и файл соберётся','wr');
  btn.disabled=true;
  try{const name=`Meals_Sheet_Record_${dmy(R.dates[0])}.xlsx`,buf=await repBook(R),er=await repSame(R,buf,name);
    if(er.length)return no('Файл не отдан: он не совпал с выгрузкой. '+er.join('; '));
    const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([buf],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}));a.download=name;document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(a.href),4000);
    RDONE={at:R.at,html:`<b>${esc(name)}</b> скачан и сверен с выгрузкой: совпало всё. Людей ${new Set(R.persons.map(p=>p.k)).size}, питаний ${repSum(R)} (${COLS.filter(([k])=>k!=='n'&&R.gt[k]>0).map(([k,n])=>`${n} ${R.gt[k]}`).join(', ')}).${R.src.logo?'':' Логотипа в выгрузке нет, поэтому в готовом файле его тоже нет.'}`};
    msg('');drawRep();$('#rend [data-a=rxl]').focus({preventScroll:true});cheer('Отчёт готов')
  }catch(e){no('Не удалось собрать файл: '+(e.message||e))}finally{btn.disabled=false}}
/* переключатель с клавиатуры: стрелки меняют режим, Tab заходит в него один раз */
document.addEventListener('keydown',e=>{const b=e.target.closest&&e.target.closest('[data-a="job"]');if(!b||!/^Arrow/.test(e.key)||e.altKey||e.ctrlKey||e.metaKey)return;
  e.preventDefault();const o=[...document.querySelectorAll('[data-a="job"]')].find(x=>x!==b);o.click();$('#p-c [data-a="job"][aria-checked="true"]').focus()});
