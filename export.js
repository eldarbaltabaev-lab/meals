/* Экспорт «Сверки» в оформленный Excel (библиотека ExcelJS).
   Берёт данные из app.js (MF, BD, checkDay, orgKnown, LBL, dmy, bconv, cmn, vis, msg).
   Листы: «Итог» (сводка и результат по дням), «Замечания» (все ошибки одной таблицей с фильтром),
   «Справочно» (допуск ±1 день и люди на вахте без питания). */
(()=>{
const C={ai:'FF27345A',ai2:'FF161F3A',kin:'FFB39A56',shu:'FFC4473B',ok:'FF3B7556',paper:'FFFFFFFF',zb:'FFF3EFE5',
  erBg:'FFFBE4E0',okBg:'FFE3F1E9',wrBg:'FFFFF1D0',wr:'FF8F6510',ink:'FF262A33',mu:'FF666A72',bd:'FFD8D0BF',gy:'FFEFEDE6'};
const FN='Calibri',FH='Cambria';
const CATS={
 nf :{t:'Нет в Breakdown',        fg:'FFC4473B',bg:'FFFBE4E0',d:'Имя из файла питания не найдено в Breakdown (даже без учёта регистра и порядка слов)'},
 nv :{t:'Имя записано иначе',     fg:'FF8F6510',bg:'FFFFF1D0',d:'Человек найден, но имя записано иначе: регистр, порядок слов, пробелы, запятые'},
 org:{t:'Компания не совпадает',  fg:'FFB25A14',bg:'FFFDE6D2',d:'Компания в файле питания не совпадает с компанией в Breakdown'},
 cc :{t:'Кост-код не совпадает',  fg:'FF5B3B8C',bg:'FFEDE4F5',d:'Кост-код в файле питания не совпадает с кост-кодом в Breakdown'},
 ab :{t:'Нет на вахте',           fg:'FF27345A',bg:'FFDCE6F5',d:'Питание есть, а в Breakdown нет единицы ни в этот день, ни за день до или после'},
 oa :{t:'Нет на вахте (другой ВГ)',fg:'FF27345A',bg:'FFDCE6F5',d:'Человек есть в Breakdown другого ВГ, но в этот день (и за ±1 день) там не отмечен'},
 ox :{t:'Проживает в другом ВГ',   fg:'FF3B7556',bg:'FFE3F1E9',d:'Нет в нашем Breakdown, но найден в Breakdown другого ВГ: принято (не ошибка)'},
 nr :{t:'Не проживает у нас',      fg:'FF3B7556',bg:'FFE3F1E9',d:'Человек из списка «Не проживающие»: питается у нас, живёт не у нас (не ошибка)'},
 ex :{t:'Исключение',              fg:'FF3B7556',bg:'FFE3F1E9',d:'В Breakdown на вахте, питания нет, но так и должно быть: человек из списка «Исключения»'},
 xc :{t:'Исключение по кост-коду',fg:'FF3B7556',bg:'FFE3F1E9',d:'Кост-код в файле питания не совпал с Breakdown, но принят по списку «Исключения»'},
 tol:{t:'Допуск ±1 день',         fg:'FF666A72',bg:'FFEFEDE6',d:'Принято по допуску: отчёт проживания закрывается в 15:00 (для справки)'},
 nm :{t:'В Breakdown, питания нет',fg:'FF666A72',bg:'FFEFEDE6',d:'Человек на вахте по Breakdown, а в файлах питания его нет (для справки)'}};
const ORD=['nf','nv','org','cc','ab','oa','ox','nr','ex','xc','tol','nm'],INFO=['ox','nr','ex','xc','tol','nm'];
const thin=c=>({style:'thin',color:{argb:c||C.bd}}),fill=a=>({type:'pattern',pattern:'solid',fgColor:{argb:a}});
const box=c=>({top:thin(c),left:thin(c),bottom:thin(c),right:thin(c)});
const font=o=>({name:FN,size:11,color:{argb:C.ink},...(o||{})});
const S=(cell,o)=>{o=o||{};cell.font=font(o.f);if(o.bg)cell.fill=fill(o.bg);cell.alignment={vertical:'middle',...(o.al||{})};if(o.b)cell.border=o.b;if(o.nf)cell.numFmt=o.nf};
const dObj=s=>{const[y,m,d]=s.split('-').map(Number);return new Date(Date.UTC(y,m-1,d))};
const WD=['Вс','Пн','Вт','Ср','Чт','Пт','Сб'],wd=s=>WD[dObj(s).getUTCDay()];
const ymd=s=>dmy(s);

/* строка с подсветкой отличающегося куска (как на сайте) */
function rich(a,b){
  a=String(a??'');b=String(b??'');const[p,s]=cmn(a,b),rt=[];
  const f=(t,hl)=>{if(t)rt.push({text:t,font:font(hl?{bold:true,color:{argb:C.shu}}:{})})};
  const head=a.slice(0,p),mid=a.slice(p,a.length-s),tail=a.slice(a.length-s);
  f(head);f(mid?vis(mid):'∅',true);f(tail);
  return{richText:rt}
}

/* ---------- сбор замечаний ---------- */
function collect(R){
  const err=[],inf=[];
  R.forEach(r=>{
    const base=(cat,p)=>({dt:r.dt,cat,nm:p.nm||'—',s:LBL[p.s]||'',o:p.o||'',c:p.c||''});
    r.nf.forEach(x=>err.push({...base('nf',x.p),field:'Имя',a:x.p.nm,b:'—',nd:1,
      note:(x.sug.length?'Похожие в Breakdown: '+x.sug.join('; '):'Похожих имён в Breakdown не найдено')+(orgKnown(x.p.o)?'':'. Компании нет в Breakdown')}));
    r.nv.forEach(x=>err.push({...base('nv',x.p),field:'Имя',a:x.p.nm,b:bconv(x.k),note:'Регистр, порядок слов или пробелы отличаются от Breakdown. В Breakdown: '+[...new Set((BD.byName.get(x.k)||[]).map(l=>l.o+' · '+l.c))].join('; ')}));
    r.org.forEach(g=>g.ppl.forEach(p=>err.push({...base('org',p),field:'Компания',a:g.a,b:g.bs.join(' / '),
      note:'Если это одна и та же компания, на сайте нажмите «Считать одинаковыми»'})));
    r.cc.forEach(x=>{const bc=near(x.p.c,x.codes)||x.codes[0],more=x.codes.filter(c=>c!==bc);
      err.push({...base('cc',x.p),field:'Кост-код',a:x.p.c,b:bc,note:more.length?'Другие коды этой компании в Breakdown: '+more.join(', '):''})});
    r.ab.forEach(x=>err.push({...base('ab',x.p),field:'Присутствие',a:'Питание есть',b:'Нет единицы за ±1 день',nd:1,
      note:'В Breakdown нет отметки 1 ни в этот день, ни за день до, ни за день после'}));
    r.oa.forEach(x=>err.push({...base('oa',x.p),field:'Присутствие',a:'Питание есть',b:'Другой ВГ: '+x.vg+', нет единицы',nd:1,
      note:'Человек найден в Breakdown другого ВГ, но в этот день и за ±1 день там не отмечен'}));
    r.ox.forEach(x=>inf.push({...base('ox',x.p),field:'Проживание',a:'Питание есть',b:'Другой ВГ: '+x.vg,nd:1,
      note:x.st==='tol'?'Единица в Breakdown другого ВГ за ±1 день':x.st==='nd'?'Этого числа нет в Breakdown другого ВГ, присутствие не проверено':'Единица в Breakdown другого ВГ'}));
    r.nr.forEach(x=>inf.push({...base('nr',x.p),field:'Проживание',a:'Питание есть',b:'Не проживает у нас',nd:1,
      note:'В списке «Не проживающие»'+(x.e.c?': '+x.e.c:'')}));
    r.ex.forEach(x=>{const L=BD.byName.get(x.k)||[],l=L.find(z=>z.v[r.dt]===1)||L[0]||{};
      inf.push({dt:r.dt,cat:'ex',nm:x.k,s:'—',o:l.o||'',c:l.c||'',field:'Присутствие',a:'Питания в файлах нет',b:'На вахте (единица)',nd:1,note:'Исключение: '+(x.e.c||'питания быть не должно')})});
    r.xc.forEach(x=>{const bc=near(x.p.c,x.codes)||x.codes[0];inf.push({...base('xc',x.p),field:'Кост-код',a:x.p.c,b:bc,note:'Исключение: '+(x.e.c||'кост-код принят по списку')})});
    r.tol.forEach(x=>inf.push({...base('tol',x.p),field:'Присутствие',a:'Питание есть',b:'Единица: '+x.w,nd:1,note:'Принято по допуску ±1 день (выселение до 15:00)'}));
    r.noMeal.forEach(k=>{const L=BD.byName.get(k)||[],l=L.find(z=>z.v[r.dt]===1)||L[0]||{};
      inf.push({dt:r.dt,cat:'nm',nm:k,s:'—',o:l.o||'',c:l.c||'',field:'Присутствие',a:'Питания в файлах нет',b:'На вахте (единица)',nd:1,note:l.c?'Кост-код в Breakdown: '+l.c:''})})
  });
  const key=(a,b)=>a.dt.localeCompare(b.dt)||ORD.indexOf(a.cat)-ORD.indexOf(b.cat)||a.nm.localeCompare(b.nm,'ru');
  return[err.sort(key),inf.sort(key)]
}

/* ---------- шапка листа ---------- */
function head(ws,n,title,sub){
  ws.mergeCells(1,1,1,n);ws.mergeCells(2,1,2,n);
  const a=ws.getCell(1,1),b=ws.getCell(2,1);a.value=title;b.value=sub;
  for(let c=1;c<=n;c++){ws.getCell(1,c).fill=fill(C.ai);ws.getCell(2,c).fill=fill(C.ai2);ws.getCell(3,c).fill=fill(C.kin)}
  S(a,{f:{name:FH,size:18,bold:true,color:{argb:'FFFFFFFF'}},bg:C.ai,al:{horizontal:'left',indent:1}});
  S(b,{f:{size:11,color:{argb:'FFD9DCE8'}},bg:C.ai2,al:{horizontal:'left',indent:1}});
  ws.getRow(1).height=34;ws.getRow(2).height=22;ws.getRow(3).height=4
}
function band(ws,row,n,text,bg){
  ws.mergeCells(row,1,row,n);const c=ws.getCell(row,1);c.value=text;
  for(let i=1;i<=n;i++)ws.getCell(row,i).fill=fill(bg||C.ai);
  S(c,{f:{name:FH,size:13,bold:true,color:{argb:'FFFFFFFF'}},bg:bg||C.ai,al:{horizontal:'left',indent:1}});ws.getRow(row).height=26
}
function page(ws,titleRow){
  ws.pageSetup={paperSize:9,orientation:'landscape',fitToPage:true,fitToWidth:1,fitToHeight:0,margins:{left:.4,right:.4,top:.5,bottom:.5,header:.3,footer:.3}};
  if(titleRow)ws.pageSetup.printTitlesRow=titleRow+':'+titleRow;
  ws.headerFooter={oddFooter:'&LСверка питания с Breakdown&RСтраница &P из &N'}
}

/* ---------- плоская таблица замечаний ---------- */
function flat(wb,name,title,sub,rows,tab,okText){
  const N=11,ws=wb.addWorksheet(name,{properties:{tabColor:{argb:tab}},views:[{showGridLines:false,state:'frozen',ySplit:4}]});
  ws.columns=[12,7,26,32,9,30,20,13,38,38,56].map(width=>({width}));
  head(ws,N,title,sub);
  const H=['Дата','День','Категория','Человек','Файл','Компания','Кост-код','Поле','В файле питания','В Breakdown','Комментарий'];
  H.forEach((t,i)=>{const c=ws.getCell(4,i+1);c.value=t;S(c,{f:{bold:true,color:{argb:'FFFFFFFF'}},bg:C.ai,al:{horizontal:'center',wrapText:true},b:{top:thin(C.ai),left:thin(C.ai),right:thin(C.ai),bottom:{style:'medium',color:{argb:C.kin}}}})});
  ws.getRow(4).height=28;
  if(!rows.length){ws.mergeCells(5,1,5,N);const c=ws.getCell(5,1);c.value=okText;
    for(let i=1;i<=N;i++)ws.getCell(5,i).fill=fill(C.okBg);S(c,{f:{size:13,bold:true,color:{argb:C.ok}},bg:C.okBg,al:{horizontal:'center'}});ws.getRow(5).height=34;page(ws,4);return ws}
  let prev=null,alt=false;
  rows.forEach((x,i)=>{
    const rn=5+i,r=ws.getRow(rn),first=x.dt!==prev;if(first&&prev!==null)alt=!alt;prev=x.dt;
    const bg=alt?C.zb:C.paper,K=CATS[x.cat],bd=box();if(first&&i>0)bd.top={style:'medium',color:{argb:C.ai}};
    const put=(col,val,o)=>{const c=r.getCell(col);c.value=val;S(c,{bg,b:bd,...o});return c};
    put(1,dObj(x.dt),{nf:'dd.mm.yyyy',al:{horizontal:'center'},f:{bold:true}});
    put(2,wd(x.dt),{al:{horizontal:'center'},f:wd(x.dt)==='Вс'?{bold:true,color:{argb:C.shu}}:{}});
    put(3,K.t,{bg:K.bg,f:{bold:true,color:{argb:K.fg}},al:{wrapText:true}});
    put(4,x.nm,{f:{bold:true},al:{wrapText:true}});
    put(5,x.s,{al:{horizontal:'center'},f:{color:{argb:x.s==='Record'?C.ai:x.s==='Report'?C.ok:C.mu},bold:true}});
    put(6,x.o,{al:{wrapText:true}});
    put(7,x.c||'—',{al:{horizontal:'center',wrapText:true},f:{size:10}});
    put(8,x.field,{al:{horizontal:'center'},f:{color:{argb:C.mu}}});
    const diff=!x.nd&&x.a!==x.b;
    put(9,diff?rich(x.a,x.b):x.a,{al:{wrapText:true,vertical:'top'}});
    put(10,diff?rich(x.b,x.a):x.b,{al:{wrapText:true,vertical:'top'}});
    put(11,x.note,{al:{wrapText:true},f:{color:{argb:C.mu},size:10}});
    r.getCell(9).alignment={vertical:'middle',wrapText:true};r.getCell(10).alignment={vertical:'middle',wrapText:true};
    r.height=Math.max(20,15*Math.max(1,Math.ceil(String(x.note||'').length/62),Math.ceil(String(x.o||'').length/32),Math.ceil(String(x.nm||'').length/34),Math.ceil(String(x.b||'').length/40)))+4
  });
  ws.autoFilter={from:{row:4,column:1},to:{row:4+rows.length,column:N}};
  page(ws,4);return ws
}

/* ---------- сборка книги ---------- */
function build(){
  const mf=[...MF.values()],dts=new Map();
  mf.forEach(o=>o.dates.forEach(d=>(dts.get(d)||dts.set(d,new Set()).get(d)).add(o.kind)));
  const D=[...dts.keys()].sort();if(!D.length)throw new Error('в файлах питания не найдено ни одной даты');
  const R=D.map(checkDay),[err,inf]=collect(R);
  const cnt=k=>R.reduce((a,r)=>a+(k==='org'?r.cntOrg:r[k].length),0),val=k=>R.reduce((a,r)=>a+(k==='org'?r.cntOrg:k==='nm'?r.noMeal.length:r[k].length),0),bad=R.filter(r=>r.n).length,all=R.reduce((a,r)=>a+r.n,0);
  const per=dmy(D[0])+' – '+dmy(D[D.length-1]),now=new Date().toLocaleString('ru',{day:'2-digit',month:'2-digit',year:'numeric',hour:'2-digit',minute:'2-digit'});
  const wb=new ExcelJS.Workbook();wb.creator='Проверка отчётов по питанию';wb.created=new Date();

  /* === лист «Итог» === */
  const N=13,ws=wb.addWorksheet('Итог',{properties:{tabColor:{argb:C.shu}},views:[{showGridLines:false}]});
  ws.columns=[12,8,14,10,10,16,15,14,13,13,14,14,18].map(width=>({width}));
  head(ws,N,'Сверка питания с Breakdown',`Период: ${per}   ·   Файлов питания: ${mf.length}   ·   Breakdown: ${BD.name}   ·   Сформировано: ${now}`);
  const kpi=(c1,c2,label,val,col,bg)=>{ws.mergeCells(5,c1,5,c2);ws.mergeCells(6,c1,6,c2);
    for(let c=c1;c<=c2;c++)[5,6].forEach(rr=>{const x=ws.getCell(rr,c);x.fill=fill(bg);const b={};if(c===c1)b.left={style:'thick',color:{argb:'FFFFFFFF'}};if(c===c2)b.right={style:'thick',color:{argb:'FFFFFFFF'}};x.border=b});
    const a=ws.getCell(5,c1),b=ws.getCell(6,c1);a.value=label;b.value=val;
    S(a,{f:{size:10,bold:true,color:{argb:C.mu}},bg,al:{horizontal:'center'},b:ws.getCell(5,c1).border});
    S(b,{f:{name:FH,size:28,bold:true,color:{argb:col}},bg,al:{horizontal:'center'},b:ws.getCell(6,c1).border})};
  ws.getRow(4).height=10;ws.getRow(5).height=22;ws.getRow(6).height=46;
  kpi(1,3,'ДНЕЙ ПРОВЕРЕНО',R.length,C.ai,C.zb);
  kpi(4,6,'БЕЗ ЗАМЕЧАНИЙ',R.length-bad,C.ok,C.okBg);
  kpi(7,10,'ДНЕЙ С ЗАМЕЧАНИЯМИ',bad,bad?C.shu:C.ok,bad?C.erBg:C.okBg);
  kpi(11,13,'ВСЕГО ЗАМЕЧАНИЙ',all,all?C.shu:C.ok,all?C.erBg:C.okBg);

  let row=8;band(ws,row++,N,'Замечания по видам');
  ['nf','nv','org','cc','ab','oa','ox','nr','ex','xc','tol','nm'].forEach(k=>{
    const K=CATS[k],v=val(k),isInf=INFO.includes(k);
    ws.mergeCells(row,1,row,3);ws.mergeCells(row,5,row,N);
    const a=ws.getCell(row,1),n=ws.getCell(row,4),d=ws.getCell(row,5);a.value=K.t;n.value=v;d.value=K.d;
    for(let c=1;c<=N;c++)ws.getCell(row,c).border=box();
    for(let c=1;c<=3;c++)ws.getCell(row,c).fill=fill(K.bg);
    S(a,{f:{bold:true,color:{argb:K.fg}},bg:K.bg,al:{indent:1},b:box()});
    S(n,{f:{bold:true,size:13,color:{argb:isInf?C.mu:v?C.shu:C.ok}},bg:isInf?C.gy:v?C.erBg:C.okBg,al:{horizontal:'center'},b:box(),nf:'0'});
    S(d,{f:{size:10,color:{argb:C.mu}},al:{indent:1},b:box()});ws.getRow(row).height=22;row++});
  row++;band(ws,row++,N,'Результат по дням');
  const HD=['Дата','День','Людей в файлах','Record','Report','На вахте (Breakdown)','Нет в Breakdown','Имя иначе','Компания','Кост-код','Нет на вахте','Всего замечаний','Статус'];
  HD.forEach((t,i)=>{const c=ws.getCell(row,i+1);c.value=t;S(c,{f:{bold:true,color:{argb:'FFFFFFFF'}},bg:C.ai,al:{horizontal:'center',wrapText:true},b:{top:thin(C.ai),left:thin(C.ai),right:thin(C.ai),bottom:{style:'medium',color:{argb:C.kin}}}})});
  ws.getRow(row).height=34;const hr=row;row++;
  const Z='0;-0;"·"';
  R.forEach(r=>{
    const v=[dObj(r.dt),wd(r.dt),r.tot,r.src.R,r.src.P,r.on,r.nf.length,r.nv.length,r.cntOrg,r.cc.length,r.ab.length+r.oa.length,r.n,r.n?'✗ Есть замечания':'✓ В порядке'];
    v.forEach((x,i)=>{const c=ws.getCell(row,i+1);c.value=x;
      const isErr=i>=6&&i<=10&&x>0;
      if(i===0)S(c,{f:{bold:true},al:{horizontal:'center'},b:box(),nf:'dd.mm.yyyy',bg:C.paper});
      else if(i===1)S(c,{al:{horizontal:'center'},b:box(),bg:C.paper,f:x==='Вс'?{bold:true,color:{argb:C.shu}}:{}});
      else if(i===11)S(c,{al:{horizontal:'center'},b:box(),nf:Z,bg:x?C.erBg:C.paper,f:{bold:true,color:{argb:x?C.shu:C.mu}}});
      else if(i===12)S(c,{al:{horizontal:'center'},b:box(),bg:r.n?C.erBg:C.okBg,f:{bold:true,color:{argb:r.n?C.shu:C.ok}}});
      else S(c,{al:{horizontal:'center'},b:box(),nf:Z,bg:isErr?C.erBg:(row%2?C.zb:C.paper),f:isErr?{bold:true,color:{argb:C.shu}}:{color:{argb:i>=6?C.mu:C.ink}}})});
    ws.getRow(row).height=21;row++});
  /* итого */
  ws.mergeCells(row,1,row,2);const t0=ws.getCell(row,1);t0.value='ИТОГО';
  for(let c=1;c<=N;c++)ws.getCell(row,c).border={top:{style:'medium',color:{argb:C.ai}},bottom:{style:'medium',color:{argb:C.ai}},left:thin(),right:thin()};
  S(t0,{f:{bold:true,color:{argb:'FFFFFFFF'}},bg:C.ai,al:{horizontal:'center'},b:ws.getCell(row,1).border});
  for(let c=3;c<=N;c++){const x=ws.getCell(row,c),a=ws.getCell(hr+1,c).address,b=ws.getCell(row-1,c).address;
    if(c===6){x.value='';S(x,{bg:C.ai,b:x.border});continue}
    if(c===13){x.value=bad+' дн. с замеч.';S(x,{f:{bold:true,color:{argb:'FFFFFFFF'}},bg:bad?C.shu:C.ok,al:{horizontal:'center'},b:x.border});continue}
    x.value={formula:`SUM(${a}:${b})`,result:R.reduce((s,r)=>s+[0,0,r.tot,r.src.R,r.src.P,0,r.nf.length,r.nv.length,r.cntOrg,r.cc.length,r.ab.length+r.oa.length,r.n][c-1],0)};
    S(x,{f:{bold:true,color:{argb:'FFFFFFFF'}},bg:C.ai,al:{horizontal:'center'},b:x.border,nf:Z})}
  ws.getRow(row).height=24;row+=2;

  /* примечания */
  const nt=[];
  const gaps=[];for(let t=Date.parse(D[0]);t<=Date.parse(D[D.length-1]);t+=864e5){const d=new Date(t).toISOString().slice(0,10);if(!dts.has(d))gaps.push(d.slice(8))}
  if(gaps.length)nt.push(['wr','Нет файлов за числа: '+gaps.join(', ')]);
  const one=k=>D.filter(d=>dts.get(d).size<2&&dts.get(d).has(k)).map(d=>d.slice(8));
  if(one('R').length)nt.push(['wr','Только Record (нет Report): '+one('R').join(', ')]);
  if(one('P').length)nt.push(['wr','Только Report (нет Record): '+one('P').join(', ')]);
  const nb=D.filter(d=>!BD.dates.has(d));if(nb.length)nt.push(['wr','Этих чисел нет в Breakdown, присутствие не проверено: '+nb.map(d=>d.slice(8)).join(', ')]);
  nt.push(['',`Допуск ±1 день: отчёт проживания закрывается в 15:00, поэтому питание за день до или после отметки в Breakdown не считается ошибкой. Такие случаи вынесены на лист «Справочно». Там же: исключения по кост-коду, люди из списков «Исключения» и «Не проживающие», а также жители других ВГ.`]);
  nt.push(['','Лист «Замечания» содержит все ошибки одной таблицей: её можно фильтровать по дате, категории, компании и человеку. Отличающиеся символы выделены красным; пробелы показаны точкой (·), пустое значение знаком ∅.']);
  band(ws,row++,N,'Примечания');
  nt.forEach(([k,txt])=>{ws.mergeCells(row,1,row,N);const c=ws.getCell(row,1);c.value=txt;
    for(let i=1;i<=N;i++){ws.getCell(row,i).fill=fill(k?C.wrBg:C.zb);ws.getCell(row,i).border=box()}
    S(c,{f:{size:10.5,color:{argb:k?C.wr:C.mu}},bg:k?C.wrBg:C.zb,al:{wrapText:true,indent:1},b:box()});
    ws.getRow(row).height=Math.max(20,16*Math.ceil(txt.length/150)+4);row++});
  page(ws,0);

  /* === остальные листы === */
  flat(wb,'Замечания','Замечания по сверке',`Период: ${per}   ·   Замечаний: ${err.length}   ·   Фильтры в заголовке таблицы`,err,C.shu,'✓ Замечаний нет: все люди, компании и кост-коды совпали с Breakdown');
  flat(wb,'Справочно','Для справки (не ошибки)',`Допуск ±1 день, исключения, не проживающие, другие ВГ и люди на вахте без питания   ·   Строк: ${inf.length}`,inf,C.kin,'Для справки ничего нет');
  listSheet(wb,'Исключения','Исключения','Есть в Breakdown, а питания быть не должно   ·   Записей: '+EXC.length,EXC,C.ok);
  listSheet(wb,'Не проживающие','Не проживающие','Питаются у нас, но живут не у нас   ·   Записей: '+NRES.length,NRES,C.ok);
  return{wb,D}
}
function listSheet(wb,name,title,sub,A,tab){
  const N=5,ws=wb.addWorksheet(name,{properties:{tabColor:{argb:tab}},views:[{showGridLines:false,state:'frozen',ySplit:4}]});
  ws.columns=[6,38,38,24,56].map(width=>({width}));head(ws,N,title,sub);
  ['№','ФИО','Компания','Кост-код','Комментарий'].forEach((t,i)=>{const c=ws.getCell(4,i+1);c.value=t;S(c,{f:{bold:true,color:{argb:'FFFFFFFF'}},bg:C.ai,al:{horizontal:'center'},b:{top:thin(C.ai),left:thin(C.ai),right:thin(C.ai),bottom:{style:'medium',color:{argb:C.kin}}}})});
  ws.getRow(4).height=26;
  if(!A.length){ws.mergeCells(5,1,5,N);const c=ws.getCell(5,1);c.value='Список пуст';S(c,{f:{color:{argb:C.mu}},al:{horizontal:'center'}});ws.getRow(5).height=26}
  A.forEach((x,i)=>{const r=ws.getRow(5+i),bg=i%2?C.zb:C.paper;
    [i+1,x.n||'(любой человек)',x.o||'—',x.k||'—',x.c||''].forEach((v,j)=>{const c=r.getCell(j+1);c.value=v;S(c,{bg,b:box(),al:{wrapText:true,horizontal:j===0?'center':'left'},f:j===1?{bold:true}:{}})});r.height=22});
  page(ws,4)
}

document.addEventListener('click',async e=>{
  const t=e.target.closest('[data-a="xv"]');if(!t)return;
  if(!window.ExcelJS)return msg('Библиотека ExcelJS не загрузилась. Проверьте интернет и обновите страницу','er');
  if(!MF.size||!BD)return msg('Для экспорта загрузите файлы питания и Breakdown','wr');
  t.disabled=true;
  try{
    const{wb,D}=build(),buf=await wb.xlsx.writeBuffer(),
      a=document.createElement('a');
    a.href=URL.createObjectURL(new Blob([buf],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}));
    a.download=`sverka_${D[0]}_${D[D.length-1]}.xlsx`;document.body.appendChild(a);a.click();
    setTimeout(()=>{URL.revokeObjectURL(a.href);a.remove()},1000);
    msg('Excel сохранён: '+a.download,'ok')
  }catch(x){console.error(x);msg('Не удалось сформировать Excel: '+(x.message||x),'er')}
  t.disabled=false
});
})();
