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
 ex :{t:'Исключение',              fg:'FF3B7556',bg:'FFE3F1E9',d:'В Breakdown на вахте, а питания нет. Человек из списка «Исключения», поэтому не попадает в строку «В Breakdown, питания нет»'},
 xn :{t:'Исключение по имени',    fg:'FF3B7556',bg:'FFE3F1E9',d:'Имя записано иначе, чем в Breakdown, но это различие принято в «Исключениях»'},
 xo :{t:'Исключение по компании', fg:'FF3B7556',bg:'FFE3F1E9',d:'Компания не совпала с Breakdown, но для этого человека принята в «Исключениях»'},
 xc :{t:'Исключение по кост-коду',fg:'FF3B7556',bg:'FFE3F1E9',d:'Кост-код в файле питания не совпал с Breakdown, но принят по списку «Исключения»'},
 tol:{t:'Допуск ±1 день',         fg:'FF666A72',bg:'FFEFEDE6',d:'Принято по допуску: отчёт проживания закрывается в 15:00 (для справки)'},
 nm :{t:'В Breakdown, питания нет',fg:'FF666A72',bg:'FFEFEDE6',d:'Человек на вахте по Breakdown, а в файлах питания его нет (для справки)'}};
const ORD=['nf','nv','org','cc','ab','oa','ox','nr','xn','xo','xc','ex','tol','nm'],INFO=['ox','nr','xn','xo','xc','ex','tol','nm'];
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
      note:'Если это одна и та же компания, на сайте нажмите «Считать одинаковыми». Если компании разные, но для человека так и должно быть, нажмите «В исключения»'})));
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
      inf.push({dt:r.dt,cat:'ex',nm:x.k,s:'—',o:l.o||'',c:l.c||'',field:'Присутствие',a:'Питания в файлах нет',b:'На вахте (единица)',nd:1,note:'Исключение'+(x.e.c?': '+x.e.c:': не показывать в «питания нет»')})});
    r.xn.forEach(x=>inf.push({...base('xn',x.p),field:'Имя',a:x.p.nm,b:bconv(x.k),note:'Исключение: '+(x.e.c||'написание имени принято')}));
    r.xo.forEach(x=>inf.push({...base('xo',x.p),field:'Компания',a:x.p.o,b:x.bs.join(' / '),note:'Исключение: '+(x.e.c||'компания принята для этого человека')}));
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
  ['nf','nv','org','cc','ab','oa','ox','nr','xn','xo','xc','ex','tol','nm'].forEach(k=>{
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
  nt.push(['',`Допуск ±1 день: отчёт проживания закрывается в 15:00, поэтому питание за день до или после отметки в Breakdown не считается ошибкой. Такие случаи вынесены на лист «Справочно». Там же: принятые исключения (имя, компания, кост-код), люди из списка «Не проживающие», а также жители других ВГ.`]);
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
  listSheet(wb,'Исключения','Исключения','В Breakdown записано иначе, чем в питании, но это допустимо   ·   Записей: '+EXC.length,EXC,C.ok,exWhat);
  listSheet(wb,'Не проживающие','Не проживающие','Питаются у нас, но живут не у нас   ·   Записей: '+NRES.length,NRES,C.ok);
  return{wb,D}
}
function listSheet(wb,name,title,sub,A,tab,what){
  const N=what?6:5,ws=wb.addWorksheet(name,{properties:{tabColor:{argb:tab}},views:[{showGridLines:false,state:'frozen',ySplit:4}]});
  ws.columns=[6,38,38,24,...(what?[48]:[]),56].map(width=>({width}));head(ws,N,title,sub);
  ['№','ФИО','Компания','Кост-код',...(what?['Что принято']:[]),'Комментарий'].forEach((t,i)=>{const c=ws.getCell(4,i+1);c.value=t;S(c,{f:{bold:true,color:{argb:'FFFFFFFF'}},bg:C.ai,al:{horizontal:'center'},b:{top:thin(C.ai),left:thin(C.ai),right:thin(C.ai),bottom:{style:'medium',color:{argb:C.kin}}}})});
  ws.getRow(4).height=26;
  if(!A.length){ws.mergeCells(5,1,5,N);const c=ws.getCell(5,1);c.value='Список пуст';S(c,{f:{color:{argb:C.mu}},al:{horizontal:'center'}});ws.getRow(5).height=26}
  A.forEach((x,i)=>{const r=ws.getRow(5+i),bg=i%2?C.zb:C.paper;
    [i+1,x.n||'(любой человек)',x.o||'—',x.k||'—',...(what?[what(x)]:[]),x.c||''].forEach((v,j)=>{const c=r.getCell(j+1);c.value=v;S(c,{bg,b:box(),al:{wrapText:true,horizontal:j===0?'center':'left'},f:j===1?{bold:true}:{}})});r.height=22});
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

/* ====================================================================================
   Экспорт «Сводки по компаниям» в оформленный Excel (ExcelJS).
   Данные берутся из подраздела «По компаниям» сводной (window._COX, его заполняет app.js).
   Листы: «Сводка» (итоги и доли по компаниям), «По дням» (тепловая карта компаний по числам),
          «Детально» (таблица по дням для каждой компании, со ссылками туда и обратно).
   ==================================================================================== */
(()=>{
const P={navy:'FF14284B',blue:'FF1D5FD0',blue2:'FF164CA8',lb:'FFE8F0FD',lb2:'FFD3E2FA',steel:'FFD8DFEA',ink:'FF1A2433',mu:'FF5A6A80',white:'FFFFFFFF',
  zb:'FFF6F8FB',red:'FFC9302C',redBg:'FFFDECEB',grey:'FFE6EAF0',greyTx:'FF8A97A8',soft:'FFB9CAEB'};
const F=(o={})=>({name:'Calibri',size:11,color:{argb:P.ink},...o});
const fl=c=>({type:'pattern',pattern:'solid',fgColor:{argb:c}});
const ln=c=>({style:'thin',color:{argb:c||P.steel}}),bx=c=>({top:ln(c),left:ln(c),bottom:ln(c),right:ln(c)});
const NF='#,##0;-#,##0;"–"',NF0='#,##0;-#,##0;;@';
const col=n=>{let s='';while(n>0){const m=(n-1)%26;s=String.fromCharCode(65+m)+s;n=Math.floor((n-1)/26)}return s};
const cap=s=>s.charAt(0).toUpperCase()+s.slice(1);
const put=(c,v,o={})=>{c.value=v;c.font=F(o.f);if(o.bg)c.fill=fl(o.bg);c.alignment={vertical:'middle',...(o.al||{})};if(o.b)c.border=o.b;if(o.nf)c.numFmt=o.nf;return c};

function setup(ws,titleRow){
  ws.pageSetup={orientation:'landscape',paperSize:9,fitToPage:true,fitToWidth:1,fitToHeight:0,margins:{left:.4,right:.4,top:.5,bottom:.6,header:.3,footer:.3}};
  if(titleRow)ws.pageSetup.printTitlesRow=titleRow;
  ws.headerFooter={oddFooter:'&L&8Сводка по компаниям&R&8Страница &P из &N'}
}
/* верхняя плашка листа */
function band(ws,n,title,sub){
  ws.mergeCells(1,1,1,n);ws.mergeCells(2,1,2,n);
  for(let c=1;c<=n;c++){ws.getCell(1,c).fill=fl(P.navy);ws.getCell(2,c).fill=fl(P.navy);ws.getCell(3,c).fill=fl(P.blue)}
  put(ws.getCell(1,1),title,{f:{size:22,bold:true,color:{argb:P.white}},al:{indent:1}});
  put(ws.getCell(2,1),sub,{f:{size:11.5,color:{argb:P.soft}},al:{indent:1}});
  ws.getRow(1).height=38;ws.getRow(2).height=24;ws.getRow(3).height=4
}
const cf=(ws,ref,hi)=>{try{ws.addConditionalFormatting({ref,rules:[{type:'colorScale',cfvo:[{type:'num',value:0},{type:'max'}],color:[{argb:'FFFFFFFF'},{argb:hi||'FF8DB8F2'}]}]})}catch(e){}};

function build(X,wb0){
  const{all,RW,SH,SM,Y,M,nd,name,ms,have,haveDays}=X,K=RW.map(r=>r[0]),hasD=new Set(haveDays),
    mn=cap(new Date(Y,M-1,1).toLocaleString('ru',{month:'long'})),
    now=new Date().toLocaleString('ru',{day:'2-digit',month:'2-digit',year:'numeric',hour:'2-digit',minute:'2-digit'}),
    sub=`${name}  ·  ${mn} ${Y}  ·  данные за ${have} из ${ms} сохранённых дней  ·  сформировано ${now}`,
    I=[...Array(nd)].map((_,i)=>i+1),dk=i=>`${SM}-${String(i).padStart(2,'0')}`,sun=i=>new Date(Y,M-1,i).getDay()===0,
    WD=['Вс','Пн','Вт','Ср','Чт','Пт','Сб'],wdn=i=>WD[new Date(Y,M-1,i).getDay()],
    dayTot=(e,i)=>{const o=e.days[dk(i)];return o?K.reduce((a,k)=>a+(o[k]||0),0):0},
    H=K.length+4,rowOf=i=>6+i*H;
  const wb=wb0||new ExcelJS.Workbook();if(!wb0){wb.creator='Проверка отчётов по питанию';wb.created=new Date();wb.title=`Сводка по компаниям, ${name}, ${mn} ${Y}`}

  /* ------------------------------ лист «Сводка» ------------------------------ */
  {const N=2+K.length+3,ws=wb.addWorksheet('Сводка',{properties:{tabColor:{argb:P.blue}},views:[{showGridLines:false,state:'frozen',ySplit:7}]});
   [6,46,...K.map(()=>13),13,9,10].forEach((w,i)=>{ws.getColumn(i+1).width=w});
   band(ws,N,'Сводка по компаниям',sub);ws.getRow(4).height=8;
   const total=all.reduce((a,e)=>a+e.sum,0),lead=all[0],
     tiles=[[1,2,'КОМПАНИЙ',String(all.length)],[3,5,'ВСЕГО ПРИЁМОВ ПИЩИ',total.toLocaleString('ru')],[6,7,'ДНЕЙ С ДАННЫМИ',`${have} из ${ms}`],[8,N,'ЛИДЕР МЕСЯЦА',lead.name]];
   tiles.forEach(([a,b,lab,val],i)=>{ws.mergeCells(5,a,5,b);for(let c=a;c<=b;c++){const x=ws.getCell(5,c);x.fill=fl(i%2?P.lb:P.lb);x.border={top:ln(P.blue),bottom:ln(P.steel),left:c===a?ln(P.steel):undefined,right:c===b?ln(P.steel):undefined}}
     const x=ws.getCell(5,a);x.value={richText:[{text:lab+'\n',font:F({size:9,bold:true,color:{argb:P.mu}})},{text:val,font:F({size:i===3?13:20,bold:true,color:{argb:P.navy}})}]};x.alignment={vertical:'middle',horizontal:'left',indent:1,wrapText:true}});
   ws.getRow(5).height=54;ws.getRow(6).height=8;
   const HR=7,hdr=['№','Компания',...K.map(k=>SH[k]),'Всего','Дней','Доля'];
   hdr.forEach((h,i)=>{put(ws.getCell(HR,i+1),h,{f:{bold:true,color:{argb:P.white}},bg:i>=2&&i<2+K.length?P.blue:P.navy,al:{horizontal:i===1?'left':'center',indent:i===1?1:0,wrapText:true},b:bx(P.navy)})});ws.getRow(HR).height=30;
   const r0=HR+1,rT=r0+all.length,cT=2+K.length+1,cD=cT+1,cS=cT+2,lastK=col(2+K.length);
   all.forEach((e,i)=>{const r=r0+i,bg=i%2?P.zb:P.white,row=ws.getRow(r);row.height=21;
     put(ws.getCell(r,1),i+1,{f:{color:{argb:P.mu}},bg,al:{horizontal:'center'},b:bx()});
     put(ws.getCell(r,2),{text:e.name,hyperlink:`#'Детально'!A${rowOf(i)}`,tooltip:'Открыть таблицу по дням'},{f:{bold:true,underline:true,color:{argb:P.blue2}},bg,al:{indent:1},b:bx()});
     K.forEach((k,j)=>put(ws.getCell(r,3+j),e.tot[k]||0,{bg,al:{horizontal:'center'},b:bx(),nf:NF}));
     put(ws.getCell(r,cT),{formula:`SUM(C${r}:${lastK}${r})`,result:e.sum},{f:{bold:true},bg,al:{horizontal:'center'},b:bx(),nf:NF});
     put(ws.getCell(r,cD),Object.keys(e.days).length,{bg,al:{horizontal:'center'},b:bx(),nf:NF});
     put(ws.getCell(r,cS),{formula:`${col(cT)}${r}/${col(cT)}$${rT}`,result:total?e.sum/total:0},{bg,al:{horizontal:'center'},b:bx(),nf:'0.0%'})});
   cf(ws,`${col(cT)}${r0}:${col(cT)}${rT-1}`);
   put(ws.getCell(rT,1),'',{bg:P.navy,b:bx(P.navy)});put(ws.getCell(rT,2),'Итого по компаниям',{f:{bold:true,size:12,color:{argb:P.white}},bg:P.navy,al:{indent:1},b:bx(P.navy)});
   K.forEach((k,j)=>{const L=col(3+j);put(ws.getCell(rT,3+j),{formula:`SUM(${L}${r0}:${L}${rT-1})`,result:all.reduce((a,e)=>a+(e.tot[k]||0),0)},{f:{bold:true,color:{argb:P.white}},bg:P.navy,al:{horizontal:'center'},b:bx(P.navy),nf:NF})});
   put(ws.getCell(rT,cT),{formula:`SUM(${col(cT)}${r0}:${col(cT)}${rT-1})`,result:total},{f:{bold:true,size:12,color:{argb:P.white}},bg:P.navy,al:{horizontal:'center'},b:bx(P.navy),nf:NF});
   put(ws.getCell(rT,cD),'',{bg:P.navy,b:bx(P.navy)});put(ws.getCell(rT,cS),{formula:`SUM(${col(cS)}${r0}:${col(cS)}${rT-1})`,result:total?1:0},{f:{bold:true,color:{argb:P.white}},bg:P.navy,al:{horizontal:'center'},b:bx(P.navy),nf:'0.0%'});ws.getRow(rT).height=26;
   ws.autoFilter={from:{row:HR,column:1},to:{row:HR,column:N}};
   const notes=['Как пользоваться файлом','Нажмите на название компании, чтобы перейти к её таблице по дням на листе «Детально».','Лист «По дням» показывает приёмы пищи каждой компании по числам месяца: чем темнее ячейка, тем больше.','Цифры берутся из сохранённых дней сводной. Если в шапке указано меньше дней, чем сохранено, остальные дни нужно сохранить заново на вкладке «Проверка».'];
   notes.forEach((t,i)=>{const r=rT+2+i;ws.mergeCells(r,1,r,N);put(ws.getCell(r,1),t,{f:i?{color:{argb:P.mu},size:10.5}:{bold:true,color:{argb:P.navy}},al:{indent:1,wrapText:true}});ws.getRow(r).height=i?20:22});
   setup(ws,`${HR}:${HR}`)}

  /* ------------------------------ лист «По дням» ------------------------------ */
  {const N=2+nd+1,ws=wb.addWorksheet('По дням',{properties:{tabColor:{argb:'FF0F766E'}},views:[{showGridLines:false,state:'frozen',xSplit:2,ySplit:6}]});
   [5,42,...I.map(()=>5.6),9].forEach((w,i)=>{ws.getColumn(i+1).width=w});
   band(ws,N,'Приёмы пищи по дням',sub);ws.getRow(4).height=8;
   ws.mergeCells(5,1,6,1);ws.mergeCells(5,2,6,2);
   put(ws.getCell(5,1),'№',{f:{bold:true,color:{argb:P.white}},bg:P.navy,al:{horizontal:'center'},b:bx(P.navy)});ws.getCell(6,1).fill=fl(P.navy);
   put(ws.getCell(5,2),'Компания',{f:{bold:true,color:{argb:P.white}},bg:P.navy,al:{indent:1},b:bx(P.navy)});ws.getCell(6,2).fill=fl(P.navy);
   I.forEach((i,j)=>{const nod=!hasD.has(dk(i)),su=sun(i),a=ws.getCell(5,3+j),b=ws.getCell(6,3+j),bg=nod?P.grey:su?P.redBg:P.navy,fc=nod?P.greyTx:su?P.red:P.white;
     put(a,i,{f:{bold:true,color:{argb:fc}},bg,al:{horizontal:'center'},b:bx(P.navy)});put(b,wdn(i),{f:{size:9,color:{argb:fc}},bg,al:{horizontal:'center'},b:bx(P.navy)})});
   ws.mergeCells(5,N,6,N);put(ws.getCell(5,N),'Σ',{f:{bold:true,size:12,color:{argb:P.white}},bg:P.blue,al:{horizontal:'center'},b:bx(P.navy)});ws.getCell(6,N).fill=fl(P.blue);
   ws.getRow(5).height=22;ws.getRow(6).height=16;
   const r0=7,rT=r0+all.length,lastD=col(2+nd);
   all.forEach((e,i)=>{const r=r0+i,bg=i%2?P.zb:P.white;ws.getRow(r).height=20;
     put(ws.getCell(r,1),i+1,{f:{color:{argb:P.mu}},bg,al:{horizontal:'center'},b:bx()});
     put(ws.getCell(r,2),{text:e.name,hyperlink:`#'Детально'!A${rowOf(i)}`,tooltip:'Открыть таблицу по дням'},{f:{bold:true,underline:true,color:{argb:P.blue2}},bg,al:{indent:1},b:bx()});
     I.forEach((d,j)=>{const nod=!hasD.has(dk(d));put(ws.getCell(r,3+j),nod?null:dayTot(e,d),{bg:nod?P.grey:bg,f:{size:10},al:{horizontal:'center'},b:bx(),nf:NF0})});
     put(ws.getCell(r,N),{formula:`SUM(C${r}:${lastD}${r})`,result:e.sum},{f:{bold:true},bg:P.lb,al:{horizontal:'center'},b:bx(),nf:NF})});
   cf(ws,`C${r0}:${lastD}${rT-1}`,'FF6FA8F0');
   put(ws.getCell(rT,1),'',{bg:P.navy,b:bx(P.navy)});put(ws.getCell(rT,2),'Итого за день',{f:{bold:true,size:12,color:{argb:P.white}},bg:P.navy,al:{indent:1},b:bx(P.navy)});
   I.forEach((d,j)=>{const L=col(3+j),nod=!hasD.has(dk(d)),tv=all.reduce((a,e)=>a+dayTot(e,d),0);put(ws.getCell(rT,3+j),{formula:`SUM(${L}${r0}:${L}${rT-1})`,result:tv},{f:{bold:true,size:10,color:{argb:nod?P.greyTx:P.white}},bg:nod?P.grey:P.navy,al:{horizontal:'center'},b:bx(P.navy),nf:NF0})});
   put(ws.getCell(rT,N),{formula:`SUM(${col(N)}${r0}:${col(N)}${rT-1})`,result:all.reduce((a,e)=>a+e.sum,0)},{f:{bold:true,size:12,color:{argb:P.white}},bg:P.blue,al:{horizontal:'center'},b:bx(P.navy),nf:NF});ws.getRow(rT).height=26;
   const lg=rT+2;ws.mergeCells(lg,1,lg,N);put(ws.getCell(lg,1),'Красным отмечены воскресенья. Серым отмечены числа, за которые в сводной нет сохранённых данных по компаниям.',{f:{color:{argb:P.mu},size:10.5},al:{indent:1}});
   setup(ws,'5:6')}

  /* ------------------------------ лист «Детально» ------------------------------ */
  {const N=1+nd+1,ws=wb.addWorksheet('Детально',{properties:{tabColor:{argb:'FF5B4FC4'}},views:[{showGridLines:false,state:'frozen',xSplit:1}]});
   [24,...I.map(()=>5.6),9].forEach((w,i)=>{ws.getColumn(i+1).width=w});
   band(ws,N,'Таблицы компаний по дням',sub);ws.getRow(4).height=8;
   ws.mergeCells(5,1,5,N);put(ws.getCell(5,1),'Каждая компания в своём блоке. Кнопка «↑ К списку» возвращает на лист «Сводка».',{f:{color:{argb:P.mu},size:10.5},al:{indent:1}});
   all.forEach((e,i)=>{const r=rowOf(i);
     ws.mergeCells(r,1,r,N-5);ws.mergeCells(r,N-4,r,N-2);ws.mergeCells(r,N-1,r,N);
     for(let c=1;c<=N;c++)ws.getCell(r,c).fill=fl(P.blue);
     put(ws.getCell(r,1),`${i+1}. ${e.name}`,{f:{bold:true,size:13,color:{argb:P.white}},bg:P.blue,al:{indent:1}});
     put(ws.getCell(r,N-4),{text:'↑ К списку',hyperlink:`#'Сводка'!A8`,tooltip:'Вернуться к списку компаний'},{f:{size:10.5,underline:true,color:{argb:'FFD3E2FA'}},bg:P.blue,al:{horizontal:'center'}});
     put(ws.getCell(r,N-1),`Σ ${e.sum.toLocaleString('ru')}`,{f:{bold:true,size:12,color:{argb:P.white}},bg:P.blue,al:{horizontal:'center'}});ws.getRow(r).height=26;
     const h=r+1;put(ws.getCell(h,1),'Показатель',{f:{bold:true,color:{argb:P.navy}},bg:P.lb2,al:{indent:1},b:bx(P.steel)});
     I.forEach((d,j)=>{const nod=!hasD.has(dk(d)),su=sun(d);put(ws.getCell(h,2+j),d,{f:{bold:true,size:10,color:{argb:nod?P.greyTx:su?P.red:P.navy}},bg:nod?P.grey:su?P.redBg:P.lb2,al:{horizontal:'center'},b:bx(P.steel)})});
     put(ws.getCell(h,N),'Σ',{f:{bold:true,color:{argb:P.navy}},bg:P.lb2,al:{horizontal:'center'},b:bx(P.steel)});
     K.forEach((k,x)=>{const rr=h+1+x,bg=x%2?P.zb:P.white;put(ws.getCell(rr,1),SH[k],{f:{bold:true},bg,al:{indent:1},b:bx()});
       I.forEach((d,j)=>{const o=e.days[dk(d)],nod=!hasD.has(dk(d));put(ws.getCell(rr,2+j),nod?null:(o?o[k]||0:0),{f:{size:10},bg:nod?P.grey:bg,al:{horizontal:'center'},b:bx(),nf:NF0})});
       put(ws.getCell(rr,N),{formula:`SUM(B${rr}:${col(1+nd)}${rr})`,result:e.tot[k]||0},{f:{bold:true},bg:P.lb,al:{horizontal:'center'},b:bx(),nf:NF})});
     const t=h+1+K.length;put(ws.getCell(t,1),'Всего',{f:{bold:true,color:{argb:P.navy}},bg:P.lb2,al:{indent:1},b:bx(P.steel)});
     I.forEach((d,j)=>{const L=col(2+j);put(ws.getCell(t,2+j),{formula:`SUM(${L}${h+1}:${L}${t-1})`,result:dayTot(e,d)},{f:{bold:true,size:10,color:{argb:P.navy}},bg:P.lb2,al:{horizontal:'center'},b:bx(P.steel),nf:NF0})});
     put(ws.getCell(t,N),{formula:`SUM(${col(N)}${h+1}:${col(N)}${t-1})`,result:e.sum},{f:{bold:true,size:12,color:{argb:P.white}},bg:P.blue,al:{horizontal:'center'},b:bx(P.blue),nf:NF});ws.getRow(t).height=22})
   ;setup(ws)}
  return wb
}

document.addEventListener('click',async e=>{
  const t=e.target.closest('[data-a="xco"]');if(!t)return;
  if(!window.ExcelJS)return msg('Библиотека ExcelJS не загрузилась. Проверьте интернет и обновите страницу','er');
  const X=(window._COX||{})[CAMPS[+t.dataset.i].id];
  if(!X||!X.all||!X.all.length)return msg('Нет данных по компаниям для экспорта','wr');
  t.disabled=true;
  try{
    const wb=build(X),buf=await wb.xlsx.writeBuffer(),a=document.createElement('a');
    a.href=URL.createObjectURL(new Blob([buf],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}));
    a.download=`Svodka_po_kompaniyam_${X.name.replace(/\s+/g,'_')}_${X.SM}.xlsx`;document.body.appendChild(a);a.click();
    setTimeout(()=>{URL.revokeObjectURL(a.href);a.remove()},1000);
    msg('Excel сохранён: '+a.download,'ok')
  }catch(x){console.error(x);msg('Не удалось сформировать Excel: '+(x.message||x),'er')}
  t.disabled=false
});
window.buildCompaniesWorkbook=build;
})();

/* ====================================================================================
   Экспорт ВСЕЙ сводной (кнопка «Экспорт всей сводной в Excel») в оформленный Excel.
   Данные: window._SMX[городок] (его заполняет renderSum в app.js).
   Лист «Сводная»: Contractors, KAL, KAL + Contractors и, если сохранены, Record, Report, Record + Report.
   Если по компаниям есть данные, в книгу добавляются листы «Сводка», «По дням», «Детально».
   ==================================================================================== */
(()=>{
const P={navy:'FF14284B',blue:'FF1D5FD0',teal:'FF0F766E',slate:'FF334155',lb:'FFE8F0FD',steel:'FFD8DFEA',ink:'FF1A2433',mu:'FF5A6A80',white:'FFFFFFFF',
  zb:'FFF6F8FB',red:'FFC9302C',redBg:'FFFDECEB',soft:'FFB9CAEB'};
const F=(o={})=>({name:'Calibri',size:11,color:{argb:P.ink},...o});
const fl=c=>({type:'pattern',pattern:'solid',fgColor:{argb:c}});
const ln=c=>({style:'thin',color:{argb:c||P.steel}}),bx=c=>({top:ln(c),left:ln(c),bottom:ln(c),right:ln(c)});
const NF='#,##0;-#,##0;"–"';
const col=n=>{let s='';while(n>0){const m=(n-1)%26;s=String.fromCharCode(65+m)+s;n=Math.floor((n-1)/26)}return s};
const cap=s=>s.charAt(0).toUpperCase()+s.slice(1);
const put=(c,v,o={})=>{c.value=v;c.font=F(o.f);if(o.bg)c.fill=fl(o.bg);c.alignment={vertical:'middle',...(o.al||{})};if(o.b)c.border=o.b;if(o.nf)c.numFmt=o.nf;return c};
const SHORT={b:'Завтрак',t:'Takeaway',l:'Обед',d:'Ужин',nl:'Ночной обед',p:'Packed'};

/* данные по компаниям из сохранённых дней (так же, как подраздел «По компаниям») */
function companyX(X){
  const{SUM,RW,SM,Y,M,nd,name}=X,ms=Object.keys(SUM).filter(d=>d.startsWith(SM)).sort(),have=ms.filter(d=>(SUM[d].co||[]).length),CO=new Map();
  have.forEach(d=>SUM[d].co.forEach(r=>{const k=nk(r.n);let e=CO.get(k);if(!e)CO.set(k,e={k,name:r.n,days:{},tot:{}});const o=e.days[d]||(e.days[d]={});RW.forEach(([x])=>{o[x]=(o[x]||0)+(r[x]||0);e.tot[x]=(e.tot[x]||0)+(r[x]||0)})}));
  const all=[...CO.values()].map(e=>(e.sum=RW.reduce((a,[x])=>a+(e.tot[x]||0),0),e)).sort((a,b)=>b.sum-a.sum||a.name.localeCompare(b.name,'ru'));
  return all.length?{all,RW,SH:SHORT,SM,Y,M,nd,name,ms:ms.length,have:have.length,haveDays:have}:null
}

function build(X){
  const{SUM,RW,SM,Y,M,nd,name}=X,I=[...Array(nd)].map((_,i)=>i+1),dk=i=>`${SM}-${String(i).padStart(2,'0')}`,sun=i=>new Date(Y,M-1,i).getDay()===0,
    WD=['Вс','Пн','Вт','Ср','Чт','Пт','Сб'],wdn=i=>WD[new Date(Y,M-1,i).getDay()],
    mn=cap(new Date(Y,M-1,1).toLocaleString('ru',{month:'long'})),mne=new Date(Y,M-1,1).toLocaleString('en',{month:'long'}),
    ds=Object.keys(SUM).filter(d=>d.startsWith(SM)).sort();
  if(!ds.length)throw new Error('за выбранный месяц нет сохранённых дней');
  const now=new Date().toLocaleString('ru',{day:'2-digit',month:'2-digit',year:'numeric',hour:'2-digit',minute:'2-digit'}),
    sub=`${name}  ·  ${mn} ${Y}  ·  сохранено дней: ${ds.length}  ·  сформировано ${now}`;
  const wb=new ExcelJS.Workbook();wb.creator='Проверка отчётов по питанию';wb.created=new Date();wb.title=`Сводная, ${name}, ${mn} ${Y}`;
  const N=nd+2,ws=wb.addWorksheet('Сводная',{properties:{tabColor:{argb:P.blue}},views:[{showGridLines:false,state:'frozen',xSplit:1,ySplit:3}]});
  [30,...I.map(()=>5.4),9].forEach((w,i)=>{ws.getColumn(i+1).width=w});
  ws.mergeCells(1,1,1,N);ws.mergeCells(2,1,2,N);
  for(let c=1;c<=N;c++){ws.getCell(1,c).fill=fl(P.navy);ws.getCell(2,c).fill=fl(P.navy);ws.getCell(3,c).fill=fl(P.blue)}
  put(ws.getCell(1,1),`Сводная по питанию: ${name}`,{f:{size:22,bold:true,color:{argb:P.white}},al:{indent:1}});
  put(ws.getCell(2,1),sub,{f:{size:11.5,color:{argb:P.soft}},al:{indent:1}});
  ws.getRow(1).height=38;ws.getRow(2).height=24;ws.getRow(3).height=4;
  let row=5;
  const section=t=>{ws.mergeCells(row,1,row,N);put(ws.getCell(row,1),t,{f:{bold:true,size:14,color:{argb:P.navy}},al:{indent:1}});
    for(let c=1;c<=N;c++)ws.getCell(row,c).border={bottom:{style:'medium',color:{argb:P.blue}}};ws.getRow(row).height=26;row+=2};
  const block=(ttl,get,color)=>{
    ws.mergeCells(row,1,row,N);for(let c=1;c<=N;c++)ws.getCell(row,c).fill=fl(color);
    put(ws.getCell(row,1),`${ttl} ${mne} ${Y} ${name}`,{f:{bold:true,size:13,color:{argb:P.white}},bg:color,al:{indent:1}});ws.getRow(row).height=24;row++;
    const hr=row;put(ws.getCell(hr,1),'Date',{f:{bold:true,color:{argb:P.navy}},bg:P.lb,al:{indent:1},b:bx()});
    I.forEach((d,j)=>{const su=sun(d);put(ws.getCell(hr,2+j),d,{f:{bold:true,size:10,color:{argb:su?P.red:P.navy}},bg:su?P.redBg:P.lb,al:{horizontal:'center'},b:bx()})});
    put(ws.getCell(hr,N),'Σ',{f:{bold:true,color:{argb:P.navy}},bg:P.lb,al:{horizontal:'center'},b:bx()});row++;
    const G=I.map(d=>get(dk(d))),f=row;
    RW.forEach(([k,n],x)=>{const r=row,bg=x%2?P.zb:P.white;put(ws.getCell(r,1),n,{f:{bold:true},bg,al:{indent:1},b:bx()});let rs=0;
      I.forEach((d,j)=>{const g=G[j],v=g?(g[k]||0):null;rs+=v||0;const sd=k==='d'&&sun(d);put(ws.getCell(r,2+j),v,{f:{size:10,color:{argb:sd?P.red:P.ink},bold:sd},bg:sd?P.redBg:bg,al:{horizontal:'center'},b:bx(),nf:NF})});
      put(ws.getCell(r,N),{formula:`SUM(B${r}:${col(1+nd)}${r})`,result:rs},{f:{bold:true},bg:P.lb,al:{horizontal:'center'},b:bx(),nf:NF});row++});
    const l=row-1,t=row;put(ws.getCell(t,1),'TOTAL',{f:{bold:true,color:{argb:P.white}},bg:color,al:{indent:1},b:bx(color)});let gt=0;
    I.forEach((d,j)=>{const g=G[j],v=g?RW.reduce((a,[k])=>a+(g[k]||0),0):0;gt+=v;const L=col(2+j);put(ws.getCell(t,2+j),{formula:`SUM(${L}${f}:${L}${l})`,result:v},{f:{bold:true,size:10,color:{argb:P.white}},bg:color,al:{horizontal:'center'},b:bx(color),nf:NF})});
    put(ws.getCell(t,N),{formula:`SUM(${col(N)}${f}:${col(N)}${l})`,result:gt},{f:{bold:true,size:12,color:{argb:P.white}},bg:color,al:{horizontal:'center'},b:bx(color),nf:NF});ws.getRow(t).height=22;row+=2};
  const sm=(a,b)=>RW.reduce((o,[k])=>(o[k]=((a||{})[k]||0)+((b||{})[k]||0),o),{});
  section('Суммарная таблица');
  block('Contractors',d=>SUM[d]&&SUM[d].con,P.blue);
  block('KAL',d=>SUM[d]&&SUM[d].kal,P.teal);
  block('KAL + Contractors',d=>SUM[d]&&sm(SUM[d].kal,SUM[d].con),P.slate);
  if(ds.some(d=>SUM[d].rec||SUM[d].rep)){
    section('Сводка по файлам Record и Report');
    block('Record',d=>SUM[d]&&SUM[d].rec,P.blue);
    block('Report',d=>SUM[d]&&SUM[d].rep,P.teal);
    block('Record + Report',d=>SUM[d]&&(SUM[d].rec||SUM[d].rep)&&sm(SUM[d].rec,SUM[d].rep),P.slate)}
  ws.mergeCells(row,1,row,N);put(ws.getCell(row,1),'Красным отмечены воскресенья (ужин). Пустые ячейки: за это число нет сохранённых данных.',{f:{color:{argb:P.mu},size:10.5},al:{indent:1}});
  ws.pageSetup={orientation:'landscape',paperSize:9,fitToPage:true,fitToWidth:1,fitToHeight:0,margins:{left:.4,right:.4,top:.5,bottom:.6,header:.3,footer:.3}};
  ws.headerFooter={oddFooter:'&L&8Сводная по питанию&R&8Страница &P из &N'};
  const cx=companyX(X);if(cx&&window.buildCompaniesWorkbook)window.buildCompaniesWorkbook(cx,wb);
  return{wb,hasCo:!!cx}
}

document.addEventListener('click',async e=>{
  const t=e.target.closest('[data-a="xsum"]');if(!t)return;
  if(!window.ExcelJS)return msg('Библиотека ExcelJS не загрузилась. Проверьте интернет и обновите страницу','er');
  const X=(window._SMX||{})[CAMPS[+t.dataset.i].id];
  if(!X)return msg('В сводной нет данных для экспорта','wr');
  t.disabled=true;
  try{
    const{wb,hasCo}=build(X),buf=await wb.xlsx.writeBuffer(),a=document.createElement('a');
    a.href=URL.createObjectURL(new Blob([buf],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}));
    a.download=`Svodnaya_${X.name.replace(/\s+/g,'_')}_${X.SM}.xlsx`;document.body.appendChild(a);a.click();
    setTimeout(()=>{URL.revokeObjectURL(a.href);a.remove()},1000);
    msg('Excel сохранён: '+a.download+(hasCo?'':'. Данных по компаниям за этот месяц нет, листы по компаниям не добавлены'),'ok')
  }catch(x){console.error(x);msg('Не удалось сформировать Excel: '+(x.message||x),'er')}
  t.disabled=false
});
})();
