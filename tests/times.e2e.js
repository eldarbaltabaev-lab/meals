/* Report: «Out of time» по времени, ночной обед Турана, заголовки столбцов. Данные вымышленные.
   Запуск: node tests/times.e2e.js (рядом нужны папки «Главной» и camp_turan с библиотекой Excel) */
const L = require('../../eldarbaltabaev-lab.github.io/tests/lib.js');
const XL = L.XL,
  CO = [
    ['TOO PRIMER SERVICE', '03-1-02-00001-26'],
    ['TOO OBRAZETS STROY', '03-1-02-00002-26'],
  ];
let ok = 0,
  bad = 0;
const t = (n, c, x) => {
  if (c) ok++;
  else bad++;
  console.log((c ? '✓ ' : '✗ ') + n + (c || x === undefined ? '' : ' → ' + JSON.stringify(x).slice(0, 700)));
};
const BASE = ['1.Breakfast', '2.Lunch', '3.Dinner', '5.Out of time'];
/* people: строки ячеек приёмов. cell 'num' — время числом с форматом, как в настоящем Excel. merged — Total уже с разложенным «Out of time» */
const file = (people, { H = BASE, cell = 'str', name = 'Full Name', nb = true, total } = {}) => {
  const A = [[name, 'Organization', 'Cost Code', 'Date', 'Nb Meals', ...H]],
    w = H.length,
    L1 = people.map((m, i) => ({ c: CO[i % 2], m })),
    cnt = (x) => x.filter((v) => v !== '').length,
    sum = (X) => (total ? total(X) : Array.from({ length: w }, (_, j) => X.filter((x) => x.m[j] !== '').length));
  let n = 0;
  CO.forEach((c) => {
    const G = L1.filter((x) => x.c === c);
    if (!G.length) return;
    G.forEach((x) => A.push([`Testov Chelovek${String.fromCharCode(65 + n++)}`, ...c, '05.12.2026', nb ? cnt(x.m) : '', ...x.m]));
    A.push([c[0], 'Total', '', '', G.reduce((a, x) => a + cnt(x.m), 0), ...sum(G)]);
  });
  A.push(['', 'Grand Total', '', '', L1.reduce((a, x) => a + cnt(x.m), 0), ...sum(L1)]);
  const ws = XL.utils.aoa_to_sheet(A);
  if (cell === 'num')
    for (const k in ws)
      if (ws[k].t === 's' && /^\d\d:\d\d(:\d\d)?$/.test(ws[k].v)) {
        const [h, m, s] = ws[k].v.split(':').map(Number);
        ws[k] = { t: 'n', v: (h * 3600 + m * 60 + (s || 0)) / 86400, z: 'hh:mm:ss' };
      }
  const wb = XL.utils.book_new();
  XL.utils.book_append_sheet(wb, ws, 'Report');
  return { name: 'Report_05.12.2026.xlsx', mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', buffer: Buffer.from(XL.write(wb, { type: 'array', bookType: 'xlsx' })) };
};

(async () => {
  const s = await L.serve(L.NEW),
    b = await L.launch(),
    er = [];
  const look = async (f, camp = 'turan', tz = 'Asia/Almaty', after) => {
    const c = await L.ctx(b, { timezoneId: tz }),
      p = await c.newPage();
    await p.addInitScript(([d]) => localStorage.getItem('demo-db') || localStorage.setItem('demo-db', d), [L.refDb]);
    await p.goto(s.url + '/meals/');
    await p.fill('#le', L.mail[camp]);
    await p.fill('#lp', 'x');
    await p.click('#lb');
    await p.waitForFunction(() => document.querySelector('#lg').classList.contains('hid'));
    await p.waitForTimeout(300);
    await p.setInputFiles('#fi', f);
    await p.waitForSelector('#sum');
    await p.waitForTimeout(300);
    if (after) await p.evaluate(after);
    const r = await p.evaluate(() => {
      const P = window.eval('FILES').P,
        D = Object.values(window._DY)[0] || { kal: {}, con: {} },
        S = (k) => (D.kal[k] || 0) + (D.con[k] || 0);
      return {
        kind: P ? 'P' : 'R',
        day: ['b', 'l', 'd', 'nl'].map(S).join(),
        who: P && P.persons.map((p) => ['b', 'l', 'd', 'nl'].filter((k) => p[k]).join('+')),
        why: [...document.querySelectorAll('.whyl li')].map((x) => x.innerText),
        can: !document.querySelector('#sum [data-a="sv"]')?.disabled,
        inf: P && P.inf.join(' '),
        bad: P && P.bad.map((x) => x.lv + ' ' + x.row + ' ' + x.why),
        all: P && P.gt.n,
        note: [...document.querySelectorAll('#res .note.wr')].map((x) => x.innerText).join(' '),
      };
    });
    er.push(...c.er);
    await c.close();
    return r;
  };
  const edges = [['04:00', 'b'], ['11:00', 'b'], ['11:15', 'l'], ['15:30', 'l'], ['16:00', 'd'], ['23:00', 'd'], ['23:30', 'nl'], ['00:00:30', 'nl'], ['03:30', 'nl']];
  await Promise.all([
    ...['str', 'num'].flatMap((cell) =>
      ['Asia/Almaty', 'UTC'].map(async (tz) => {
        const r = await look(file(edges.map(([x]) => ['', '', '', x]), { cell }), 'turan', tz);
        t(`Out of time, границы (${cell}, ${tz}): завтрак 2, обед 2, ужин 2, ночной обед 3`, r.day === '2,2,2,3' && r.who.join() === [0, 1].flatMap((o) => edges.filter((_, i) => i % 2 === o)).map((x) => x[1]).join(), r); // люди в файле идут по компаниям
        t(`Total сходятся, день можно сохранить (${cell}, ${tz})`, r.can && !r.why.length, r);
      }),
    ),
    (async () => {
      const r = await look(file([['06:10', '', '', '11:07'], ['06:10', '', '', '23:10'], ['06:10', '', '', '03:45'], ['06:10', '', '', '15:45']]));
      t('время между приёмами: ошибка со строкой и временем, сохранить нельзя', !r.can && r.bad.length === 4 && /er 2 .*11:07/.test(r.bad[0]), r);
    })(),
    (async () => {
      const r = await look(file([['06:10', '11:30:02', '17:20', '11:29:57'], ['', '', '17:20', '11:29']]));
      t('обед уже есть: «Out of time» второй раз не считается', r.day === '1,2,2,0' && r.can && r.all === 5 && /Второй раз/.test(r.inf), r);
    })(),
    (async () => {
      const H = BASE,
        r = await look(file([['', '12:10', '18:00', '09:30'], ['', '12:10', '', '18:30']], { H, total: (X) => [X.filter((x) => x.m[3] === '09:30').length, X.length, X.filter((x) => x.m[2] || x.m[3] === '18:30').length, 0] }));
      t('в Total «Out of time» уже разложен вручную: тоже сходится', r.can && r.day === '1,2,2,0', r);
    })(),
    (async () => {
      const r = await look(file([['06:10', '12:10', '18:40', ''], ['', '', '00:40', ''], ['', '', '23:45', '']], { cell: 'num' }));
      t('Turan: 00:40 и 23:45 в столбце 3.Dinner — ночной обед', r.day === '1,1,1,2' && r.can && /ночной обед: 2/.test(r.inf), r);
    })(),
    (async () => {
      const r = await look(file([['06:10', '12:10', '18:40', ''], ['', '', '00:40', '']]), 'perm');
      const q = await look(file([['06:10', '12:10', '18:40', ''], ['', '', '00:40', '']]), 'perm', 'Asia/Almaty', () => window.eval('CUR=2;render()'));
      t('сменили городок на Turan после загрузки: сайт просит загрузить файл снова', /Загрузите снова/.test(q.note) && !/Загрузите снова/.test(r.note), q);
      t('Permanent: ночное время в Dinner остаётся ужином, об этом написано', r.day === '1,1,2,0' && r.can && /только в Turan/.test(r.inf), r);
    })(),
    (async () => {
      const H = ['1.Breakfast', '2.Lunch', '3.Night Dinner'],
        r = await look(file([['06:10', '12:10', '18:40'], ['', '', '01:15'], ['', '', '-']], { H }));
      t('столбец Night Dinner: 01:15 ночной обед, 18:40 ужин', r.who.slice(0, 2).join() === 'b+l+d,nl', r);
    })(),
    (async () => {
      const r = await look(file([['06:10', '12:10', '18:40', '']], { H: ['1.Breakfast', '2.Lunch', '3.Dinnеr', '5.Out of time'] }));
      t('«3.Dinnеr» с русской «е» читается', r.day === '1,1,1,0' && r.can, r);
    })(),
    (async () => {
      const r = await look(file([['06:10', '12:10', '', '18:40'], ['', '', '', '19:00']], { H: ['1.Breakfast', '2.Lunch', '3.Dinner', '3.Dinner'] }));
      t('два столбца «3.Dinner», первый пустой: ужины на месте', r.day === '1,1,2,0' && r.can, r);
    })(),
    (async () => {
      const r = await look(file([['06:10', '12:10', '18:40', '']], { name: 'Person Name', cell: 'num' }));
      t('Report узнаётся и без заголовка Full Name', r.kind === 'P' && r.day === '1,1,1,0', r);
    })(),
    (async () => {
      const r = await look(file([['06:10', '12:10', '18:40', '01:00']], { H: ['1.Breakfast', '2.Lunch', '3.Dinner', '4.Supper'] }));
      t('незнакомый столбец со временем назван в замечании', !r.can && r.why.some((x) => /4\.Supper/.test(x)), r);
    })(),
  ]);
  t('ошибок на странице нет', !er.length, er);
  console.log(`\nИтого: ${ok} из ${ok + bad}`);
  await b.close();
  s.close();
  process.exit(bad ? 1 : 0);
})().catch((e) => {
  console.error(e);
  process.exit(1);
});
