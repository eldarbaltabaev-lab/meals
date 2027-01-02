/* «Проверка»: сайт сам называет строку, человека и причину, если что-то в файле не прочиталось. Данные вымышленные.
   Запуск: node tests/rows.e2e.js (рядом нужны папки «Главной» и camp_turan или gen_menu_kerege с библиотекой Excel). */
const fs = require('fs'),
  os = require('os'),
  path = require('path'),
  L = require('../../eldarbaltabaev-lab.github.io/tests/lib.js');
const XL = L.XL,
  D = '05.12.2026';
let ok = 0,
  bad = 0;
const t = (n, c, x) => {
  if (c) ok++;
  else bad++;
  console.log((c ? '✓ ' : '✗ ') + n + (c || x === undefined ? '' : ' → ' + JSON.stringify(x).slice(0, 700)));
};
/* поправить первый лист файла: fn получает массив строк, hide — номера скрытых строк (как в Excel, с единицы), extra — ещё листы */
const edit = (f, fn, { hide = [], extra = {} } = {}) => {
  const wb = XL.read(f.buffer),
    n = wb.SheetNames[0],
    A = XL.utils.sheet_to_json(wb.Sheets[n], { header: 1, defval: null });
  fn(A);
  const ws = XL.utils.aoa_to_sheet(A);
  ws['!rows'] = [];
  hide.forEach((r) => (ws['!rows'][r - 1] = { hidden: true }));
  wb.Sheets[n] = ws;
  for (const k in extra) XL.utils.book_append_sheet(wb, XL.utils.aoa_to_sheet(extra[k]), k);
  return { ...f, buffer: Buffer.from(XL.write(wb, { type: 'array', bookType: 'xlsx' })) };
};
/* первая строка с человеком и её номер в Excel */
const man = (A) => {
  const i = A.findIndex((r) => r.includes(D) && r[1] !== 'Total' && r[1] !== 'Grand Total');
  return { r: A[i], n: i + 1, name: A[i][0], org: A[i][1] };
};
const state = () => ({
  why: window._WHY,
  can: !document.querySelector('#sum [data-a="sv"],#sum [data-a="svm"]')?.disabled,
  bar: document.querySelector('#sum .bar')?.innerText.replace(/\s+/g, ' '),
  list: [...document.querySelectorAll('.whyl li')].map((x) => x.innerText.replace(/\s+/g, ' ')),
  top: document.querySelector('#rowerr')?.innerText.replace(/\s+/g, ' ') || '',
  ck4: document.querySelector('#ck4')?.innerText.replace(/\s+/g, ' ') || '',
  tile: document.querySelector('.tile[data-go="ck4"]')?.className || '',
  pd: document.querySelector('#sum tr.pd')?.innerText.replace(/\s+/g, ' ') || '',
  chips: [...document.querySelectorAll('.fc')].map((x) => x.innerText.replace(/\s+/g, ' ')),
  notes: [...document.querySelectorAll('#res .note')].map((x) => x.innerText.replace(/\s+/g, ' ')),
  tk: window.eval('FILES').P?.tk.map((x) => x.nm),
});

(async () => {
  const s = await L.serve(L.NEW),
    b = await L.launch(),
    er = [];
  const enter = async (opt) => {
    const c = await L.ctx(b, opt),
      p = await c.newPage();
    p.setDefaultTimeout(20000);
    await p.addInitScript(
      ([d]) => {
        if (!localStorage.getItem('demo-db')) localStorage.setItem('demo-db', d);
      },
      [L.refDb],
    );
    await p.goto(s.url + '/meals/');
    await p.fill('#le', L.mail.perm);
    await p.fill('#lp', 'x');
    await p.click('#lb');
    await p.waitForFunction(() => document.querySelector('#lg').classList.contains('hid'));
    await p.waitForTimeout(400);
    p.bye = async () => {
      er.push(...c.er);
      await c.close();
    };
    return p;
  };
  const look = async (files, before) => {
    const p = await enter();
    if (before) await before(p);
    await p.setInputFiles('#fi', files);
    await p.waitForSelector('#sum');
    await p.waitForTimeout(500);
    const r = await p.evaluate(state);
    r.p = p;
    return r;
  };
  const [R, P] = L.DAY(5);
  const multi = (p) => p.click('[data-a="mode"][data-v="multi"]');

  await Promise.all([
    (async () => {
      const r = await look([R, P]);
      t('исправные файлы: можно сохранять, лишних сообщений нет', r.can && !r.why && !r.top && !r.list.length && !r.pd, r);
      t('исправные файлы: плитка «Строки и итоги файлов» зелёная', /\bok\b/.test(r.tile) && /всё сходится/.test(r.ck4), r.ck4);
      t('у файла видно, когда его загрузили', r.chips.every((x) => /загружен \d\d\.\d\d, \d\d:\d\d/.test(x)), r.chips);
      await r.p.bye();
    })(),
    ...[
      ['дата через запятые', '29,12,2026', 'Дата «29,12,2026» не читается'],
      ['год двумя цифрами', '05.12.26', 'Дата «05.12.26» не читается'],
      ['месяц и день местами', '12/29/2026', 'Дата «12/29/2026» не читается'],
      ['дата пустая', null, 'Не указана дата'],
    ].map(async ([n, v, msg]) => {
      let m;
      const f = edit(R, (A) => {
        m = man(A);
        m.r[3] = v;
      });
      const r = await look([f, P]);
      t(`${n}: сверху названы файл, строка, человек и причина`, r.top.includes(`Record, строка ${m.n}`) && r.top.includes(m.name) && r.top.includes(msg), [m.n, m.name, r.top]);
      t(`${n}: подсказано, что вписать, и какие приёмы не вошли`, r.top.includes('Впишите 05.12.2026') && /не вошло в день: завтрак/.test(r.top), r.top);
      t(`${n}: та же причина у кнопки, сохранить нельзя`, !r.can && r.list.length === 1 && r.list[0].includes(`строка ${m.n}`) && !/Grand Total/.test(r.list[0]), r.list);
      t(`${n}: плитка красная, в карточке строка таблицы`, /\ber\b/.test(r.tile) && r.ck4.includes(m.name), r.ck4);
      t(`${n}: в «Итогах» появилась строка «Посчитано по людям»`, /Посчитано по людям/.test(r.pd), r.pd);
      await r.p.bye();
    }),
    (async () => {
      let m;
      const f = edit(R, (A) => {
        m = man(A);
        m.r[3] = '06.12.2026';
      });
      const r = await look([f, P]);
      t('чужая дата у одного человека: названы строка и обе даты', r.top.includes(`Record, строка ${m.n}`) && /Дата 06\.12\.2026, а у остальных 05\.12\.2026/.test(r.top), r.top);
      t('чужая дата: у кнопки видно, сколько людей на каждый день и где лишний', !r.can && r.list.join(' ').includes(`06.12.2026 — 1 чел. (строка ${m.n})`), r.list);
      await r.p.bye();
    })(),
    (async () => {
      const f = edit(R, (A) => {
        const m = man(A);
        m.r[3] = '06.12.2026';
      });
      const r = await look([f, P], multi);
      t('«Несколько дней»: чужая дата не даёт сохранить ни свой, ни чужой день', !r.can && r.notes.some((x) => /05\.12.*а у остальных/.test(x) && /06\.12/.test(x)), [r.can, r.notes]);
      await r.p.bye();
    })(),
    (async () => {
      let m;
      const f = edit(R, (A) => {
        m = man(A);
        m.r[3] = null;
      });
      const r = await look([f, P], multi);
      t('«Несколько дней»: день со строкой без даты не сохраняется, причина названа', !r.can && r.notes.some((x) => /Не будут сохранены/.test(x) && x.includes(`строка ${m.n}`)), r.notes);
      await r.p.bye();
    })(),
    (async () => {
      let m;
      const f = edit(P, (A) => {
        m = man(A);
        m.r[1] = null;
        m.r[3] = null;
      });
      const r = await look([R, f]);
      t('нет ни компании, ни даты: это строка с ошибкой, а не «итог компании»', r.top.includes(m.name) && /Не указаны ни компания, ни дата/.test(r.top) && !r.ck4.includes(`«${m.name}»`), [r.top, r.ck4]);
      await r.p.bye();
    })(),
    (async () => {
      let m, tr;
      const f = edit(P, (A) => {
        m = man(A);
        m.r[6] = null;
        tr = A.findIndex((r) => r[0] === m.org && r[1] === 'Total') + 1;
      });
      const r = await look([R, f]);
      t('ужина нет у человека, а в Total он есть: названы компания, строки и разница', r.ck4.includes(m.org) && r.ck4.includes(`Total в строке ${tr}`) && /меньше на 1/.test(r.ck4), r.ck4);
      t('то же расхождение видно у кнопки', !r.can && r.list.some((x) => x.includes(m.org) && /Report/.test(x)), r.list);
      await r.p.bye();
    })(),
    (async () => {
      let m;
      const f = edit(
        P,
        (A) => {
          m = man(A);
        },
        { hide: [man(XL.utils.sheet_to_json(XL.read(P.buffer).Sheets[XL.read(P.buffer).SheetNames[0]], { header: 1, defval: null })).n], extra: { 'Ошибка выгрузки': [['1', 'Лишний Человек', 'TOO PRIMER']] } },
      );
      const r = await look([R, f]);
      t('скрытая строка с человеком: номер назван, сохранять можно', r.can && r.ck4.includes(`Скрытых строк с людьми: 1 (${m.n})`), r.ck4);
      t('лист, который сайт не читает, назван', r.ck4.includes('Сайт не читает листы: «Ошибка выгрузки» (строк: 1)'), r.ck4);
      await r.p.bye();
    })(),
    (async () => {
      let m;
      const f = edit(P, (A) => {
        m = man(A);
        m.r[6] = '-';
      });
      const r = await look([R, f]);
      t('прочерк вместо времени: подсказано, что сайт счёл его приёмом', r.can && r.ck4.includes(`стоит «-»: сайт посчитал это как приём`) && r.ck4.includes(m.name), r.ck4);
      await r.p.bye();
    })(),
    (async () => {
      let m;
      const f = edit(R, (A) => {
        m = man(A);
        A.find((r) => r.includes(D) && r[0] !== m.name)[8] = '1 шт';
      });
      const r = await look([f, P]);
      t('текст вместо числа в Record: назван столбец и значение', /стоит «1 шт»: сайт это не посчитал/.test(r.ck4), r.ck4);
      await r.p.bye();
    })(),
    (async () => {
      const name = man(XL.utils.sheet_to_json(XL.read(P.buffer).Sheets[XL.read(P.buffer).SheetNames[0]], { header: 1, defval: null })).name;
      const num = edit(P, () => {}, { extra: { 'take away': [[12, name, 'TOO PRIMER SERVICE', 'OTDEL', '03', D, 1, '06:10:00']] } }),
        old = edit(P, () => {}, { extra: { 'take away': [['Full Name', 'Organization'], [name, 'TOO PRIMER SERVICE']] } });
      for (const [n, f] of [
        ['лист take away с номером в первом столбце', num],
        ['лист take away с именем в первом столбце', old],
      ]) {
        const r = await look([R, f]);
        t(`${n}: имя прочитано, завтрак при takeaway найден`, r.tk.join() === name && r.list.some((x) => /Takeaway и завтрак/.test(x)), [r.tk, r.list]);
        await r.p.bye();
      }
    })(),
    (async () => {
      const f = edit(R, (A) => A.forEach((r) => r[3] === D && (r[3] = '12/29/2026')));
      const r = await look([{ ...f, name: 'Record_05.12.2026.xlsx' }, P]);
      t('даты не читаются во всём файле: взята дата из имени файла, и об этом сказано', r.can && /Даты в столбце «Date» не читаются.*взята из имени файла/.test(r.ck4), r.ck4);
      await r.p.bye();
    })(),
    (async () => {
      const o = L.DAY(6);
      const r = await look([R, o[1]]);
      t('файлы за разные дни: сказано, какой за какой', !r.can && /Record за 05\.12\.2026, Report за 06\.12\.2026/.test(r.list.join(' ')), r.list);
      await r.p.bye();
    })(),
    (async () => {
      // файл правят в Excel уже после загрузки
      const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'meals-')),
        fr = path.join(dir, R.name),
        fp = path.join(dir, P.name);
      fs.writeFileSync(fr, R.buffer);
      fs.writeFileSync(fp, P.buffer);
      const r = await look([fr, fp]);
      await r.p.evaluate(() => window.dispatchEvent(new Event('focus')));
      await r.p.waitForTimeout(300);
      t('файл не меняли: предупреждения нет', !(await r.p.evaluate(state)).notes.some((x) => /изменился/.test(x)));
      await new Promise((k) => setTimeout(k, 1200));
      fs.writeFileSync(fp + '.tmp', Buffer.concat([P.buffer, Buffer.from('\n')]));
      fs.renameSync(fp + '.tmp', fp);
      await r.p.evaluate(() => window.dispatchEvent(new Event('focus')));
      await r.p.waitForTimeout(400);
      let v = await r.p.evaluate(state);
      t('файл исправили после загрузки: сайт просит загрузить его снова', v.notes.some((x) => /изменился после загрузки/.test(x) && x.includes(P.name) && !x.includes(R.name)), v.notes);
      await r.p.setInputFiles('#fi', [fp]);
      await r.p.waitForTimeout(500);
      v = await r.p.evaluate(state);
      t('загрузили снова: предупреждение ушло', v.can && !v.notes.some((x) => /изменился/.test(x)), v.notes);
      await r.p.reload();
      await r.p.waitForSelector('#sum');
      const m = await r.p.textContent('#msg');
      t('после обновления страницы сказано, что файлы прежние', /восстановлены/.test(m) && /загрузите его снова/.test(m), m);
      await r.p.bye();
      fs.rmSync(dir, { recursive: true });
    })(),
    (async () => {
      // месячный Record: разные даты — это норма, но человек без даты назван, и сохранение без него — только с согласия
      const day = (d) => XL.utils.sheet_to_json(Object.values(XL.read(L.DAY(d)[0].buffer).Sheets)[0], { header: 1, defval: null }),
        people = (A) => A.slice(1).filter((r) => r[3] && !/total/i.test(r[1] || '')),
        all = [5, 6, 7].flatMap((d) => people(day(d)));
      const file = (L2) => L.X('Record_декабрь.xlsx', L.book({ Details: [day(5)[0], ...L2] }));
      let p = await enter();
      await multi(p);
      await p.setInputFiles('#fi', [file(all)]);
      await p.waitForSelector('#sum');
      await p.waitForTimeout(500);
      let r = await p.evaluate(state);
      t('месячный файл: разные даты ошибкой не считаются', !r.top && !/а у остальных/.test(r.ck4), [r.top, r.ck4]);
      await p.bye();
      const L2 = all.map((x) => [...x]);
      L2[3][3] = null;
      p = await enter();
      await multi(p);
      const said = [];
      p.on('dialog', (d) => said.push(d.message()));
      await p.setInputFiles('#fi', [file(L2)]);
      await p.waitForSelector('#sum');
      await p.waitForTimeout(500);
      r = await p.evaluate(state);
      t('месячный файл: человек без даты назван по строке', r.top.includes('строка 5') && r.top.includes(L2[3][0]) && r.notes.some((x) => /Людей без даты: 1/.test(x)), [r.top, r.notes]);
      await p.click('#sum [data-a="svm"]');
      await p.waitForTimeout(400);
      t('месячный файл: перед сохранением сайт спрашивает про людей без даты', said.some((x) => /без даты: 1.*Сохранить без них/.test(x)), said);
      await p.bye();
    })(),
    (async () => {
      // «Сверка»: строка без даты не пропадает молча
      let m;
      const f = edit(R, (A) => {
        m = man(A);
        m.r[3] = null;
      });
      const p = await enter();
      await p.click('[data-t="v"]');
      await p.setInputFiles('#fmf', [f, P]);
      await p.waitForTimeout(700);
      const x = (await p.textContent('#vres')).replace(/\s+/g, ' ');
      t('«Сверка»: названы строка и человек, которые в неё не попали', x.includes(`строка ${m.n}`) && x.includes(m.name) && /Не указана дата/.test(x), x);
      await p.bye();
    })(),
    (async () => {
      // кнопка входа включается, когда вход готов; сводная скачивается в Excel библиотекой с самого сайта
      {
        const c = await L.ctx(b),
          q = await c.newPage();
        let free;
        const held = new Promise((r) => (free = r));
        await c.route('**/firebase-auth.js', async (r) => (await held, r.fallback()));
        await q.goto(s.url + '/meals/');
        t('вход ещё грузится: кнопка так и говорит', (await q.isDisabled('#lb')) && (await q.textContent('#lb')) === 'Загружаю…', await q.textContent('#lb'));
        free();
        await q.waitForFunction(() => !document.querySelector('#lb').disabled);
        t('вход готов: кнопка «Войти»', (await q.textContent('#lb')) === 'Войти');
        await c.close();
      }
      const p = await enter({ acceptDownloads: true });
      await p.setInputFiles('#fi', [R, P]);
      await p.waitForSelector('#sum [data-a="sv"]');
      await p.click('#sum [data-a="sv"]');
      await p.waitForTimeout(400);
      await p.click('[data-t="s0"]');
      const [d] = await Promise.all([p.waitForEvent('download'), p.click('[data-a="xsum"]')]);
      const wb = L.XL.read(require('fs').readFileSync(await d.path()), { type: 'buffer' });
      t('сводная скачалась в Excel, листы не пустые', /\.xlsx$/.test(d.suggestedFilename()) && wb.SheetNames.length >= 1 && Object.keys(wb.Sheets[wb.SheetNames[0]]).length > 20, wb.SheetNames);
      t('библиотеки грузятся с самого сайта', await p.evaluate(() => [...document.scripts].every((x) => !x.src || new URL(x.src).origin === location.origin)));
      await p.bye();
    })(),
    (async () => {
      // телефон и переход к карточке
      const f = edit(R, (A) => {
        man(A).r[3] = null;
      });
      const p = await enter({ viewport: { width: 390, height: 800 } });
      await p.setInputFiles('#fi', [f, P]);
      await p.waitForSelector('.whyl');
      await p.click('.whyl [data-go="ck4"]');
      await p.waitForTimeout(500);
      const r = await p.evaluate(() => ({ w: document.documentElement.scrollWidth, y: document.querySelector('#ck4').getBoundingClientRect().top }));
      t('телефон: страница не шире экрана, «Показать» ведёт к карточке', r.w <= 390 && r.y < 500, r);
      await p.bye();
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
