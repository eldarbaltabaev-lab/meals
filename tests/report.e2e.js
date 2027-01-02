/* «Собрать готовый отчёт»: выгрузка Record → ошибки → сверка с Breakdown → готовый Excel, равный выгрузке. Данные вымышленные.
   Запуск: node tests/report.e2e.js (рядом нужна папка «Главной»). */
const L = require('../../eldarbaltabaev-lab.github.io/tests/lib.js'),
  ExcelJS = require('../lib/exceljs-4.4.0.min.js');
let ok = 0,
  bad = 0;
const t = (n, c, x) => {
  c ? ok++ : bad++;
  console.log((c ? '✓ ' : '✗ ') + n + (c || x === undefined ? '' : ' → ' + JSON.stringify(x).slice(0, 700)));
};
const A = 'TOO PRIMER SERVICE',
  B = 'TOO OBRAZETS STROY',
  CA = '03-1-02-00001-26',
  CB = '03-1-02-00002-26',
  DAY = new Date(Date.UTC(2026, 11, 17)),
  PNG = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==', 'base64');
const X = (name, buf) => ({ name, mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', buffer: Buffer.from(buf) });
/* человек: [имя, компания, кост-код, завтрак, обед, ужин, take away, вторая строка?]. Вторая строка: {c, m: [..], how: 'all' | 'name'} */
const TEAM = () => [
  ['Aidar Testov', A, CA, 1, 1, 1, 0],
  ['Berik Primerov', A, CA, 0, 1, 1, 1],
  ['Daulet Obraztsov', A, CA, 1, 0, 1, 0],
  ['Yerlan Probny', B, CB, 1, 1, 0, 0],
  ['Zhanat Uslovny ', B, CB, 0, 0, 1, 0],
];
/* выгрузка Details: таблица со столбца B, компания и завтрак — объединённые ячейки, итог компании без слова Total */
const raw = async (P, { nb = {} } = {}) => {
  const wb = new ExcelJS.Workbook(),
    ws = wb.addWorksheet('Details');
  ws.getCell('F2').value = 'Meals Sheet Record\n';
  ws.getCell('E5').value = 'KAZ Minerals Aktogay/Contractors\n';
  ws.getCell('G8').value = 'From 12/17/2026 to 12/17/2026';
  ws.addImage(wb.addImage({ buffer: PNG, extension: 'png' }), 'B3:C6');
  let r = 10;
  const put = (n, o, c, d, m, sp = 0) => {
    const v = { B: n, C: o, H: c, I: d, J: m.reduce((a, b) => a + b, 0), K: m[0], O: m[1], P: m[2], Q: m[3] };
    for (const k in v) if (v[k] !== null) ws.getCell(k + r).value = v[k];
    if (!sp) ws.mergeCells(`C${r}:G${r}`);
    ws.mergeCells(`K${r}:N${r}`);
    r++;
  };
  Object.entries({ B: 'Person Name', C: 'Organization', H: 'Cost Code', I: 'Date', J: 'Nb Meals', K: '1 - BREAKFAST', O: '2 - LUNCH', P: '3 - DINNER', Q: '5 - BREAKFAST (TAKE AWAY)' }).forEach(([k, v]) => (ws.getCell(k + 10).value = v));
  r = 11;
  const G = [0, 0, 0, 0];
  for (const o of [...new Set(P.map((p) => p[1]))]) {
    const T = [0, 0, 0, 0];
    for (const p of P.filter((x) => x[1] === o)) {
      const two = p[7],
        m = p.slice(3, 7),
        r0 = r,
        all = two && two.how === 'all';
      put(p[0], o, p[2], DAY, m, all ? 1 : 0);
      if (nb[p[0]] !== undefined) ws.getCell('J' + r0).value = nb[p[0]];
      m.forEach((v, i) => (T[i] += v));
      if (two) {
        put(null, all ? null : o, two.c, all ? null : DAY, two.m, all ? 1 : 0);
        ws.mergeCells(`B${r0}:B${r0 + 1}`);
        if (all) ws.mergeCells(`C${r0}:G${r0 + 1}`);
        if (all) ws.mergeCells(`I${r0}:I${r0 + 1}`);
        two.m.forEach((v, i) => (T[i] += v));
      }
    }
    put(o, '', '', '', T);
    T.forEach((v, i) => (G[i] += v));
  }
  put('Total', '', '', '', G);
  return X('Details.xlsx', await wb.xlsx.writeBuffer());
};
/* Breakdown by Company: [компания, имя, кост-код, на вахте 17-го] */
const brk = (P, from = 1) =>
  X(
    `Breakdown ${from}.xlsx`,
    L.XL.write(
      (() => {
        const wb = L.XL.utils.book_new(),
          D = [...Array(5)].map((_, i) => from + i);
        L.XL.utils.book_append_sheet(wb, L.XL.utils.aoa_to_sheet([['Breakdown by Company'], [`From ${String(from).padStart(2, '0')}.12.2026 to ${from + 4}.12.2026`], ['Organization', 'People Full Name', 'Cost Code', ...D.map((d) => String(d).padStart(2, '0') + '/12')], ...P.map(([o, n, c, on = 1]) => [o, n, c, ...D.map(() => on)]), ['Grand Total']]), 'B');
        return wb;
      })(),
      { type: 'array', bookType: 'xlsx' },
    ),
  );
const HOME = () => TEAM().map(([n, o, c]) => [o, n.trim(), c]);
const change = (P, n, f) => P.map((p) => (p[0].trim() === n ? f([...p]) : p));
const sq = (s) => (s || '').replace(/\s+/g, ' ').trim();

(async () => {
  const s = await L.serve(L.NEW),
    b = await L.launch(),
    er = [];
  const enter = async (timezoneId = 'UTC', width = 1366, slow = 0) => {
    const c = await L.ctx(b, { viewport: { width, height: 900 }, acceptDownloads: true, timezoneId }),
      p = await c.newPage();
    p.setDefaultTimeout(15000);
    await p.addInitScript(([d]) => localStorage.getItem('demo-db') || localStorage.setItem('demo-db', d), [L.refDb]);
    /* slow: память браузера открывается с задержкой, уже после входа */
    if (slow)
      await p.addInitScript((ms) => {
        const open = indexedDB.open.bind(indexedDB);
        IDBFactory.prototype.open = (...a) => {
          const o = {};
          setTimeout(() => {
            const r = open(...a);
            r.onupgradeneeded = () => ((o.result = r.result), o.onupgradeneeded && o.onupgradeneeded());
            r.onsuccess = () => ((o.result = r.result), o.onsuccess && o.onsuccess());
            r.onerror = () => ((o.error = r.error), o.onerror && o.onerror());
          }, ms);
          return o;
        };
      }, slow);
    await p.goto(s.url + '/meals/');
    await p.fill('#le', L.mail.perm);
    await p.fill('#lp', 'x');
    await p.click('#lb');
    await p.waitForFunction(() => document.querySelector('#lg').classList.contains('hid'));
    await p.waitForTimeout(300);
    p.up = async (f, id = '#fi') => {
      const n = await p.evaluate(() => window.eval('FL').R[0]?.at || 0);
      await p.setInputFiles(id, f);
      if (id === '#fi') await p.waitForFunction((n) => (window.eval('FL').R[0]?.at || 0) !== n || window.eval('FL').P.length, n);
      await p.waitForTimeout(350);
    };
    p.st = () =>
      p.evaluate(() => {
        const q = (x) => (document.querySelector(x)?.innerText || '').replace(/\s+/g, ' ').trim(),
          vis = (x) => !!document.querySelector(x)?.getClientRects().length;
        return {
          step: window.eval('RSTEP'),
          on: document.querySelector('#rsteps .on b')?.textContent,
          tiles: Object.fromEntries([...document.querySelectorAll('#res .tile')].map((x) => [x.dataset.go, x.querySelector('.tn').textContent])),
          order: [...document.querySelectorAll('#res .tile')].map((x) => x.dataset.go).join(),
          fix: q('#sum .fixit'),
          next: document.querySelector('[data-a=rnext]')?.innerText || '',
          bar: q('#sum .bar'),
          msg: q('#msg'),
          top: q('#rmsg'),
          res: q('#rres'),
          two: vis('#rep2'),
          one: vis('#res'),
          who: q('#rwho'),
          secs: [...document.querySelectorAll('#rres>section')].map((x) => x.id + ':' + x.className),
          end: q('#rend'),
          dl: vis('[data-a=rxl]'),
        };
      });
    p.txt = (q) => p.evaluate((q) => (document.querySelector(q)?.innerText || '').replace(/\s+/g, ' '), q);
    p.bye = async () => {
      er.push(...c.er);
      await c.close();
    };
    return p;
  };

  await Promise.all(
    [
      async () => {
        /* весь путь без ошибок и готовый файл */
        const p = await enter();
        t('при первом входе выбрана обычная проверка', (await p.getAttribute('#p-c', 'data-job')) === 'day' && (await p.locator('.modebar').isVisible()) && !(await p.locator('#rsteps').isVisible()));
        await p.click('[data-a=job][data-v=rep]');
        t('«Собрать готовый отчёт»: видны шаги, скрыты кнопки обычной проверки', (await p.locator('#rsteps').isVisible()) && !(await p.locator('.modebar').isVisible()));
        await p.up(await raw(TEAM()));
        let q = await p.st();
        t('выгрузка без ошибок: пять зелёных плиток, сначала количество', q.order === 'ck3,ck2,ck5,ck1,ck4' && Object.values(q.tiles).every((x) => x === 'без замечаний'), q);
        t('внизу кнопка «Перейти к сверке с Breakdown»', /Перейти к сверке/.test(q.next) && /людей 5, питаний 11/.test(q.bar), q.bar);
        await p.click('[data-a=rnext]');
        q = await p.st();
        t('Record сам перешёл в сверку', q.two && !q.one && q.on === '2' && /Details\.xlsx, 17\.12\.2026: людей 5, питаний 11/.test(q.who), q);
        const BD = HOME();
        BD[0] = [A, 'Aidar Testova', CA]; // опечатка: в Breakdown на букву больше
        BD.splice(4, 1); // Zhanat нигде не живёт
        BD.push([A, 'Yerlan Probov', CA]); // просто похожая фамилия, не опечатка
        await p.up(brk(BD, 15), '#frb');
        q = await p.st();
        t('«Нет в Breakdown» показано первым и не мешает', q.secs[0] === 'rv0:ck in' && q.secs[1] === 'rv1:ck ok' && q.dl && q.on === '3', q);
        const nf = sq(await p.txt('#rv0'));
        t('опечатка в имени вынесена наверх, похожая фамилия — нет', /опечатку в имени: 1/.test(nf) && /Aidar·Testov/.test(nf) && /Zhanat Uslovny/.test(nf), nf);
        t('вкладка «Сверка» не тронута', (await p.evaluate(() => window.eval('MF').size + (window.eval('BD') ? 1 : 0))) === 0);
        const [dl] = await Promise.all([p.waitForEvent('download'), p.click('[data-a=rxl]')]);
        t('имя готового файла', dl.suggestedFilename() === 'Meals_Sheet_Record_17.12.2026.xlsx', dl.suggestedFilename());
        const wb = new ExcelJS.Workbook();
        await wb.xlsx.load(require('fs').readFileSync(await dl.path()));
        const ws = wb.worksheets[0],
          R = (n) => ws.getRow(n).values.slice(1).map((v) => (v instanceof Date ? v.toISOString().slice(0, 10) : v));
        t('столбцы как в готовом файле: take away сразу после завтрака', R(10).join('|') === 'Person Name|Organization|Cost Code|Date|Nb Meals|1 - BREAKFAST|5 - BREAKFAST (TAKE AWAY)|2 - LUNCH|3 - DINNER', R(10));
        t('человек переписан без изменений', R(12).join('|') === `Berik Primerov|${A}|${CA}|2026-12-17|3|0|1|1|1`, R(12));
        t('пробел в конце имени сохранён, как в выгрузке', R(16)[0] === 'Zhanat Uslovny ', R(16));
        t('итог компании и Grand Total', R(14).join('|') === `${A}|Total||2026-12-17|8|2|1|2|3` && R(18).slice(1).join('|') === 'Grand Total||2026-12-17|11|3|1|3|4', [R(14), R(18)]);
        t('шапка и логотип взяты из выгрузки', ws.getCell('C2').value === 'Meals Sheet Record' && /From 12\/17\/2026/.test(ws.getCell('C8').value) && ws.getImages().length === 1);
        await p.waitForSelector('.okn');
        t('сайт сверил готовый файл с выгрузкой', /совпало всё\. Людей 5, питаний 11 /.test(await p.txt('.okn')), await p.txt('.okn'));
        await p.reload();
        await p.waitForFunction(() => window.eval('FL').R.length);
        await p.waitForTimeout(300);
        q = await p.st();
        t('обновили страницу: шаг, Record и Breakdown на месте', q.two && q.step === 2 && q.dl, q);
        /* обычная проверка на тех же файлах */
        await p.click('[data-a=job][data-v=day]');
        t('переключили на «Проверить день»: файл остался, плиток четыре', (await p.st()).order === 'ck1,ck2,ck3,ck4' && /Сохранить в сводную Permanent/.test(await p.txt('#sum .bar')) && !(await p.locator('#rep2').isVisible()));
        await p.click('#lo');
        await p.waitForFunction(() => !document.querySelector('#lg').classList.contains('hid'));
        /* запись стирается не мгновенно: ждём до 2 секунд, но она должна исчезнуть и больше не появиться */
        const left = () => p.evaluate(async () => Object.keys(await window.eval('IDB').all()).filter((k) => k.startsWith('day:')).length);
        for (let i = 0; i < 20 && (await left()); i++) await p.waitForTimeout(100);
        const n1 = await left();
        await p.waitForTimeout(400);
        t('вышли из аккаунта: файлы и Breakdown стёрты', !n1 && !(await left()) && (await p.evaluate(() => !window.eval('RBD') && !window.eval('FL').R.length)));
        await p.bye();
      },
      async () => {
        /* ошибки в выгрузке */
        const p = await enter();
        await p.click('[data-a=job][data-v=rep]');
        let P = TEAM();
        P = change(P, 'Aidar Testov', (x) => ((x[4] = 2), x)); // два обеда
        P = change(P, 'Berik Primerov', (x) => ((x[3] = 1), x)); // завтрак и take away
        P = change(P, 'Daulet Obraztsov', (x) => [...x, { c: '03-1-02-00002-26', m: [0, 1, 0, 0], how: 'all' }]); // второй кост-код, всё объединено
        P = change(P, 'Yerlan Probny', (x) => [...x, { c: '03-1-02-09999-26', m: [0, 0, 1, 0], how: 'name' }]); // объединено только имя
        await p.up(await raw(P));
        let q = await p.st();
        t('два обеда, завтрак с take away и два кост-кода найдены', q.tiles.ck3 === '1 чел.' && q.tiles.ck2 === '1 чел.' && q.tiles.ck5 === '2 чел.', q.tiles);
        t('приёмы из второй строки посчитаны: итоги сходятся', q.tiles.ck4 === 'без замечаний', q);
        const c5 = sq(await p.txt('#ck5'));
        t('видны строки, коды и приёмы', /Daulet Obraztsov 17\.12\.2026 13 .*00001-26 завтрак, ужин 14 .*00002-26 обед/.test(c5) && /Yerlan Probny/.test(c5) && !/Устранено/.test(c5), c5);
        t('снизу красным «Исправьте это в сайте Record»', /^Исправьте это в сайте Record/.test(q.fix) && /Больше одного приёма: 1/.test(q.fix) && /Два кост-кода у одного человека: 2/.test(q.fix) && !q.next, q.fix);
        t('подсказка и под каждой карточкой', /Исправьте это в сайте Record, выгрузите/.test(await p.txt('#ck3 .fix')) && /Добавить в справочник/.test(await p.txt('#ck1 .fix')));
        /* обычная проверка видит второй кост-код и не сохраняет день */
        await p.click('[data-a=job][data-v=day]');
        q = await p.st();
        t('обычная проверка: строка без имени и компании по-прежнему не даёт сохранить день', q.tiles.ck5 === '1 чел.' && (await p.evaluate(() => document.querySelector('[data-a=sv]').disabled)), q);
        await p.click('[data-a=job][data-v=rep]');
        /* тёзки: имя в каждой строке своё */
        P = TEAM();
        P.splice(1, 0, ['Aidar Testov', A, '03-1-02-00002-26', 0, 0, 0, 1]);
        P[0][3] = 0;
        await p.evaluate(() => (window.eval('ref').push({ o: 'TOO PRIMER SERVICE', c: '03-1-02-00002-26' }), window.eval('saveRef')()));
        await p.up(await raw(P));
        q = await p.st();
        t('одно имя в двух строках с разными кодами: ошибка с кнопкой «Устранено»', q.tiles.ck5 === '1 чел.' && !q.next, q);
        await p.click('[data-a=job][data-v=day]');
        t('обычная проверка тёзок не блокирует, как и раньше', (await p.st()).order === 'ck1,ck2,ck3,ck4' && !(await p.evaluate(() => document.querySelector('[data-a=sv]').disabled)));
        await p.click('[data-a=job][data-v=rep]');
        await p.click('#ck5 [data-a=dis]');
        await p.waitForTimeout(200);
        t('тёзок приняли: можно идти дальше, скрытое названо', !!(await p.st()).next && /Скрыто как «разные люди»: 1/.test(await p.txt('#ck5')));
        /* отметка про кост-коды не прячет «Больше одного приёма» */
        P[0][5] = 2;
        await p.up(await raw(P));
        t('два ужина у того же человека всё равно видны', (await p.st()).tiles.ck3 === '1 чел.', (await p.st()).tiles);
        /* правка руками */
        await p.up(await raw(TEAM(), { nb: { 'Aidar Testov': 2 } }));
        q = await p.st();
        t('«Nb Meals» поправили руками: просит выгрузить заново', q.tiles.ck4 !== 'без замечаний' && /ничего в нём не меняя/.test(await p.txt('#ck4 .fix')), q);
        /* только коды */
        await p.up(await raw(change(TEAM(), 'Yerlan Probny', (x) => ((x[2] = '03-1-02-07777-26'), x))));
        q = await p.st();
        t('только неизвестный код: «Проверьте компании и кост-коды»', /^Проверьте компании и кост-коды/.test(q.fix), q.fix);
        await p.click('#ck1 [data-a=addu]');
        await p.waitForTimeout(200);
        t('пару добавили в справочник: путь открыт', !!(await p.st()).next);
        await p.bye();
      },
      async () => {
        /* расхождения с Breakdown */
        const p = await enter();
        await p.click('[data-a=job][data-v=rep]');
        await p.up(await raw(TEAM()));
        await p.click('[data-a=rnext]');
        const BD = HOME();
        BD[0] = [A, 'TESTOV AIDAR', CA]; // имя иначе
        BD[1] = [B, 'Berik Primerov', CA]; // другая компания
        BD[3] = [B, 'Yerlan Probny', '03-1-02-00003-26']; // другой код
        BD[4] = [B, 'Zhanat Uslovny', CB, 0]; // не на вахте
        await p.up(brk(BD, 15), '#frb');
        let q = await p.st();
        t('имя, компания и кост-код мешают, «не на вахте» нет', q.secs.join() === 'rv0:ck ok,rv2:ck in,rv1:ck er,rend:sumry' && !q.dl, q);
        t('снизу красным и просьба выгрузить с сервера отчётов', /Исправьте это в сайте Record Имя записано иначе: 1 чел\..*Компания не совпадает: 1 чел\..*Кост-код не совпадает: 1 чел\..*с сервера отчётов/.test(q.end), q.end);
        await p.click('#rv1 [data-a=exq][data-t1=n]');
        await p.click('#rv1 [data-a=exo]');
        await p.waitForTimeout(250);
        t('«В исключения» работает прямо здесь', /Кост-код не совпадает: 1/.test((await p.st()).end) && !/Имя записано|Компания не/.test((await p.st()).end), (await p.st()).end);
        /* исправили в Record и загрузили новый файл */
        await p.evaluate(() => (window.eval('ref').push({ o: 'TOO OBRAZETS STROY', c: '03-1-02-00003-26' }), window.eval('saveRef')()));
        await p.up(await raw(change(TEAM(), 'Yerlan Probny', (x) => ((x[2] = '03-1-02-00003-26'), x))));
        q = await p.st();
        t('новый Record: сверка пересчитана, Breakdown остался', q.two && q.dl && /Расхождений нет/.test(q.end), q);
        await p.up(await raw(change(TEAM(), 'Aidar Testov', (x) => ((x[5] = 2), x))));
        q = await p.st();
        t('в новом файле ошибка: вернулись к первому шагу и сказали об этом', q.one && !q.two && q.on === '1' && /В новом файле есть ошибки/.test(q.top), q);
        await p.up(await raw(TEAM()));
        t('ошибок больше нет: предупреждение над шагом ушло', !(await p.st()).top, (await p.st()).top);
        await p.click('[data-a=rnext]');
        t('Breakdown загружать заново не нужно', (await p.st()).secs.length >= 3);
        await p.up(brk(HOME(), 1), '#frb');
        t('Breakdown не за тот период: предупредили', /В этом Breakdown нет 17\.12\.2026/.test(await p.txt('#rres')));
        await p.up(X('not.xlsx', L.XL.write({ SheetNames: ['a'], Sheets: { a: L.XL.utils.aoa_to_sheet([['x']]) } }, { type: 'array', bookType: 'xlsx' })), '#frb');
        t('чужой файл вместо Breakdown: причина названа, прежний остался', /^Breakdown не прочитан\. not\.xlsx/.test((await p.st()).res) && (await p.st()).secs.length >= 3);
        /* Breakdown с датами другого вида: причина своя, за Report его не принимаем */
        const odd = L.XL.utils.book_new();
        L.XL.utils.book_append_sheet(odd, L.XL.utils.aoa_to_sheet([['Breakdown by Company'], ['Organization', 'People Full Name', 'Cost Code', '15 дек'], [A, 'Aidar Testov', CA, 1]]), 'B');
        await p.up(X('odd.xlsx', L.XL.write(odd, { type: 'array', bookType: 'xlsx' })), '#frb');
        q = await p.st();
        t('Breakdown с испорченной шапкой: названа причина, остаёмся на сверке', /Breakdown не прочитан\. odd\.xlsx: .*даты/.test(q.res) && q.two && !(await p.evaluate(() => window.eval('FL').P.length)), q.res.slice(0, 200));
        /* Breakdown из вкладки «Сверка» */
        await p.setInputFiles('#fbd', brk(HOME(), 14));
        await p.waitForFunction(() => window.eval('BD'));
        await p.click('[data-t=v]');
        await p.click('[data-t=c]');
        const rt = await p.locator('#rtake').isVisible();
        await p.click('#rtake');
        t('Breakdown берётся из вкладки «Сверка» одной кнопкой, старое сообщение ушло', rt && !/не прочитан/.test((await p.st()).res) && /Breakdown 14\.xlsx/.test(await p.txt('#rbi')) && !(await p.locator('#rtake').isVisible()));
        await p.bye();
      },
      async () => {
        /* файл, который собрать нельзя: причина видна сразу, а не на последней кнопке */
        const p = await enter('Asia/Almaty');
        await p.click('[data-a=job][data-v=rep]');
        const edit = async (f) => {
          const wb = new ExcelJS.Workbook();
          await wb.xlsx.load((await raw(TEAM())).buffer);
          f(wb.worksheets[0]);
          return X('Details.xlsx', await wb.xlsx.writeBuffer());
        };
        await p.up(await edit((w) => (w.getCell('O13').value = 'x')));
        let q = await p.st();
        t('буква вместо числа останавливает отчёт', !q.next && /стоит «x»/.test(q.fix) && /^Исправьте это в сайте Record/.test(q.fix), q.fix);
        await p.up(await edit((w) => w.spliceColumns(10, 1, [])));
        q = await p.st();
        t('нет столбца Nb Meals: сказано сразу', !q.next && /нет столбца Nb Meals/.test(q.fix), q.fix);
        await p.up(await edit((w) => ['I13', 'J13', 'K13', 'P13'].forEach((c) => (w.getCell(c).value = null))));
        q = await p.st();
        t('человек без даты и приёмов: сказано сразу', !q.next && /Daulet Obraztsov.*Не указана дата/.test(q.fix), q.fix);
        /* Report за другой день */
        const rep = X('Meals report.xlsx', L.XL.write(((w) => (L.XL.utils.book_append_sheet(w, L.XL.utils.aoa_to_sheet([['Full Name', 'Organization', 'Cost Code', 'Date', '1.Breakfast', '2.Lunch', '3.Dinner'], ['Marat Uslovny', A, CA, '16.12.2026', '06:10:00', '', ''], [A, 'Total', '', '', 1, 0, 0], ['', 'Grand Total', '', '', 1, 0, 0]]), 'R'), w))(L.XL.utils.book_new()), { type: 'array', bookType: 'xlsx' }));
        await p.up(await raw(TEAM()));
        await p.up(rep);
        q = await p.st();
        t('Report за другой день: Record не виноват', /^Record и Report за разные дни/.test(q.fix) && /его можно убрать/.test(q.fix) && !/сайте Record/.test(q.fix), q.fix);
        await p.click('#sum [data-a=rdelp]');
        t('«Убрать Report»: путь открыт', !!(await p.st()).next);
        /* другой ВГ без основного Breakdown переживает обновление страницы */
        await p.click('[data-a=rnext]');
        await p.up(brk([[A, 'Aidar Testov', CA]], 14), '#frx');
        await p.reload();
        await p.waitForFunction(() => window.eval('FL').R.length);
        await p.waitForTimeout(300);
        t('Breakdown другого ВГ не потерялся после обновления страницы', /Breakdown 14\.xlsx/.test(await p.txt('#rxi')));
        /* справочник пришёл позже файлов: шаг не сбивается */
        await p.up(brk(HOME(), 15), '#frb');
        await p.evaluate(() => (window.eval('window._r=ref;ref=[];reidx();render()')));
        q = await p.st();
        const wait = q.two && q.step === 2 && (await p.locator('[data-a=rxl]').isDisabled());
        await p.evaluate(() => window.eval('ref=window._r;reidx();render()'));
        t('справочник загрузился позже файлов: шаг тот же, скачать можно только с ним', wait && (await p.locator('[data-a=rxl]').isEnabled()));
        /* исправленный Record положили в рамку для Breakdown */
        await p.up(await raw(TEAM().slice(0, 4)), '#frb');
        await p.waitForTimeout(300);
        q = await p.st();
        t('Record вместо Breakdown: принят как Record и сказано об этом', /это Record, а не Breakdown/.test(q.res) && /людей 4/.test(q.who), q);
        const [dl] = await Promise.all([p.waitForEvent('download'), p.click('[data-a=rxl]')]);
        const wb = new ExcelJS.Workbook();
        await wb.xlsx.load(require('fs').readFileSync(await dl.path()));
        t('часовой пояс Казахстана не сдвигает дату', wb.worksheets[0].getCell('D11').value.toISOString().slice(0, 10) === '2026-12-17');
        /* готовый файл испорчен: не отдаём и пишем рядом с кнопкой */
        let got = 0;
        p.on('download', () => got++);
        await p.evaluate(() => window.eval('window._b=repBook;repBook=async R=>{const P=R.persons.map((p,i)=>i?p:{...p,q:p.q.map(x=>x+1)});return window._b({...R,persons:P})}'));
        await p.click('[data-a=rxl]');
        await p.waitForSelector('#rend .note.er');
        t('файл не совпал с выгрузкой: не отдан, причина у кнопки', !got && /Файл не отдан.*Aidar Testov/.test(await p.txt('#rend .note.er')) && !(await p.locator('.okn').count()), await p.txt('#rend'));
        /* выход: имён нет и в скрытой части */
        await p.click('#lo');
        await p.waitForFunction(() => !document.querySelector('#lg').classList.contains('hid'));
        t('после выхода имён не осталось и в скрытой части', await p.evaluate(() => !/Testov|Primerov/.test(document.querySelector('#rep2').innerHTML + document.querySelector('#res').innerHTML) && !Object.keys(window._AL).some((k) => k.startsWith('r|'))));
        await p.bye();
      },
      async () => {
        /* расхождение только в Report; клавиатура; обычная проверка и строки без имени; телефон */
        const p = await enter('UTC', 390);
        await p.locator('[data-a=job][data-v=day]').focus();
        await p.keyboard.press('ArrowRight');
        t('переключатель работает стрелками', (await p.getAttribute('#p-c', 'data-job')) === 'rep' && (await p.evaluate(() => document.activeElement.dataset.v)) === 'rep');
        await p.up(await raw(TEAM()));
        await p.evaluate(() => (window.eval('ref').push({ o: 'TOO PRIMER SERVICE', c: '03-1-02-00005-26' }), window.eval('saveRef')()));
        await p.up(X('Meals report.xlsx', L.XL.write(((w) => (L.XL.utils.book_append_sheet(w, L.XL.utils.aoa_to_sheet([['Full Name', 'Organization', 'Cost Code', 'Date', '1.Breakfast', '2.Lunch', '3.Dinner'], ['Marat Uslovny', A, '03-1-02-00005-26', '17.12.2026', '06:10:00', '', ''], [A, 'Total', '', '', 1, 0, 0], ['', 'Grand Total', '', '', 1, 0, 0]]), 'R'), w))(L.XL.utils.book_new()), { type: 'array', bookType: 'xlsx' })));
        await p.click('[data-a=rnext]');
        await p.up(brk([...HOME(), [A, 'Marat Uslovny', CA]], 15), '#frb');
        let q = await p.st();
        t('расхождение только в Report: так и сказано, есть «Убрать Report»', /Исправьте это в файле Report/.test(q.end) && !/сайте Record/.test(q.end), q.end);
        await p.click('#rend [data-a=rdelp]');
        t('Report убрали: готовый Record можно скачать', (await p.st()).dl && /Расхождений нет/.test((await p.st()).end), (await p.st()).end);
        t('страница телефона не шире экрана', await p.evaluate(() => document.documentElement.scrollWidth <= innerWidth));
        /* обычная проверка: две строки совсем без имени сохранить день не мешают, как раньше */
        await p.click('[data-a=job][data-v=day]');
        await p.up(await raw([...TEAM(), ['', A, CA, 1, 0, 0, 0], ['', A, '03-1-02-00005-26', 0, 1, 0, 0]]));
        t('обычная проверка: строки без имени подряд день не останавливают', !(await p.st()).tiles.ck5 && !(await p.evaluate(() => document.querySelector('[data-a=sv]').disabled)), await p.st());
        await p.bye();
      },
      async () => {
        /* память браузера открылась позже входа: файлы дня на месте, переключатель их не стирает */
        const p = await enter('UTC', 1366, 900);
        await p.waitForFunction(() => window.eval('ready'));
        await p.up(await raw(TEAM()));
        await p.waitForTimeout(200);
        await p.reload();
        await p.waitForFunction(() => window.eval('typeof FB!=="undefined"&&FB.user') && !document.querySelector('#lg').getClientRects().length);
        await p.click('[data-a=job][data-v=rep]');
        await p.waitForFunction(() => window.eval('FL').R.length, null, { timeout: 5000 }).catch(() => {});
        await p.waitForTimeout(200);
        t('режим, выбранный во время медленного старта, не отменяется', (await p.getAttribute('#p-c', 'data-job')) === 'rep');
        t('медленная память браузера: файлы дня вернулись', (await p.evaluate(() => window.eval('FL').R.length)) === 1 && (await p.evaluate(async () => Object.keys(await window.eval('IDB').all()).filter((k) => k.startsWith('day:')).length)) === 1);
        t('медленная память браузера: справочник с сервера не заменился исходным', (await p.evaluate(() => window.eval('ref').map((x) => x.o).sort().join())) === [B, A].join(), await p.evaluate(() => window.eval('ref').length));
        /* обычная проверка: под человеком строка без имени, та же компания, другой код */
        await p.click('[data-a=job][data-v=day]');
        await p.evaluate(() => (window.eval('ref').push({ o: 'TOO PRIMER SERVICE', c: '03-1-02-00005-26' }), window.eval('saveRef')()));
        const two = (m) => raw(change(TEAM(), 'Daulet Obraztsov', (x) => [...x, { c: '03-1-02-00005-26', m, how: 'name' }]));
        await p.up(await two([0, 1, 0, 0]));
        let q = await p.st();
        t('обычная проверка: второй кост-код с другим приёмом день не останавливает', !q.tiles.ck5 && !(await p.evaluate(() => document.querySelector('[data-a=sv]').disabled)), q);
        await p.up(await two([0, 0, 1, 0]));
        q = await p.st();
        t('обычная проверка: ужин в обеих строках — больше одного приёма', q.tiles.ck3 === '1 чел.' && /Daulet Obraztsov/.test(await p.txt('#ck3')), q);
        /* все столбцы приёмов доходят до готового файла */
        await p.click('[data-a=job][data-v=rep]');
        const wb = new ExcelJS.Workbook();
        await wb.xlsx.load((await raw(TEAM())).buffer);
        const w = wb.worksheets[0];
        ['9 - PACKED MEALS', '7 - STEAK', '4 - NIGHT LUNCH'].forEach((h, i) => {
          const c = ['R', 'S', 'T'][i];
          w.getCell(c + 10).value = h;
          for (let r = 11; r <= 18; r++) w.getCell(c + r).value = 0;
          [11, 14, 18].forEach((r) => ((w.getCell(c + r).value = 1), (w.getCell('J' + r).value += 1)));
        });
        await p.up(X('Details.xlsx', await wb.xlsx.writeBuffer()));
        t('стейк вместе с ужином — больше одного приёма', (await p.st()).tiles.ck3 === '1 чел.', (await p.st()).tiles);
        w.getCell('P11').value = 0;
        w.getCell('J11').value -= 1;
        [14, 18].forEach((r) => ((w.getCell('P' + r).value -= 1), (w.getCell('J' + r).value -= 1)));
        await p.up(X('Details.xlsx', await wb.xlsx.writeBuffer()));
        await p.click('[data-a=rnext]');
        await p.up(brk(HOME(), 15), '#frb');
        const [dl] = await Promise.all([p.waitForEvent('download'), p.click('[data-a=rxl]')]);
        const o = new ExcelJS.Workbook();
        await o.xlsx.load(require('fs').readFileSync(await dl.path()));
        const V = (r) => o.worksheets[0].getRow(r).values.slice(5).join('|');
        t('packed, стейк и ночной обед есть в готовом файле', V(10) === 'Nb Meals|1 - BREAKFAST|5 - BREAKFAST (TAKE AWAY)|2 - LUNCH|3 - DINNER|9 - PACKED MEALS|7 - STEAK|4 - NIGHT LUNCH' && V(11) === '5|1|0|1|0|1|1|1', [V(10), V(11)]);
        await p.bye();
      },
    ].map((f) => f().catch((e) => t('сценарий упал: ' + e.message.slice(0, 300), false))),
  );
  t('ошибок на странице нет', !er.length, er);
  console.log(`\nИтого: ${ok} из ${ok + bad}`);
  await b.close();
  process.exit(bad ? 1 : 0);
})().catch((e) => {
  console.error('СБОЙ', e);
  process.exit(1);
});
