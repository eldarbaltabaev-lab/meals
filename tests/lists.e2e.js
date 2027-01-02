/* Справочник и списки: что уходит на сервер, когда сервер или память браузера отвечают медленно. Сервер подставной, данные вымышленные.
   Запуск: node tests/lists.e2e.js (рядом нужна папка «Главной»). */
const L = require('../../eldarbaltabaev-lab.github.io/tests/lib.js');
let ok = 0,
  bad = 0;
const t = (n, c, x) => {
  c ? ok++ : bad++;
  console.log((c ? '✓ ' : '✗ ') + n + (c || x === undefined ? '' : ' → ' + JSON.stringify(x).slice(0, 600)));
};
const U = 'users/u-permanent@gmail.com/settings/',
  PAIR = { o: 'TOO NOVAYA PROBA', c: '03-1-02-00009-26' };
(async () => {
  const s = await L.serve(L.NEW),
    b = await L.launch(),
    er = [];
  /* mem, net — задержка памяти браузера и сервера после обновления страницы, мс; fail — первый ответ сервера — ошибка */
  const open = async (o = {}, db) => {
    const c = await L.ctx(b, { viewport: { width: 1366, height: 900 } }),
      p = await c.newPage();
    p.setDefaultTimeout(12000);
    p.said = [];
    p.on('dialog', (d) => p.said.push(d.message())); // закрывает окна общий помощник L.ctx
    await p.addInitScript(
      ([d, o]) => {
        localStorage.getItem('demo-db') || localStorage.setItem('demo-db', d);
        if (!sessionStorage.getItem('slow')) return;
        if (o.mem) {
          const real = indexedDB.open.bind(indexedDB);
          IDBFactory.prototype.open = (...a) => {
            const r = {};
            setTimeout(() => {
              const q = real(...a);
              q.onupgradeneeded = () => ((r.result = q.result), r.onupgradeneeded && r.onupgradeneeded());
              q.onsuccess = () => ((r.result = q.result), r.onsuccess && r.onsuccess());
            }, o.mem);
            return r;
          };
        }
        let fb,
          n = 0;
        Object.defineProperty(window, 'FB', {
          configurable: true,
          get: () => fb,
          set: (v) => {
            const pull = v.pull;
            v.pull = async () => {
              await new Promise((k) => setTimeout(k, o.net || 0));
              if (o.fail && !n++) throw new Error('нет ответа');
              return pull.call(v);
            };
            fb = v;
          },
        });
      },
      [db || L.refDb, o],
    );
    await p.goto(s.url + '/meals/');
    await p.fill('#le', L.mail.perm);
    await p.fill('#lp', 'x');
    await p.click('#lb');
    await p.waitForFunction(() => document.querySelector('#lg').classList.contains('hid') && window.eval('SYNCED&&ready'));
    await p.waitForTimeout(200);
    p.srv = (k) => p.evaluate((k) => JSON.parse(localStorage.getItem('demo-db'))[k]?.list, U + k + '_perm');
    p.add = () => p.evaluate((x) => ((document.querySelector('#no').value = x.o), (document.querySelector('#nc').value = x.c), document.querySelector('[data-a=add]').click()), PAIR);
    p.chip = () => p.evaluate(() => document.querySelector('#sync').textContent);
    p.again = async () => {
      await p.evaluate(() => sessionStorage.setItem('slow', '1'));
      await p.reload();
      await p.waitForFunction(() => window.FB && FB.user);
    };
    p.sync = async () => {
      await p.waitForFunction(() => window.eval('SYNCED&&ready'));
      await p.waitForTimeout(250);
    };
    p.bye = async () => {
      er.push(...c.er);
      await c.close();
    };
    return p;
  };
  await Promise.all(
    [
      async () => {
        const p = await open({ net: 1200 });
        t('обычный вход: справочник с сервера, индикатор «Сохранено»', (await p.evaluate(() => window.eval('ref').length)) === 2 && /Сохранено на сервере/.test(await p.chip()), await p.chip());
        await p.evaluate(() => (window.eval('EXC').push({ n: 'Aidar Testov', o: '', k: '', c: '' }), window.eval('saveL')('e')));
        await p.waitForTimeout(200);
        await p.again();
        await p.waitForFunction(() => window.eval('ready'));
        t('сервер ещё не ответил: «Загружаю списки…»', /Загружаю списки/.test(await p.chip()), await p.chip());
        await p.add();
        await p.evaluate(() => ((document.querySelector('#Len').value = 'Berik Primerov'), document.querySelector('[data-a=ladd][data-l=e]').click()));
        t('правка до ответа сервера не принята, и сказано почему', p.said.length === 2 && /ещё не пришли с сервера/.test(p.said[0]), p.said);
        t('введённое не стёрто', (await p.evaluate(() => document.querySelector('#no').value)) === PAIR.o);
        await p.sync();
        t('справочник и исключения на сервере целы', (await p.srv('ref')).length === 2 && (await p.srv('exc')).length === 1, [(await p.srv('ref')).length, (await p.srv('exc')).length]);
        t('на экране списки с сервера', (await p.evaluate(() => window.eval('ref').length)) === 2 && (await p.evaluate(() => window.eval('EXC').length)) === 1);
        await p.add();
        await p.waitForTimeout(250);
        t('сервер ответил: правка добавила одну пару', (await p.srv('ref')).length === 3 && p.said.length === 2, (await p.srv('ref')).length);
        /* «обновить данные с сервера» */
        await p.click('#sync');
        await p.evaluate(() => document.querySelector('[data-a=rr]').click());
        t('во время обновления с сервера правки тоже закрыты', p.said.length === 3 && /ещё не пришли/.test(p.said[2]), p.said);
        await p.sync();
        t('после обновления всё на месте', (await p.srv('ref')).length === 3 && /Сохранено на сервере/.test(await p.chip()));
        await p.bye();
      },
      async () => {
        const p = await open({ net: 300, fail: 1 });
        await p.again();
        await p.waitForFunction(() => /не загружены/.test(document.querySelector('#sync').textContent));
        await p.add();
        t('сервер не ответил: правка не принята', p.said.length === 1 && (await p.srv('ref')).length === 2, p.said);
        await p.click('#sync');
        await p.sync();
        await p.add();
        await p.waitForTimeout(250);
        t('нажали «Повторить»: списки пришли, правка записана', (await p.srv('ref')).length === 3 && p.said.length === 1, [(await p.srv('ref')).length, p.said]);
        await p.bye();
      },
      async () => {
        const p = await open({ mem: 1200 });
        await p.again();
        await p.sync();
        t('память браузера открылась позже сервера: справочник прежний', (await p.evaluate(() => window.eval('ref').length)) === 2);
        await p.add();
        await p.waitForTimeout(250);
        t('и на сервере к нему добавилась одна пара', (await p.srv('ref')).length === 3, (await p.srv('ref')).length);
        /* на сервере списка нет, свой только в браузере */
        await p.evaluate((k) => {
          const d = JSON.parse(localStorage.getItem('demo-db'));
          delete d[k];
          localStorage.setItem('demo-db', JSON.stringify(d));
        }, U + 'ref_perm');
        await p.again();
        await p.waitForTimeout(500);
        t('списка на сервере нет, память ещё закрыта: исходный не записан', (await p.srv('ref')) === undefined && /Загружаю списки/.test(await p.chip()), [await p.srv('ref'), await p.chip()]);
        await p.sync();
        t('память открылась: на сервер ушёл свой справочник', (await p.srv('ref')).length === 3 && (await p.evaluate(() => window.eval('ref').length)) === 3, (await p.srv('ref')).length);
        await p.bye();
      },
      async () => {
        /* самый первый вход: на сервере пусто */
        const p = await open({}, '{}');
        t('первый вход: на сервер записан исходный справочник, можно править', (await p.srv('ref')).length > 100 && /Сохранено на сервере/.test(await p.chip()));
        const n = (await p.srv('ref')).length;
        await p.add();
        await p.waitForTimeout(250);
        t('первая правка записана', (await p.srv('ref')).length === n + 1);
        /* выход закрывает правки до следующего ответа сервера */
        await p.click('#lo');
        await p.waitForFunction(() => !document.querySelector('#lg').classList.contains('hid'));
        t('после выхода списки снова закрыты', !(await p.evaluate(() => window.eval('SYNCED'))));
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
