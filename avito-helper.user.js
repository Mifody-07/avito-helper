// ==UserScript==
// @name         Авито: помощник
// @namespace    avito-helper-userscript
// @version      0.14.2
// @description  Помощник для покупки и продажи на Авито: подсказки по цене, фильтры, быстрый просмотр объявлений и экспорт в Excel и CSV.
// @match        https://www.avito.ru/*
// @noframes
// @run-at       document-idle
// @grant        GM_getValue
// @grant        GM_setValue
// ==/UserScript==

/* Скрипт только читает выдачу: ничего не нажимает и не отправляет.
 * Запросы — только к avito.ru (следующие страницы той же выдачи, по кнопке)
 * и хранилище Tampermonkey.
 */

(() => {
  'use strict';

  // =====================================================================
  //  НАСТРОЙКИ — править здесь
  // =====================================================================

  const CONFIG = {
    trimLow: 0.4,            // нереалистичная цена: ниже медианы × trimLow — не считается
    trimHigh: 2.5,           // выше медианы × trimHigh — не считается
    minPrice: 50,            // цены ниже (1 ₽, 10 ₽ «за просмотр») — не считаются
    maxExtraPages: 4,        // кнопка «Проанализировать ещё страницу»: сколько следующих страниц можно догрузить
    pauseMinSec: 3,          // пауза перед загрузкой следующей страницы: случайно от min до max
    pauseMaxSec: 5,
    descPauseMinSec: 2,      // «Проверить полные описания»: пауза между объявлениями, случайно от min до max
    descPauseMaxSec: 4,
    descKeep: 800,           // сколько полных описаний помнить (старые забываются)
    dimExcluded: true,       // приглушать на странице объявления, не попавшие в расчёт
    dimOpacity: 0.15,        // насколько видны приглушённые: 1 — как обычно, 0 — совсем не видно
    defaultExclude: 'куплю, комплект, набор, обмен, на запчасти, нерабоч',
    defaultExcludeDesc: '',  // слова для поля «Не учитывать, если в описании есть»
    // Размер и место панели — как у окна «Сообщения» Авито (замер 2026-10-31), только слева.
    // Постоянные: панель никогда не подстраивается под окно сообщений.
    panelWidth: 411,         // ширина раскрытой панели, px — наибольшая; если не хватает места
    panelMinWidth: 300,      //   до объявлений, панель уже (но не уже этого), чтобы не закрывать фото
    panelHeight: 590,        // высота раскрытой панели, px (меньше, если экран ниже)
    headerHeight: 74,        // высота шапки раскрытой панели, px
    collapsedWidth: 260,     // свёрнутая плашка: ширина, px
    collapsedHeight: 52,     // свёрнутая плашка: высота, px
    panelLeft: 20,           // отступ от левого края экрана, px
  };

  // =====================================================================

  const K = { filters: 'filters_v1', ui: 'ui_v1', mode: 'mode_v1', desc: 'desc_v1', hide: 'hide_v1', opacity: 'opacity_v1', size: 'size_v1', trim: 'trim_v1' };
  const get = (k, def) => { const v = GM_getValue(k); return v === undefined ? def : v; };
  const set = (k, v) => GM_setValue(k, v);

  const sleep = ms => new Promise(r => setTimeout(r, ms));
  const fmt = n => (n == null || isNaN(n)) ? '—' : Math.round(n).toLocaleString('ru-RU');
  // Текст для сравнения слов: строчные, ё → е, любые пробелы (в т.ч. неразрывные) — один пробел,
  // латинские буквы-двойники → русские («нa зaпчacти» с латинскими a и c = «на запчасти»).
  const LOOKALIKE = { a: 'а', c: 'с', e: 'е', o: 'о', p: 'р', x: 'х', y: 'у', k: 'к', m: 'м', t: 'т', b: 'в', h: 'н' };
  const norm = s => (s || '').toLowerCase().replace(/ё/g, 'е').replace(/[acepoxykmtbh]/g, ch => LOOKALIKE[ch])
    .replace(/\s+/g, ' ').trim();
  const words = s => (s || '').split(',').map(norm).filter(Boolean);
  const quantile = (sorted, q) => {
    if (!sorted.length) return null;
    const pos = (sorted.length - 1) * q, lo = Math.floor(pos), hi = Math.ceil(pos);
    return sorted[lo] + (sorted[hi] - sorted[lo]) * (pos - lo);
  };

  // --- выдача -----------------------------------------------------------

  const queryText = () => new URL(location.href).searchParams.get('q') || '';
  // Ключ фильтров и истории: текст запроса, а без него — путь каталога.
  const queryKey = () => (queryText() || location.pathname).trim().toLowerCase();

  function cardPrice(card) {
    const meta = card.querySelector('[itemprop="price"]');
    if (meta && +meta.getAttribute('content')) return +meta.getAttribute('content');
    const el = card.querySelector('[data-marker="item-price"]');
    const txt = el ? el.textContent : ((card.textContent.match(/[\d\s ]+₽/) || [''])[0]);
    return +txt.replace(/[^\d]/g, '') || 0;
  }

  // Описание из карточки выдачи — это только начало текста, которое Авито показывает в списке.
  // Полное описание есть лишь на странице самого объявления.
  function cardDesc(card) {
    const meta = card.querySelector('meta[itemprop="description"]');
    if (meta && meta.getAttribute('content')) return meta.getAttribute('content');
    const el = card.querySelector('[data-marker="item-description"], [data-marker*="description" i], [class*="description" i]');
    if (el) return el.textContent;
    // У Авито (замер diag_search.js, 2026-10-31) начало описания — абзац <p> без data-marker,
    // обрезанный «...». Берём самый длинный такой абзац; если не нашли — весь текст карточки.
    const ps = [...card.querySelectorAll('p:not([data-marker])')].map(p => p.textContent.trim()).filter(t => t.length > 40);
    if (ps.length) return ps.sort((a, b) => b.length - a.length)[0];
    const c = card.cloneNode(true);
    c.querySelectorAll('.avh-qv, [data-marker="item-title"]').forEach(x => x.remove());
    return c.textContent;
  }

  // Плашка «Забронировано»: одна проверка и для выдачи, и для главной, и для страницы объявления.
  const isReserved = text => /забронирован/i.test(text);

  // Полные описания (со страниц объявлений): { id: текст }, хранятся в Tampermonkey.
  let fullDescs = get(K.desc, {});
  function saveFullDesc(id, text) {
    if (!id || !text) return;
    delete fullDescs[id];
    fullDescs[id] = text.slice(0, 5000);
    const ids = Object.keys(fullDescs);
    if (ids.length > CONFIG.descKeep) for (const old of ids.slice(0, ids.length - CONFIG.descKeep)) delete fullDescs[old];
    set(K.desc, fullDescs);
  }

  function parseCards(root) {
    return [...root.querySelectorAll('[data-marker="item"]')].map(card => {
      const a = card.querySelector('a[data-marker="item-title"]') || card.querySelector('[data-marker="item-title"] a');
      const titleEl = card.querySelector('[data-marker="item-title"]');
      const href = a ? a.getAttribute('href') : '';
      return {
        id: card.getAttribute('data-item-id') || href,
        title: (titleEl ? titleEl.textContent : '').trim(),
        price: cardPrice(card),
        desc: (fullDescs[card.getAttribute('data-item-id')] || cardDesc(card)).replace(/\s+/g, ' ').trim(),
        fullDesc: !!fullDescs[card.getAttribute('data-item-id')],
        reserved: isReserved(card.textContent),
        url: href ? new URL(href, location.origin).href : '',
        card,
      };
    }).filter(x => x.id);
  }

  // Объявления с догруженных страниц (без DOM-узлов на текущей странице).
  let extra = [];
  let extraPages = 0;
  let extraNodes = [];     // карточки догруженных страниц, вставленные в список
  let binFilter = null;    // выбран столбик графика: показывать только объявления {lo, hi, last}
  let selLabel = null;     // подпись выбранного столбика для шапки
  let pageCounts = [];     // сколько объявлений дала каждая страница: [стр.1, +стр.2, …]
  let loading = false;
  let lastDoc = null;      // последняя догруженная страница — по ней видно, есть ли следующая

  // Есть ли у выдачи следующая страница: кнопка «следующая» в пагинации Авито,
  // а если её не нашлось — ссылка на страницу с номером больше текущей (?p=N).
  function hasNextPage() {
    const root = lastDoc || document;
    const next = root.querySelector('[data-marker="pagination-button/nextPage"], [data-marker="pagination-button/next"]');
    if (next) return !(next.hasAttribute('disabled') || next.getAttribute('aria-disabled') === 'true');
    const cur = (+new URL(location.href).searchParams.get('p') || 1) + extraPages;
    return [...root.querySelectorAll('a[href*="p="]')].some(a => {
      try { return +new URL(a.getAttribute('href'), location.origin).searchParams.get('p') > cur; } catch { return false; }
    });
  }

  function allItems() {
    const seen = new Set(), out = [];
    for (const it of [...parseCards(document), ...extra]) {
      if (seen.has(it.id)) continue;
      seen.add(it.id); out.push(it);
    }
    return out;
  }

  // Режим: «buy» — покупаю (забронированные не считаются и скрыты: их уже купили),
  // «sell» — продаю (забронированные считаются: это цены, по которым реально покупают).
  const mode = () => get(K.mode, 'buy');
  // Неподходящие объявления на странице: false — бледные, true — скрыты совсем.
  const hideExcluded = () => get(K.hide, false);
  // Скрывать ли забронированные: на выдаче и на главной решает один и тот же режим.
  const hidesReserved = () => mode() === 'buy';
  // Отсеивать ли слишком дешёвые и слишком дорогие объявления (пороги trimLow и trimHigh).
  const trimPrices = () => get(K.trim, true);

  function compute() {
    const f = get(K.filters, {})[queryKey()] || { inc: '', exc: CONFIG.defaultExclude, excDesc: CONFIG.defaultExcludeDesc };
    const inc = words(f.inc), exc = words(f.exc), excDesc = words(f.excDesc);
    const items = allItems();
    for (const it of items) {
      const t = norm(it.title), dsc = norm(it.desc);
      it.reason = hidesReserved() && it.reserved ? 'забронировано'
        : !it.price || it.price < CONFIG.minPrice ? 'без цены'
        : inc.length && !inc.some(w => t.includes(w)) ? 'нет нужного слова'
        : exc.some(w => t.includes(w)) ? 'исключённое слово'
        : excDesc.some(w => dsc.includes(w)) ? 'слово в описании' : '';
    }
    const pre = items.filter(x => !x.reason).map(x => x.price).sort((a, b) => a - b);
    const m0 = quantile(pre, 0.5);
    if (trimPrices()) for (const it of items) {
      if (it.reason) continue;
      if (it.price < m0 * CONFIG.trimLow) it.reason = 'нереалистично низкая цена';
      else if (it.price > m0 * CONFIG.trimHigh) it.reason = 'нереалистично высокая цена';
    }
    const kept = items.filter(x => !x.reason);
    const p = kept.map(x => x.price).sort((a, b) => a - b);
    const stats = {
      total: items.length, n: p.length, prices: p,
      min: p[0], max: p[p.length - 1],
      med: quantile(p, 0.5), q1: quantile(p, 0.25), q3: quantile(p, 0.75), p40: quantile(p, 0.4),
      avg: p.length ? p.reduce((s, x) => s + x, 0) / p.length : null,
    };
    return { f, items, stats };
  }

  // --- окно -------------------------------------------------------------

  const host = document.createElement('div');
  const shadow = host.attachShadow({ mode: 'open' });
  shadow.innerHTML = `<style>
    :host{all:initial}
    .w{position:fixed;z-index:2147483000;bottom:0;left:24px;width:320px;display:flex;flex-direction:column;box-sizing:border-box;font-size:13px;line-height:1.35;color:#000;
       background:#fff;border-radius:3px;box-shadow:rgba(0,0,0,.15) 0 5px 17px 0}
    .h{display:flex;align-items:center;gap:6px;height:74px;padding:0 4px 0 16px;box-sizing:border-box;cursor:pointer;user-select:none}
    .h b{flex:none;font-size:21px;font-weight:700}
    .h .sum{margin-left:auto;min-width:0;display:flex;overflow:hidden}
    .w.open.filtered .h b{display:none}
    .fchip{min-width:0}.fchip span{overflow:hidden;text-overflow:ellipsis}
    .hm{display:flex;background:#f2f3f5;border-radius:10px;padding:2px;flex:none}
    .hm button{border:0;background:none;border-radius:8px;padding:5px 7px;font:inherit;font-size:12px;font-weight:600;color:#555;cursor:pointer}
    .hm button.on{background:#fff;color:#000;box-shadow:0 1px 3px rgba(0,0,0,.12)}
    .w:not(.open) .hm{display:none}
    .w.open .sum .med{display:none}
    .h .sum{font-size:15px;font-weight:700;color:#1a5fd0;font-variant-numeric:tabular-nums}
    .w:not(.open) .h b{font-size:17px}
    .w:not(.open) .h .sum{font-size:14px}
    .h .gear{width:32px;height:32px;border-radius:50%;display:flex;align-items:center;justify-content:center;flex:none;margin-left:2px}
    .h .gear:hover,.h .gear.on{background:rgba(0,0,0,.06)}
    .h .gear svg{transform:none!important}
    .w:not(.open) .h .gear{display:none}
    .set{position:absolute;left:12px;right:12px;z-index:3;background:#fff;border-radius:12px;box-shadow:0 6px 24px rgba(0,0,0,.18);padding:12px 14px;font-size:13px}
    .set[hidden]{display:none}
    .set h4{margin:0 0 8px;font-size:14px}
    .set .row2{display:flex;align-items:center;justify-content:space-between;gap:10px;margin:8px 0}
    .set .seg{display:inline-flex;background:#f2f3f5;border-radius:8px;padding:2px}
    .set .seg button{border:0;background:none;border-radius:6px;padding:4px 10px;font:inherit;font-size:12px;color:#555;cursor:pointer}
    .set .seg button.on{background:#fff;color:#000;box-shadow:0 1px 2px rgba(0,0,0,.12)}
    .set input[type=range]{width:130px}
    .set .lnk{border:0;background:none;color:#1a5fd0;font:inherit;font-size:12px;cursor:pointer;padding:0}
    .rz{position:absolute;z-index:4}
    .w:not(.open) .rz{display:none}
    .rz-n{top:-4px;left:12px;right:12px;height:8px;cursor:ns-resize}
    .rz-e{top:12px;bottom:0;right:-4px;width:8px;cursor:ew-resize}
    .rz-ne{top:-5px;right:-5px;width:16px;height:16px;cursor:nesw-resize}
    .h .tg{width:32px;height:32px;border-radius:50%;display:flex;align-items:center;justify-content:center;flex:none}
    .h:hover .tg{background:rgba(0,0,0,.05)}
    .h svg{width:20px;height:20px;transition:transform .15s}
    .w.open .h svg{transform:rotate(180deg)}
    .h{flex:none}
    .b{flex:1 1 auto;min-height:0;padding:0 16px 14px;max-height:calc(100vh - 140px);overflow:auto}
    .cnt{font-size:12px;margin-bottom:8px;display:flex;flex-wrap:wrap;align-items:baseline;gap:5px}
    .cnt b{font-size:15px}
    .chip{font-size:11px;color:#555;background:#eef0f3;border-radius:9px;padding:1px 7px;cursor:help}
    .pages{font-size:11px;color:#777;margin:-4px 0 8px}
    .rec{display:flex;gap:8px;margin:0 0 10px}
    .rec div{flex:1;background:#f2f3f5;border-radius:12px;padding:7px 10px;cursor:help}
    .rec span{display:block;font-size:11px;color:#666}
    .rec b{font-size:16px;font-variant-numeric:tabular-nums;white-space:nowrap}
    .rec .sell b{color:#0a8a3c}
    .st{display:flex;justify-content:space-between;font-size:11px;line-height:14px;color:#666;font-variant-numeric:tabular-nums;white-space:nowrap;margin:2px 0 4px}
    .st b{display:block;font-size:13px;line-height:18px;color:#1a1a1a}
    .st .md{text-align:center}.st .mx{text-align:right}
    .st .md b{font-size:15px;color:#1a5fd0}
    .peak ol{margin:2px 0 0;padding-left:18px}
    .peak li{line-height:18px}
    .sub{font-size:11px;color:#777;margin:4px 0 6px}
    .hg{position:relative;display:flex;align-items:flex-end;gap:2px;height:64px;border-bottom:1px solid #c9ced6;margin-top:2px}
    .hg .col{flex:1;min-width:0;height:100%;display:flex;flex-direction:column;justify-content:flex-end;align-items:stretch}
    .hg .col em{font-style:normal;font-size:10px;line-height:12px;text-align:center;color:#555;font-variant-numeric:tabular-nums}
    .hg .col.pk em{color:#1a5fd0;font-weight:700}
    .hg .col i{display:block;width:100%;background:#9cc3f5;border-radius:3px 3px 0 0}
    .hg .col.pk i{background:#1a5fd0}
    .hg .col{cursor:pointer}
    .hg.picked .col:not(.sel){opacity:.35}
    .hg .col.sel i{background:#0a8a3c}.hg .col.sel em{color:#0a8a3c;font-weight:700}
    .peak li[data-bin]{cursor:pointer}.peak li[data-bin]:hover{text-decoration:underline}
    .fchip{display:inline-flex;align-items:center;gap:4px;background:#e9f6ee;color:#0a8a3c;border-radius:10px;padding:4px 4px 4px 8px;font-size:12px;font-weight:700;white-space:nowrap}
    .fchip i{flex:none;font-style:normal;display:inline-flex;align-items:center;justify-content:center;width:20px;height:20px;border-radius:50%;background:#fff;color:#000;font-size:12px}
    .fchip:hover i{background:#000;color:#fff}
    .hg .col:hover i{background:#5f97e0}
    .hg .ml{position:absolute;top:13px;bottom:0;width:0;border-left:2px dashed #222;pointer-events:none}
    .hgbox{margin:10px 0 4px;padding-top:8px;border-top:1px solid #eceef1}
    .peak{font-size:12px;margin-bottom:6px}
    .hgax{display:flex;justify-content:space-between;font-size:11px;color:#777;margin-top:3px;font-variant-numeric:tabular-nums}
    label{display:block;font-size:12px;color:#555;margin-top:5px}
    textarea{display:block;width:100%;box-sizing:border-box;padding:6px 8px;border:1px solid #d5d9df;border-radius:8px;font:inherit;font-size:12px;line-height:16px;resize:none;overflow:hidden;margin-top:2px}
    .btns{display:flex;flex-wrap:wrap;gap:5px;margin-top:8px}
    .btns button{flex:1 1 auto;padding:7px 10px;border:0;background:#f2f3f5;border-radius:8px;cursor:pointer;font:inherit;font-size:12px;font-weight:600}
    .btns button:hover:not(:disabled){background:#e7e9ec}
    .btns button:disabled{opacity:.5;cursor:default}
    .msg{font-size:12px;color:#a15c00;margin-top:5px;min-height:0}
    .small{font-size:11px;color:#777}
    .qv{position:fixed;inset:0;z-index:2147483001;background:rgba(0,0,0,.45);display:flex;align-items:center;justify-content:center;padding:24px;box-sizing:border-box}
    .qv[hidden]{display:none}
    .qvb{position:relative;display:flex;gap:20px;width:min(1280px,100%);height:min(900px,100%);background:#fff;border-radius:16px;padding:20px;box-sizing:border-box;color:#000;font-size:14px;line-height:1.4;box-shadow:0 10px 40px rgba(0,0,0,.25)}
    .qvx{position:absolute;top:10px;right:10px;width:36px;height:36px;border:0;border-radius:50%;background:#f2f3f5;font-size:16px;cursor:pointer}
    .qvx:hover{background:#e7e9ec}
    .qvg{flex:0 0 60%;display:flex;flex-direction:column;gap:8px;min-width:0;min-height:0}
    .qvm{position:relative;flex:1;min-height:0;background:#f2f3f5;border-radius:12px;overflow:hidden;display:flex;align-items:center;justify-content:center}
    .qvm .slot{position:absolute;inset:0;display:flex;align-items:center;justify-content:center}
    .qvm img,.qvm video{max-width:100%;max-height:100%;object-fit:contain}
    .qvm iframe{width:100%;height:100%;border:0}
    .qvt .vt{width:72px;height:54px;flex:none;border-radius:6px;background:#222;color:#fff;display:flex;align-items:center;justify-content:center;font-size:20px;cursor:pointer;opacity:.7}
    .qvt .vt.on{opacity:1;outline:2px solid #1a5fd0}
    .vh{font-size:13px;color:#1a5fd0}
    .kinl{position:absolute;top:8px;left:8px;z-index:2;background:rgba(0,0,0,.6);color:#fff;border-radius:8px;padding:3px 8px;font-size:12px;text-decoration:none}
    .avv{position:relative;display:flex;width:100%;height:100%;align-items:center;justify-content:center;background:#111;text-decoration:none}
    .avv img{max-width:100%;max-height:100%;object-fit:contain;opacity:.75}
    .avp{position:absolute;width:72px;height:72px;border-radius:50%;background:rgba(255,255,255,.92);color:#000;font-size:30px;display:flex;align-items:center;justify-content:center}
    .avt{position:absolute;bottom:16px;left:50%;transform:translateX(-50%);background:rgba(0,0,0,.65);color:#fff;border-radius:10px;padding:6px 12px;font-size:14px;white-space:nowrap}
    .qvm button{z-index:1;position:absolute;top:50%;transform:translateY(-50%);width:36px;height:36px;border:0;border-radius:50%;background:rgba(255,255,255,.9);font-size:18px;cursor:pointer}
    .qvm .pv{left:8px}.qvm .nx{right:8px}
    .qvm .cnt2{z-index:1;position:absolute;bottom:8px;right:10px;background:rgba(0,0,0,.55);color:#fff;border-radius:8px;padding:1px 7px;font-size:12px}
    .qvt{display:flex;gap:6px;overflow-x:auto;padding-bottom:2px}
    .qvt img{width:72px;height:54px;object-fit:cover;border-radius:6px;cursor:pointer;opacity:.6;flex:none}
    .qvt img.on{opacity:1;outline:2px solid #1a5fd0}
    .qvi{flex:1;min-width:0;overflow:auto;padding-right:30px}
    .qvi h2{font-size:20px;line-height:1.25;margin:0 0 6px}
    .qvi .pr{font-size:24px;font-weight:700;margin:0 0 4px}
    .qvi .meta{font-size:12px;color:#666;margin-bottom:10px}
    .qvi .tag.est{background:#eef3ff;color:#1a4fb0}
    .qvi .tag{display:inline-block;background:#fff3d6;color:#8a5a00;border-radius:8px;padding:1px 8px;font-size:12px;font-weight:600;margin:0 0 8px}
    .qvi h3{font-size:14px;margin:12px 0 4px}
    .qvi ul{margin:0;padding-left:18px}
    .qvi li{margin:1px 0}
    .qvi .ds{white-space:pre-wrap;word-break:break-word}
    .qvi .go{display:inline-block;margin-top:14px;background:#00aaff;color:#fff;text-decoration:none;border-radius:10px;padding:9px 16px;font-weight:600}
    .qvi .go:hover{background:#0098e6}
    .qvl{margin:auto;color:#666}
  </style>
  <div class="w"><div class="h" title="Свернуть / развернуть"><b>Цены</b><span class="hm"></span><span class="sum"></span>
    <span class="gear" title="Настройки"><svg viewBox="0 0 20 20" fill="none" stroke="#000" stroke-width="1.6" stroke-linejoin="round"><path d="M8.6 2.5h2.8l.4 2.1 1.6.9 2-.8 1.4 2.4-1.6 1.4v1.9l1.6 1.4-1.4 2.4-2-.8-1.6.9-.4 2.1H8.6l-.4-2.1-1.6-.9-2 .8-1.4-2.4 1.6-1.4V8.5L3.2 7.1l1.4-2.4 2 .8 1.6-.9z"/><circle cx="10" cy="10" r="2.4"/></svg></span>
    <span class="tg"><svg viewBox="0 0 20 20" fill="none" stroke="#000" stroke-width="2" stroke-linecap="round"><path d="M5 12.5l5-5 5 5"/></svg></span></div>
  <div class="set" hidden></div>
  <div class="b"></div>
  <div class="rz rz-n" title="Потяните, чтобы изменить высоту"></div><div class="rz rz-e" title="Потяните, чтобы изменить ширину"></div><div class="rz rz-ne" title="Потяните, чтобы изменить размер"></div></div>
  <div class="qv" hidden><div class="qvb"><button class="qvx" title="Закрыть (Esc)">✕</button><div class="in" style="display:contents"></div></div></div>`;
  const win = shadow.querySelector('.w');
  const body = shadow.querySelector('.b');
  const sum = shadow.querySelector('.sum');

  // Панель стоит в левом нижнем углу, зеркально окну «Сообщения» справа: тот же размер
  // и стиль, раскрывается вверх. При каждой загрузке страницы свёрнута.
  const ui = { min: true };
  win.style.left = CONFIG.panelLeft + 'px';
  win.style.maxWidth = `calc(100vw - ${2 * CONFIG.panelLeft}px)`;
  win.style.fontFamily = '"Primary Sans", Manrope, Arial, "Helvetica Neue", Helvetica, sans-serif';

  // Ширина раскрытой панели: до левого края объявлений с зазором 12px. Считается один раз
  // и заново только при изменении окна браузера — пока панель открыта, не меняется.
  let openW = null;
  function openWidth() {
    if (openW) return openW;
    const card = document.querySelector('[data-marker="item"]');
    const room = card ? Math.round(card.getBoundingClientRect().left) - 12 - CONFIG.panelLeft : CONFIG.panelWidth;
    openW = Math.max(CONFIG.panelMinWidth, Math.min(CONFIG.panelWidth, room > 0 ? room : CONFIG.panelWidth));
    return openW;
  }
  window.addEventListener('resize', () => { openW = null; place(); });

  function place() {
    shadow.querySelector('.h').style.height = (ui.min ? CONFIG.collapsedHeight : CONFIG.headerHeight) + 'px';
    const own = get(K.size, null);      // размер, который пользователь задал, потянув за край
    win.style.width = (ui.min ? CONFIG.collapsedWidth : own ? Math.min(own.w, window.innerWidth - CONFIG.panelLeft - 8) : openWidth()) + 'px';
    win.style.height = ui.min ? '' : `min(${own ? own.h : CONFIG.panelHeight}px, calc(100vh - 16px))`;
    if (ui.min) shadow.querySelector('.set').hidden = true;
    setPos();
    body.style.maxHeight = ui.min ? '' : 'none';
    win.classList.toggle('open', !ui.min);
    body.style.display = ui.min ? 'none' : '';
  }

  shadow.querySelector('.h').addEventListener('click', e => {
    if (e.target.closest('.fchip')) { binFilter = null; render(); return; }   // сброс фильтра по столбику
    const mb = e.target.closest('[data-m]');
    if (mb) { set(K.mode, mb.dataset.m); render(); return; }                    // режим Покупаю / Продаю
    if (e.target.closest('.hm')) return;
    if (e.target.closest('.gear')) { toggleSettings(); return; }
    ui.min = !ui.min; place(); body.querySelectorAll('textarea').forEach(fitHeight); });

  // --- настройки -------------------------------------------------------
  const setBox = shadow.querySelector('.set');
  const setPos = () => { setBox.style.top = (CONFIG.headerHeight - 4) + 'px'; };

  function toggleSettings() {
    setBox.hidden = !setBox.hidden;
    shadow.querySelector('.gear').classList.toggle('on', !setBox.hidden);
    if (!setBox.hidden) renderSettings();
  }

  function renderSettings() {
    const hide = hideExcluded(), op = get(K.opacity, CONFIG.dimOpacity), trim = trimPrices();
    setBox.innerHTML = `
      <h4>Настройки</h4>
      <div class="row2" title="Вкл: цены ниже ${String(CONFIG.trimLow).replace('.', ',')} и выше ${String(CONFIG.trimHigh).replace('.', ',')} медианы не считаются. Выкл: считаются все цены от ${CONFIG.minPrice} ₽."><span>Отсеивать слишком дешёвые и дорогие</span>
        <span class="seg"><button data-t="1" class="${trim ? 'on' : ''}">вкл</button><button data-t="0" class="${trim ? '' : 'on'}">выкл</button></span></div>
      <div class="row2"><span>Неподходящие объявления</span>
        <span class="seg"><button data-h="0" class="${hide ? '' : 'on'}">бледные</button><button data-h="1" class="${hide ? 'on' : ''}">скрыть</button></span></div>
      <div class="row2" style="${hide ? 'opacity:.4' : ''}"><span>Прозрачность бледных</span>
        <input type="range" min="0.05" max="0.7" step="0.05" value="${op}" title="${Math.round(op * 100)}% видимости" ${hide ? 'disabled' : ''}></div>
      <div class="row2"><span>Размер окна</span>
        <button class="lnk" data-a="size">${get(K.size, null) ? 'вернуть стандартный' : 'тяните за верхний или правый край'}</button></div>`;
    for (const b of setBox.querySelectorAll('[data-h]')) b.addEventListener('click', () => { set(K.hide, b.dataset.h === '1'); renderSettings(); render(); });
    // Сброс фильтра по столбику: столбики графика пересчитываются, выбранного может больше не быть.
    for (const b of setBox.querySelectorAll('[data-t]')) b.addEventListener('click', () => { set(K.trim, b.dataset.t === '1'); binFilter = null; renderSettings(); render(); });
    const r = setBox.querySelector('input[type=range]');
    r.addEventListener('input', () => { set(K.opacity, +r.value); r.title = Math.round(r.value * 100) + '% видимости'; render(); });
    setBox.querySelector('[data-a="size"]').addEventListener('click', () => { set(K.size, null); place(); renderSettings(); });
  }

  // --- изменение размера: верхний край — высота, правый — ширина, угол — оба ----------
  for (const h of shadow.querySelectorAll('.rz')) {
    h.addEventListener('mousedown', e => {
      e.preventDefault();
      const r0 = win.getBoundingClientRect(), x0 = e.clientX, y0 = e.clientY;
      const wE = h.classList.contains('rz-e') || h.classList.contains('rz-ne');
      const wN = h.classList.contains('rz-n') || h.classList.contains('rz-ne');
      let w = r0.width, hgt = r0.height;
      const move = ev => {
        if (wE) w = Math.max(CONFIG.panelMinWidth, Math.min(window.innerWidth - CONFIG.panelLeft - 8, r0.width + ev.clientX - x0));
        if (wN) hgt = Math.max(300, Math.min(window.innerHeight - 16, r0.height - (ev.clientY - y0)));
        win.style.width = w + 'px'; win.style.height = hgt + 'px';
      };
      const up = () => {
        document.removeEventListener('mousemove', move); document.removeEventListener('mouseup', up);
        set(K.size, { w: Math.round(w), h: Math.round(hgt) });
        if (!setBox.hidden) renderSettings();
      };
      document.addEventListener('mousemove', move); document.addEventListener('mouseup', up);
    });
  }

  let message = '';

  function render() {
    restoreExtraCards();
    selLabel = null;
    const { f, items, stats } = compute();
    const key = queryKey();
    const active = document.activeElement === host ? shadow.activeElement : null;
    if (active && active.tagName === 'TEXTAREA') { applyDim(items); return; }   // не мешать набору

    const m = mode();
    body.innerHTML = `
      <div class="cnt"><span title="В расчёте из просмотренных объявлений"><b>${stats.n}</b> из ${stats.total}</span>${excludedChips(items)}</div>
      ${pageCounts.length > 1 ? `<div class="pages">${pageCounts.map((c, i) => i ? `стр. ${i + 1}: +${c}` : `стр. 1: ${c}`).join(' · ')}</div>` : ''}
      ${stats.n ? `
      ${recHtml(stats, m)}
      ${statsHtml(stats)}
      ${histHtml(stats)}` : ''}
      <label>Учитывать, если в названии есть:<textarea rows="1" data-f="inc" placeholder="любое из слов через запятую: 2696 v2, 2696v2">${esc(f.inc)}</textarea></label>
      <label>Не учитывать, если в названии есть:<textarea rows="1" data-f="exc">${esc(f.exc)}</textarea></label>
      <label title="Проверяется начало описания, которое Авито показывает в списке объявлений">Не учитывать, если в описании есть:<textarea rows="1" data-f="excDesc" placeholder="например: не работает, не включается, на запчасти">${esc(f.excDesc || '')}</textarea></label>
      <div class="btns">
        ${moreButton()}
        <button data-a="xlsx" title="Скачать готовую таблицу Excel">Скачать Excel</button>
        <button data-a="csv" title="Скачать данные в CSV">CSV</button>
        ${descButton(items, f)}
      </div>
      <div class="msg">${esc(message)}</div>`;

    // Поля слов растут по высоте под текст, чтобы были видны все слова. Enter — применить.
    for (const inp of body.querySelectorAll('textarea')) {
      inp.addEventListener('input', () => fitHeight(inp));
      inp.addEventListener('change', () => {
        const all = get(K.filters, {});
        const cur = all[key] || { inc: '', exc: CONFIG.defaultExclude, excDesc: CONFIG.defaultExcludeDesc };
        cur[inp.dataset.f] = inp.value.replace(/\s*\n\s*/g, ', ');   // вставка с переносами строк
        all[key] = cur; set(K.filters, all);
        inp.blur(); render();
      });
      inp.addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); inp.dispatchEvent(new Event('change')); } });
    }
    // Режим — в шапке раскрытой панели (в свёрнутой не виден).
    shadow.querySelector('.hm').innerHTML = `
      <button data-m="buy" class="${m === 'buy' ? 'on' : ''}" title="Забронированные объявления скрыты и не считаются — их уже купили">Покупаю</button>
      <button data-m="sell" class="${m === 'sell' ? 'on' : ''}" title="Забронированные считаются — это цены, по которым реально покупают">Продаю</button>`;
    body.querySelector('[data-a="more"]').addEventListener('click', loadMore);
    for (const el of body.querySelectorAll('[data-bin]')) el.addEventListener('click', () => pickBin(el.dataset.bin));
    // Шапка: медиана, а при фильтре по столбику — зелёная плашка с крестиком «показать все».
    // Место элементов на панели при этом не меняется.
    if (selLabel) {
      sum.innerHTML = `<span class="fchip" title="Показаны только объявления ${esc(selLabel.range)} (${selLabel.n} шт)${hasNextPage() ? ' из загруженных страниц; есть ещё — «Загрузить ещё страницу»' : ''}. Нажмите, чтобы показать все."><span>${esc(selLabel.range)}</span><i>✕</i></span>`;
    } else sum.innerHTML = stats.n ? `<span class="med">медиана ${fmt(stats.med)} ₽</span>` : '';
    win.classList.toggle('filtered', !!selLabel);   // при фильтре в раскрытой шапке вместо «Цены» — плашка фильтра
    body.querySelector('[data-a="xlsx"]').addEventListener('click', () => exportItems(items, 'xlsx'));
    body.querySelector('[data-a="csv"]').addEventListener('click', () => exportItems(items, 'csv'));
    const db = body.querySelector('[data-a="desc"]');
    if (db) db.addEventListener('click', () => descRun ? (descRun.stop = true) : checkDescs());
    applyDim(items);
    togglePagination();
    body.querySelectorAll('textarea').forEach(fitHeight);
  }

  function fitHeight(el) {
    if (!el.offsetParent) return;     // панель свёрнута — размеров нет
    el.style.height = 'auto';
    el.style.height = el.scrollHeight + 2 + 'px';
  }

  // Три числа в строку: мин слева, медиана по центру, макс справа.
  // Круглая цена вниз: 7 963 → 7 900, 1 248 → 1 200, 36 400 → 36 000.
  function roundDown(v) {
    const step = v < 1000 ? 10 : v < 5000 ? 50 : v < 20000 ? 100 : v < 100000 ? 500 : 1000;
    return Math.floor(v / step) * step;
  }

  // Подсказка по цене. Продать — дешевле ~60% похожих объявлений (40-й процентиль, круглая
  // сумма вниз): заметно в выдаче, но без лишней скидки. Купить — дешёвая половина рынка
  // (от 25% до медианы); ниже — скорее всего с подвохом, стоит проверить состояние.
  function recHtml(stats, m) {
    if (stats.n < 3) return '';
    const sell = roundDown(stats.p40);
    return m === 'sell' ? `
      <div class="rec">
        <div class="sell" title="Дешевле примерно 60% похожих объявлений: заметно в выдаче, но без лишней скидки. Это цены объявлений, а не продаж — при торге закладывайте 5–10%.">
          <span>Продать за</span><b>${fmt(sell)} ₽</b></div>
      </div>` : `
      <div class="rec">
        <div class="buy" title="Дешёвая половина рынка${trimPrices() ? ' без нереалистичных цен' : ''}. Дешевле этого диапазона — проверяйте состояние и продавца.">
          <span>Купить выгодно</span><b>${fmt(roundDown(stats.q1))}–${fmt(roundDown(stats.med))} ₽</b></div>
      </div>`;
  }

  function statsHtml(stats) {
    return `
      <div class="st">
        <div class="mn">мин<b>${fmt(stats.min)} ₽</b></div>
        <div class="md">медиана<b>${fmt(stats.med)} ₽</b></div>
        <div class="mx">макс<b>${fmt(stats.max)} ₽</b></div>
      </div>`;
  }

  // Круглый шаг: 1, 2, 2.5 или 5 × 10ⁿ, ближайший к raw (может быть до 30% мельче).
  function niceStep(raw) {
    const p = Math.pow(10, Math.floor(Math.log10(raw)));
    return [1, 2, 2.5, 5, 10].map(m => m * p).find(s => s >= raw * 0.7);
  }

  // Сколько объявлений в каждом ценовом отрезке. Отрезки круглые (700–800, 800–900),
  // самые высокие столбики — тёмные, пунктир — медиана.
  function histHtml(stats) {
    const prices = stats.prices;
    if (prices.length < 3 || stats.max === stats.min) return '';
    const want = Math.max(6, Math.min(16, Math.round(Math.sqrt(prices.length) * 2)));
    const step = niceStep((stats.max - stats.min) / want);
    const start = Math.floor(stats.min / step) * step;
    const k = Math.max(1, Math.ceil((stats.max - start) / step + 1e-9));
    const end = start + step * k;
    const counts = Array(k).fill(0);
    for (const v of prices) counts[Math.min(k - 1, Math.floor((v - start) / step))]++;
    const top = Math.max(...counts);
    const range = i => `${fmt(start + step * i)}–${fmt(start + step * (i + 1))} ₽`;
    const medPos = (stats.med - start) / (end - start) * 100;
    const lo = i => start + step * i;
    const isSel = i => binFilter && binFilter.lo === lo(i) && binFilter.hi === lo(i + 1);
    const bin = i => `data-bin="${lo(i)},${lo(i + 1)},${i === k - 1 ? 1 : 0}"`;
    const cols = counts.map((c, i) =>
      `<div class="col${c === top ? ' pk' : ''}${isSel(i) ? ' sel' : ''}" ${bin(i)} title="${range(i)} — нажмите, чтобы показать только их"><em>${c || ''}</em><i style="height:calc((100% - 12px) * ${c / top})"></i></div>`).join('');
    const selI = counts.findIndex((c, i) => isSel(i));
    selLabel = selI >= 0 ? { range: range(selI), n: counts[selI] } : null;
    // До трёх самых частых отрезков, по убыванию числа объявлений.
    const best = counts.map((c, i) => [c, i]).filter(([c]) => c > 0)
      .sort((a, b) => b[0] - a[0] || a[1] - b[1]).slice(0, 3);
    return `
      <div class="hgbox">
        <div class="peak">Чаще всего:<ol>${best.map(([c, i], n) =>
          `<li ${bin(i)} title="Показать только их">${n ? range(i) : `<b>${range(i)}</b>`} — ${c} шт</li>`).join('')}</ol></div>
        <div class="hg${selI >= 0 ? ' picked' : ''}">${cols}<div class="ml" style="left:${medPos}%"></div></div>
        <div class="hgax"><span>${fmt(stats.min)} ₽</span><span>пунктир — медиана</span><span>${fmt(stats.max)} ₽</span></div>
      </div>`;
  }

  // Короткие значки для причин исключения и подсказка к ним при наведении.
  const CHIP = {
    'исключённое слово': ['✕ слово', 'в названии есть слово из «Не учитывать»'],
    'слово в описании': ['✕ описание', 'в описании есть слово из «Не учитывать, если в описании есть»'],
    'нет нужного слова': ['∉ слово', 'в названии нет ни одного слова из «Учитывать»'],
    'нереалистично низкая цена': ['↓ цена', 'слишком низкая цена'],
    'нереалистично высокая цена': ['↑ цена', 'слишком высокая цена'],
    'без цены': ['0 ₽', 'цена не указана'],
    'забронировано': ['бронь', 'забронировано — товар уже купили или зарезервировали, скрыто'],
  };

  function excludedChips(items) {
    const by = {};
    for (const it of items) if (it.reason) by[it.reason] = (by[it.reason] || 0) + 1;
    return Object.entries(by).map(([r, c]) =>
      ` <span class="chip" title="Не вошли в расчёт: ${(CHIP[r] || [r, r])[1]}">${(CHIP[r] || [r])[0]} ${c}</span>`).join('');
  }

  const inBin = v => v >= binFilter.lo && (v < binFilter.hi || (binFilter.last && v <= binFilter.hi));

  // Клик по столбику (или строке «Чаще всего»): на странице остаются только объявления
  // этого ценового отрезка; повторный клик или «Показать все» — вернуть все.
  function pickBin(s) {
    const [lo, hi, last] = s.split(',').map(Number);
    binFilter = binFilter && binFilter.lo === lo && binFilter.hi === hi ? null : { lo, hi, last: !!last };
    render();
    const first = [...document.querySelectorAll('[data-marker="item"]')].find(c => c.style.display !== 'none');
    if (binFilter && first) first.scrollIntoView({ behavior: 'smooth', block: 'center' });
  }

  function applyDim(items) {
    for (const it of items) {
      if (!it.card) continue;
      const outOfBin = binFilter && (it.reason || !inBin(it.price));
      it.card.style.display = it.reason === 'забронировано' || outOfBin || (it.reason && hideExcluded()) ? 'none' : '';
      it.card.style.opacity = CONFIG.dimExcluded && it.reason ? String(get(K.opacity, CONFIG.dimOpacity)) : '';
      it.card.title = it.reason ? 'Не в расчёте: ' + it.reason : '';
      addQvButton(it.card);
    }
  }

  // --- главная страница: скрытие забронированных и быстрый просмотр -------
  // Разметка карточек главной не замерена, поэтому карточка ищется не по селектору:
  // от надписи или ссылки вверх до самого большого блока со ссылкой только на одно объявление.
  const isHome = () => location.pathname === '/';
  const inMessenger = el => !!el.closest('[data-marker="mini-messenger"], [class*="messenger" i]');
  const itemIdFromHref = href => (String(href).match(/_(\d{6,})(?:[/?#]|$)/) || [])[1];

  function itemIdsIn(el) {
    const links = [...el.querySelectorAll('a[href]')];
    if (el.matches('a[href]')) links.push(el);
    return new Set(links.map(a => itemIdFromHref(a.getAttribute('href'))).filter(Boolean));
  }

  function cardAround(node) {
    let card = null;
    for (let el = node.nodeType === 1 ? node : node.parentElement; el && el !== document.body; el = el.parentElement) {
      const n = itemIdsIn(el).size;
      if (n > 1) return card;     // дальше уже блок с соседними объявлениями
      if (n === 1) card = el;
    }
    return null;                  // соседей не нашлось — это не лента объявлений
  }

  function reservedFeedCards() {
    const out = new Set();
    const walker = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT);
    while (walker.nextNode()) {
      const t = walker.currentNode.nodeValue.trim();
      if (!t || t.length > 40 || !isReserved(t)) continue;    // надпись, а не текст с этим словом
      if (inMessenger(walker.currentNode.parentElement)) continue;
      const card = cardAround(walker.currentNode);
      if (card) out.add(card);
    }
    return out;
  }

  // Только главная: режим «Покупаю» скрывает забронированные, «Продаю» — показывает.
  function hideReservedOnHome() {
    const cards = isHome() && hidesReserved() ? reservedFeedCards() : new Set();
    for (const el of document.querySelectorAll('[data-avh-reserved]')) {
      if (cards.has(el)) continue;
      el.removeAttribute('data-avh-reserved');
      el.style.display = '';
    }
    for (const el of cards) { el.setAttribute('data-avh-reserved', ''); el.style.display = 'none'; }
  }

  // Кнопка быстрого просмотра на карточках главной. Карточки с data-marker="item"
  // получают её в applyDim, как на выдаче.
  function addQvButtonsOnHome() {
    if (!isHome()) return;
    // Блок считался карточкой, пока был один, а теперь в нём несколько объявлений — снять отметку.
    for (const el of document.querySelectorAll('[data-avh-card]')) {
      if (itemIdsIn(el).size === 1) continue;
      el.removeAttribute('data-avh-card');
      const b = el.querySelector(':scope > .avh-qv');
      if (b) b.remove();
    }
    for (const a of document.querySelectorAll('a[href]')) {
      if (!itemIdFromHref(a.getAttribute('href')) || a.closest('[data-avh-card], [data-marker="item"]') || inMessenger(a)) continue;
      const card = cardAround(a);
      if (!card) continue;
      card.setAttribute('data-avh-card', '');
      addQvButton(card);
    }
  }

  function esc(s) {
    return String(s ?? '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  }

  // --- действия ---------------------------------------------------------

  // «Проверить полные описания»: в выдаче видно только начало описания (или ничего), поэтому
  // для поля «Не учитывать, если в описании есть» объявления открываются в фоне по одному,
  // с паузами. Полное описание запоминается — повторно то же объявление не загружается.
  let descRun = null;      // { done, total, stop } пока идёт проверка

  // Кого проверять: объявления, прошедшие остальные фильтры, без полного описания.
  const needDesc = items => items.filter(it => it.url && !it.fullDesc && (!it.reason || it.reason === 'слово в описании'));

  function descButton(items, f) {
    if (!words(f.excDesc).length) return '';
    if (descRun) return `<button data-a="desc" title="Нажмите, чтобы остановить">Описания: ${descRun.done}/${descRun.total}… стоп</button>`;
    const n = needDesc(items).length;
    return n ? `<button data-a="desc" title="Открыть ${n} объявл. в фоне по одному (пауза ${CONFIG.descPauseMinSec}–${CONFIG.descPauseMaxSec} с) и проверить полное описание">Проверить полные описания (${n})</button>`
      : '<button data-a="desc" disabled title="У всех объявлений в расчёте полное описание уже проверено">Описания проверены</button>';
  }

  async function checkDescs() {
    const todo = needDesc(compute().items);
    if (!todo.length) return;
    descRun = { done: 0, total: todo.length, stop: false };
    message = ''; render();
    for (const it of todo) {
      if (descRun.stop) break;
      try {
        const r = await fetch(it.url, { credentials: 'include' });
        if (!r.ok) throw new Error('ответ ' + r.status);
        const d = parseItemHtml(await r.text());
        if (!d.title) throw new Error('страница объявления не разобралась — возможно, проверка Авито (капча)');
        saveFullDesc(it.id, d.desc || ' ');
      } catch (e) {
        message = 'Проверка описаний остановлена: ' + e.message;
        break;
      }
      descRun.done++;
      render();
      await sleep((CONFIG.descPauseMinSec + Math.random() * (CONFIG.descPauseMaxSec - CONFIG.descPauseMinSec)) * 1000);
    }
    descRun = null; render();
  }

  function moreButton() {
    const [text, off, tip] =
      loading ? ['Загрузка…', true, ''] :
      extraPages >= CONFIG.maxExtraPages ? [`Загружено ${extraPages + 1} стр. (предел)`, true, 'Предел задаётся в CONFIG.maxExtraPages'] :
      !hasNextPage() ? ['Больше страниц нет', true, 'Это последняя страница выдачи'] :
      ['Загрузить ещё страницу', false, 'Подгрузить объявления следующей страницы Авито сюда же, под текущие, и добавить их в расчёт'];
    return `<button data-a="more" ${off ? 'disabled' : ''} title="${tip}">${text}</button>`;
  }

  async function loadMore() {
    if (loading || extraPages >= CONFIG.maxExtraPages || !hasNextPage()) return;
    loading = true; message = ''; render();
    try {
      const pause = CONFIG.pauseMinSec + Math.random() * (CONFIG.pauseMaxSec - CONFIG.pauseMinSec);
      await sleep(pause * 1000);
      const url = new URL(location.href);
      const page = (+url.searchParams.get('p') || 1) + extraPages + 1;
      url.searchParams.set('p', page);
      const r = await fetch(url.href, { credentials: 'include' });
      if (!r.ok) throw new Error('ответ ' + r.status);
      const doc = new DOMParser().parseFromString(await r.text(), 'text/html');
      const got = parseCards(doc).map(x => ({ ...x, card: null }));
      if (!got.length) throw new Error('на странице ' + page + ' нет объявлений (конец выдачи или проверка Авито)');
      const before = allItems().length;
      appendCards(doc);
      extra.push(...got); extraPages++; lastDoc = doc;
      if (!pageCounts.length) pageCounts.push(before);              // страница 1
      pageCounts.push(allItems().length - before);                  // новые с этой страницы
    } catch (e) {
      message = 'Не загрузилось: ' + e.message;
    }
    loading = false; render();
  }

  // Карточки догруженной страницы — в конец списка объявлений на текущей странице.
  // Это копия разметки Авито: ссылки и фото работают, кнопки на карточке (избранное,
  // показать телефон) — нет, для них нужно открыть объявление.
  // Если Авито перерисовал список и выкинул догруженные карточки — вернуть их в конец списка.
  function restoreExtraCards() {
    const lost = extraNodes.filter(n => !n.isConnected);
    if (!lost.length) return;
    const first = document.querySelector('[data-marker="item"]:not([data-avh-extra])');
    if (first) for (const n of lost) first.parentElement.appendChild(n);
  }

  // Пагинация Авито не нужна, когда все загруженные страницы уже в одном списке
  // или включён фильтр по столбику (иначе она торчит сразу под коротким списком).
  function togglePagination() {
    const hide = extraPages > 0 || !!binFilter;
    const mark = document.querySelector('[data-marker^="pagination"]');
    const box = mark && (mark.closest('nav, [class*="pagination" i], [data-marker="pagination-button"]') || mark.parentElement);
    if (box) box.style.display = hide ? 'none' : '';
  }

  function appendCards(doc) {
    const first = document.querySelector('[data-marker="item"]');
    if (!first) return;
    const list = first.parentElement;
    const have = new Set([...document.querySelectorAll('[data-marker="item"]')].map(c => c.getAttribute('data-item-id')));
    for (const card of doc.querySelectorAll('[data-marker="item"]')) {
      if (have.has(card.getAttribute('data-item-id'))) continue;
      const node = document.importNode(card, true);
      for (const img of node.querySelectorAll('img')) {      // ленивые картинки: адрес в data-*
        if (!img.getAttribute('src') && img.dataset.src) img.src = img.dataset.src;
        if (!img.getAttribute('srcset') && img.dataset.srcset) img.srcset = img.dataset.srcset;
      }
      node.setAttribute('data-avh-extra', '');
      list.appendChild(node);
      extraNodes.push(node);
    }
  }

  function download(name, blob) {
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = name; a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 2000);
  }
  // Текст всегда в кавычках: запятые и переносы внутри поля не разделяют ячейки.
  const csvCell = v => typeof v === 'number' ? String(v) : '"' + String(v).replace(/"/g, '""') + '"';
  const csv = rows => rows.map(r => r.map(csvCell).join(',')).join('\r\n');

  // XLSX состоит из XML-файлов в ZIP. Записываем их без сжатия и без внешних библиотек.
  function zipFiles(files) {
    const encoder = new TextEncoder(), chunks = [], directory = [];
    const crcTable = Uint32Array.from({ length: 256 }, (_, i) => {
      for (let bit = 0; bit < 8; bit++) i = (i >>> 1) ^ ((i & 1) ? 0xedb88320 : 0);
      return i;
    });
    const record = (size, words, dwords) => {
      const view = new DataView(new ArrayBuffer(size));
      for (const [at, n] of words) view.setUint16(at, n, true);
      for (const [at, n] of dwords) view.setUint32(at, n, true);
      return view.buffer;
    };
    let offset = 0, directorySize = 0;
    for (const [path, content] of Object.entries(files)) {
      const name = encoder.encode(path), bytes = encoder.encode(content);
      let crc = 0xffffffff;
      for (const b of bytes) crc = (crc >>> 8) ^ crcTable[(crc ^ b) & 255];
      crc ^= 0xffffffff;
      chunks.push(record(30, [[4, 20], [12, 33], [26, name.length]], [[0, 0x04034b50], [14, crc], [18, bytes.length], [22, bytes.length]]), name, bytes);
      directory.push(record(46, [[4, 20], [6, 20], [14, 33], [28, name.length]], [[0, 0x02014b50], [16, crc], [20, bytes.length], [24, bytes.length], [42, offset]]), name);
      offset += 30 + name.length + bytes.length;
      directorySize += 46 + name.length;
    }
    const count = directory.length / 2;
    const end = record(22, [[8, count], [10, count]], [[0, 0x06054b50], [12, directorySize], [16, offset]]);
    return new Blob([...chunks, ...directory, end], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  }

  function xlsx(rows) {
    const sheetNS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
    const relNS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const rels = entries => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${entries.map(([id, type, target]) => `<Relationship Id="${id}" Type="${relNS}/${type}" Target="${target}"/>`).join('')}</Relationships>`;
    // Inline-строки сохраняют исходный текст, не превращая его в формулы.
    const xmlText = v => esc(String(v).toWellFormed().replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]/g, '')
      .replace(/_x[\da-f]{4}_/gi, s => '_x005F' + s)).replace(/\r/g, '&#13;');
    const data = rows.map((row, i) => `<row r="${i + 1}"${i ? ' ht="32" customHeight="1"' : ''}>${row.map((v, j) => {
      const ref = `${'ABCDEF'[j]}${i + 1}`;
      if (typeof v === 'number' && Number.isFinite(v)) return `<c r="${ref}" s="3"><v>${v}</v></c>`;
      const style = i === 0 ? 1 : j === 0 || j === 5 ? 2 : 0;
      return `<c r="${ref}" s="${style}" t="inlineStr"><is><t xml:space="preserve">${xmlText(v)}</t></is></c>`;
    }).join('')}</row>`).join('');
    const cols = [42, 14, 14, 28, 38, 65].map((width, i) => `<col min="${i + 1}" max="${i + 1}" width="${width}" customWidth="1"/>`).join('');
    return zipFiles({
      '[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>',
      '_rels/.rels': rels([['rId1', 'officeDocument', 'xl/workbook.xml']]),
      'xl/workbook.xml': `<workbook xmlns="${sheetNS}" xmlns:r="${relNS}"><bookViews><workbookView/></bookViews><sheets><sheet name="Объявления" sheetId="1" r:id="rId1"/></sheets></workbook>`,
      'xl/_rels/workbook.xml.rels': rels([['rId1', 'worksheet', 'worksheets/sheet1.xml'], ['rId2', 'styles', 'styles.xml']]),
      'xl/styles.xml': `<styleSheet xmlns="${sheetNS}">
        <fonts count="2"><font><sz val="11"/><name val="Arial"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Arial"/></font></fonts>
        <fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF25476A"/><bgColor indexed="64"/></patternFill></fill></fills>
        <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
        <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
        <cellXfs count="4">
          <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="top"/></xf>
          <xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>
          <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
          <xf numFmtId="3" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyAlignment="1"><alignment vertical="top"/></xf>
        </cellXfs>
        <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
      </styleSheet>`,
      'xl/worksheets/sheet1.xml': `<worksheet xmlns="${sheetNS}"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols>${cols}</cols><sheetData>${data}</sheetData><autoFilter ref="A1:F${rows.length}"/></worksheet>`,
    });
  }
  const today = () => new Date().toISOString().slice(0, 10);
  const fileSafe = s => s.replace(/[^\p{L}\p{N}]+/gu, '_').replace(/^_|_$/g, '').slice(0, 60) || 'avito';

  function exportItems(items, format) {
    const rows = [['Название', 'Цена', 'В расчёте', 'Причина', 'Ссылка', 'Описание (начало)']];
    for (const it of items) rows.push([it.title, it.price || '', it.reason ? 'нет' : 'да', it.reason, it.url, it.desc]);
    const blob = format === 'xlsx' ? xlsx(rows) : new Blob(['\uFEFF', csv(rows)], { type: 'text/csv;charset=utf-8' });
    download(`avito_${fileSafe(queryKey())}_${today()}.${format}`, blob);
  }


  // --- быстрый просмотр ---------------------------------------------------
  // Кнопка на фото карточки: по клику страница объявления загружается в фоне и показывается
  // окном поверх выдачи. Запрос — только по клику, результат запоминается до перезагрузки.

  const qv = shadow.querySelector('.qv');
  const qvBody = shadow.querySelector('.qvb .in');
  const qvCache = new Map();
  let qvCard = null, qvImgs = [], qvIdx = 0;

  // Кнопка «Быстрый просмотр» на карточках: стиль кладётся на страницу один раз.
  function ensureQvStyle() {
    if (document.getElementById('avh-qv-style')) return;
    const st = document.createElement('style');
    st.id = 'avh-qv-style';
    st.textContent = `.avh-qv{position:absolute;top:8px;left:8px;z-index:50;border:0;border-radius:8px;
      background:rgba(255,255,255,.92);color:#000;font:600 12px/1 "Primary Sans",Manrope,Arial,sans-serif;
      padding:6px 9px;cursor:pointer;box-shadow:0 1px 4px rgba(0,0,0,.25);pointer-events:auto}
      .avh-qv:hover{background:#000;color:#fff}`;
    document.head.appendChild(st);
  }

  function addQvButton(card) {
    if (card.querySelector(':scope > .avh-qv')) return;
    ensureQvStyle();
    if (getComputedStyle(card).position === 'static') card.style.position = 'relative';
    const b = document.createElement('button');
    b.className = 'avh-qv';
    b.type = 'button';
    b.textContent = '👁 Быстрый просмотр';
    b.addEventListener('click', e => { e.preventDefault(); e.stopPropagation(); openQuickView(card); });
    card.appendChild(b);
  }

  // Текст с переносами строк из HTML-узла (в DOMParser нет innerText).
  function htmlText(el) {
    if (!el) return '';
    const c = el.cloneNode(true);
    c.querySelectorAll('br').forEach(br => br.replaceWith('\n'));
    c.querySelectorAll('p, div, li').forEach(p => p.append('\n'));
    return c.textContent.replace(/\n{3,}/g, '\n\n').trim();
  }

  const metaContent = (doc, sel) => (doc.querySelector(sel) || {}).content || '';

  // Разбор страницы объявления. Несколько способов на каждое поле: разметка Авито,
  // микроразметка itemprop, Open Graph — что найдётся.
  // Товар из скрытой разметки для поисковиков (schema.org Product в ld+json):
  // там полный список фото, описание и цена.
  function ldProduct(doc) {
    for (const sc of doc.querySelectorAll('script[type="application/ld+json"]')) {
      try {
        const j = JSON.parse(sc.textContent);
        const list = [].concat(j['@graph'] || j);
        const p = list.find(x => x && x['@type'] === 'Product');
        if (p) return p;
      } catch { /* битый JSON — пропустить */ }
    }
    return null;
  }

  // Характеристики: по строке на пункт без повторов. Если подпись и значение в разных
  // элементах без двоеточия («СостояниеОтличное») — склеить через «: ».
  function paramLines(doc) {
    const out = [];
    for (const box of doc.querySelectorAll('[data-marker="item-view/item-params"], [class*="params-paramsList"]')) {
      const rows = box.querySelectorAll('li').length ? box.querySelectorAll('li') : box.querySelectorAll('p');
      for (const row of rows) {
        let t = row.textContent.replace(/\s+/g, ' ').trim();
        const kids = [...row.querySelectorAll('*')].filter(k => !k.children.length).map(k => k.textContent.replace(/\s+/g, ' ').trim()).filter(Boolean);
        if (!t.includes(':') && kids.length >= 2) t = kids[0] + ': ' + kids.slice(1).join(' ');
        if (t && !/^все характеристики$/i.test(t) && !out.includes(t)) out.push(t);
      }
    }
    return out;
  }

  // Большие фото из данных страницы: Авито хранит размеры картинок ключами вида "1280x960".
  function bigImagesFromHtml(html) {
    const found = [];
    for (const size of ['1280x960', '640x480']) {
      const re = new RegExp(size + '\\\\*"\\s*:\\s*\\\\*"(https?:[^"]+)', 'g');
      for (const m of html.matchAll(re)) {
        const u = m[1].replace(/\\u002F/gi, '/').replace(/\\/g, '');   // JSON внутри строки: экранированные слэши
        if (!found.includes(u)) found.push(u);
      }
      if (found.length) break;
    }
    return found.length <= 40 ? found : [];
  }

  // Видео в объявлении: YouTube, og:video, <video>, ссылки на .mp4 в данных страницы.
  // Есть упоминание видео, но ссылку достать не удалось — videoHint, покажем «есть видео».
  function videosFromPage(doc, html) {
    const out = [];
    const add = v => { if (!out.some(x => x.url === v.url)) out.push(v); };
    const plain = html.replace(/\\u002F/gi, '/').replace(/\\\//g, '/');
    for (const m of plain.matchAll(/(?:youtube\.com\/(?:embed\/|watch\?v=)|youtu\.be\/)([\w-]{11})/g)) add({ type: 'yt', url: 'https://www.youtube.com/embed/' + m[1] });
    for (const m of doc.querySelectorAll('meta[property="og:video"], meta[property="og:video:url"]')) if (/^https?:/.test(m.content)) add({ type: /youtube|youtu\.be/.test(m.content) ? 'yt' : 'mp4', url: m.content });
    for (const v of doc.querySelectorAll('video[src], video source[src]')) add({ type: 'mp4', url: new URL(v.getAttribute('src'), location.origin).href });
    for (const m of plain.matchAll(/https?:[^"'\s<>\\]+?\.mp4(?:\?[^"'\s<>\\]*)?/g)) add({ type: 'mp4', url: m[0] });
    // Видео Авито лежит на Kinescope: kinescope.io/<id>/master.m3u8 → встроенный плеер kinescope.io/embed/<id>.
    for (const m of plain.matchAll(/kinescope\.io\/([A-Za-z0-9]+)\/master\.m3u8/g)) add({ type: 'kin', url: 'https://kinescope.io/embed/' + m[1], page: 'https://kinescope.io/' + m[1] });
    // Свой плеер Авито без ссылки на поток — показываем превью и ведём в объявление.
    const player = doc.querySelector('[data-marker^="videoStreamPlayer"]');
    if (player && !out.length) {
      const prev = doc.querySelector('[data-marker="player/preview-image"] img, [data-marker="player/preview-image"]');
      const img = prev && (prev.getAttribute('src') || (prev.querySelector && prev.querySelector('img') && prev.querySelector('img').getAttribute('src')) ||
        ((prev.getAttribute('style') || '').match(/url\(["']?([^"')]+)/) || [])[1]);
      const dur = (player.textContent.match(/\d{1,2}:\d{2}(?!.*\d{1,2}:\d{2})/) || [''])[0];
      out.push({ type: 'avito', url: '', preview: img || '', dur });
    }
    const pv = (doc.querySelector('[data-marker="player/preview-image"] img') || { getAttribute: () => '' }).getAttribute('src') || '';
    for (const v of out) if (v.type === 'kin' && !v.preview) v.preview = pv;
    return { videos: out.slice(0, 5), poster: pv, videoHint: !out.length && /"video[A-Za-z]*"\s*:\s*[{\["]|\.m3u8/.test(plain) };
  }

  function parseItemHtml(html) {
    return parseItemPage(new DOMParser().parseFromString(html, 'text/html'), html);
  }

  function parseItemPage(doc, html = '') {
    const media = videosFromPage(doc, html);
    const q = s => doc.querySelector(s);
    const ld = ldProduct(doc) || {};
    const title = (q('[data-marker="item-view/title-info"]') || q('h1') || {}).textContent || metaContent(doc, 'meta[property="og:title"]');
    const priceEl = q('[data-marker="item-view/item-price"]') || q('[itemprop="price"]');
    const price = (priceEl ? +(priceEl.getAttribute('content') || priceEl.textContent.replace(/[^\d]/g, '')) : 0) ||
      +((ld.offers || {}).price || 0);
    const desc = htmlText(q('[data-marker="item-view/item-description"]') || q('[itemprop="description"]')) ||
      ld.description || metaContent(doc, 'meta[property="og:description"]');
    const params = paramLines(doc);
    const big = img => {
      const ss = img.getAttribute('srcset') || img.getAttribute('data-srcset') || '';
      const last = ss.split(',').map(x => x.trim().split(' ')[0]).filter(Boolean).pop();
      return last || img.getAttribute('src') || img.getAttribute('data-src') || '';
    };
    let imgs = [...doc.querySelectorAll('[data-marker*="image-frame"] img, [data-marker*="image-preview"] img, [data-marker*="gallery"] img')]
      .map(big).filter(u => /^https?:/.test(u));
    // Фото: большие из данных страницы (1280×960); иначе самый полный из списков,
    // при равной длине галерея важнее: в ld+json и og:image бывает заглушка, а не фото.
    const notLogo = u => !/logo|favicon|\.svg(?:[?#]|$)|\/s\/common\//i.test(u);
    const ldImgs = [...new Set([].concat(ld.image || []).map(x => typeof x === 'string' ? x : (x && (x.url || x.contentUrl)) || '').filter(Boolean))].filter(notLogo);
    const og = [...new Set([...doc.querySelectorAll('meta[property="og:image"]')].map(m => m.content).filter(Boolean))].filter(notLogo);
    const gallery = [...new Set(imgs)].filter(notLogo);
    const bigs = bigImagesFromHtml(html);
    imgs = (bigs.length ? bigs : [gallery, ldImgs, og].sort((a, b) => b.length - a.length)[0]).filter(u => u !== media.poster);
    const text = s => ((q(s) || {}).textContent || '').replace(/\s+/g, ' ').trim();
    return {
      title: (title || '').trim(), price, desc, params, imgs, videos: media.videos, videoHint: media.videoHint,
      seller: text('[data-marker="seller-info/name"]'),
      address: text('[itemprop="address"]') || text('[data-marker="item-view/item-address"]') || text('[class*="item-address"]'),
      date: text('[data-marker="item-view/item-date"]').replace(/^[·\s]+/, ''),
      sellerType: text('[data-marker="seller-info/label"]'),
      // Оценка цены от Авито («Цена выше рыночной», «Хорошая цена»…)
      badges: [...new Set([...doc.querySelectorAll('[data-marker^="badge-title"]')].map(b => b.textContent.replace(/\s+/g, ' ').trim()).filter(Boolean))],
      used: /UsedCondition/.test((ld.offers || {}).itemCondition || '') ? 'Б/у' : /NewCondition/.test((ld.offers || {}).itemCondition || '') ? 'Новое' : '',
      reserved: isReserved(doc.body ? doc.body.textContent.slice(0, 20000) : ''),
    };
  }

  function cardUrl(card) {
    const links = [...card.querySelectorAll('a[href]')];
    if (card.matches('a[href]')) links.push(card);
    const a = card.querySelector('a[data-marker="item-title"]') || card.querySelector('[data-marker="item-title"] a') ||
      links.find(l => itemIdFromHref(l.getAttribute('href'))) || links[0];
    return a ? new URL(a.getAttribute('href'), location.origin).href : '';
  }

  async function openQuickView(card) {
    qvCard = card;
    const url = cardUrl(card);
    if (!url) return;
    qv.hidden = false;
    qvBody.innerHTML = '<div class="qvl">Загрузка…</div>';
    try {
      if (!qvCache.has(url)) {
        const r = await fetch(url, { credentials: 'include' });
        if (!r.ok) throw new Error('ответ ' + r.status);
        qvCache.set(url, parseItemHtml(await r.text()));
        saveFullDesc(card.getAttribute('data-item-id'), qvCache.get(url).desc);
      }
      if (qvCard === card) showQuickView(qvCache.get(url), url);
    } catch (e) {
      qvBody.innerHTML = `<div class="qvl">Не загрузилось: ${esc(e.message)}<br><a class="go" href="${esc(url)}" target="_blank">Открыть объявление</a></div>`;
    }
  }

  let qvUrl = '';
  function showQuickView(d, url) {
    qvUrl = url;
    // Галерея: сначала видео, потом фото.
    qvImgs = [...(d.videos || []), ...d.imgs.map(u => ({ type: 'img', url: u }))]; qvIdx = 0;
    const empty = !d.desc && !qvImgs.length && !d.params.length;
    const thumb = (m, i) => m.type === 'img' ? `<img src="${esc(m.url)}" data-i="${i}" alt="">`
      : (m.type === 'avito' || m.type === 'kin') && m.preview ? `<span class="vt" data-i="${i}" title="Видео" style="background:#222 center/cover url('${esc(m.preview)}')">▶</span>`
      : `<span class="vt" data-i="${i}" title="Видео">▶</span>`;
    qvBody.innerHTML = `
      <div class="qvg">
        <div class="qvm"><div class="slot"></div>${qvImgs.length > 1 ? '<button class="pv" title="Назад">‹</button><button class="nx" title="Вперёд">›</button><span class="cnt2"></span>' : ''}${qvImgs.length ? '' : '<span class="qvl">Нет фото</span>'}</div>
        ${qvImgs.length > 1 ? `<div class="qvt">${qvImgs.map(thumb).join('')}</div>` : ''}
        ${d.videoHint ? `<a class="vh" href="${esc(url)}" target="_blank">▶ В объявлении есть видео — открыть объявление</a>` : ''}
      </div>
      <div class="qvi">
        <h2>${esc(d.title)}</h2>
        ${d.price ? `<div class="pr">${fmt(d.price)} ₽</div>` : ''}
        ${d.badges.map(b => `<div class="tag est">${esc(b)}</div> `).join('')}${d.reserved ? '<div class="tag">Забронировано</div>' : ''}
        <div class="meta">${[d.used, d.address, d.seller && (d.sellerType ? `${d.seller} (${d.sellerType.toLowerCase()})` : d.seller), d.date].filter(Boolean).map(esc).join(' · ')}</div>
        ${d.params.length ? `<h3>Характеристики</h3><ul>${d.params.map(p => `<li>${esc(p)}</li>`).join('')}</ul>` : ''}
        ${d.desc ? `<h3>Описание</h3><div class="ds">${esc(d.desc)}</div>` : ''}
        ${empty ? '<p class="qvl">Не удалось разобрать страницу объявления — откройте его.</p>' : ''}
        <a class="go" href="${esc(url)}" target="_blank">Открыть объявление</a>
      </div>`;
    showImg(0);
    const pv = qvBody.querySelector('.pv'), nx = qvBody.querySelector('.nx');
    if (pv) pv.addEventListener('click', () => showImg(qvIdx - 1));
    if (nx) nx.addEventListener('click', () => showImg(qvIdx + 1));
    qvBody.querySelectorAll('.qvt [data-i]').forEach(t => t.addEventListener('click', () => showImg(+t.dataset.i)));
  }

  function showImg(i) {
    if (!qvImgs.length) return;
    qvIdx = (i + qvImgs.length) % qvImgs.length;
    const m = qvImgs[qvIdx], slot = qvBody.querySelector('.qvm .slot');
    if (slot) slot.innerHTML = m.type === 'img' ? `<img src="${esc(m.url)}" alt="">`
      : m.type === 'kin' ? `<iframe src="${esc(m.url)}" allow="autoplay; fullscreen; picture-in-picture; encrypted-media" allowfullscreen></iframe><a class="kinl" href="${esc(m.page)}" target="_blank">Не играет? Открыть видео отдельно</a>`
      : m.type === 'avito' ? `<a class="avv" href="${esc(qvUrl)}" target="_blank">${m.preview ? `<img src="${esc(m.preview)}" alt="">` : ''}<span class="avp">▶</span><span class="avt">Смотреть видео в объявлении${m.dur ? ' · ' + esc(m.dur) : ''}</span></a>`
      : m.type === 'yt' ? `<iframe src="${esc(m.url)}" allow="autoplay; encrypted-media; picture-in-picture" allowfullscreen></iframe>`
      : `<video src="${esc(m.url)}" controls playsinline></video>`;
    const c = qvBody.querySelector('.cnt2');
    if (c) c.textContent = `${qvIdx + 1} / ${qvImgs.length}`;
    qvBody.querySelectorAll('.qvt [data-i]').forEach(t => t.classList.toggle('on', +t.dataset.i === qvIdx));
  }

  // Соседнее видимое объявление в выдаче (для стрелок ← → с клавиатуры).
  function neighbourCard(dir) {
    const cards = [...document.querySelectorAll('[data-marker="item"], [data-avh-card]')].filter(c => c.style.display !== 'none');
    const i = cards.indexOf(qvCard);
    return i < 0 ? null : cards[i + dir] || null;
  }

  function closeQuickView() { qv.hidden = true; qvCard = null; qvBody.innerHTML = ''; }

  qv.addEventListener('click', e => { if (e.target === qv) closeQuickView(); });
  shadow.querySelector('.qvx').addEventListener('click', closeQuickView);
  document.addEventListener('keydown', e => {
    if (qv.hidden) return;
    if (e.key === 'Escape') closeQuickView();
    else if (e.key === 'ArrowRight' || e.key === 'ArrowLeft') {
      if (e.shiftKey) { showImg(qvIdx + (e.key === 'ArrowRight' ? 1 : -1)); return; }
      const n = neighbourCard(e.key === 'ArrowRight' ? 1 : -1);
      if (n) openQuickView(n);
    } else return;
    e.preventDefault();
  }, true);

  // --- запуск -----------------------------------------------------------

  let lastUrl = location.href;
  let timer = null;
  function scheduleRender() {
    clearTimeout(timer);
    timer = setTimeout(() => {
      if (location.href !== lastUrl) { lastUrl = location.href; extra = []; extraPages = 0; pageCounts = []; binFilter = null; extraNodes = []; lastDoc = null; message = ''; }
      const has = document.querySelector('[data-marker="item"]');
      // На главной без карточек выдачи панель цен скрыта, но окно быстрого просмотра должно работать.
      const need = has || isHome();
      if (need && !host.isConnected) { document.body.appendChild(host); place(); }
      if (!need && host.isConnected) host.remove();
      win.style.display = has ? '' : 'none';
      if (has) render();
      hideReservedOnHome();
      addQvButtonsOnHome();
    }, 400);
  }

  new MutationObserver(muts => {
    if (muts.every(m => host.contains(m.target) || m.target === host)) return;
    scheduleRender();
  }).observe(document.body, { childList: true, subtree: true });
  scheduleRender();
})();
