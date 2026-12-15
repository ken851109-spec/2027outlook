
/* Card export (2026-12-11), offline and Pages editions only. Each card of 數據與工具 (各家數字, 議題地圖, the
   workbench charts and the JPM matrix) gets one small control with two actions:
   - 下載圖片: the card in its current state (view, period, metric, firms, sort, filters, language) without its
     controls, laid out off screen at the export width so the page's own renderers redraw it there, copied with the
     page's style sheet into an SVG <foreignObject>, drawn on a canvas at 2x and saved as PNG. Folds and scroll boxes
     open; a list taller than LIMIT keeps its folds and says so. A browser that refuses the canvas (WebKit taints
     foreignObject) gets a short message and 「列印這張」 only: the intermediate SVG holds the card's full markup
     (table rows and cells), so it is never shown, linked or offered for saving.
   - 列印這張: the same header, footer and layout as the picture, printed alone on A4. The card is laid out at the
     portrait width; content that does not fit there prints landscape, scaled to the page width and, where it stays
     legible, to one page. A table too wide to read at landscape page width (the forecast matrix in 全部, the stance
     table) prints from an off-screen copy of the card instead, split into groups of columns that each repeat the
     row-header column and the header rows. Everything is undone on afterprint, or when print mode ends without one
     (matchMedia('print') turns false), by the same idempotent cleanup that releases the lock.
   One export or print runs at a time (the lock is held until a print is cleaned up), and any error restores the page
   at once. An export started while the English dictionary is still loading waits for the switch, so its title,
   caption, footer, content and file name are in one language.
   There is no data download, and no global function returns the SVG, the markup or the picture (see the end of this
   file). Labels are kept here in both languages, outside the page's translation layer. */
(function () {
  'use strict';
  if (window.__outlookCardExport) return;
  window.__outlookCardExport = true;
  const doc = document, root = doc.documentElement, appendix = doc.getElementById('appendix');
  if (!appendix) return;
  const $ = (s, r) => (r || doc).querySelector(s), $$ = (s, r) => [...(r || doc).querySelectorAll(s)];
  const en = () => root.lang === 'en';
  const TEXT = {
    menu: ['下載圖片或列印', 'Download image or print'],
    png: ['下載圖片（PNG）', 'Download image (PNG)'],
    print: ['列印這張', 'Print this'],
    saved: ['已下載圖片', 'Image downloaded'],
    report: ['2027 跨機構市場展望', '2027 Cross-Institution Market Outlook'],
    asof: ['資料截至 ', 'Data as of '],
    unit: ['單位：', 'Unit: '],
    firms: ['所選機構：', 'Selected firms: '],
    shown: ['已篩選 {n}／{m} 項', 'Filtered: {n} of {m}'],
    noRefs: ['不顯示參考值', 'References hidden'],
    search: ['搜尋：', 'Search: '],
    anchor: ['基準資產：', 'Base asset: '],
    sorted: ['依「{c}」排序（{d}）', 'Sorted by “{c}” ({d})'],
    up: ['由低到高', 'low to high'],
    down: ['由高到低', 'high to low'],
    stance: ['立場分布', 'Stance distribution'],
    jpm: ['JPM 2027 長期資本市場假設：EUR／GBP 矩陣', 'JPM 2027 long-term capital market assumptions: EUR/GBP matrix'],
    more: ['清單較長，圖中保留畫面上的收合；完整清單見網站。', 'Long list: folded rows stay folded here; the full list is on the site.'],
    failText: ['這個瀏覽器無法產生圖片，請改用「列印這張」存成 PDF。', 'This browser can\'t create the image; use “Print this” to save a PDF.'],
    close: ['關閉', 'Close'],
    chunk: ['第 {i}／{n} 組欄位：第 {a}–{b} 欄，共 {m} 欄', 'Columns {a}–{b} of {m} (part {i} of {n})'],
    cont: ['（續）', ' (continued)']
  };
  const t = key => TEXT[key][en() ? 1 : 0];
  const SITE = 'ken851109-spec.github.io/2027outlook';
  const WIDTH = 1200, LIMIT = 6000, SCALE = 2, MAX_AREA = 120e6, MAX_SIDE = 32000;
  const MM = 96 / 25.4, MARGIN = 10;
  // Print zoom: below MIN_ZOOM a landscape page is too small to read, so a wide table prints in column groups, each
  // filled up to CHUNK_ZOOM.
  const MIN_ZOOM = 0.6, CHUNK_ZOOM = 0.7;
  const PAGE = {portrait: [(210 - 2 * MARGIN) * MM, (297 - 2 * MARGIN) * MM],
    landscape: [(297 - 2 * MARGIN) * MM, (210 - 2 * MARGIN) * MM]};
  // A CSS-drawn icon: an <svg> here would be the first one in the card for code that looks up the card's plot.
  const ICON = '<span class="cx-icon" aria-hidden="true"></span>';
  const make = (tag, cls, text) => {
    const el = doc.createElement(tag);
    if (cls) el.className = cls;
    if (text != null) el.textContent = text;
    el.setAttribute('data-i18n-skip', '');
    el.setAttribute('translate', 'no');
    return el;
  };
  // Visible text of an element without its note numbers, buttons added by the page and sort arrows.
  const clean = el => {
    if (!el) return '';
    const copy = el.cloneNode(true);
    $$('.note-ref,.cx-tools,.copy-chart-link,.g-arrow,.g-distribution-open,.screen-reader,.path-chip-remove', copy).forEach(n => n.remove());
    return copy.textContent.replace(/\s+/g, ' ').trim();
  };
  const chosen = select => select && select.selectedIndex >= 0 ? clean(select.options[select.selectedIndex]) : '';
  // The active button of a group, as [value, position] for the file name and its label for the caption.
  const active = (scope, selector) => {
    const buttons = $$(selector, scope), on = buttons.find(b => b.matches('[aria-pressed="true"],[aria-checked="true"]'));
    return on ? {value: on.dataset.value ?? (on.dataset.gFocus || '').split('|').pop(), index: buttons.indexOf(on),
      label: on.getAttribute('title') && on.getAttribute('aria-label') ? on.getAttribute('aria-label') : clean(on)} : null;
  };
  const fromSelect = select => select ? {value: select.value, index: select.selectedIndex, label: chosen(select)} : null;
  const slug = parts => parts.filter(Boolean).map(part => String(part.value ?? '').toLowerCase().replace(/[^a-z0-9]+/g, '-')
    .replace(/^-+|-+$/g, '') || (part.index >= 0 ? 'v' + (part.index + 1) : '')).filter(Boolean).join('-').slice(0, 60) || 'view';
  const join = parts => parts.filter(Boolean).join(' · ');
  const typeFilter = () => {
    const type = active($('#g-numbers .g-shared-filter'), '.g-seg button');
    return type && {...type, value: type.value || 'all'};
  };
  const metric = () => active($('#g-numbers .g-metric-controls'), '.g-seg button') || fromSelect($('#g-numbers .g-metric-controls select'));

  function chartState(el) {
    const caption = clean($('.view-caption', el));
    const metricSelect = fromSelect($('.chart-metric', el)), dropdown = fromSelect($('.chart-select', el));
    const view = active(el, '.chart-views [role=radio]'), period = active(el, '.period-set:not([hidden]) [role=radio]');
    const mode = active(el, '.chart-modes [role=radio]');
    const firms = $$('.path-chip', el).map(clean).filter(Boolean);
    const pick = $('select.path-firm', el);
    if (!firms.length && pick && pick.value) firms.push(chosen(pick));
    const sort = $('.dot-sort:not([hidden]) select', el);
    const boxes = $$('.series-filters input[type=checkbox]', el), shown = boxes.filter(box => box.checked).length;
    const refs = $('.chart-references input', el), unit = clean($('.panel-head small', el));
    return {
      caption: join([caption || join([metricSelect?.label, view?.label, dropdown?.label, period?.label]), mode?.label,
        firms.length && t('firms') + firms.join(en() ? ', ' : '、'), sort && sort.value === 'low' && chosen(sort),
        boxes.length && shown < boxes.length && t('shown').replace('{n}', shown).replace('{m}', boxes.length),
        refs && !refs.checked && t('noRefs'), unit && t('unit') + unit]),
      slug: slug([metricSelect, view, dropdown, period, mode && mode.value !== 'stats' && mode])
    };
  }
  const CARDS = [
    {kind: 'chart', find: () => $$('#workbench [data-chart]'), anchor: el => $('.panel-head > h3', el), id: el => el.id,
      title: el => clean($('.panel-head > h3', el)), state: chartState},
    {kind: 'rank', find: () => $$('#g-numbers .g-metric-panel'), anchor: el => $('#g-metric', el), id: () => 'g-rank',
      title: el => clean($('#g-metric', el)),
      state: () => { const m = metric(), type = typeFilter(); return {caption: join([m?.label, type?.label]), slug: slug([m, type])}; }},
    {kind: 'scatter', find: () => $$('#g-numbers .g-scatter'), anchor: el => $(':scope > h4', el), id: () => 'g-scatter',
      title: el => clean($(':scope > h4', el)),
      state: el => {
        const a = metric(), b = fromSelect($('select', el)), type = typeFilter();
        return {caption: join([a && b && a.label + ' × ' + b.label, type?.label]), slug: slug([a, {value: 'vs'}, b, type])};
      }},
    {kind: 'matrix', find: () => $$('#g-numbers .g-matrix-panel'), anchor: el => $(':scope > h3', el), id: () => 'g-matrix',
      title: el => clean($(':scope > h3', el)),
      state: el => {
        const group = active(el, '.g-controls .g-seg button'), type = typeFilter(), query = $('.g-search', el)?.value.trim();
        const coverage = $('.g-check input', el), column = $('thead th[aria-sort="ascending"],thead th[aria-sort="descending"]', el);
        return {caption: join([group?.label, type?.label, query && t('search') + query,
          coverage?.checked && clean(coverage.closest('label')),
          column && t('sorted').replace('{c}', clean($('.g-colbtn', column))).replace('{d}', t(column.getAttribute('aria-sort') === 'ascending' ? 'up' : 'down'))]),
          slug: slug([group, type])};
      }},
    {kind: 'theme', find: () => $$('#g-themes .g-theme'), anchor: el => $(':scope > h3', el), id: el => el.id, width: 640,
      title: el => clean($(':scope > h3', el)),
      state: el => ({caption: join([clean($('#g-themes > h2')), t('stance')]), slug: slug([{value: el.dataset.theme}])})},
    {kind: 'stance', find: () => $$('#g-themes .g-stance-table-wrap').map(wrap => wrap.parentElement),
      anchor: el => $('.g-stance-controls', el), id: () => 'g-stance-table',
      title: () => join([clean($('#g-themes > h2')), active($('#g-themes'), ':scope > .g-controls .g-seg button')?.label]),
      state: el => {
        const seg = $$('.g-stance-controls .g-seg', el), type = active(seg[0], 'button'), cover = active(seg[1], 'button');
        const query = $('.g-search', el)?.value.trim();
        return {caption: join([type?.label, cover?.label, query && t('search') + query]),
          slug: slug([type && {value: type.value || 'all'}, cover && {value: cover.value === 'true' ? 'all-firms' : 'min-3'}])};
      }},
    {kind: 'jpm', find: () => $$('#jpm-matrix-controls'), anchor: el => $('.matrix-controls', el), id: () => 'jpm-matrix', width: 1000,
      title: () => t('jpm'),
      state: el => {
        const currency = fromSelect($('.matrix-currency', el)), view = fromSelect($('.matrix-view', el));
        const category = fromSelect($('.matrix-category', el)), base = $('.matrix-anchor', el), query = $('.matrix-search', el)?.value.trim();
        const correlation = view && view.index === 1;
        return {caption: join([currency?.label, view?.label, category?.label, correlation && base && t('anchor') + chosen(base),
          query && t('search') + query]),
          slug: slug([currency, {value: correlation ? 'correlation' : 'returns'}, {index: category?.index}])};
      }}
  ];

  /* ---------- the control ---------- */
  let openMenu = null, busy = false;
  const status = make('div', 'screen-reader');
  status.setAttribute('role', 'status');
  doc.body.append(status);
  function paint(tools) {
    const card = tools._card, toggle = tools.firstChild;
    toggle.setAttribute('aria-label', t('menu') + (en() ? ': ' : '：') + (card._cx.title(card) || ''));
    toggle.title = t('menu');
    $$('.cx-item', tools).forEach(item => { item.textContent = t(item.dataset.cxAction); });
  }
  function closeMenu(focus) {
    if (!openMenu) return;
    const tools = openMenu;
    openMenu = null;
    $('.cx-menu', tools)?.remove();
    tools.firstChild.setAttribute('aria-expanded', 'false');
    tools.firstChild.removeAttribute('aria-controls');
    tools.classList.remove('is-open');
    if (focus) tools.firstChild.focus({preventScroll: true});
  }
  function showMenu(tools) {
    closeMenu(false);
    const menu = make('span', 'cx-menu');
    menu.id = 'cx-menu';
    menu.setAttribute('role', 'group');
    menu.setAttribute('aria-label', t('menu'));
    for (const action of ['png', 'print']) {
      const item = make('button', 'cx-item');
      item.type = 'button';
      item.dataset.cxAction = action;
      menu.append(item);
    }
    tools.append(menu);
    tools.classList.add('is-open');
    paint(tools);
    const toggle = tools.firstChild;
    toggle.setAttribute('aria-expanded', 'true');
    toggle.setAttribute('aria-controls', menu.id);
    openMenu = tools;
    const box=menu.getBoundingClientRect();
    if (box.right > innerWidth - 8) menu.classList.add('is-end');
    if (box.bottom > innerHeight-8 && toggle.getBoundingClientRect().top>box.height+80)
      menu.classList.add('is-above');
    menu.firstChild.focus({preventScroll: true});
  }
  function makeTools(card) {
    const tools = make('span', 'cx-tools'), toggle = make('button', 'cx-toggle');
    toggle.type = 'button';
    toggle.setAttribute('aria-expanded', 'false');
    toggle.innerHTML = ICON;
    tools.append(toggle);
    tools._card = card;
    paint(tools);
    toggle.addEventListener('click', () => openMenu === tools ? closeMenu(true) : showMenu(tools));
    tools.addEventListener('click', event => {
      const item = event.target.closest('.cx-item');
      if (!item) return;
      closeMenu(true);
      if (busy) return;
      (item.dataset.cxAction === 'png' ? downloadImage : printCard)(tools._card).catch(error => console.error(error));
    });
    // A click on an item keeps the focus where it is (Safari would otherwise blur the menu before the click lands).
    tools.addEventListener('mousedown', event => { if (event.target.closest('.cx-menu')) event.preventDefault(); });
    tools.addEventListener('keydown', event => {
      if (event.key !== 'Escape' || openMenu !== tools) return;
      event.stopPropagation();
      closeMenu(true);
    });
    tools.addEventListener('focusout', event => {
      if (openMenu === tools && !tools.contains(event.relatedTarget)) setTimeout(() => {
        if (openMenu === tools && !tools.contains(doc.activeElement)) closeMenu(false);
      });
    });
    return tools;
  }
  // Cards that redraw (theme cards on a new order, the stance table) get their control back after each change.
  function ensure() {
    for (const def of CARDS) for (const card of def.find()) {
      if (!card || card.closest('.cx-sheet')) continue;
      card._cx = def;
      if (card.dataset.cxCard !== def.kind) card.dataset.cxCard = def.kind;
      const anchor = def.anchor(card);
      if (!anchor || [...anchor.children].some(child => child.classList.contains('cx-tools'))) continue;
      anchor.append(makeTools(card));
    }
  }
  let queued = false;
  new MutationObserver(() => {
    if (queued) return;
    queued = true;
    Promise.resolve().then(() => { queued = false; ensure(); });
  }).observe(appendix, {childList: true, subtree: true});
  ensure();
  doc.addEventListener('click', event => { if (openMenu && !openMenu.contains(event.target)) closeMenu(false); });
  doc.addEventListener('outlook:language', () => $$('.cx-tools').forEach(paint));

  /* ---------- capture ---------- */
  const frame = () => new Promise(done => {
    const timer = setTimeout(done, 120);
    requestAnimationFrame(() => { clearTimeout(timer); done(); });
  });
  const settle = async st => {
    await frame(); await frame(); window.outlookI18n?.flush?.(); await frame();
    // A renderer that redraws the whole card (the scatter) drops the header and footer; put them back.
    if (st.head.parentElement !== st.card) st.card.prepend(st.head);
    if (st.foot.parentElement !== st.card) st.card.append(st.foot);
    if (st.note && st.note.parentElement !== st.card) st.foot.before(st.note);
    // Scroll boxes open and sticky headers stay in place (they would follow the page while the card is off screen);
    // checked after every redraw, since a renderer may have replaced the boxes marked before.
    const boxes = $$('div,section,figure,details,table,thead,th,ul,ol,dl,p', st.card).filter(el => !el.closest('svg'));
    const reads = boxes.map(el => getComputedStyle(el)), count = st.marks.length;
    mark(boxes.filter((el, i) => /auto|scroll/.test(reads[i].overflowX + reads[i].overflowY)), 'cx-uncap', st.marks);
    mark(boxes.filter((el, i) => reads[i].position === 'sticky'), 'cx-unstick', st.marks);
    if (st.marks.length > count) { await frame(); window.outlookI18n?.flush?.(); }
  };
  const cutoff = () => (typeof report !== 'undefined' && report.glanceMeta?.cutoff) || $('.issue time')?.getAttribute('datetime') || '';
  const mark = (els, cls, list) => els.forEach(el => {
    if (!el.classList.contains(cls)) { list.push([el, cls, el.hasAttribute('class')]); el.classList.add(cls); }
  });

  // The record of one capture or print, made before anything changes: each change below is noted in it as it is made,
  // so that unstage(st) undoes a stage that failed half way as well as a finished one.
  const begin = card => ({card, scroll: [scrollX, scrollY], top: card.getBoundingClientRect().top, marks: [],
    focus: doc.activeElement, lang: root.lang, classed: card.hasAttribute('class')});
  // Puts the card off screen at `width`, in its capture state, with the header and footer; a holder keeps its place.
  async function stage(st, width) {
    const {card} = st, style = getComputedStyle(card), box = card.getBoundingClientRect(), def = card._cx;
    st.width = width;
    const holder = make('div', 'cx-holder');
    holder.setAttribute('aria-hidden', 'true');
    holder.style.cssText = 'height:' + box.height + 'px;margin:' + style.margin + ';grid-column:' + style.gridColumn
      + ';grid-row:' + style.gridRow;
    const {caption, slug: name} = def.state(card);
    const head = make('div', 'cx-head'), foot = make('div', 'cx-foot');
    head.append(make('div', 'cx-title', def.title(card)));
    if (caption) head.append(make('div', 'cx-caption', caption));
    foot.append(make('b', '', t('report')), make('span', '', t('asof') + cutoff()), make('span', '', SITE));
    Object.assign(st, {holder, head, foot, slug: name, title: def.title(card)});
    card.before(holder);
    card.style.setProperty('--cx-w', width + 'px');
    card.classList.add('cx-stage', 'cx-capture', 'cx-expand');
    card.prepend(head);
    card.append(foot);
    await settle(st);
    return st;
  }
  async function resize(st, width) {
    st.width = width;
    st.card.style.setProperty('--cx-w', width + 'px');
    await settle(st);
  }
  // Width the content needs: wide tables and plots may run past the card's right edge.
  function needed(card) {
    const box = card.getBoundingClientRect(), style = getComputedStyle(card);
    let right = box.right - parseFloat(style.paddingRight) - parseFloat(style.borderRightWidth);
    for (const el of $$('table,svg,img,.dot-plot', card)) if (el.getClientRects().length) right = Math.max(right, el.getBoundingClientRect().right);
    return Math.ceil(right - box.left + parseFloat(style.paddingRight) + parseFloat(style.borderRightWidth));
  }
  // Undoes everything `st` records, whatever point the stage reached (once; later calls do nothing).
  function unstage(st) {
    if (!st || st.undone) return;
    st.undone = true;
    const {card} = st;
    card.classList.remove('cx-stage', 'cx-capture', 'cx-expand', 'cx-print-target');
    if (!st.classed && !card.classList.length) card.removeAttribute('class');
    card.style.removeProperty('--cx-w');
    card.style.removeProperty('--cx-zoom');
    if (!card.getAttribute('style')) card.removeAttribute('style');
    // Last mark first, so that an element without a class attribute before gets none back.
    for (const [el, cls, classed] of st.marks.reverse()) {
      el.classList.remove(cls);
      if (!classed && !el.classList.length) el.removeAttribute('class');
    }
    st.marks = [];
    [st.head, st.foot, st.note, st.holder, st.sheet].forEach(el => el?.remove());
    if (scrollX !== st.scroll[0] || scrollY !== st.scroll[1]) scrollTo({left: st.scroll[0], top: st.scroll[1], behavior: 'instant'});
    if (st.focus && st.focus.isConnected && doc.activeElement !== st.focus) st.focus.focus({preventScroll: true});
  }
  // Long lists keep their on-screen folds above LIMIT; the note says where the rest is.
  async function fitHeight(st) {
    if (st.card.offsetHeight <= LIMIT) return;
    st.card.classList.remove('cx-expand');
    st.note = make('p', 'cx-note', t('more'));
    st.foot.before(st.note);
    await settle(st);
  }

  // The page's own style text as it applies now: top-level @media blocks resolved for this window (print rules drop
  // out) and viewport units fixed, so the copy lays out as the staged card did. The source text is used, not CSSOM
  // cssText, which loses shorthands written with var() (body{font:15px/1.65 var(--sans)}).
  function flatten(text) {
    let out = '', depth = 0, start = 0;
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (ch === '"' || ch === "'") { i = text.indexOf(ch, i + 1); if (i < 0) break; continue; }
      if (ch === '{') depth++;
      else if (ch === '}') depth--;
      else if (depth === 0 && ch === '@' && text.startsWith('@media', i)) {
        const open = text.indexOf('{', i);
        let end = open, level = 0;
        for (; end < text.length; end++) {
          const c = text[end];
          if (c === '"' || c === "'") end = text.indexOf(c, end + 1);
          else if (c === '{') level++;
          else if (c === '}' && --level === 0) break;
        }
        out += text.slice(start, i);
        if (matchMedia(text.slice(i + 6, open).trim()).matches) out += flatten(text.slice(open + 1, end));
        i = end;
        start = end + 1;
      }
    }
    return out + text.slice(start);
  }
  function styleText() {
    const text = $$('style').filter(el => el.id !== 'cx-page').map(el => flatten(el.textContent.replace(/\/\*[\s\S]*?\*\//g, ''))).join('\n');
    const unit = {vw: innerWidth, vh: innerHeight, vmin: Math.min(innerWidth, innerHeight), vmax: Math.max(innerWidth, innerHeight)};
    return text.replace(/(-?(?:\d+\.?\d*|\.\d+))(d|s|l)?(vw|vh|vmin|vmax)\b/g, (m, n, x, u) => (n * unit[u] / 100).toFixed(2) + 'px');
  }
  const NEUTRAL = ';display:block!important;position:static!important;margin:0!important;padding:0!important;border:0!important;'
    + 'width:auto!important;min-width:0!important;max-width:none!important;height:auto!important;min-height:0!important;'
    + 'max-height:none!important;overflow:visible!important;background:none!important;box-shadow:none!important;'
    + 'transform:none!important;float:none!important';
  // The card inside copies of its ancestors (same classes, neutral boxes), so the page's selectors still match.
  function snapshot(st, width, height) {
    const xhtml = 'http://www.w3.org/1999/xhtml';
    const html = doc.createElementNS(xhtml, 'html');
    for (const name of ['class', 'lang', 'dir']) if (root.hasAttribute(name)) html.setAttribute(name, root.getAttribute(name));
    const head = doc.createElementNS(xhtml, 'head'), sheet = doc.createElementNS(xhtml, 'style');
    sheet.textContent = styleText();
    head.append(sheet);
    html.append(head);
    let host = html;
    const chain = [];
    for (let el = st.card.parentElement; el && el !== root; el = el.parentElement) chain.unshift(el);
    for (const el of chain) {
      const copy = doc.createElementNS(xhtml, el.localName === 'details' ? 'div' : el.localName);
      for (const {name, value} of el.attributes) if (name !== 'open' && !name.startsWith('aria-')) copy.setAttribute(name, value);
      copy.setAttribute('style', (el.getAttribute('style') || '') + NEUTRAL);
      host.append(copy);
      host = copy;
    }
    const card = st.card.cloneNode(true);
    card.classList.remove('cx-stage');
    card.style.cssText += ';position:static!important;width:' + width + 'px!important;max-width:none!important;margin:0!important';
    // Hover text, note bodies and other attributes nobody sees stay out of the picture.
    for (const el of [card, ...$$('*', card)]) {
      for (const name of ['title', 'data-tip', 'data-note', 'data-tooltip', 'data-g-hover', 'data-g-focus', 'data-views',
        'aria-description']) el.removeAttribute(name);
    }
    $$('script,template,noscript,dialog,.cx-tools', card).forEach(el => el.remove());
    host.append(card);
    const body = new XMLSerializer().serializeToString(html);
    return '<svg xmlns="http://www.w3.org/2000/svg" width="' + width + '" height="' + height + '" viewBox="0 0 ' + width + ' '
      + height + '"><foreignObject x="0" y="0" width="' + width + '" height="' + height + '">' + body + '</foreignObject></svg>';
  }
  const withTimeout = (promise, ms) => Promise.race([promise, new Promise((_, fail) => setTimeout(() => fail(new Error('timeout')), ms))]);
  // Draws the SVG picture of the card on a canvas and returns the PNG. The SVG stays in this function: it carries the
  // card's full markup, so it is never put in the page, linked or offered for saving.
  async function rasterize(svg, width, height, paper) {
    const image = new Image();
    image.decoding = 'sync';
    const loaded = new Promise((done, fail) => { image.onload = done; image.onerror = () => fail(new Error('image')); });
    image.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svg);
    try {
      await withTimeout(loaded, 20000);
      if (image.decode) await withTimeout(image.decode().catch(() => {}), 20000);
      const scale = Math.max(1, Math.min(SCALE, Math.sqrt(MAX_AREA / (width * height)), MAX_SIDE / width, MAX_SIDE / height));
      const canvas = doc.createElement('canvas');
      canvas.width = Math.round(width * scale);
      canvas.height = Math.round(height * scale);
      const context = canvas.getContext('2d');
      context.fillStyle = paper;
      context.fillRect(0, 0, canvas.width, canvas.height);
      context.drawImage(image, 0, 0, canvas.width, canvas.height);
      return await withTimeout(new Promise((done, fail) => canvas.toBlob(blob => blob ? done(blob) : fail(new Error('toBlob')), 'image/png')), 20000);
    } finally {
      image.onload = image.onerror = null;
      image.removeAttribute('src');
    }
  }
  // Saves the PNG through a short-lived object URL, revoked once the download has started (or at once on a failure).
  function save(blob, filename) {
    const url = URL.createObjectURL(blob), link = make('a');
    try {
      link.href = url;
      link.download = filename;
      link.hidden = true;
      doc.body.append(link);
      link.click();
    } catch (error) {
      URL.revokeObjectURL(url);
      throw error;
    } finally {
      link.remove();
    }
    setTimeout(() => URL.revokeObjectURL(url), 4000);
  }
  // A browser that cannot make the PNG (WebKit taints a canvas holding foreignObject): a short message and 「列印這張」.
  function fallback(card) {
    let dialog = $('#cx-fallback');
    if (!dialog) {
      dialog = make('dialog', 'navigation-dialog cx-dialog');
      dialog.id = 'cx-fallback';
      dialog.setAttribute('aria-labelledby', 'cx-fallback-text');
      dialog.innerHTML = '<p id="cx-fallback-text" class="cx-fallback-text"></p>'
        + '<p class="cx-fallback-actions"><button type="button" class="action" data-cx-print></button>'
        + '<button type="button" class="action" data-close></button></p>';
      dialog.addEventListener('click', event => {
        if (event.target.closest('[data-close]')) dialog.close();
        else if (event.target.closest('[data-cx-print]')) {
          dialog.close();
          printCard(dialog._card).catch(error => console.error(error));
        }
      });
      doc.body.append(dialog);
    }
    dialog._card = card;
    $('.cx-fallback-text', dialog).textContent = t('failText');
    $('[data-cx-print]', dialog).textContent = t('print');
    $('[data-close]', dialog).textContent = t('close');
    if (!dialog.open) outlookCompat.openDialog(dialog);
    $('[data-cx-print]', dialog).focus();
  }
  // One export or print at a time. `run(hold)` may call hold() to keep the lock past its own return (a print waits for
  // afterprint); hold() gives the function that releases it. Otherwise, and on any error, the lock is released when
  // run settles. A call while another runs does nothing and resolves to {busy: true}.
  async function lock(card, run) {
    if (busy) return {busy: true};
    busy = true;
    let held = false, released = false, toggle = null;
    const release = () => {
      if (released) return;
      released = true;
      busy = false;
      toggle?.removeAttribute('aria-busy');
      // A card that redrew its heading (the scatter) gets the focus back on its new control.
      if (!$('#cx-fallback[open]') && (!doc.activeElement || doc.activeElement === doc.body)) {
        frame().then(frame).then(() => {
          if (doc.activeElement === doc.body) $('.cx-toggle', card)?.focus({preventScroll: true});
        });
      }
    };
    try {
      toggle = $('.cx-toggle', card);
      toggle?.setAttribute('aria-busy', 'true');
      return await run(() => { held = true; return release; });
    } catch (error) {
      release();
      throw error;
    } finally {
      if (!held) release();
    }
  }
  // Waits while the page switches language (the Pages edition fetches its English dictionary first; i18n.js gives
  // every request a deadline, so this ends), so that one export is made in one language.
  async function languageReady() {
    const i18n = window.outlookI18n;
    for (const start = Date.now(); i18n?.pending?.() && Date.now() - start < 30000;) {
      await new Promise(done => setTimeout(done, 50));
    }
    i18n?.flush?.();
  }

  async function capture(card) {
    const def = card._cx, base = def.width || WIDTH;
    for (let attempt = 1; ; attempt++) {
      await languageReady();
      const st = begin(card);
      let snap;
      try {
        await stage(st, base);
        const need = needed(card);
        if (need > base + 1) await resize(st, need);
        await fitHeight(st);
        const width = st.width, height = Math.ceil(card.getBoundingClientRect().height);
        snap = {svg: snapshot(st, width, height), width, height, slug: st.slug, title: st.title, lang: st.lang,
          paper: getComputedStyle(doc.body).backgroundColor || '#f7f7f0'};
      } finally {
        unstage(st);
      }
      // The language changed while the card was laid out (a switch made during the capture): lay it out again.
      if (root.lang !== snap.lang && attempt < 3) continue;
      snap.filename = '2027-outlook_' + def.id(card) + '_' + snap.slug + '_' + (snap.lang === 'en' ? 'en' : 'zh') + '.png';
      return snap;
    }
  }
  function downloadImage(card) {
    if (card.dataset.chart) window.outlookCharts?.mount(card);
    return lock(card, async () => {
      let snap, blob;
      try {
        snap = await capture(card);
        blob = await rasterize(snap.svg, snap.width, snap.height, snap.paper);
      } catch (error) {
        // WebKit marks a canvas holding foreignObject as tainted (SecurityError): say so and offer 列印這張.
        fallback(card);
        return {fallback: String(error && error.name || error)};
      }
      try {
        save(blob, snap.filename);
      } catch (error) {
        fallback(card);
        return {fallback: String(error && error.name || error)};
      }
      status.textContent = t('saved');
      return {filename: snap.filename, size: blob.size};
    });
  }

  /* ---------- print: a table too wide for the page, in groups of columns ---------- */
  // The table that makes the staged card wider than `limit` (CSS px from the card's left edge), if any.
  function wideTable(card, limit) {
    const left = card.getBoundingClientRect().left;
    const tables = $$('table', card).filter(table => table.getClientRects().length && !table.parentElement.closest('table'));
    const widest = tables.sort((a, b) => b.getBoundingClientRect().right - a.getBoundingClientRect().right)[0];
    return widest && widest.getBoundingClientRect().right - left > limit ? widest : null;
  }
  // Each row's cells with the grid column they start in and their span (rowspans from the rows above respected).
  function grid(table) {
    const taken = [];
    return [...table.rows].map((row, r) => {
      let column = 0;
      return [...row.cells].map(cell => {
        while (taken[r]?.[column]) column++;
        const start = column, span = Math.max(1, cell.colSpan);
        for (let below = 1; below < Math.max(1, cell.rowSpan); below++) {
          for (let c = start; c < start + span; c++) (taken[r + below] || (taken[r + below]=[]))[c] = true;
        }
        column += span;
        return {cell, start, span};
      });
    });
  }
  // Groups of data columns [start, end): as few as fit `capacity` CSS px each, then evened out (no narrow last group).
  function split(widths, capacity) {
    const sum = (from, to) => widths.slice(from, to).reduce((total, width) => total + width, 0);
    let count = 1, used = 0;
    for (const width of widths) {
      if (used && used + width > capacity) { count++; used = 0; }
      used += width;
    }
    const groups = [];
    let start = 0;
    for (let i = 0; i < count; i++) {
      const target = sum(start) / (count - i);
      let end = start, width = 0;
      while (end < widths.length && (end === start || (width + widths[end] / 2 <= target && width + widths[end] <= capacity))) {
        width += widths[end++];
      }
      groups.push([start, i === count - 1 ? widths.length : end]);
      start = end;
    }
    if (sum(groups[groups.length-1][0]) <= capacity) return groups;
    // Evening out left too much for the last group: fill each group up to capacity instead.
    const greedy = [];
    start = used = 0;
    widths.forEach((width, index) => {
      if (used && used + width > capacity) { greedy.push([start, index]); start = index; used = 0; }
      used += width;
    });
    return [...greedy, [start, widths.length]];
  }
  // A print-only copy of the staged card, off screen beside it: the wide table becomes one table per column group,
  // each with the leading row-header column(s) and all header rows; the card's title and caption stay above the
  // first group and its footer below the last. The card itself is not changed.
  async function chunkSheet(st, table, [pageWidth, pageHeight]) {
    const {card} = st, rows = grid(table), list = [...table.rows];
    const columns = Math.max(0, ...rows.map(row => row.reduce((end, cell) => Math.max(end, cell.start + cell.span), 0)));
    const widths = Array(columns).fill(0);
    for (const row of rows) for (const {cell, start, span} of row) {
      if (span === 1) widths[start] = Math.max(widths[start], cell.getBoundingClientRect().width);
    }
    // Row-header columns: the header cells (or cells held in place while scrolling) that start a body row.
    let lead = 0;
    for (const {cell, start, span} of rows[Math.max(0, list.findIndex(row => row.parentElement.localName === 'tbody'))] || []) {
      if (start !== lead || !(cell.localName === 'th' || cell.classList.contains('cx-unstick'))) break;
      lead += span;
    }
    lead = Math.max(0, Math.min(lead, columns - 1));
    const fixed = widths.slice(0, lead).reduce((total, width) => total + width, 0), data = widths.slice(lead);
    // Card padding, borders and the frames around the table.
    const spare = Math.max(0, card.getBoundingClientRect().width - table.getBoundingClientRect().width);
    const groups = split(data, Math.max(data.length ? Math.max(...data) : 0, pageWidth / CHUNK_ZOOM - spare - fixed));
    // Noted in `st` at once, so that unstage(st) removes it whatever happens next.
    const sheet = st.sheet = card.cloneNode(true);
    sheet.classList.add('cx-sheet');
    // No duplicate IDs, note markers for the page's endnotes or references to elements of the card.
    for (const el of [sheet, ...$$('*', sheet)]) {
      for (const name of ['id', 'data-note', 'aria-labelledby', 'aria-describedby', 'aria-controls', 'tabindex']) el.removeAttribute(name);
    }
    $$('.cx-tools', sheet).forEach(el => el.remove());
    sheet.setAttribute('aria-hidden', 'true');
    sheet.setAttribute('data-i18n-skip', '');
    sheet.setAttribute('translate', 'no');
    let block = locate(sheet, card, table);
    const inner = block;
    while (block.parentElement !== sheet) block = block.parentElement;
    groups.forEach(([from, to], index) => {
      const part = block.cloneNode(true), copy = locate(part, block, inner);
      const keep = column => column < lead || (column >= lead + from && column < lead + to);
      const cells = [...copy.rows].map(row => [...row.cells]);
      rows.forEach((row, r) => row.forEach(({start, span}, k) => {
        let kept = 0;
        for (let column = start; column < start + span; column++) kept += keep(column);
        if (!kept) cells[r][k].remove();
        else if (kept !== span) cells[r][k].colSpan = kept;
      }));
      copy.querySelectorAll(':scope > colgroup').forEach(el => el.remove());
      const label = t('chunk').replace('{i}', index + 1).replace('{n}', groups.length).replace('{a}', from + 1)
        .replace('{b}', to).replace('{m}', data.length);
      const chunk = make('div', 'cx-chunk');
      chunk.append(make('p', 'cx-chunk-label', (index ? st.title + ' · ' : '') + label), part);
      chunk._cxTable = copy;
      block.before(chunk);
    });
    block.remove();
    const width = Math.ceil(spare + fixed + Math.max(0, ...groups.map(([from, to]) => data.slice(from, to).reduce((a, b) => a + b, 0))));
    sheet.style.setProperty('--cx-w', width + 'px');
    card.after(sheet);
    await frame(); await frame();
    const fit = Math.max(width, needed(sheet));
    if (fit !== width) {
      sheet.style.setProperty('--cx-w', fit + 'px');
      await frame();
    }
    const zoom = Math.min(1, pageWidth / fit);
    paginate(sheet, zoom, pageHeight);
    return {chunks: groups.length, zoom};
  }
  // Long column groups continue on the next page as a copy of the group holding the next rows, each under its own
  // full header rows. (A browser repeats a table's header on later pages, but Chrome leaves out parts of these
  // headers, such as the column names and the distribution dots.) Each group, and each continuation, starts a page.
  function paginate(sheet, zoom, pageHeight) {
    const room = (pageHeight - 4) / zoom * 0.97, top = sheet.getBoundingClientRect().top;
    $$(':scope > .cx-chunk', sheet).forEach((chunk, index) => {
      const table = chunk._cxTable, box = chunk.getBoundingClientRect(), edge = table.getBoundingClientRect();
      const above = edge.top - box.top + (table.tHead ? table.tHead.getBoundingClientRect().height : 0);
      const below = box.bottom - edge.bottom;
      const rows = [...table.tBodies].flatMap(body => [...body.rows]);
      const pages = [[]];
      let used = (index ? 0 : box.top - top) + above;
      for (const [position, row] of rows.entries()) {
        const height = row.getBoundingClientRect().height;
        if (pages[pages.length-1].length && used + height + below > room) { pages.push([]); used = above; }
        pages[pages.length-1].push(position);
        used += height;
      }
      if (pages.length < 2) return;
      const label = chunk.firstElementChild.textContent;
      // Every copy is made before any rows are removed.
      const copies = pages.map((_, page) => page ? chunk.cloneNode(true) : chunk);
      copies.forEach((copy, page) => {
        const keep = new Set(pages[page]);
        [...(page ? locate(copy, chunk, table) : table).tBodies].flatMap(body => [...body.rows])
          .forEach((row, position) => { if (!keep.has(position)) row.remove(); });
        if (page) copy.firstElementChild.textContent = label + t('cont');
      });
      chunk.after(...copies.slice(1));
    });
  }
  // The element of `copy` at the place `node` has in `original`.
  function locate(copy, original, node) {
    const steps = [];
    for (let el = node; el !== original; el = el.parentElement) steps.unshift([...el.parentElement.children].indexOf(el));
    return steps.reduce((el, i) => el.children[i], copy);
  }

  /* ---------- print ---------- */
  // Lays the card out for print in `st`: A4 portrait or landscape, the zoom, column groups for a table too wide to
  // read, the print marks, the @page rule and the body classes. Every change is noted in `st` (undoPrint).
  async function layoutPrint(st) {
    const {card} = st, [portrait] = PAGE.portrait;
    await stage(st, Math.floor(Math.min(portrait, card._cx.width || portrait)));
    const orientation = needed(card) > portrait + 1 ? 'landscape' : 'portrait';
    const [pageWidth, pageHeight] = PAGE[orientation];
    if (orientation === 'landscape') await resize(st, Math.max(Math.floor(pageWidth), needed(card)));
    const width = Math.max(st.width, needed(card));
    if (width !== st.width) await resize(st, width);
    const fitWidth = Math.min(1, pageWidth / width);
    // A table that would print below MIN_ZOOM at landscape page width prints in groups of columns instead.
    const wide = orientation === 'landscape' && fitWidth < MIN_ZOOM ? wideTable(card, pageWidth / MIN_ZOOM) : null;
    let target = card, chunks = 0, flow, zoom;
    if (wide) {
      ({chunks, zoom} = await chunkSheet(st, wide, PAGE.landscape));
      target = st.sheet;
      flow = true;
    } else {
      const height = card.getBoundingClientRect().height, fitPage = (pageHeight - 4) / height;
      // One page when the scale stays legible; otherwise the card runs on at page width (table headers repeat).
      flow = height * fitWidth > pageHeight - 4 && fitPage < MIN_ZOOM;
      zoom = flow ? fitWidth : Math.min(fitWidth, fitPage);
    }
    target.style.setProperty('--cx-zoom', zoom.toFixed(4));
    const path = [];
    for (let el = card.parentElement; el && el !== root; el = el.parentElement) path.push(el);
    mark(path, 'cx-path', st.marks);
    target.classList.add('cx-print-target');
    st.page = make('style');
    st.page.id = 'cx-page';
    st.page.textContent = '@page{size:A4 ' + orientation + ';margin:' + MARGIN + 'mm}';
    doc.head.append(st.page);
    st.printing = true;
    doc.body.classList.add('cx-printing');
    doc.body.classList.toggle('cx-flow', flow);
    doc.body.dataset.cxPrint = orientation;
    return {orientation, zoom, flow, chunks};
  }
  // Undoes layoutPrint (once), whatever point it reached.
  function undoPrint(st) {
    if (st.printing) {
      st.printing = false;
      doc.body.classList.remove('cx-printing', 'cx-flow');
      delete doc.body.dataset.cxPrint;
    }
    st.page?.remove();
    unstage(st);
  }
  // Charts redraw for the screen once print layout ends; keep the card where the reader left it. A reader who scrolls
  // (wheel, touch, key or pointer) before the correction runs keeps their own position.
  function realign(st, resume) {
    const {card} = st, inputs = ['wheel', 'touchmove', 'keydown', 'pointerdown'];
    let moved = false;
    const stop = () => { moved = true; };
    inputs.forEach(type => addEventListener(type, stop, {capture: true, passive: true}));
    const correct = () => {
      if (moved || !card.isConnected) return;
      const shift = card.getBoundingClientRect().top - st.top;
      if (Math.abs(shift) > 1) scrollBy({top: shift, behavior: 'instant'});
    };
    frame().then(frame).then(correct);
    setTimeout(() => {
      try { correct(); }
      finally {
        inputs.forEach(type => removeEventListener(type, stop, {capture: true}));
        resume?.();
      }
    }, 400);
  }
  function printCard(card) {
    if (card.dataset.chart) window.outlookCharts?.mount(card);
    return lock(card, async hold => {
      // The lock is held until the print is cleaned up, so no other print or picture can start meanwhile.
      const release = hold();
      let st = null;
      try {
        let plan;
        for (let attempt = 1; ; attempt++) {
          await languageReady();
          // Registered before the card is touched: any error from here on restores the page at once.
          st = begin(card);
          plan = await layoutPrint(st);
          if (root.lang === st.lang || attempt === 3) break;
          // The language changed while the card was laid out: lay it out again in the new language.
          undoPrint(st);
        }
        // One idempotent cleanup for every way a print can end: afterprint; print mode turning off without an afterprint
        // (matchMedia('print') changes back to not-print); a click, key or minute later out of print mode; print()
        // throwing. Each of them undoes the layout and releases the lock, once.
        let done = false;
        const timers = [], inputs = ['pointerdown', 'keydown'], media = matchMedia('print');
        const late = () => { if (!media.matches) finish(); };
        const change = event => { if (!event.matches) finish(); };
        const listen = on => {
          const method = on ? 'addEventListener' : 'removeEventListener';
          if (media[method]) media[method]('change', change);
          else media[on ? 'addListener' : 'removeListener']?.(change);
        };
        const finish = () => {
          if (done) return;
          done = true;
          try {
            removeEventListener('afterprint', finish);
            listen(false);
            timers.forEach(clearTimeout);
            inputs.forEach(type => removeEventListener(type, late, {capture: true}));
            const resume = window.outlookInlineCharts?.suspend?.();
            try { undoPrint(st); }
            finally { realign(st, resume); }
          } finally { release(); }
        };
        try {
          addEventListener('afterprint', finish);
          listen(true);
          window.print();
        } catch (error) {
          finish();
          throw error;
        }
        // Browsers that return from print() before printing get their cleanup on afterprint or when print mode ends.
        if (!done) {
          timers.push(setTimeout(late, 60000),
            setTimeout(() => inputs.forEach(type => addEventListener(type, late, {capture: true})), 500));
        }
        return plan;
      } catch (error) {
        // The lock is released even if undoing the layout fails as well.
        try { if (st) undoPrint(st); } finally { release(); }
        throw error;
      }
    });
  }

  // Nothing is exposed on a normal page load: the menu is the only way in, and no global returns the card's SVG, markup
  // or image data. Browser tests only (browser-qa-glance.cjs): a harness that sets window.__outlookExportTestHook = true
  // before the page loads (Playwright addInitScript) gets the menu's two actions by card element (their results are file
  // names, sizes and print plans, never the picture), the list of cards and the lock state. The SVG itself is checked
  // by intercepting XMLSerializer in the test, not through this hook.
  if (window.__outlookExportTestHook === true) {
    window.outlookCardExport = Object.freeze({
      cards: () => CARDS.flatMap(def => def.find()).filter(card => card && !card.closest('.cx-sheet')),
      downloadImage, printCard, busy: () => busy});
  }
})();
