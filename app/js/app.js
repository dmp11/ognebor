(function () {
  'use strict';

  const DB_NAME = 'ognabor-db';
  const DB_VER = 1;
  const STORE_CACHE = 'cache';
  const STORE_HISTORY = 'history';
  const KEY_XLSX = 'xlsx';
  const KEY_META = 'meta';
  const LS_URL = 'ognabor.sheetUrl';
  const LS_SIZE_MODE = 'ognabor.sizeMode';

  const state = {
    data: null,
    sizeMode: localStorage.getItem(LS_SIZE_MODE) || 'opening',
    lastCalc: null,
  };

  // ---------- DOM ----------
  const $ = (s) => document.querySelector(s);
  const $$ = (s) => Array.from(document.querySelectorAll(s));
  const els = {
    banner: $('#sync-banner'),
    form: $('#calc-form'),
    doorType: $('#doorType'),
    fireClass: $('#fireClass'),
    paint: $('#paint'),
    glazing: $('#glazing'),
    region: $('#region'),
    quantity: $('#quantity'),
    width: $('#width'),
    height: $('#height'),
    hardwareList: $('#hardware-list'),
    mounting: $('#mounting'),
    formWarning: $('#form-warning'),
    formError: $('#form-error'),
    result: $('#result'),
    rDoor: $('#r-door'),
    rHw: $('#r-hw'),
    rDelivery: $('#r-delivery'),
    rMount: $('#r-mount'),
    rMountRow: $('#r-mount-row'),
    rTotal: $('#r-total'),
    historyList: $('#history-list'),
    helpContent: $('#help-content'),
    sheetUrl: $('#sheet-url'),
    syncStatus: $('#sync-status'),
    openingHint: $('#opening-hint'),
  };

  // ---------- Utils ----------
  function fmtRub(n) {
    if (n == null || isNaN(n)) return '—';
    const v = Math.round(Number(n));
    return v.toLocaleString('ru-RU') + ' ₽';
  }
  function fmtDate(ts) {
    if (!ts) return '—';
    const d = new Date(ts);
    return d.toLocaleString('ru-RU');
  }
  function esc(s) {
    return String(s == null ? '' : s).replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
  }
  function show(el, on) { el.classList.toggle('hidden', !on); }
  function setText(el, t) { el.textContent = t; }

  function toNumber(v) {
    if (v == null || v === '') return NaN;
    if (typeof v === 'number') return v;
    let s = String(v).trim().replace(/\s/g, '').replace(',', '.');
    if (s.endsWith('%')) s = s.slice(0, -1);
    const n = Number(s);
    return isNaN(n) ? NaN : n;
  }
  function isHiddenVal(v) {
    const s = String(v == null ? '' : v).toLowerCase();
    return s.includes('скрыт');
  }
  function valOrRaw(v) {
    const n = toNumber(v);
    return isNaN(n) ? v : n;
  }

  // ---------- IndexedDB ----------
  function openDb() {
    return new Promise((resolve, reject) => {
      const req = indexedDB.open(DB_NAME, DB_VER);
      req.onupgradeneeded = () => {
        const db = req.result;
        if (!db.objectStoreNames.contains(STORE_CACHE)) db.createObjectStore(STORE_CACHE);
        if (!db.objectStoreNames.contains(STORE_HISTORY)) db.createObjectStore(STORE_HISTORY, { keyPath: 'id' });
      };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });
  }
  async function dbGet(store, key) {
    const db = await openDb();
    return new Promise((resolve, reject) => {
      const tx = db.transaction(store, 'readonly');
      const req = tx.objectStore(store).get(key);
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });
  }
  async function dbPut(store, key, value) {
    const db = await openDb();
    return new Promise((resolve, reject) => {
      const tx = db.transaction(store, 'readwrite');
      const os = tx.objectStore(store);
      const req = key != null ? os.put(value, key) : os.put(value);
      req.onsuccess = () => resolve();
      req.onerror = () => reject(req.error);
    });
  }
  async function dbGetAll(store) {
    const db = await openDb();
    return new Promise((resolve, reject) => {
      const tx = db.transaction(store, 'readonly');
      const req = tx.objectStore(store).getAll();
      req.onsuccess = () => resolve(req.result || []);
      req.onerror = () => reject(req.error);
    });
  }
  async function dbDelete(store, key) {
    const db = await openDb();
    return new Promise((resolve, reject) => {
      const tx = db.transaction(store, 'readwrite');
      const req = tx.objectStore(store).delete(key);
      req.onsuccess = () => resolve();
      req.onerror = () => reject(req.error);
    });
  }
  async function dbClear(store) {
    const db = await openDb();
    return new Promise((resolve, reject) => {
      const tx = db.transaction(store, 'readwrite');
      const req = tx.objectStore(store).clear();
      req.onsuccess = () => resolve();
      req.onerror = () => reject(req.error);
    });
  }

  // ---------- XLSX loading & parsing ----------
  function yandexDirectUrl(url) {
    if (!url) return url;
    // Try to convert common public share links to download API; if already a direct/download link, keep it.
    const m = url.match(/yadi\.sk\/[id]\/([\w-]+)/) || url.match(/disk\.yandex\.(?:ru|com)\/[id]\/([\w-]+)/);
    if (m || url.includes('disk.yandex')) {
      // Use public resources download endpoint
      return 'https://cloud-api.yandex.net/v1/disk/public/resources/download?public_key=' + encodeURIComponent(url);
    }
    return url;
  }
  async function resolveDownloadUrl(inputUrl) {
    const apiUrl = yandexDirectUrl(inputUrl);
    if (apiUrl.includes('cloud-api.yandex.net')) {
      const r = await fetch(apiUrl);
      if (!r.ok) throw new Error('Не удалось получить ссылку скачивания Яндекс Диска (' + r.status + ')');
      const j = await r.json();
      if (!j.href) throw new Error('Яндекс Диск не вернул ссылку на файл');
      return j.href;
    }
    return inputUrl;
  }

  function rowsOf(sheet) {
    return XLSX.utils.sheet_to_json(sheet, { header: 1, defval: null, raw: true });
  }

  function parseWorkbook(ab) {
    const wb = XLSX.read(ab, { type: 'array' });
    const byName = {};
    wb.SheetNames.forEach(n => byName[n] = wb.Sheets[n]);
    const need = ['Прайс', 'Фурнитура', 'Доставка', 'Примеры_расчёта', 'Инструкция'];
    for (const n of need) if (!byName[n]) throw new Error('В файле нет листа «' + n + '»');

    const priceRows = rowsOf(byName['Прайс']);
    const hwRows = rowsOf(byName['Фурнитура']);
    const delRows = rowsOf(byName['Доставка']);
    const exRows = rowsOf(byName['Примеры_расчёта']);
    const insRows = rowsOf(byName['Инструкция']);

    // Прайс: row4-6 (idx 3-5) cols A,B (class), C,D (type), E,F (paint); row7 col E,F paint extra
    const fireClasses = [];
    const doorTypes = [];
    const paints = [];
    for (let i = 3; i <= 5; i++) {
      const r = priceRows[i] || [];
      if (r[0]) fireClasses.push({ name: String(r[0]).trim(), value: valOrRaw(r[1]) });
      if (r[2]) doorTypes.push({ name: String(r[2]).trim(), value: valOrRaw(r[3]) });
      if (r[4]) paints.push({ name: String(r[4]).trim(), value: valOrRaw(r[5]) });
    }
    const r7 = priceRows[6] || [];
    if (r7[4]) paints.push({ name: String(r7[4]).trim(), value: valOrRaw(r7[5]) });

    // glazing rows 10-12 (idx 9-11) cols A,B
    const glazings = [];
    for (let i = 9; i <= 11; i++) {
      const r = priceRows[i] || [];
      if (r[0]) glazings.push({ name: String(r[0]).trim(), value: valOrRaw(r[1]) });
    }
    // size note from row 10 col E (idx 4) if present
    let sizeNote = null;
    const r10 = priceRows[9] || [];
    if (r10[4]) sizeNote = String(r10[4]);

    // Фурнитура: header row 3 idx2, data from idx3 while col A present
    const hardware = [];
    for (let i = 3; i < hwRows.length; i++) {
      const r = hwRows[i] || [];
      if (!r[0]) continue;
      const name = String(r[0]).trim();
      if (!name || name.toLowerCase().includes('позиция')) continue;
      hardware.push({ name, price: valOrRaw(r[1]) });
    }

    // Доставка: header row3 idx2, data rows with region name in col A until empty/logical text
    const regions = [];
    for (let i = 3; i < delRows.length; i++) {
      const r = delRows[i] || [];
      if (!r[0]) continue;
      const name = String(r[0]).trim();
      if (name.startsWith('Логика')) break;
      if (name.toLowerCase() === 'регион') continue;
      regions.push({
        name,
        zone: r[1] != null ? String(r[1]) : '',
        base: valOrRaw(r[2]),
        extra: valOrRaw(r[3]),
        mountPct: valOrRaw(r[4]),
      });
    }

    // Examples
    const examples = [];
    for (let i = 3; i < exRows.length; i++) {
      const r = exRows[i] || [];
      if (!r[0]) continue;
      const name = String(r[0]).trim();
      if (name.toLowerCase() === 'пример') continue;
      if (name.startsWith('Монтаж')) continue;
      examples.push({
        name,
        params: r[1],
        doorHw: valOrRaw(r[2]),
        delivery: valOrRaw(r[3]),
        totalNoMount: valOrRaw(r[4]),
        totalWithMount: valOrRaw(r[5]),
      });
    }

    // Instruction: join all non-empty col A texts in order
    const instrLines = [];
    for (let i = 0; i < insRows.length; i++) {
      const r = insRows[i] || [];
      if (r[0] != null && String(r[0]).trim() !== '') instrLines.push(String(r[0]));
    }

    return { fireClasses, doorTypes, paints, glazings, sizeNote, hardware, regions, examples, instruction: instrLines.join('\n') };
  }

  async function loadFromCache() {
    const buf = await dbGet(STORE_CACHE, KEY_XLSX);
    const meta = await dbGet(STORE_CACHE, KEY_META);
    if (!buf) return null;
    try {
      const data = parseWorkbook(buf);
      return { data, meta };
    } catch (e) {
      console.error('Cache parse error', e);
      return null;
    }
  }

  async function syncNow(showAlerts) {
    const url = (els.sheetUrl.value || localStorage.getItem(LS_URL) || '').trim();
    if (!url) {
      if (showAlerts) setStatus('Укажите ссылку на таблицу в настройках.');
      return false;
    }
    try {
      setStatus('Синхронизация...');
      const dl = await resolveDownloadUrl(url);
      const resp = await fetch(dl, { cache: 'no-store' });
      if (!resp.ok) throw new Error('Ошибка загрузки файла (' + resp.status + ')');
      const ab = await resp.arrayBuffer();
      const data = parseWorkbook(ab);
      const meta = { syncedAt: Date.now(), url };
      await dbPut(STORE_CACHE, KEY_XLSX, ab);
      await dbPut(STORE_CACHE, KEY_META, meta);
      state.data = data;
      applyDataToUI();
      updateBanner(meta);
      setStatus('Синхронизировано: ' + fmtDate(meta.syncedAt));
      return true;
    } catch (e) {
      console.error(e);
      setStatus('Ошибка синхронизации: ' + e.message + '. Используются сохранённые данные, если есть.');
      if (showAlerts) alert('Не удалось обновить: ' + e.message);
      return false;
    }
  }

  function updateBanner(meta) {
    if (meta && meta.syncedAt) {
      setText(els.banner, 'Цены от последней синхронизации: ' + fmtDate(meta.syncedAt));
      show(els.banner, true);
      setText(els.syncStatus, 'Последняя синхронизация: ' + fmtDate(meta.syncedAt));
    } else {
      setText(els.banner, 'Нет сохранённых данных. Укажите ссылку на таблицу и выполните синхронизацию.');
      show(els.banner, true);
      setText(els.syncStatus, 'Синхронизация ещё не выполнялась.');
    }
  }

  function setStatus(msg) { setText(els.syncStatus, msg); }

  // ---------- UI binding ----------
  function fillSelect(sel, items, labelKey='name') {
    sel.innerHTML = '';
    (items || []).forEach((it, idx) => {
      const opt = document.createElement('option');
      opt.value = String(idx);
      opt.textContent = it[labelKey] || it.name || String(it);
      sel.appendChild(opt);
    });
  }
  function renderHardware(list) {
    els.hardwareList.innerHTML = '';
    (list || []).forEach((h, idx) => {
      const id = 'hw-' + idx;
      const label = document.createElement('label');
      label.className = 'checkbox-item';
      label.innerHTML = `<input type="checkbox" id="${id}" data-hw-idx="${idx}"><span>${esc(h.name)}</span>`;
      els.hardwareList.appendChild(label);
    });
  }

  function applyDataToUI() {
    const d = state.data;
    if (!d) return;
    fillSelect(els.doorType, d.doorTypes);
    fillSelect(els.fireClass, d.fireClasses);
    fillSelect(els.paint, d.paints);
    fillSelect(els.glazing, d.glazings);
    fillSelect(els.region, d.regions);
    renderHardware(d.hardware);
    // Color EI options text hint via redraw not necessary; keep simple.
    els.helpContent.textContent = d.instruction || 'Нет данных.';
    if (d.sizeNote) setText(els.openingHint, 'При указании проёма ширина полотна = ширина проёма − 35 мм (для расчёта площади). ' + d.sizeNote);
    validateLive();
  }

  function currentHardwareSelection() {
    const checks = els.hardwareList.querySelectorAll('input[type="checkbox"]');
    const selected = [];
    checks.forEach(ch => { if (ch.checked) selected.push(state.data.hardware[Number(ch.dataset.hwIdx)]); });
    return selected;
  }

  function validateLive() {
    show(els.formWarning, false);
    show(els.formError, false);
    if (!state.data) return;
    const doorType = state.data.doorTypes[Number(els.doorType.value)];
    const selectedHw = currentHardwareSelection();
    const hasAntipanic = selectedHw.some(h => /антипаник/i.test(h.name));
    if (doorType && /однополь/i.test(doorType.name) && hasAntipanic) {
      setText(els.formWarning, 'Предупреждение: «Антипаника» предназначена для путей эвакуации и, как правило, для двупольных дверей (см. Справку, п. 8).');
      show(els.formWarning, true);
    }
  }

  // ---------- Calculation ----------
  function getLeafSize() {
    let w = Number(els.width.value);
    let h = Number(els.height.value);
    if (state.sizeMode === 'opening') {
      w = w - 35; // середина диапазона 30–40 мм
    }
    return { w, h, areaM2: (w / 1000) * (h / 1000) };
  }

  function normalizeMountPct(v) {
    const n = toNumber(v);
    if (isNaN(n)) return NaN;
    // if given as 15 treat as 15%, if as 0.15 treat as 15%
    return n > 1 ? n / 100 : n;
  }

  function calculate() {
    const d = state.data;
    if (!d) throw new Error('Данные прайса не загружены. Выполните синхронизацию.');
    const fc = d.fireClasses[Number(els.fireClass.value)];
    const dt = d.doorTypes[Number(els.doorType.value)];
    const pt = d.paints[Number(els.paint.value)];
    const gl = d.glazings[Number(els.glazing.value)];
    const rg = d.regions[Number(els.region.value)];
    if (!fc || !dt || !pt || !gl || !rg) throw new Error('Не все параметры выбраны.');

    const width = Number(els.width.value);
    const height = Number(els.height.value);
    const qty = Math.round(Number(els.quantity.value));
    if (!(width >= 600 && width <= 1200)) throw new Error('Ширина должна быть от 600 до 1200 мм.');
    if (!(height >= 1900 && height <= 2300)) throw new Error('Высота должна быть от 1900 до 2300 мм.');
    if (!(qty >= 1 && qty <= 20)) throw new Error('Количество дверей должно быть от 1 до 20.');

    const nums = [fc.value, dt.value, pt.value, gl.value, rg.base, rg.extra, rg.mountPct];
    const hidden = [fc, dt, pt, gl].some(x => isHiddenVal(x.value)) || isHiddenVal(rg.base) || isHiddenVal(rg.extra) || isHiddenVal(rg.mountPct);
    if (hidden || nums.some(v => isNaN(toNumber(v)))) {
      throw new Error('В таблице отсутствуют рабочие значения (указано «скрыт(а)»). Подставьте рабочий прайс и обновите данные.');
    }

    const { areaM2 } = getLeafSize();
    if (!(areaM2 > 0)) throw new Error('Некорректная площадь полотна.');

    const base = toNumber(fc.value);
    const kType = toNumber(dt.value);
    const kPaint = toNumber(pt.value);
    const kGl = toNumber(gl.value);
    const doorOnlyPerUnit = base * areaM2 * kType * kPaint * kGl;
    const doorOnlyTotal = doorOnlyPerUnit * qty;

    const selectedHw = currentHardwareSelection();
    for (const h of selectedHw) {
      if (isHiddenVal(h.price) || isNaN(toNumber(h.price))) throw new Error('Цена фурнитуры «' + h.name + '» не задана в таблице.');
    }
    const hwPerUnit = selectedHw.reduce((s, h) => s + toNumber(h.price), 0);
    const hwTotal = hwPerUnit * qty;

    const doorAndHw = doorOnlyTotal + hwTotal;

    const baseDel = toNumber(rg.base);
    const extraDel = toNumber(rg.extra);
    const delivery = baseDel + extraDel * (qty - 1);

    const mountEnabled = els.mounting.checked;
    const mountPct = normalizeMountPct(rg.mountPct);
    const mountingCost = mountEnabled ? (doorAndHw * mountPct) : 0;

    const total = doorAndHw + delivery + mountingCost;

    const round = (x) => Math.round(x);
    return {
      params: {
        doorType: dt.name, fireClass: fc.name, paint: pt.name, glazing: gl.name,
        region: rg.name, qty, width, height, sizeMode: state.sizeMode,
        hardware: selectedHw.map(h => h.name), mounting: mountEnabled,
      },
      areaM2,
      doorOnlyTotal: round(doorOnlyTotal),
      hwTotal: round(hwTotal),
      doorAndHw: round(doorAndHw),
      delivery: round(delivery),
      mountingCost: round(mountingCost),
      total: round(total),
      createdAt: Date.now(),
    };
  }

  function renderResult(res) {
    setText(els.rDoor, fmtRub(res.doorOnlyTotal));
    setText(els.rHw, fmtRub(res.hwTotal));
    setText(els.rDelivery, fmtRub(res.delivery));
    setText(els.rMount, fmtRub(res.mountingCost));
    show(els.rMountRow, res.params.mounting);
    setText(els.rTotal, fmtRub(res.total));
    show(els.result, true);
    state.lastCalc = res;
  }

  // ---------- History ----------
  async function saveHistory(res) {
    const item = { id: String(Date.now()) + '-' + Math.random().toString(16).slice(2), ...res };
    await dbPut(STORE_HISTORY, null, item);
    await renderHistory();
  }
  async function renderHistory() {
    const items = (await dbGetAll(STORE_HISTORY)).sort((a,b) => b.createdAt - a.createdAt);
    if (!items.length) { els.historyList.innerHTML = '<div class="empty">История пуста.</div>'; return; }
    els.historyList.innerHTML = items.map(it => {
      const p = it.params || {};
      const params = [p.fireClass, p.doorType, (p.width||'')+'×'+(p.height||'')+' мм', p.paint, p.glazing, p.region, (p.qty||1)+' шт.'].filter(Boolean).join(', ');
      return `<div class="history-card" data-id="${esc(it.id)}">
        <div class="history-meta">${esc(fmtDate(it.createdAt))}</div>
        <div class="history-params">${esc(params)}</div>
        <div class="history-total mono">${esc(fmtRub(it.total))}</div>
        <div class="history-actions">
          <button class="open" data-act="open" data-id="${esc(it.id)}">Открыть</button>
          <button class="del" data-act="del" data-id="${esc(it.id)}">Удалить</button>
        </div>
      </div>`;
    }).join('');
    els.historyList.querySelectorAll('button').forEach(btn => btn.addEventListener('click', onHistoryAction));
  }
  async function onHistoryAction(e) {
    const id = e.currentTarget.dataset.id;
    const act = e.currentTarget.dataset.act;
    const items = await dbGetAll(STORE_HISTORY);
    const it = items.find(x => x.id === id);
    if (!it) return;
    if (act === 'del') { await dbDelete(STORE_HISTORY, id); await renderHistory(); return; }
    if (act === 'open') { loadCalcIntoForm(it); switchTab('calc'); }
  }
  function loadCalcIntoForm(it) {
    const d = state.data; if (!d) return;
    const p = it.params || {};
    const setByName = (sel, arr, name) => { const i = arr.findIndex(x => x.name === name); if (i >= 0) sel.value = String(i); };
    setByName(els.doorType, d.doorTypes, p.doorType);
    setByName(els.fireClass, d.fireClasses, p.fireClass);
    setByName(els.paint, d.paints, p.paint);
    setByName(els.glazing, d.glazings, p.glazing);
    setByName(els.region, d.regions, p.region);
    els.quantity.value = p.qty || 1;
    els.width.value = p.width || 900;
    els.height.value = p.height || 2100;
    els.mounting.checked = !!p.mounting;
    if (p.sizeMode) { state.sizeMode = p.sizeMode; localStorage.setItem(LS_SIZE_MODE, state.sizeMode); updateSizeModeUI(); }
    // hardware
    const names = new Set(p.hardware || []);
    els.hardwareList.querySelectorAll('input[type="checkbox"]').forEach(ch => {
      const h = d.hardware[Number(ch.dataset.hwIdx)];
      ch.checked = h && names.has(h.name);
    });
    renderResult(it);
    validateLive();
  }

  // ---------- PDF & Share ----------
  async function exportPdf() {
    const res = state.lastCalc;
    if (!res) { alert('Сначала выполните расчёт.'); return; }
    const { jsPDF } = window.jspdf || {};
    if (!jsPDF) { alert('Библиотека PDF не загружена.'); return; }
    const doc = new jsPDF({ unit: 'pt', format: 'a4' });
    const pageW = doc.internal.pageSize.getWidth();
    let y = 48;
    const margin = 40;
    doc.setFont('helvetica', 'bold'); doc.setFontSize(20); doc.setTextColor(36,41,46);
    doc.text('ОГНЕБОР', margin, y);
    y += 22; doc.setFont('helvetica', 'normal'); doc.setFontSize(11); doc.setTextColor(110,127,141);
    doc.text('Расчёт стоимости противопожарной двери', margin, y);
    y += 18; doc.setTextColor(36,41,46); doc.text('Дата: ' + fmtDate(res.createdAt), margin, y);
    y += 22; doc.setDrawColor(215,221,227); doc.line(margin, y, pageW - margin, y); y += 18;

    const p = res.params;
    doc.setFontSize(12); doc.setFont('helvetica', 'bold'); doc.text('Параметры', margin, y); y += 16;
    doc.setFont('helvetica', 'normal');
    const lines = [
      'Тип полотна: ' + p.doorType,
      'Класс огнестойкости: ' + p.fireClass,
      'Окраска: ' + p.paint,
      'Остекление: ' + p.glazing,
      'Размер: ' + p.width + ' × ' + p.height + ' мм (' + (p.sizeMode === 'opening' ? 'указан проём' : 'указано полотно') + ')',
      'Количество: ' + p.qty,
      'Регион: ' + p.region,
      'Фурнитура: ' + ((p.hardware && p.hardware.length) ? p.hardware.join(', ') : 'нет'),
      'Монтаж: ' + (p.mounting ? 'да' : 'нет'),
    ];
    lines.forEach(line => { const split = doc.splitTextToSize(line, pageW - margin*2); doc.text(split, margin, y); y += split.length * 15; });

    y += 8; doc.line(margin, y, pageW - margin, y); y += 18;
    doc.setFont('helvetica', 'bold'); doc.text('Разбивка сумм', margin, y); y += 18; doc.setFont('helvetica', 'normal');
    const rows = [
      ['Дверь', fmtRub(res.doorOnlyTotal)],
      ['Фурнитура', fmtRub(res.hwTotal)],
      ['Доставка', fmtRub(res.delivery)],
    ];
    if (p.mounting) rows.push(['Монтаж', fmtRub(res.mountingCost)]);
    rows.push(['Итого', fmtRub(res.total)]);
    rows.forEach(([l,v], i) => {
      const isTotal = i === rows.length - 1;
      if (isTotal) { doc.setFont('helvetica','bold'); doc.setTextColor(242,92,5); doc.setFontSize(14); }
      else { doc.setFont('helvetica','normal'); doc.setTextColor(36,41,46); doc.setFontSize(12); }
      doc.text(l, margin, y);
      doc.text(v, pageW - margin, y, { align: 'right' });
      y += isTotal ? 22 : 18;
    });

    const blob = doc.output('blob');
    const fileName = 'ognabor-raschet-' + new Date(res.createdAt).toISOString().slice(0,10) + '.pdf';
    const file = new File([blob], fileName, { type: 'application/pdf' });
    if (navigator.canShare && navigator.canShare({ files: [file] })) {
      // share handled separately, but also trigger download as fallback-like
    }
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a'); a.href = url; a.download = fileName; a.click();
    setTimeout(() => URL.revokeObjectURL(url), 5000);
    return file;
  }

  async function shareResult() {
    const res = state.lastCalc;
    if (!res) { alert('Сначала выполните расчёт.'); return; }
    const p = res.params;
    const text = `ОГНЕБОР — расчёт\n${p.fireClass}, ${p.doorType}, ${p.width}×${p.height} мм, ${p.qty} шт.\nРегион: ${p.region}\nИтого: ${fmtRub(res.total)}`;
    // try to share with PDF if possible
    try {
      const { jsPDF } = window.jspdf || {};
      if (jsPDF && navigator.canShare) {
        const doc = new jsPDF({ unit: 'pt', format: 'a4' });
        // quick minimal pdf for share: reuse export logic by regenerating blob
      }
    } catch (_) {}
    if (navigator.share) {
      try {
        await navigator.share({ title: 'ОГНЕБОР — расчёт', text });
        return;
      } catch (e) { if (e && e.name === 'AbortError') return; }
    }
    // fallback: mailto
    const subject = encodeURIComponent('ОГНЕБОР — расчёт стоимости');
    const body = encodeURIComponent(text);
    window.location.href = 'mailto:?subject=' + subject + '&body=' + body;
  }

  // ---------- Tabs & events ----------
  function switchTab(name) {
    $$('.tab').forEach(t => t.classList.toggle('active', t.dataset.tab === name));
    $$('.tab-panel').forEach(p => p.classList.toggle('active', p.id === 'tab-' + name));
    if (name === 'history') renderHistory();
  }

  function updateSizeModeUI() {
    $$('.toggle-btn').forEach(b => b.classList.toggle('active', b.dataset.sizeMode === state.sizeMode));
    const hint = state.sizeMode === 'opening'
      ? 'При указании проёма ширина полотна = ширина проёма − 35 мм (для расчёта площади).'
      : 'Указаны размеры полотна — площадь считается по ним напрямую.';
    const extra = (state.data && state.data.sizeNote) ? ' ' + state.data.sizeNote : '';
    setText(els.openingHint, hint + extra);
  }

  function bindEvents() {
    $$('.tab').forEach(t => t.addEventListener('click', () => switchTab(t.dataset.tab)));
    $$('.toggle-btn').forEach(b => b.addEventListener('click', () => {
      state.sizeMode = b.dataset.sizeMode; localStorage.setItem(LS_SIZE_MODE, state.sizeMode); updateSizeModeUI();
    }));
    els.form.addEventListener('submit', async (e) => {
      e.preventDefault();
      show(els.formError, false);
      try {
        validateLive();
        const res = calculate();
        renderResult(res);
        await saveHistory(res);
      } catch (err) {
        setText(els.formError, err.message || String(err));
        show(els.formError, true);
        show(els.result, false);
      }
    });
    ['change','input'].forEach(ev => {
      els.doorType.addEventListener(ev, validateLive);
      els.hardwareList.addEventListener(ev, validateLive);
    });
    $('#btn-pdf').addEventListener('click', () => exportPdf().catch(e => alert(e.message)));
    $('#btn-share').addEventListener('click', () => shareResult());
    $('#btn-sync').addEventListener('click', async () => {
      const url = els.sheetUrl.value.trim();
      if (url) localStorage.setItem(LS_URL, url);
      await syncNow(true);
    });
    els.sheetUrl.addEventListener('change', () => localStorage.setItem(LS_URL, els.sheetUrl.value.trim()));
    $('#btn-clear-history').addEventListener('click', async () => {
      if (!confirm('Очистить всю историю расчётов?')) return;
      await dbClear(STORE_HISTORY); await renderHistory();
    });
    updateSizeModeUI();
  }

  // ---------- Init ----------
  async function init() {
    bindEvents();
    els.sheetUrl.value = localStorage.getItem(LS_URL) || '';
    // Try cache
    const cached = await loadFromCache();
    if (cached && cached.data) {
      state.data = cached.data;
      applyDataToUI();
      updateBanner(cached.meta);
    } else {
      // try bundled local template in same folder parent? or prompt
      updateBanner(null);
      setText(els.helpContent, 'Нет данных. Укажите ссылку на xlsx-файл и нажмите «Обновить сейчас».');
    }
    // Auto-sync if online and URL set
    const url = localStorage.getItem(LS_URL);
    if (navigator.onLine && url) {
      syncNow(false);
    }
    window.addEventListener('online', () => { if (localStorage.getItem(LS_URL)) syncNow(false); });
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init); else init();
})();
