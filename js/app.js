import {
  openDB,
  isUsingMemoryFallback,
  getAllItems,
  putItem,
  putItems,
  deleteItem,
  replaceAllItems,
  getMeta,
  setMeta,
  exportBackupData,
  importBackupData
} from './db.js';
import { readSpreadsheetFile } from './xlsx-reader.js';
import {
  cleanAddress,
  extractContacts,
  createRecipientItem,
  recomputeItem,
  parseSheetsToItems,
  mergeItems,
  buildNavUrl,
  buildTelHref,
  buildWhatsAppUrl,
  buildTelegramUrl,
  normalizeWhitespace
} from './parser.js';

// ---------- State ----------
const state = {
  items: [],
  selectedDate: 'all', // 'all' | 'YYYY-MM-DD'
  filter: 'all',       // 'all' | 'active' | 'pass' | 'done'
  search: '',
  navMode: 'maps_search',
  theme: 'auto',
  lastFile: null,
  expandedDoneStops: new Set(),
  pendingImport: null, // { fileName, items }
  moveItemId: null,
  dayPickerSearch: ''
};

const commentTimers = new Map();
let toastTimer = null;
let lastUndoAction = null;

// ---------- Helpers ----------
function el(id) {
  return document.getElementById(id);
}

function escapeHtml(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function formatIsoDate(date) {
  const y = date.getFullYear();
  const m = String(date.getMonth() + 1).padStart(2, '0');
  const d = String(date.getDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
}

function getTodayIso() {
  return formatIsoDate(new Date());
}

function getTomorrowIso() {
  const d = new Date();
  d.setDate(d.getDate() + 1);
  return formatIsoDate(d);
}

function formatDateHuman(iso) {
  if (!iso) return '';
  const today = getTodayIso();
  const tomorrow = getTomorrowIso();
  if (iso === today) return 'Сегодня';
  if (iso === tomorrow) return 'Завтра';
  const [y, m, d] = iso.split('-').map(Number);
  if (!y || !m || !d) return iso;
  const dateObj = new Date(y, m - 1, d);
  return dateObj.toLocaleDateString('ru-RU', { day: 'numeric', month: 'short' }).replace(/\.$/, '');
}

function showToast(text, actionLabel = null, onAction = null, duration = 3500) {
  const toast = el('toast');
  const toastText = el('toastText');
  const toastAction = el('toastAction');

  clearTimeout(toastTimer);
  toastText.textContent = text;

  if (actionLabel && onAction) {
    lastUndoAction = onAction;
    toastAction.textContent = actionLabel;
    toastAction.classList.remove('hidden');
  } else {
    lastUndoAction = null;
    toastAction.classList.add('hidden');
  }

  toast.classList.remove('hidden');
  toastTimer = setTimeout(() => {
    toast.classList.add('hidden');
    lastUndoAction = null;
  }, duration);
}

async function copyText(text) {
  if (navigator.clipboard && window.isSecureContext) {
    try {
      await navigator.clipboard.writeText(text);
      return true;
    } catch {
      // Fallback below
    }
  }
  const ta = document.createElement('textarea');
  ta.value = text;
  ta.setAttribute('readonly', '');
  ta.style.position = 'fixed';
  ta.style.opacity = '0';
  document.body.appendChild(ta);
  ta.select();
  ta.setSelectionRange(0, text.length);
  let ok = false;
  try {
    ok = document.execCommand('copy');
  } catch {
    ok = false;
  }
  document.body.removeChild(ta);
  return ok;
}

function isIosSafariNonStandalone() {
  const ua = navigator.userAgent || '';
  const isIos = /iPad|iPhone|iPod/.test(ua) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);
  const isStandalone = window.matchMedia?.('(display-mode: standalone)').matches || window.navigator.standalone === true;
  return isIos && !isStandalone;
}

// ---------- Sheet Modal Management ----------
function openSheet(id) {
  el(id).classList.remove('hidden');
  document.body.classList.add('modal-open');
}

function closeSheet(id) {
  el(id).classList.add('hidden');
  const anyOpen = document.querySelectorAll('.sheet-backdrop:not(.hidden)').length > 0;
  if (!anyOpen) document.body.classList.remove('modal-open');
}

// ---------- Theme ----------
function applyTheme(theme) {
  state.theme = theme;
  if (theme === 'light' || theme === 'dark') {
    document.documentElement.setAttribute('data-theme', theme);
  } else {
    document.documentElement.removeAttribute('data-theme');
  }
  document.querySelectorAll('#themeGroup .seg-btn').forEach((btn) => {
    btn.classList.toggle('active', btn.dataset.themeVal === theme);
  });
}

// ---------- Filtering & Grouping ----------
function getItemsForSelectedDate() {
  if (state.selectedDate === 'all') return state.items;
  return state.items.filter((it) => it.date === state.selectedDate);
}

function getFilteredItems() {
  let list = getItemsForSelectedDate();

  if (state.filter === 'active') {
    list = list.filter((it) => !it.delivered);
  } else if (state.filter === 'pass') {
    list = list.filter((it) => it.passStatus === 'needed' || it.passStatus === 'ordered');
  } else if (state.filter === 'done') {
    list = list.filter((it) => it.delivered);
  }

  const q = normalizeWhitespace(state.search).toLowerCase();
  if (q) {
    const digitsQ = q.replace(/\D/g, '');
    list = list.filter((it) => {
      const hay = [
        it.fio,
        it.rawAddress,
        it.cleanAddress,
        it.rawContact,
        it.role,
        it.note,
        it.section,
        it.comment,
        ...it.phones.map((p) => `${p.label} ${p.number} ${p.displayNumber}`)
      ].join(' ').toLowerCase();
      if (hay.includes(q)) return true;
      if (digitsQ.length >= 3) {
        return it.phones.some((p) => p.number.replace(/\D/g, '').includes(digitsQ));
      }
      return false;
    });
  }

  return list;
}

function groupIntoStops(items) {
  const map = new Map();
  for (const item of items) {
    const key = item.addressGroupKey || `single:${item.id}`;
    if (!map.has(key)) {
      map.set(key, {
        key,
        items: [],
        firstOrder: item.order ?? 0
      });
    }
    const g = map.get(key);
    g.items.push(item);
    if ((item.order ?? 0) < g.firstOrder) g.firstOrder = item.order ?? 0;
  }

  const groups = Array.from(map.values()).map((g) => {
    g.items.sort((a, b) => {
      if (a.delivered !== b.delivered) return a.delivered ? 1 : -1;
      return (a.order ?? 0) - (b.order ?? 0);
    });
    const allDone = g.items.every((it) => it.delivered);
    const cleanAddr = g.items.find((it) => it.cleanAddress)?.cleanAddress || '';
    const uniqueRaw = new Set(g.items.map((it) => normalizeWhitespace(it.rawAddress)).filter(Boolean));
    const displayAddress = !cleanAddr
      ? (g.items[0].rawAddress ? g.items[0].rawAddress : 'Адрес не указан')
      : (uniqueRaw.size === 1 ? g.items[0].rawAddress : cleanAddr);

    return {
      key: g.key,
      items: g.items,
      allDone,
      cleanAddr,
      displayAddress,
      hasDifferentRawAddresses: uniqueRaw.size > 1,
      firstOrder: g.firstOrder
    };
  });

  // Active stops first, fully delivered stops collapsed at the bottom
  groups.sort((a, b) => {
    if (a.allDone !== b.allDone) return a.allDone ? 1 : -1;
    return a.firstOrder - b.firstOrder;
  });

  return groups;
}

// ---------- Rendering ----------
function renderDateStrip() {
  const strip = el('dateStrip');
  const today = getTodayIso();
  const tomorrow = getTomorrowIso();

  const dateCounts = new Map();
  for (const it of state.items) {
    if (it.date) {
      dateCounts.set(it.date, (dateCounts.get(it.date) || 0) + 1);
    }
  }

  const tabs = [
    { id: 'all', label: 'Все', count: state.items.length },
    { id: today, label: 'Сегодня', count: dateCounts.get(today) || 0 },
    { id: tomorrow, label: 'Завтра', count: dateCounts.get(tomorrow) || 0 }
  ];

  const extraDates = Array.from(dateCounts.keys())
    .filter((d) => d !== today && d !== tomorrow)
    .sort();

  if (state.selectedDate !== 'all' && state.selectedDate !== today && state.selectedDate !== tomorrow && !extraDates.includes(state.selectedDate)) {
    extraDates.push(state.selectedDate);
    extraDates.sort();
  }

  for (const iso of extraDates) {
    tabs.push({ id: iso, label: formatDateHuman(iso), count: dateCounts.get(iso) || 0 });
  }

  strip.innerHTML = tabs.map((t) => `
    <button type="button" class="date-tab ${state.selectedDate === t.id ? 'active' : ''}" data-date="${escapeHtml(t.id)}">
      <span>${escapeHtml(t.label)}</span>
      <span class="tab-count">${t.count}</span>
    </button>
  `).join('') + `
    <label class="date-tab" title="Выбрать любую дату">
      <span>+ Дата</span>
      <input type="date" id="customDateInput" class="date-picker-overlay" aria-label="Выбрать дату">
    </label>
  `;
}

function renderProgress() {
  const progress = el('progressText');
  if (state.items.length === 0) {
    progress.textContent = 'Нет загруженных точек';
    return;
  }
  const dayItems = getItemsForSelectedDate();
  const doneCount = dayItems.filter((it) => it.delivered).length;
  const label = state.selectedDate === 'all' ? 'Всего' : formatDateHuman(state.selectedDate);
  progress.textContent = `${label}: выполнено ${doneCount} из ${dayItems.length}`;
}

function renderPhonesHtml(item) {
  const parts = [];
  if (item.phones.length > 0) {
    for (const ph of item.phones) {
      const telHref = buildTelHref(ph);
      const waUrl = buildWhatsAppUrl(ph);
      const tgUrl = buildTelegramUrl(ph);
      parts.push(`
        <div class="phone-row">
          <a href="${escapeHtml(telHref)}" class="phone-link">
            <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M22 16.92v3a2 2 0 0 1-2.18 2 19.79 19.79 0 0 1-8.63-3.07 19.5 19.5 0 0 1-6-6 19.79 19.79 0 0 1-3.07-8.67A2 2 0 0 1 4.11 2h3a2 2 0 0 1 2 1.72 12.84 12.84 0 0 0 .7 2.81 2 2 0 0 1-.45 2.11L8.09 9.91a16 16 0 0 0 6 6l1.27-1.27a2 2 0 0 1 2.11-.45 12.84 12.84 0 0 0 2.81.7A2 2 0 0 1 22 16.92z"/></svg>
            <span class="phone-link-text">
              ${ph.label ? `<span class="phone-label">${escapeHtml(ph.label)}</span>` : ''}
              <span class="phone-number">${escapeHtml(ph.displayNumber)}</span>
            </span>
          </a>
          <button type="button" class="phone-side-btn" data-copy-phone="${escapeHtml(ph.number)}" aria-label="Копировать номер" title="Копировать">
            <svg width="17" height="17" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round"><rect x="9" y="9" width="13" height="13" rx="2"/><path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"/></svg>
          </button>
          ${waUrl ? `<a href="${escapeHtml(waUrl)}" target="_blank" rel="noopener noreferrer" class="phone-side-btn wa" aria-label="WhatsApp">WA</a>` : ''}
          ${tgUrl ? `<a href="${escapeHtml(tgUrl)}" target="_blank" rel="noopener noreferrer" class="phone-side-btn tg" aria-label="Telegram">TG</a>` : ''}
        </div>
      `);
    }
    // Show non-phone extra remark if rawContact contains "/" comment that wasn't already inside a phone label
    const rawClean = normalizeWhitespace(item.rawContact);
    if (rawClean && item.phones.length === 1 && !item.phones[0].label && rawClean.length > 15) {
      parts.push(`<div class="contact-note">${escapeHtml(rawClean)}</div>`);
    }
  } else if (item.rawContact) {
    parts.push(`<div class="contact-plain">${escapeHtml(item.rawContact)}</div>`);
  }
  return parts.join('');
}

function renderRecipientHtml(item, showRawAddress) {
  const colorStyle = item.rowColor ? `style="--row-accent: ${escapeHtml(item.rowColor)}"` : '';
  const colorClass = item.rowColor ? 'has-row-color' : '';

  const metaChips = [];
  if (item.section) metaChips.push(`<span class="meta-chip">${escapeHtml(item.section)}</span>`);
  if (item.role) metaChips.push(`<span class="meta-chip">${escapeHtml(item.role)}</span>`);
  if (item.note) metaChips.push(`<span class="meta-chip note">${escapeHtml(item.note)}</span>`);
  if (state.selectedDate === 'all' && item.date) {
    metaChips.push(`<span class="meta-chip date-chip">${escapeHtml(formatDateHuman(item.date))}</span>`);
  }

  if (item.delivered) {
    return `
      <div class="recipient-item delivered ${colorClass}" data-id="${escapeHtml(item.id)}" ${colorStyle}>
        <div class="rec-top">
          <div class="rec-info">
            <div class="rec-fio">${escapeHtml(item.fio)}</div>
            ${metaChips.length ? `<div class="rec-meta">${metaChips.join('')}</div>` : ''}
          </div>
          <div class="rec-actions">
            <button type="button" class="mini-icon-btn" data-edit="${escapeHtml(item.id)}" aria-label="Редактировать">
              <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 20h9"/><path d="M16.5 3.5a2.121 2.121 0 0 1 3 3L7 19l-4 1 1-4L16.5 3.5z"/></svg>
            </button>
          </div>
        </div>
        <button type="button" class="deliver-btn is-done" data-toggle-done="${escapeHtml(item.id)}">
          Вернуть в активные
        </button>
      </div>
    `;
  }

  const navText = state.navMode === 'navi' ? 'Яндекс Навигатор' : 'Яндекс Карты';
  void navText;

  return `
    <div class="recipient-item ${colorClass}" data-id="${escapeHtml(item.id)}" ${colorStyle}>
      <div class="rec-top">
        <div class="rec-info">
          <div class="rec-fio">${escapeHtml(item.fio)}</div>
          ${metaChips.length ? `<div class="rec-meta">${metaChips.join('')}</div>` : ''}
        </div>
        <div class="rec-actions">
          <button type="button" class="mini-icon-btn" data-move-date="${escapeHtml(item.id)}" aria-label="Дата доставки" title="Перенести дату">
            <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="4" width="18" height="18" rx="2"/><line x1="16" y1="2" x2="16" y2="6"/><line x1="8" y1="2" x2="8" y2="6"/><line x1="3" y1="10" x2="21" y2="10"/></svg>
          </button>
          <button type="button" class="mini-icon-btn" data-edit="${escapeHtml(item.id)}" aria-label="Редактировать" title="Редактировать адрес и телефон">
            <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 20h9"/><path d="M16.5 3.5a2.121 2.121 0 0 1 3 3L7 19l-4 1 1-4L16.5 3.5z"/></svg>
          </button>
        </div>
      </div>

      ${showRawAddress && item.rawAddress ? `<div class="rec-raw-address">${escapeHtml(item.rawAddress)}</div>` : ''}

      <div class="phones-block">
        ${renderPhonesHtml(item)}
      </div>

      <div class="pass-tracker" role="group" aria-label="Статус пропуска">
        <button type="button" class="pass-btn ${item.passStatus === 'none' ? 'active' : ''}" data-pass="none" data-pass-id="${escapeHtml(item.id)}">Не нужен</button>
        <button type="button" class="pass-btn ${item.passStatus === 'needed' ? 'active' : ''}" data-pass="needed" data-pass-id="${escapeHtml(item.id)}">Заказать</button>
        <button type="button" class="pass-btn ${item.passStatus === 'ordered' ? 'active' : ''}" data-pass="ordered" data-pass-id="${escapeHtml(item.id)}">Заказан</button>
      </div>

      <div class="comment-box">
        <textarea class="comment-input" data-comment-id="${escapeHtml(item.id)}" rows="2" placeholder="Комментарий для себя (код, охрана, перенос)...">${escapeHtml(item.comment)}</textarea>
        <div class="quick-chips">
          <button type="button" class="quick-chip" data-chip="Не берет трубку" data-chip-id="${escapeHtml(item.id)}">Не берет</button>
          <button type="button" class="quick-chip" data-chip="Оставил на охране" data-chip-id="${escapeHtml(item.id)}">На охране</button>
          <button type="button" class="quick-chip" data-chip="Перенос на завтра" data-chip-id="${escapeHtml(item.id)}">Перенос</button>
        </div>
      </div>

      <button type="button" class="deliver-btn" data-toggle-done="${escapeHtml(item.id)}">
        <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.6" stroke-linecap="round" stroke-linejoin="round"><polyline points="20 6 9 17 4 12"/></svg>
        Доставлено
      </button>
    </div>
  `;
}

function renderStopCardHtml(stop) {
  const isCollapsed = stop.allDone && !state.expandedDoneStops.has(stop.key);
  const countBadge = stop.items.length > 1 ? `<span class="stop-count-badge">${stop.items.length} чел.</span>` : '';

  if (isCollapsed) {
    const names = stop.items.map((it) => it.fio).join(', ');
    return `
      <article class="stop-card all-done" data-stop-key="${escapeHtml(stop.key)}">
        <div class="stop-header">
          <button type="button" class="stop-done-toggle" data-toggle-stop="${escapeHtml(stop.key)}">
            <span class="done-summary">
              <span class="done-check-dot">✓</span>
              <span class="done-title">${escapeHtml(names)}</span>
            </span>
            ${countBadge}
          </button>
        </div>
      </article>
    `;
  }

  const navUrl = stop.cleanAddr ? buildNavUrl(stop.cleanAddr, state.navMode) : '';
  const navLabel = state.navMode === 'navi' ? 'Яндекс Навигатор' : 'Яндекс Карты';
  const mapActionHtml = navUrl
    ? `
      <a href="${escapeHtml(navUrl)}" target="_blank" rel="noopener noreferrer" class="nav-btn">
        <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><polygon points="3 11 22 2 13 21 11 13 3 11"/></svg>
        ${escapeHtml(navLabel)}
      </a>
    `
    : `
      <button type="button" class="nav-btn missing" data-edit="${escapeHtml(stop.items[0].id)}">
        <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 20h9"/><path d="M16.5 3.5a2.121 2.121 0 0 1 3 3L7 19l-4 1 1-4L16.5 3.5z"/></svg>
        Указать адрес для карты
      </button>
    `;

  return `
    <article class="stop-card ${stop.allDone ? 'all-done' : ''}" data-stop-key="${escapeHtml(stop.key)}">
      <div class="stop-header">
        <div class="stop-address-row">
          <div class="stop-address ${stop.cleanAddr ? '' : 'missing'}">${escapeHtml(stop.displayAddress)}</div>
          ${countBadge}
        </div>
        ${mapActionHtml}
      </div>
      <div class="recipients-list">
        ${stop.items.map((it) => renderRecipientHtml(it, stop.hasDifferentRawAddresses)).join('')}
      </div>
    </article>
  `;
}

function renderAll() {
  renderDateStrip();
  renderProgress();

  const hasItems = state.items.length > 0;
  el('emptyState').classList.toggle('hidden', hasItems);
  el('workspace').classList.toggle('hidden', !hasItems);

  if (!hasItems) return;

  // Show day picker CTA when viewing a specific day
  const isSpecificDate = state.selectedDate !== 'all';
  el('dayActionBar').classList.toggle('hidden', !isSpecificDate);
  if (isSpecificDate) {
    el('dayPickerBtnText').textContent = `Выбрать людей на ${formatDateHuman(state.selectedDate)}`;
  }

  // Update filter pills active state
  document.querySelectorAll('#filterPills .pill').forEach((p) => {
    p.classList.toggle('active', p.dataset.filter === state.filter);
  });

  // Search clear button
  el('btnClearSearch').classList.toggle('hidden', !state.search);

  const filtered = getFilteredItems();
  const feed = el('stopsFeed');
  const noResults = el('noResults');

  if (filtered.length === 0) {
    feed.innerHTML = '';
    noResults.classList.remove('hidden');
    if (isSpecificDate && getItemsForSelectedDate().length === 0) {
      el('noResultsText').textContent = `На «${formatDateHuman(state.selectedDate)}» пока никто не выбран.`;
      el('btnNoResultsAction').textContent = 'Выбрать людей на этот день';
      el('btnNoResultsAction').dataset.mode = 'pick';
    } else {
      el('noResultsText').textContent = 'По текущему фильтру ничего не найдено.';
      el('btnNoResultsAction').textContent = 'Сбросить фильтры';
      el('btnNoResultsAction').dataset.mode = 'reset';
    }
  } else {
    noResults.classList.add('hidden');
    const stops = groupIntoStops(filtered);
    feed.innerHTML = stops.map(renderStopCardHtml).join('');
  }

  renderLastFileInfo();
}

function renderLastFileInfo() {
  const info = el('lastFileInfo');
  if (!state.lastFile) {
    info.textContent = 'Файл ещё не загружен';
    return;
  }
  const dt = new Date(state.lastFile.importedAt).toLocaleString('ru-RU', {
    day: 'numeric', month: 'short', hour: '2-digit', minute: '2-digit'
  });
  info.textContent = `${state.lastFile.name} · ${state.lastFile.count} зап. · ${dt}`;
}

// ---------- Day Picker ----------
function renderDayPicker() {
  const dateIso = state.selectedDate === 'all' ? getTodayIso() : state.selectedDate;
  el('dayPickerTitle').textContent = `На ${formatDateHuman(dateIso)}`;

  const q = normalizeWhitespace(state.dayPickerSearch).toLowerCase();
  const filtered = state.items.filter((it) => {
    if (!q) return true;
    return `${it.fio} ${it.rawAddress} ${it.rawContact} ${it.role} ${it.note}`.toLowerCase().includes(q);
  });

  const sorted = [...filtered].sort((a, b) => {
    const aSel = a.date === dateIso ? 0 : 1;
    const bSel = b.date === dateIso ? 0 : 1;
    if (aSel !== bSel) return aSel - bSel;
    return a.fio.localeCompare(b.fio, 'ru');
  });

  const list = el('dayPickerList');
  list.innerHTML = sorted.map((it) => {
    const checked = it.date === dateIso;
    const sub = it.rawAddress ? normalizeWhitespace(it.rawAddress) : 'Адрес не указан';
    let badge = '';
    if (it.delivered) {
      badge = '<span class="picker-badge done">Доставлено</span>';
    } else if (it.date && it.date !== dateIso) {
      badge = `<span class="picker-badge">${escapeHtml(formatDateHuman(it.date))}</span>`;
    }
    return `
      <label class="picker-row">
        <input type="checkbox" class="picker-checkbox" data-pick-id="${escapeHtml(it.id)}" ${checked ? 'checked' : ''}>
        <div class="picker-info">
          <div class="picker-fio">${escapeHtml(it.fio)}</div>
          <div class="picker-sub">${escapeHtml(sub)}</div>
        </div>
        ${badge}
      </label>
    `;
  }).join('');

  const selectedCount = state.items.filter((it) => it.date === dateIso).length;
  el('dayPickerCount').textContent = `Выбрано: ${selectedCount}`;
}

function openDayPicker() {
  if (state.selectedDate === 'all') {
    state.selectedDate = getTodayIso();
  }
  state.dayPickerSearch = '';
  el('dayPickerSearch').value = '';
  renderDayPicker();
  openSheet('dayPickerSheet');
}

// ---------- Edit Sheet ----------
function updateEditLivePreviews() {
  const rawAddr = el('editAddress').value;
  const { cleanAddress: cleaned } = cleanAddress(rawAddr);
  el('editCleanAddressText').textContent = cleaned || 'Адрес не распознан (кнопка карты будет скрыта)';

  const rawContact = el('editContact').value;
  const phones = extractContacts(rawContact, rawAddr);
  const chips = el('editPhonesChips');
  if (phones.length === 0) {
    chips.innerHTML = '<span class="preview-chip">Номера не найдены</span>';
  } else {
    chips.innerHTML = phones.map((p) => (
      `<span class="preview-chip">${p.label ? escapeHtml(p.label) + ' · ' : ''}${escapeHtml(p.displayNumber)}</span>`
    )).join('');
  }
}

function openEditSheet(itemId = null) {
  const isNew = !itemId;
  const item = isNew ? null : state.items.find((it) => it.id === itemId);
  if (!isNew && !item) return;

  el('editSheetTitle').textContent = isNew ? 'Новая запись' : 'Редактировать запись';
  el('editId').value = item ? item.id : '';
  el('editFio').value = item ? item.fio : '';
  el('editAddress').value = item ? item.rawAddress : '';
  el('editContact').value = item ? item.rawContact : '';
  el('editRole').value = item ? item.role : '';
  el('editNote').value = item ? item.note : '';
  el('editDate').value = item ? (item.date || '') : (state.selectedDate === 'all' ? '' : state.selectedDate);
  el('btnDeleteItem').classList.toggle('hidden', isNew);

  updateEditLivePreviews();
  openSheet('editSheet');
}

// ---------- File Import ----------
async function handleSpreadsheetUpload(file) {
  if (!file) return;
  try {
    showToast('Читаю таблицу...', null, null, 2000);
    const parsed = await readSpreadsheetFile(file);
    const incoming = parseSheetsToItems(parsed);

    if (incoming.length === 0) {
      showToast('Не удалось найти строки с данными в файле', null, null, 4500);
      return;
    }

    if (state.items.length === 0) {
      state.items = incoming;
      state.lastFile = { name: file.name, importedAt: Date.now(), count: incoming.length };
      await replaceAllItems(state.items);
      await setMeta('lastImportedFile', state.lastFile);
      state.selectedDate = 'all';
      renderAll();
      showToast(`Загружено записей: ${incoming.length}`);
    } else {
      state.pendingImport = { fileName: file.name, items: incoming };
      el('importModeDesc').textContent = `В файле «${file.name}» найдено ${incoming.length} записей. Сейчас в приложении ${state.items.length}.`;
      openSheet('importModeSheet');
    }
  } catch (err) {
    console.error('Import error:', err);
    showToast(err?.message || 'Ошибка чтения файла', null, null, 5000);
  }
}

async function applyPendingImport(mode) {
  if (!state.pendingImport) return;
  const { fileName, items: incoming } = state.pendingImport;
  state.pendingImport = null;
  closeSheet('importModeSheet');
  closeSheet('settingsSheet');

  if (mode === 'merge') {
    const { merged, stats } = mergeItems(state.items, incoming);
    state.items = merged;
    state.lastFile = { name: fileName, importedAt: Date.now(), count: merged.length };
    await replaceAllItems(state.items);
    await setMeta('lastImportedFile', state.lastFile);
    renderAll();
    showToast(`Обновлено: ${stats.updated}, новых: ${stats.added}`, null, null, 4500);
  } else {
    state.items = incoming;
    state.lastFile = { name: fileName, importedAt: Date.now(), count: incoming.length };
    state.selectedDate = 'all';
    await replaceAllItems(state.items);
    await setMeta('lastImportedFile', state.lastFile);
    renderAll();
    showToast(`Загружено с нуля: ${incoming.length}`);
  }
}

// ---------- JSON Backup ----------
async function handleExportJson() {
  try {
    const data = await exportBackupData();
    const json = JSON.stringify(data, null, 2);
    const blob = new Blob([json], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `flashcourier-backup-${getTodayIso()}.json`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(() => URL.revokeObjectURL(url), 1000);
    showToast('Бэкап скачан');
  } catch (err) {
    showToast(err?.message || 'Ошибка экспорта бэкапа');
  }
}

async function handleImportJson(file) {
  if (!file) return;
  try {
    const text = await file.text();
    const payload = JSON.parse(text);
    const { itemsCount } = await importBackupData(payload);
    state.items = await getAllItems();
    state.navMode = await getMeta('navMode', 'maps_search');
    state.theme = await getMeta('theme', 'auto');
    state.lastFile = await getMeta('lastImportedFile', null);
    applyTheme(state.theme);
    closeSheet('settingsSheet');
    renderAll();
    showToast(`Восстановлено записей: ${itemsCount}`);
  } catch (err) {
    showToast(err?.message || 'Ошибка чтения JSON-бэкапа', null, null, 4500);
  }
}

// ---------- Event Listeners ----------
function bindEvents() {
  // Close sheets by button or backdrop click
  document.addEventListener('click', (e) => {
    const closeTarget = e.target.closest('[data-close-sheet]');
    if (closeTarget) {
      closeSheet(closeTarget.dataset.closeSheet);
      return;
    }
    if (e.target.classList?.contains('sheet-backdrop')) {
      closeSheet(e.target.id);
    }
  });

  document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') {
      document.querySelectorAll('.sheet-backdrop:not(.hidden)').forEach((s) => closeSheet(s.id));
    }
  });

  // Header buttons
  el('btnAddItem').addEventListener('click', () => openEditSheet(null));
  el('btnSettings').addEventListener('click', () => {
    document.querySelectorAll('input[name="navMode"]').forEach((r) => {
      r.checked = r.value === state.navMode;
    });
    renderLastFileInfo();
    openSheet('settingsSheet');
  });

  // iOS banner dismiss
  el('btnDismissIos').addEventListener('click', async () => {
    el('iosBanner').classList.add('hidden');
    await setMeta('iosHintDismissed', true);
  });

  // File inputs
  const bindFileInput = (id, handler) => {
    el(id).addEventListener('change', async (e) => {
      const file = e.target.files?.[0];
      e.target.value = '';
      if (file) await handler(file);
    });
  };
  bindFileInput('emptyFileInput', handleSpreadsheetUpload);
  bindFileInput('settingsFileInput', handleSpreadsheetUpload);
  bindFileInput('emptyBackupInput', handleImportJson);
  bindFileInput('importJsonInput', handleImportJson);

  // Import mode buttons
  el('btnImportMerge').addEventListener('click', () => applyPendingImport('merge'));
  el('btnImportReplace').addEventListener('click', () => applyPendingImport('replace'));

  // Date strip delegation
  el('dateStrip').addEventListener('click', (e) => {
    const tab = e.target.closest('[data-date]');
    if (!tab) return;
    state.selectedDate = tab.dataset.date;
    setMeta('selectedDate', state.selectedDate);
    renderAll();
  });

  el('dateStrip').addEventListener('change', (e) => {
    if (e.target.id === 'customDateInput' && e.target.value) {
      state.selectedDate = e.target.value;
      setMeta('selectedDate', state.selectedDate);
      renderAll();
    }
  });

  // Day picker
  el('btnOpenDayPicker').addEventListener('click', openDayPicker);
  el('dayPickerSearch').addEventListener('input', (e) => {
    state.dayPickerSearch = e.target.value;
    renderDayPicker();
  });
  el('dayPickerList').addEventListener('change', async (e) => {
    const id = e.target.dataset?.pickId;
    if (!id) return;
    const item = state.items.find((it) => it.id === id);
    if (!item) return;
    const dateIso = state.selectedDate === 'all' ? getTodayIso() : state.selectedDate;
    item.date = e.target.checked ? dateIso : null;
    item.updatedAt = Date.now();
    await putItem(item);
    const selectedCount = state.items.filter((it) => it.date === dateIso).length;
    el('dayPickerCount').textContent = `Выбрано: ${selectedCount}`;
    renderAll();
  });

  // Search & filters
  el('searchInput').addEventListener('input', (e) => {
    state.search = e.target.value;
    renderAll();
  });
  el('btnClearSearch').addEventListener('click', () => {
    state.search = '';
    el('searchInput').value = '';
    renderAll();
  });
  el('filterPills').addEventListener('click', (e) => {
    const pill = e.target.closest('[data-filter]');
    if (!pill) return;
    state.filter = pill.dataset.filter;
    renderAll();
  });
  el('btnNoResultsAction').addEventListener('click', (e) => {
    if (e.currentTarget.dataset.mode === 'pick') {
      openDayPicker();
    } else {
      state.search = '';
      state.filter = 'all';
      el('searchInput').value = '';
      renderAll();
    }
  });

  // Stops feed delegation
  const feed = el('stopsFeed');
  feed.addEventListener('click', async (e) => {
    // Expand/collapse done stop
    const toggleStop = e.target.closest('[data-toggle-stop]');
    if (toggleStop) {
      const key = toggleStop.dataset.toggleStop;
      if (state.expandedDoneStops.has(key)) state.expandedDoneStops.delete(key);
      else state.expandedDoneStops.add(key);
      renderAll();
      return;
    }

    // Edit recipient
    const editBtn = e.target.closest('[data-edit]');
    if (editBtn) {
      openEditSheet(editBtn.dataset.edit);
      return;
    }

    // Move date
    const moveBtn = e.target.closest('[data-move-date]');
    if (moveBtn) {
      const item = state.items.find((it) => it.id === moveBtn.dataset.moveDate);
      if (!item) return;
      state.moveItemId = item.id;
      el('dateMoveSubtitle').textContent = item.fio;
      el('dateMoveInput').value = item.date || '';
      openSheet('dateMoveSheet');
      return;
    }

    // Copy phone
    const copyBtn = e.target.closest('[data-copy-phone]');
    if (copyBtn) {
      const ok = await copyText(copyBtn.dataset.copyPhone);
      showToast(ok ? `Скопировано: ${copyBtn.dataset.copyPhone}` : 'Не удалось скопировать');
      return;
    }

    // Pass status
    const passBtn = e.target.closest('[data-pass-id]');
    if (passBtn) {
      const item = state.items.find((it) => it.id === passBtn.dataset.passId);
      if (!item) return;
      item.passStatus = passBtn.dataset.pass;
      item.updatedAt = Date.now();
      renderAll();
      await putItem(item);
      return;
    }

    // Quick comment chip
    const chipBtn = e.target.closest('[data-chip-id]');
    if (chipBtn) {
      const item = state.items.find((it) => it.id === chipBtn.dataset.chipId);
      if (!item) return;
      const phrase = chipBtn.dataset.chip;
      item.comment = item.comment.trim()
        ? (item.comment.includes(phrase) ? item.comment : `${item.comment.trim()}; ${phrase}`)
        : phrase;
      item.updatedAt = Date.now();
      const ta = feed.querySelector(`textarea[data-comment-id="${CSS.escape(item.id)}"]`);
      if (ta) ta.value = item.comment;
      await putItem(item);
      showToast(`Добавлено: «${phrase}»`, null, null, 1600);
      return;
    }

    // Toggle delivered with 5s Undo toast
    const doneBtn = e.target.closest('[data-toggle-done]');
    if (doneBtn) {
      const item = state.items.find((it) => it.id === doneBtn.dataset.toggleDone);
      if (!item) return;
      const prevDelivered = item.delivered;
      const prevDeliveredAt = item.deliveredAt;
      item.delivered = !prevDelivered;
      item.deliveredAt = item.delivered ? Date.now() : null;
      item.updatedAt = Date.now();
      state.expandedDoneStops.delete(item.addressGroupKey);
      renderAll();
      await putItem(item);

      if (item.delivered) {
        showToast(
          `Доставлено: ${item.fio}`,
          'Отменить',
          async () => {
            item.delivered = prevDelivered;
            item.deliveredAt = prevDeliveredAt;
            item.updatedAt = Date.now();
            renderAll();
            await putItem(item);
          },
          5000
        );
      } else {
        showToast('Возвращено в активные', null, null, 2000);
      }
    }
  });

  // Debounced comment auto-save
  feed.addEventListener('input', (e) => {
    const id = e.target.dataset?.commentId;
    if (!id) return;
    const item = state.items.find((it) => it.id === id);
    if (!item) return;
    item.comment = e.target.value;
    item.updatedAt = Date.now();
    clearTimeout(commentTimers.get(id));
    commentTimers.set(
      id,
      setTimeout(() => {
        putItem(item);
        commentTimers.delete(id);
      }, 250)
    );
  });

  // Edit form live preview & save
  el('editAddress').addEventListener('input', updateEditLivePreviews);
  el('editContact').addEventListener('input', updateEditLivePreviews);

  el('editForm').addEventListener('submit', async (e) => {
    e.preventDefault();
    const id = el('editId').value;
    const fio = normalizeWhitespace(el('editFio').value);
    if (!fio) {
      showToast('Введите ФИО или название');
      el('editFio').focus();
      return;
    }

    const rawAddress = el('editAddress').value.trim();
    const rawContact = el('editContact').value.trim();
    const role = normalizeWhitespace(el('editRole').value);
    const note = normalizeWhitespace(el('editNote').value);
    const date = el('editDate').value || null;

    if (id) {
      const item = state.items.find((it) => it.id === id);
      if (!item) return;
      if (item.rawAddress !== rawAddress) item.manualEdits.address = true;
      if (item.rawContact !== rawContact) item.manualEdits.contact = true;
      if (item.fio !== fio) item.manualEdits.fio = true;

      item.fio = fio;
      item.rawAddress = rawAddress;
      item.rawContact = rawContact;
      item.role = role;
      item.note = note;
      item.date = date;
      recomputeItem(item);
      await putItem(item);
      showToast('Сохранено');
    } else {
      const newItem = createRecipientItem(
        {
          fio,
          rawAddress,
          rawContact,
          role,
          note,
          date,
          manualEdits: { address: true, contact: true, fio: true }
        },
        state.items.length
      );
      state.items.push(newItem);
      await putItem(newItem);
      showToast('Добавлено');
    }

    closeSheet('editSheet');
    renderAll();
  });

  el('btnDeleteItem').addEventListener('click', async () => {
    const id = el('editId').value;
    const item = state.items.find((it) => it.id === id);
    if (!item) return;
    if (!confirm(`Удалить «${item.fio}»?`)) return;
    state.items = state.items.filter((it) => it.id !== id);
    await deleteItem(id);
    closeSheet('editSheet');
    renderAll();
    showToast('Запись удалена');
  });

  // Quick date move actions
  const moveSelectedToDate = async (newDate) => {
    const item = state.items.find((it) => it.id === state.moveItemId);
    if (!item) return;
    item.date = newDate || null;
    item.updatedAt = Date.now();
    await putItem(item);
    closeSheet('dateMoveSheet');
    renderAll();
    showToast(newDate ? `Перенесено на ${formatDateHuman(newDate)}` : 'Убрано с даты');
  };
  el('btnMoveToday').addEventListener('click', () => moveSelectedToDate(getTodayIso()));
  el('btnMoveTomorrow').addEventListener('click', () => moveSelectedToDate(getTomorrowIso()));
  el('btnMoveClear').addEventListener('click', () => moveSelectedToDate(null));
  el('dateMoveInput').addEventListener('change', (e) => {
    if (e.target.value) moveSelectedToDate(e.target.value);
  });

  // Settings
  document.querySelectorAll('input[name="navMode"]').forEach((radio) => {
    radio.addEventListener('change', async (e) => {
      state.navMode = e.target.value;
      await setMeta('navMode', state.navMode);
      renderAll();
    });
  });

  el('themeGroup').addEventListener('click', async (e) => {
    const btn = e.target.closest('[data-theme-val]');
    if (!btn) return;
    applyTheme(btn.dataset.themeVal);
    await setMeta('theme', state.theme);
  });

  el('btnExportJson').addEventListener('click', handleExportJson);

  // Toast Undo click
  el('toastAction').addEventListener('click', async () => {
    const fn = lastUndoAction;
    lastUndoAction = null;
    clearTimeout(toastTimer);
    el('toast').classList.add('hidden');
    if (fn) await fn();
  });

  // Expose helper for diagnostics / tests
  window.__flashCourierState = state;
  window.__flashCourierHelpers = { putItems };
}

// ---------- Init ----------
async function init() {
  await openDB();
  if (isUsingMemoryFallback()) {
    el('memoryWarning').classList.remove('hidden');
  }

  const [items, navMode, theme, selectedDate, lastFile, iosDismissed] = await Promise.all([
    getAllItems(),
    getMeta('navMode', 'maps_search'),
    getMeta('theme', 'auto'),
    getMeta('selectedDate', 'all'),
    getMeta('lastImportedFile', null),
    getMeta('iosHintDismissed', false)
  ]);

  state.items = items.sort((a, b) => (a.order ?? 0) - (b.order ?? 0));
  state.navMode = navMode;
  state.selectedDate = selectedDate || 'all';
  state.lastFile = lastFile;
  applyTheme(theme);

  if (isIosSafariNonStandalone() && !iosDismissed) {
    el('iosBanner').classList.remove('hidden');
  }

  bindEvents();
  renderAll();

  // Request persistent storage (helps Safari/Chrome keep data safe)
  try {
    navigator.storage?.persist?.();
  } catch {
    // ignore
  }

  // Register offline Service Worker
  if ('serviceWorker' in navigator && (location.protocol === 'https:' || location.hostname === 'localhost' || location.hostname === '127.0.0.1')) {
    navigator.serviceWorker.register('./sw.js').catch((err) => {
      console.warn('SW registration failed:', err);
    });
  }
}

init();
