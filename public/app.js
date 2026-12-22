const KHMER_DIGITS = ['០', '១', '២', '៣', '៤', '៥', '៦', '៧', '៨', '៩'];
const KHMER_MONTHS = [
  'មករា', 'កុម្ភៈ', 'មីនា', 'មេសា', 'ឧសភា', 'មិថុនា',
  'កក្កដា', 'សីហា', 'កញ្ញា', 'តុលា', 'វិច្ឆិកា', 'ធ្នូ'
];
const EN_MONTHS = [
  'January', 'February', 'March', 'April', 'May', 'June',
  'July', 'August', 'September', 'October', 'November', 'December'
];
const WEEKDAYS = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];

const state = {
  isStaticMode: false, // true when hosted on GitHub Pages (uses localStorage + client-side .xlsx/PDF)
  year: new Date().getFullYear(),
  month: new Date().getMonth() + 1,
  exchangeRate: 4000,
  days: {},
  settings: {
    defaultExchangeRate: 4000,
    defaultCurrency: 'KHR',
    excelMode: 'yearly',
    customExcelPath: '',
    autoSync: true,
    includeEmptyDays: false
  },
  filterMode: 'all', // 'all' | 'filled'
  selectedDay: null, // null = show all matching days, or '01'..'31' to focus a single day (great on mobile!)
  searchQuery: '',
  targetPath: '',
  sheetName: '',
  saveTimer: null,
  draftCurrencyByDay: {}
};

// Elements
const selectMonth = document.getElementById('selectMonth');
const selectYear = document.getElementById('selectYear');
const inputRate = document.getElementById('inputRate');
const grandTotalUsd = document.getElementById('grandTotalUsd');
const grandTotalMeta = document.getElementById('grandTotalMeta');
const syncStatusPill = document.getElementById('syncStatusPill');
const excelTargetLabel = document.getElementById('excelTargetLabel');
const daysContainer = document.getElementById('daysContainer');
const dayJumpBar = document.getElementById('dayJumpBar');
const quickPicksBar = document.getElementById('quickPicksBar');
const productSuggestions = document.getElementById('productSuggestions');
const suggestDropdown = document.getElementById('suggestDropdown');
const inputSearch = document.getElementById('inputSearch');
const btnFilterAll = document.getElementById('btnFilterAll');
const btnFilterFilled = document.getElementById('btnFilterFilled');
const toastEl = document.getElementById('toast');

function toKhmerDigits(val) {
  return String(val).replace(/\d/g, (d) => KHMER_DIGITS[Number(d)]);
}

function makeId() {
  return `${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 7)}`;
}

function computeUsd(item) {
  const amt = Number(item.amount) || 0;
  if (item.currency === 'USD') {
    return Math.round(amt * 100) / 100;
  }
  const rate = Number(state.exchangeRate) || 4000;
  if (rate <= 0) return 0;
  return Math.round((amt / rate) * 100) / 100;
}

function formatUsd(val) {
  return `$ ${Number(val || 0).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
}

let toastTimeout = null;
function showToast(msg, type = 'info', undoAction = null) {
  toastEl.innerHTML = '';
  const span = document.createElement('span');
  span.textContent = msg;
  toastEl.appendChild(span);

  if (typeof undoAction === 'function') {
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'toast-undo-btn';
    btn.textContent = 'Undo';
    btn.addEventListener('click', () => {
      clearTimeout(toastTimeout);
      toastEl.classList.add('hidden');
      undoAction();
    });
    toastEl.appendChild(btn);
  }

  toastEl.className = `toast ${type === 'error' ? 'toast-error' : type === 'success' ? 'toast-success' : ''}`;
  clearTimeout(toastTimeout);
  toastTimeout = setTimeout(() => {
    toastEl.classList.add('hidden');
  }, undoAction ? 5500 : 3500);
}

function setSyncStatus(mode, text) {
  syncStatusPill.className = `status-pill status-${mode}`;
  syncStatusPill.textContent = text;
}

function initSelectors() {
  selectMonth.innerHTML = '';
  for (let m = 1; m <= 12; m++) {
    const opt = document.createElement('option');
    opt.value = m;
    opt.textContent = `${String(m).padStart(2, '0')} - ${EN_MONTHS[m - 1]} (${KHMER_MONTHS[m - 1]})`;
    selectMonth.appendChild(opt);
  }
  selectMonth.value = state.month;

  selectYear.innerHTML = '';
  const currentYear = new Date().getFullYear();
  for (let y = currentYear - 2; y <= currentYear + 3; y++) {
    const opt = document.createElement('option');
    opt.value = y;
    opt.textContent = `${y} (${toKhmerDigits(y)})`;
    selectYear.appendChild(opt);
  }
  selectYear.value = state.year;
}

const LS_SETTINGS_KEY = 'pettycash_settings_v1';
const LS_MONTH_PREFIX = 'pettycash_month_v1_';
const SEED_SUGGESTIONS = [
  'ប្រេងកាត',
  'សម្ភារៈជាង',
  'ថ្លៃបាយ បុគ្គលិក (យប់)',
  'សម្ភារៈបោះពុម្ព',
  'ស្ព្រាយច្រេស',
  'សម្លៀងកាំបិត',
  'ប្រេងបូម',
  'សេវាដឹកជញ្ជូន សម្ភារៈ',
  'ថ្លៃដឹកជញ្ជូន សម្ភារៈ',
  'ក្រណាត់ជូត'
];
let lastFocusedDayKey = null;
let allSuggestionsList = [...SEED_SUGGESTIONS];
let activeSuggestInput = null;
let activeSuggestOnPick = null;

function hideSuggestDropdown() {
  if (suggestDropdown) suggestDropdown.classList.add('hidden');
  activeSuggestInput = null;
  activeSuggestOnPick = null;
}

function showSuggestDropdown(inputEl, onPick) {
  if (!suggestDropdown || !inputEl) return;
  const q = inputEl.value.trim().toLowerCase();
  const matches = allSuggestionsList.filter((name) =>
    !q || name.toLowerCase().includes(q)
  );
  if (matches.length === 0) {
    hideSuggestDropdown();
    return;
  }

  activeSuggestInput = inputEl;
  activeSuggestOnPick = onPick;
  suggestDropdown.innerHTML = '';

  for (const name of matches.slice(0, 15)) {
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'suggest-item';
    btn.textContent = name;
    // Use pointerdown so it fires before input blur on both iOS/Android & Desktop
    btn.addEventListener('pointerdown', (e) => {
      e.preventDefault();
      inputEl.value = name;
      hideSuggestDropdown();
      if (onPick) onPick(name);
    });
    suggestDropdown.appendChild(btn);
  }

  const rect = inputEl.getBoundingClientRect();
  suggestDropdown.style.left = `${Math.max(8, rect.left)}px`;
  suggestDropdown.style.width = `${Math.min(window.innerWidth - 16, Math.max(rect.width, 220))}px`;
  const spaceBelow = window.innerHeight - rect.bottom;
  if (spaceBelow < 180 && rect.top > 200) {
    suggestDropdown.style.top = 'auto';
    suggestDropdown.style.bottom = `${window.innerHeight - rect.top + 4}px`;
  } else {
    suggestDropdown.style.bottom = 'auto';
    suggestDropdown.style.top = `${rect.bottom + 4}px`;
  }
  suggestDropdown.classList.remove('hidden');
}

document.addEventListener('pointerdown', (e) => {
  if (
    suggestDropdown &&
    !suggestDropdown.classList.contains('hidden') &&
    !suggestDropdown.contains(e.target) &&
    e.target !== activeSuggestInput
  ) {
    hideSuggestDropdown();
  }
});

window.addEventListener('scroll', (e) => {
  if (suggestDropdown && (e.target === suggestDropdown || suggestDropdown.contains(e.target))) {
    return; // Keep dropdown open while scrolling inside it
  }
  hideSuggestDropdown();
}, true);

document.addEventListener('keydown', (e) => {
  if (e.key === 'Escape') {
    hideSuggestDropdown();
    if (typeof closeSettings === 'function') closeSettings();
    if (typeof closePdfPreview === 'function') closePdfPreview();
    if (typeof closeQuickAddSheet === 'function') closeQuickAddSheet();
  }
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 's') {
    e.preventDefault();
    saveMonthNow().then(() => showToast('Saved!', 'success'));
  }
});

function lsMonthKey(year, month) {
  return `${LS_MONTH_PREFIX}${year}-${String(month).padStart(2, '0')}`;
}

async function detectBackendMode() {
  try {
    const res = await fetch('/api/settings', { cache: 'no-store' });
    if (!res.ok) throw new Error('no backend');
    const ct = res.headers.get('content-type') || '';
    if (!ct.includes('application/json')) throw new Error('not json');
    state.settings = await res.json();
    state.isStaticMode = false;
  } catch {
    state.isStaticMode = true;
    try {
      const saved = JSON.parse(localStorage.getItem(LS_SETTINGS_KEY) || '{}');
      state.settings = { ...state.settings, ...saved };
    } catch {
      // keep defaults
    }
    // Hide desktop-only buttons in static GitHub Pages mode
    const btnSync = document.getElementById('btnSyncNow');
    const btnOpen = document.getElementById('btnOpenFolder');
    if (btnSync) btnSync.style.display = 'none';
    if (btnOpen) btnOpen.style.display = 'none';
  }
}

async function loadSuggestions() {
  let list = [...SEED_SUGGESTIONS];
  if (state.isStaticMode) {
    const set = new Set(list);
    for (let i = 0; i < localStorage.length; i++) {
      const k = localStorage.key(i);
      if (k && k.startsWith(LS_MONTH_PREFIX)) {
        try {
          const parsed = JSON.parse(localStorage.getItem(k) || '{}');
          for (const items of Object.values(parsed.days || {})) {
            for (const it of items || []) {
              if (it && it.product && it.product.trim()) set.add(it.product.trim());
            }
          }
        } catch {}
      }
    }
    list = Array.from(set);
  } else {
    const res = await fetch('/api/suggestions');
    const data = await res.json();
    list = data.suggestions || list;
  }
  allSuggestionsList = list;
  productSuggestions.innerHTML = '';
  for (const s of list) {
    const opt = document.createElement('option');
    opt.value = s;
    productSuggestions.appendChild(opt);
  }
  renderQuickPicks(list);
}

function renderQuickPicks(list) {
  if (!quickPicksBar) return;
  quickPicksBar.innerHTML = '';
  const label = document.createElement('span');
  label.className = 'quick-pick-label';
  label.textContent = 'Quick:';
  quickPicksBar.appendChild(label);

  // Show top 12 quick product chips
  for (const name of list.slice(0, 12)) {
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'quick-chip';
    btn.textContent = name;
    btn.addEventListener('click', () => {
      const targetDayKey =
        state.selectedDay ||
        lastFocusedDayKey ||
        (daysContainer.querySelector('.add-row') && daysContainer.querySelector('.add-row').dataset.dayKey);
      if (!targetDayKey) return;
      const addRow = document.querySelector(`#day-${targetDayKey} .add-row`);
      if (!addRow) return;
      const prodInput = addRow.querySelector('.add-product-input');
      const priceInput = addRow.querySelector('.price-input');
      if (prodInput) prodInput.value = name;
      if (priceInput) {
        priceInput.focus();
        priceInput.scrollIntoView({ behavior: 'smooth', block: 'center' });
      }
    });
    quickPicksBar.appendChild(btn);
  }
}

async function loadMonth(year, month) {
  commitAllPendingDrafts(false);
  state.year = year;
  state.month = month;
  selectMonth.value = month;
  selectYear.value = year;

  if (state.isStaticMode) {
    let parsed = {};
    try {
      parsed = JSON.parse(localStorage.getItem(lsMonthKey(year, month)) || '{}');
    } catch {}
    state.exchangeRate = parsed.exchangeRate || state.settings.defaultExchangeRate || 4000;
    state.days = parsed.days || {};
    inputRate.value = state.exchangeRate;
    excelTargetLabel.textContent = 'Saved on this device (Cloud / GitHub Pages mode)';
    setSyncStatus('synced', 'Saved on Device ✓');
    renderAll();
    return;
  }

  setSyncStatus('saving', 'Loading...');
  const res = await fetch(`/api/month/${year}/${month}`);
  const data = await res.json();

  state.exchangeRate = data.exchangeRate || state.settings.defaultExchangeRate || 4000;
  state.days = data.days || {};
  state.targetPath = data.targetPath || '';
  state.sheetName = data.sheetName || '';

  inputRate.value = state.exchangeRate;
  excelTargetLabel.textContent = `${state.targetPath}  [${state.sheetName}]`;
  excelTargetLabel.title = state.targetPath;
  setSyncStatus(data.excelExists ? 'synced' : 'idle', data.excelExists ? 'Synced ✓' : 'Not yet synced');

  renderAll();
}

function scheduleSave() {
  setSyncStatus('saving', 'Saving...');
  clearTimeout(state.saveTimer);
  state.saveTimer = setTimeout(saveMonthNow, 400);
}

// Auto-commit any typed text/price in "+ Add" rows so users never lose uncommitted input
function commitAllPendingDrafts(shouldRender = true) {
  let committedAny = false;
  const addRows = document.querySelectorAll('.add-row');
  addRows.forEach((row) => {
    const dayKey = row.dataset.dayKey;
    const prodInput = row.querySelector('.add-product-input');
    const priceInput = row.querySelector('.price-input');
    const noteInput = row.querySelector('.add-note-input');
    if (!dayKey || !prodInput || !priceInput) return;

    const product = prodInput.value.trim();
    const amount = parseFloat(priceInput.value);
    const note = noteInput ? noteInput.value.trim() : '';

    if (!product && (isNaN(amount) || amount === 0)) return;

    const currency = state.draftCurrencyByDay[dayKey] || state.settings.defaultCurrency || 'KHR';
    if (!state.days[dayKey]) state.days[dayKey] = [];
    state.days[dayKey].push({
      id: makeId(),
      product: product || '(Unnamed)',
      amount: isNaN(amount) ? 0 : amount,
      currency,
      note
    });
    prodInput.value = '';
    priceInput.value = '';
    if (noteInput) noteInput.value = '';
    committedAny = true;
  });

  if (committedAny && shouldRender) {
    renderAll();
  }
  return committedAny;
}

async function saveMonthNow() {
  clearTimeout(state.saveTimer);
  commitAllPendingDrafts(true);

  if (state.isStaticMode) {
    try {
      localStorage.setItem(
        lsMonthKey(state.year, state.month),
        JSON.stringify({
          year: state.year,
          month: state.month,
          exchangeRate: state.exchangeRate,
          days: state.days,
          updatedAt: new Date().toISOString()
        })
      );
      setSyncStatus('synced', 'Saved on Device ✓');
      loadSuggestions();
    } catch (err) {
      setSyncStatus('error', 'Save Failed');
      showToast('Storage error: ' + err.message, 'error');
    }
    return;
  }

  setSyncStatus('saving', 'Syncing...');
  try {
    const res = await fetch(`/api/month/${state.year}/${state.month}`, {
      method: 'PUT',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        exchangeRate: state.exchangeRate,
        days: state.days
      })
    });
    const result = await res.json();
    if (result.targetPath) {
      state.targetPath = result.targetPath;
      state.sheetName = result.sheetName;
      excelTargetLabel.textContent = `${state.targetPath}  [${state.sheetName}]`;
      excelTargetLabel.title = state.targetPath;
    }

    if (result.synced) {
      setSyncStatus('synced', 'Auto-Synced ✓');
    } else if (result.syncError) {
      setSyncStatus('error', 'Saved (Excel Locked ⚠)');
      showToast(result.syncError, 'error');
    } else {
      setSyncStatus('idle', 'Saved (Manual Sync)');
    }
    loadSuggestions();
  } catch (err) {
    setSyncStatus('error', 'Save Failed');
    showToast('Failed to save: ' + err.message, 'error');
  }
}

async function syncNow() {
  await saveMonthNow();
  setSyncStatus('saving', 'Syncing .xlsx...');
  try {
    const res = await fetch(`/api/month/${state.year}/${state.month}/sync`, { method: 'POST' });
    const data = await res.json();
    if (!res.ok) {
      setSyncStatus('error', data.code === 'FILE_LOCKED' ? 'Excel Open ⚠ Close & Retry' : 'Sync Error');
      showToast(data.error || 'Sync failed', 'error');
      return;
    }
    setSyncStatus('synced', 'Synced ✓');
    showToast(`Updated ${data.sheetName} (${data.itemCount} items, ${formatUsd(data.grandTotal)})`, 'success');
  } catch (err) {
    setSyncStatus('error', 'Sync Error');
    showToast(err.message, 'error');
  }
}

function updateTotals() {
  const daysInMonth = new Date(state.year, state.month, 0).getDate();
  let grandTotal = 0;
  let itemCount = 0;
  let activeDays = 0;

  for (let d = 1; d <= daysInMonth; d++) {
    const key = String(d).padStart(2, '0');
    const items = state.days[key] || [];
    if (items.length > 0) activeDays++;
    let daySum = 0;
    for (const item of items) {
      daySum = Math.round((daySum + computeUsd(item)) * 100) / 100;
      itemCount++;
    }
    grandTotal = Math.round((grandTotal + daySum) * 100) / 100;

    // Update inline day subtotal badge if rendered
    const subEl = document.querySelector(`[data-day-subtotal="${key}"]`);
    if (subEl) {
      subEl.textContent = formatUsd(daySum);
    }
  }

  grandTotalUsd.textContent = formatUsd(grandTotal);
  const khrApprox = Math.round(grandTotal * state.exchangeRate).toLocaleString('en-US');
  grandTotalMeta.textContent = `${itemCount} items · ${activeDays} days · ≈ ${khrApprox} ៛`;
}

function isMobileViewport() {
  return window.innerWidth <= 860;
}

function renderJumpBar() {
  const daysInMonth = new Date(state.year, state.month, 0).getDate();
  dayJumpBar.innerHTML = '';

  const allBtn = document.createElement('button');
  allBtn.className = `day-pill day-pill-all${state.selectedDay === null ? ' is-selected' : ''}`;
  allBtn.textContent = 'All';
  allBtn.title = 'Show all days';
  allBtn.addEventListener('click', () => {
    state.selectedDay = null;
    renderAll();
  });
  dayJumpBar.appendChild(allBtn);

  for (let d = 1; d <= daysInMonth; d++) {
    const key = String(d).padStart(2, '0');
    const hasItems = (state.days[key] || []).length > 0;
    const isSelected = state.selectedDay === key;
    const btn = document.createElement('button');
    btn.className = `day-pill${hasItems ? ' has-items' : ''}${isSelected ? ' is-selected' : ''}`;
    btn.textContent = key;
    btn.title = `${key}-${String(state.month).padStart(2, '0')}-${state.year}`;
    btn.addEventListener('click', () => {
      if (isMobileViewport()) {
        // On mobile, tapping a day focuses just that single day (super clean, no endless scrolling!)
        state.selectedDay = key;
        renderAll();
        return;
      }
      state.selectedDay = null;
      const target = document.getElementById(`day-${key}`);
      if (target) {
        target.scrollIntoView({ behavior: 'smooth', block: 'start' });
        const addInput = target.querySelector('.add-product-input');
        if (addInput) addInput.focus();
      } else if (state.filterMode === 'filled') {
        state.filterMode = 'all';
        btnFilterAll.classList.add('active');
        btnFilterFilled.classList.remove('active');
        renderAll();
        setTimeout(() => {
          const el = document.getElementById(`day-${key}`);
          if (el) {
            el.scrollIntoView({ behavior: 'smooth', block: 'start' });
            const inp = el.querySelector('.add-product-input');
            if (inp) inp.focus();
          }
        }, 30);
      }
    });
    dayJumpBar.appendChild(btn);
  }
}

function renderAll(focusDayKey = null) {
  const daysInMonth = new Date(state.year, state.month, 0).getDate();
  const mm = String(state.month).padStart(2, '0');
  const khmerMonth = KHMER_MONTHS[state.month - 1];
  const query = state.searchQuery.trim().toLowerCase();

  daysContainer.innerHTML = '';
  let runningNo = 0;

  for (let d = 1; d <= daysInMonth; d++) {
    const key = String(d).padStart(2, '0');
    const items = state.days[key] || [];
    const filteredItems = query
      ? items.filter(
          (it) =>
            (it.product || '').toLowerCase().includes(query) ||
            (it.note || '').toLowerCase().includes(query)
        )
      : items;

    const startNoForDay = runningNo;
    runningNo += items.length;

    if (state.selectedDay && state.selectedDay !== key) continue;
    if (!state.selectedDay && state.filterMode === 'filled' && items.length === 0) continue;
    if (query && filteredItems.length === 0) continue;

    const weekday = WEEKDAYS[new Date(state.year, state.month - 1, d).getDay()];
    const daySum = items.reduce((acc, it) => Math.round((acc + computeUsd(it)) * 100) / 100, 0);

    const dayBlock = document.createElement('div');
    dayBlock.className = `day-block${items.length > 0 ? ' has-items' : ''}`;
    dayBlock.id = `day-${key}`;

    // Left Date Column
    const dayCell = document.createElement('div');
    dayCell.className = 'day-cell';
    dayCell.innerHTML = `
      <div>
        <div class="day-date-main">
          <span>${key}-${mm}-${state.year}</span>
          <span class="day-weekday">${weekday}</span>
        </div>
        <div class="day-khmer">ថ្ងៃទី ${toKhmerDigits(key)} ខែ ${khmerMonth}</div>
      </div>
      ${
        items.length > 0
          ? `<div class="day-subtotal-badge">
              <span>សរុប</span>
              <span class="sub-amt" data-day-subtotal="${key}">${formatUsd(daySum)}</span>
            </div>`
          : ''
      }
    `;

    // Right Items Column
    const itemsCell = document.createElement('div');
    itemsCell.className = 'items-cell';

    // Existing items
    items.forEach((item, idx) => {
      if (query && !filteredItems.includes(item)) return;
      const itemNo = startNoForDay + idx + 1;
      const row = buildItemRow(key, item, itemNo);
      itemsCell.appendChild(row);
    });

    // Quick Add Row (desktop inline) + Mobile tap-to-add CTA
    if (!query) {
      itemsCell.appendChild(buildQuickAddRow(key));
      const mobileAddBtn = document.createElement('button');
      mobileAddBtn.type = 'button';
      mobileAddBtn.className = 'mobile-day-add-btn';
      mobileAddBtn.textContent = items.length > 0
        ? `＋ Add another item (${key}-${mm})`
        : `＋ Add item for ${key}-${mm}-${state.year}`;
      mobileAddBtn.addEventListener('click', () => openQuickAddSheet(key));
      itemsCell.appendChild(mobileAddBtn);
    }

    dayBlock.appendChild(dayCell);
    dayBlock.appendChild(itemsCell);
    daysContainer.appendChild(dayBlock);
  }

  if (daysContainer.children.length === 0) {
    const empty = document.createElement('div');
    empty.className = 'empty-state-box';
    empty.innerHTML = `<p>${
      query
        ? 'No items matched your search.'
        : 'No expenses recorded for this month yet (មិនទាន់មានទិន្នន័យ).'
    }</p>`;
    const actionBtn = document.createElement('button');
    actionBtn.type = 'button';
    actionBtn.className = 'btn btn-primary';
    if (query) {
      actionBtn.textContent = 'Clear Search';
      actionBtn.addEventListener('click', () => {
        inputSearch.value = '';
        state.searchQuery = '';
        renderAll();
      });
    } else {
      actionBtn.textContent = isMobileViewport() ? '＋ Add First Expense' : 'Show All Days';
      actionBtn.addEventListener('click', () => {
        state.filterMode = 'all';
        btnFilterAll.classList.add('active');
        btnFilterFilled.classList.remove('active');
        if (mBtnFilter) mBtnFilter.classList.remove('m-bar-active');
        if (mBtnFilterLabel) mBtnFilterLabel.textContent = 'Filled';
        if (isMobileViewport()) {
          state.selectedDay = String(new Date().getDate()).padStart(2, '0');
          renderAll();
          openQuickAddSheet(state.selectedDay);
        } else {
          renderAll();
        }
      });
    }
    empty.appendChild(actionBtn);
    daysContainer.appendChild(empty);
  }

  renderJumpBar();
  updateTotals();

  if (focusDayKey) {
    const el = document.querySelector(`#day-${focusDayKey} .add-product-input`);
    if (el) el.focus();
  }
}

function buildItemRow(dayKey, item, itemNo) {
  const row = document.createElement('div');
  row.className = 'item-row';

  const noEl = document.createElement('div');
  noEl.className = 'item-no';
  noEl.textContent = itemNo;

  const prodInput = document.createElement('input');
  prodInput.type = 'text';
  prodInput.className = 'cell-input';
  prodInput.setAttribute('autocomplete', 'off');
  prodInput.value = item.product || '';
  prodInput.placeholder = 'ឈ្មោះទំនិញ...';
  prodInput.addEventListener('focus', () => {
    showSuggestDropdown(prodInput, (picked) => {
      item.product = picked;
      scheduleSave();
    });
  });
  prodInput.addEventListener('input', () => {
    item.product = prodInput.value;
    showSuggestDropdown(prodInput, (picked) => {
      item.product = picked;
      scheduleSave();
    });
    scheduleSave();
  });
  prodInput.addEventListener('keydown', (e) => {
    if (e.key === 'Tab') hideSuggestDropdown();
  });

  // Price group
  const priceGroup = document.createElement('div');
  priceGroup.className = 'price-group';

  const priceInput = document.createElement('input');
  priceInput.type = 'number';
  priceInput.step = 'any';
  priceInput.min = '0';
  priceInput.className = 'cell-input price-input';
  priceInput.value = item.amount ?? '';
  priceInput.placeholder = '0';

  const currBtn = document.createElement('button');
  currBtn.type = 'button';
  currBtn.className = `currency-btn ${item.currency === 'USD' ? 'is-usd' : 'is-khr'}`;
  currBtn.textContent = item.currency === 'USD' ? '$' : '៛';
  currBtn.title = 'Click to switch KHR / USD';

  const usdPrev = document.createElement('span');
  usdPrev.className = 'usd-preview';
  usdPrev.textContent = item.currency === 'KHR' ? formatUsd(computeUsd(item)) : '';

  priceInput.addEventListener('input', () => {
    item.amount = parseFloat(priceInput.value) || 0;
    usdPrev.textContent = item.currency === 'KHR' ? formatUsd(computeUsd(item)) : '';
    updateTotals();
    scheduleSave();
  });

  currBtn.addEventListener('click', () => {
    item.currency = item.currency === 'USD' ? 'KHR' : 'USD';
    currBtn.textContent = item.currency === 'USD' ? '$' : '៛';
    currBtn.className = `currency-btn ${item.currency === 'USD' ? 'is-usd' : 'is-khr'}`;
    usdPrev.textContent = item.currency === 'KHR' ? formatUsd(computeUsd(item)) : '';
    updateTotals();
    scheduleSave();
  });

  priceGroup.append(priceInput, currBtn, usdPrev);

  const noteInput = document.createElement('input');
  noteInput.type = 'text';
  noteInput.className = 'cell-input';
  noteInput.value = item.note || '';
  noteInput.placeholder = 'ផ្សេងៗ...';
  noteInput.addEventListener('input', () => {
    item.note = noteInput.value;
    scheduleSave();
  });

  const delBtn = document.createElement('button');
  delBtn.type = 'button';
  delBtn.className = 'del-btn';
  delBtn.title = 'Delete item';
  delBtn.textContent = '×';
  delBtn.addEventListener('click', () => {
    const arr = state.days[dayKey] || [];
    const idx = arr.indexOf(item);
    if (idx === -1) return;
    const removed = { ...item };
    arr.splice(idx, 1);
    if (arr.length === 0) delete state.days[dayKey];
    renderAll();
    scheduleSave();
    showToast(`Deleted "${removed.product || 'item'}"`, 'info', () => {
      if (!state.days[dayKey]) state.days[dayKey] = [];
      state.days[dayKey].splice(Math.min(idx, state.days[dayKey].length), 0, removed);
      renderAll();
      scheduleSave();
    });
  });

  row.append(noEl, prodInput, priceGroup, noteInput, delBtn);
  return row;
}

function buildQuickAddRow(dayKey) {
  const row = document.createElement('div');
  row.className = 'add-row';
  row.dataset.dayKey = dayKey;

  const plusLabel = document.createElement('div');
  plusLabel.className = 'item-no';
  plusLabel.textContent = '+';

  const prodInput = document.createElement('input');
  prodInput.type = 'text';
  prodInput.className = 'cell-input add-product-input';
  prodInput.setAttribute('autocomplete', 'off');
  prodInput.placeholder = '+ Add product (ឈ្មោះទំនិញ)...';
  prodInput.addEventListener('focus', () => {
    lastFocusedDayKey = dayKey;
    showSuggestDropdown(prodInput, () => {
      priceInput.focus();
    });
  });
  prodInput.addEventListener('input', () => {
    showSuggestDropdown(prodInput, () => {
      priceInput.focus();
    });
  });
  prodInput.addEventListener('keydown', (e) => {
    if (e.key === 'Tab') hideSuggestDropdown();
  });

  const priceGroup = document.createElement('div');
  priceGroup.className = 'price-group';

  let draftCurrency = state.draftCurrencyByDay[dayKey] || state.settings.defaultCurrency || 'KHR';

  const priceInput = document.createElement('input');
  priceInput.type = 'number';
  priceInput.step = 'any';
  priceInput.min = '0';
  priceInput.className = 'cell-input price-input';
  priceInput.placeholder = draftCurrency === 'USD' ? '0.00' : '60000';

  const currBtn = document.createElement('button');
  currBtn.type = 'button';
  currBtn.className = `currency-btn ${draftCurrency === 'USD' ? 'is-usd' : 'is-khr'}`;
  currBtn.textContent = draftCurrency === 'USD' ? '$' : '៛';
  currBtn.title = 'Click to switch KHR / USD';

  const usdPrev = document.createElement('span');
  usdPrev.className = 'usd-preview';

  function refreshDraftPreview() {
    const amt = parseFloat(priceInput.value) || 0;
    if (draftCurrency === 'KHR' && amt > 0) {
      usdPrev.textContent = formatUsd(computeUsd({ amount: amt, currency: 'KHR' }));
    } else {
      usdPrev.textContent = '';
    }
  }

  priceInput.addEventListener('input', refreshDraftPreview);
  currBtn.addEventListener('click', () => {
    draftCurrency = draftCurrency === 'USD' ? 'KHR' : 'USD';
    state.draftCurrencyByDay[dayKey] = draftCurrency;
    currBtn.textContent = draftCurrency === 'USD' ? '$' : '៛';
    currBtn.className = `currency-btn ${draftCurrency === 'USD' ? 'is-usd' : 'is-khr'}`;
    priceInput.placeholder = draftCurrency === 'USD' ? '0.00' : '60000';
    refreshDraftPreview();
  });

  priceGroup.append(priceInput, currBtn, usdPrev);

  const noteInput = document.createElement('input');
  noteInput.type = 'text';
  noteInput.className = 'cell-input add-note-input';
  noteInput.placeholder = 'Note (ផ្សេងៗ)';

  const addBtn = document.createElement('button');
  addBtn.type = 'button';
  addBtn.className = 'add-btn';
  addBtn.title = 'Add item (Enter)';
  addBtn.textContent = '+ Add';

  function commitAdd(keepFocus = true) {
    const product = prodInput.value.trim();
    const amount = parseFloat(priceInput.value);
    const note = noteInput.value.trim();

    if (!product && (isNaN(amount) || amount === 0)) return;

    if (!state.days[dayKey]) state.days[dayKey] = [];
    state.days[dayKey].push({
      id: makeId(),
      product: product || '(Unnamed)',
      amount: isNaN(amount) ? 0 : amount,
      currency: draftCurrency,
      note
    });

    renderAll(keepFocus ? dayKey : null);
    scheduleSave();
  }

  addBtn.addEventListener('click', () => commitAdd(true));
  [prodInput, priceInput, noteInput].forEach((inp) => {
    inp.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') {
        e.preventDefault();
        commitAdd(true);
      }
    });
  });

  // Auto-commit when leaving this add-row if both product and price were filled
  row.addEventListener('focusout', () => {
    setTimeout(() => {
      if (!row.isConnected || row.contains(document.activeElement)) return;
      const product = prodInput.value.trim();
      const amount = parseFloat(priceInput.value);
      if (product && !isNaN(amount) && amount > 0) {
        commitAdd(false);
      }
    }, 80);
  });

  row.append(plusLabel, prodInput, priceGroup, noteInput, addBtn);
  return row;
}

// Event bindings
selectMonth.addEventListener('change', () => {
  loadMonth(state.year, parseInt(selectMonth.value, 10));
});

selectYear.addEventListener('change', () => {
  loadMonth(parseInt(selectYear.value, 10), state.month);
});

document.getElementById('btnPrevMonth').addEventListener('click', () => {
  let y = state.year;
  let m = state.month - 1;
  if (m < 1) { m = 12; y -= 1; }
  loadMonth(y, m);
});

document.getElementById('btnNextMonth').addEventListener('click', () => {
  let y = state.year;
  let m = state.month + 1;
  if (m > 12) { m = 1; y += 1; }
  loadMonth(y, m);
});

inputRate.addEventListener('input', () => {
  const val = parseFloat(inputRate.value);
  if (val > 0) {
    state.exchangeRate = val;
    renderAll();
    scheduleSave();
  }
});

btnFilterAll.addEventListener('click', () => {
  state.filterMode = 'all';
  state.selectedDay = null;
  btnFilterAll.classList.add('active');
  btnFilterFilled.classList.remove('active');
  renderAll();
});

btnFilterFilled.addEventListener('click', () => {
  state.filterMode = 'filled';
  state.selectedDay = null;
  btnFilterFilled.classList.add('active');
  btnFilterAll.classList.remove('active');
  renderAll();
});

inputSearch.addEventListener('input', () => {
  state.searchQuery = inputSearch.value;
  if (state.searchQuery.trim()) state.selectedDay = null;
  renderAll();
});

document.getElementById('btnSyncNow').addEventListener('click', syncNow);

document.getElementById('btnDownload').addEventListener('click', async () => {
  await saveMonthNow();
  if (state.isStaticMode) {
    try {
      showToast('Building .xlsx...', 'info');
      await window.ClientExport.downloadExcelClient(
        { year: state.year, month: state.month, exchangeRate: state.exchangeRate, days: state.days },
        { includeEmptyDays: state.settings.includeEmptyDays }
      );
      showToast('Downloaded .xlsx!', 'success');
    } catch (err) {
      showToast(err.message, 'error');
    }
    return;
  }
  window.location.href = `/api/month/${state.year}/${state.month}/download`;
});

// PDF Preview Modal
const pdfPreviewModal = document.getElementById('pdfPreviewModal');
const pdfPreviewFrame = document.getElementById('pdfPreviewFrame');
const pdfPreviewTitle = document.getElementById('pdfPreviewTitle');
const btnDownloadPdfFile = document.getElementById('btnDownloadPdfFile');
const btnPrintPreview = document.getElementById('btnPrintPreview');

async function openPdfPreview() {
  await saveMonthNow();
  pdfPreviewTitle.textContent = `Preview — ${EN_MONTHS[state.month - 1]} ${state.year}`;
  btnDownloadPdfFile.style.display = '';
  btnDownloadPdfFile.disabled = false;
  btnDownloadPdfFile.textContent = '↓ Save PDF';
  btnPrintPreview.className = 'btn btn-secondary';

  if (state.isStaticMode) {
    const html = window.ClientExport.buildReportHtmlClient(
      { year: state.year, month: state.month, exchangeRate: state.exchangeRate, days: state.days },
      { includeEmptyDays: state.settings.includeEmptyDays }
    );
    pdfPreviewFrame.srcdoc = html;
  } else {
    pdfPreviewFrame.removeAttribute('srcdoc');
    pdfPreviewFrame.src = `/report/${state.year}/${state.month}?t=${Date.now()}`;
  }

  pdfPreviewModal.classList.remove('hidden');
}

function closePdfPreview() {
  pdfPreviewModal.classList.add('hidden');
}

document.getElementById('btnDownloadPdf').addEventListener('click', openPdfPreview);
document.getElementById('btnClosePdfPreview').addEventListener('click', closePdfPreview);
pdfPreviewModal.querySelector('.modal-backdrop').addEventListener('click', closePdfPreview);

btnPrintPreview.addEventListener('click', () => {
  try {
    pdfPreviewFrame.contentWindow.focus();
    pdfPreviewFrame.contentWindow.print();
  } catch (err) {
    showToast('Unable to open print dialog: ' + err.message, 'error');
  }
});

btnDownloadPdfFile.addEventListener('click', async () => {
  const mm = String(state.month).padStart(2, '0');
  const filename = `Petty_Cash_${state.year}-${mm}.pdf`;

  if (state.isStaticMode) {
    btnDownloadPdfFile.disabled = true;
    btnDownloadPdfFile.textContent = 'Saving...';
    showToast('Generating PDF file...', 'info');
    try {
      await window.ClientExport.downloadPdfClient(
        { year: state.year, month: state.month, exchangeRate: state.exchangeRate, days: state.days },
        { includeEmptyDays: state.settings.includeEmptyDays },
        filename
      );
      showToast(`Saved ${filename}`, 'success');
    } catch (err) {
      showToast(err.message, 'error');
    } finally {
      btnDownloadPdfFile.disabled = false;
      btnDownloadPdfFile.textContent = '↓ Save PDF';
    }
    return;
  }

  showToast('Downloading PDF...', 'info');
  window.location.href = `/api/month/${state.year}/${state.month}/pdf`;
});

document.getElementById('btnOpenFolder').addEventListener('click', async () => {
  await fetch('/api/open-output-folder', { method: 'POST' });
});

// Settings modal
const settingsModal = document.getElementById('settingsModal');
const setExcelMode = document.getElementById('setExcelMode');
const setCustomPath = document.getElementById('setCustomPath');
const setDefaultCurrency = document.getElementById('setDefaultCurrency');
const setDefaultRate = document.getElementById('setDefaultRate');
const setAutoSync = document.getElementById('setAutoSync');
const setIncludeEmptyDays = document.getElementById('setIncludeEmptyDays');

async function openSettings() {
  setExcelMode.value = state.settings.excelMode || 'yearly';
  setCustomPath.value = state.settings.customExcelPath || '';
  setDefaultCurrency.value = state.settings.defaultCurrency || 'KHR';
  setDefaultRate.value = state.settings.defaultExchangeRate || 4000;
  setAutoSync.checked = state.settings.autoSync !== false;
  setIncludeEmptyDays.checked = Boolean(state.settings.includeEmptyDays);
  settingsModal.classList.remove('hidden');

  const listEl = document.getElementById('mobileUrlsList');
  if (state.isStaticMode) {
    listEl.textContent = window.location.href;
    return;
  }
  try {
    const res = await fetch('/api/network-info');
    const info = await res.json();
    if (info.urls && info.urls.length > 0) {
      listEl.innerHTML = info.urls.map((u) => `<div>${u}</div>`).join('');
    } else {
      listEl.textContent = 'Connect PC to Wi-Fi to see LAN address.';
    }
  } catch {
    listEl.textContent = 'Unavailable';
  }
}

function closeSettings() {
  settingsModal.classList.add('hidden');
}

document.getElementById('btnSettings').addEventListener('click', openSettings);
document.getElementById('btnCloseSettings').addEventListener('click', closeSettings);
document.getElementById('btnCancelSettings').addEventListener('click', closeSettings);
settingsModal.querySelector('.modal-backdrop').addEventListener('click', closeSettings);

document.getElementById('btnSaveSettings').addEventListener('click', async () => {
  const payload = {
    excelMode: setExcelMode.value,
    customExcelPath: setCustomPath.value.trim(),
    defaultCurrency: setDefaultCurrency.value,
    defaultExchangeRate: parseFloat(setDefaultRate.value) || 4000,
    autoSync: setAutoSync.checked,
    includeEmptyDays: setIncludeEmptyDays.checked
  };
  if (state.isStaticMode) {
    state.settings = { ...state.settings, ...payload };
    localStorage.setItem(LS_SETTINGS_KEY, JSON.stringify(state.settings));
    closeSettings();
    showToast('Settings saved!', 'success');
    await loadMonth(state.year, state.month);
    return;
  }
  const res = await fetch('/api/settings', {
    method: 'PUT',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(payload)
  });
  state.settings = await res.json();
  closeSettings();
  showToast('Settings saved!', 'success');
  await loadMonth(state.year, state.month);
});

// Export / Import Month Backup JSON (for syncing phone -> PC)
document.getElementById('btnExportJson').addEventListener('click', async () => {
  await saveMonthNow();
  const payload = {
    year: state.year,
    month: state.month,
    exchangeRate: state.exchangeRate,
    days: state.days,
    exportedAt: new Date().toISOString()
  };
  const mm = String(state.month).padStart(2, '0');
  const blob = new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `Petty_Cash_Backup_${state.year}-${mm}.json`;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
  showToast('Backup exported! Send this file to PC & Import.', 'success');
});

const inputImportJson = document.getElementById('inputImportJson');
document.getElementById('btnImportJson').addEventListener('click', () => {
  inputImportJson.value = '';
  inputImportJson.click();
});

inputImportJson.addEventListener('change', async (e) => {
  const file = e.target.files && e.target.files[0];
  if (!file) return;
  try {
    const text = await file.text();
    const parsed = JSON.parse(text);
    if (!parsed || typeof parsed.days !== 'object') {
      throw new Error('Invalid backup file');
    }
    if (parsed.year && parsed.month) {
      state.year = Number(parsed.year);
      state.month = Number(parsed.month);
      selectYear.value = state.year;
      selectMonth.value = state.month;
    }
    if (parsed.exchangeRate) {
      state.exchangeRate = Number(parsed.exchangeRate);
      inputRate.value = state.exchangeRate;
    }
    state.days = parsed.days;
    renderAll();
    await saveMonthNow();
    closeSettings();
    showToast('Backup imported & synced!', 'success');
  } catch (err) {
    showToast('Import failed: ' + err.message, 'error');
  }
});

// Mobile Bottom Thumb Bar & Quick-Add Bottom Sheet
const mBtnExcel = document.getElementById('mBtnExcel');
const mBtnPdf = document.getElementById('mBtnPdf');
const mBtnQuickAdd = document.getElementById('mBtnQuickAdd');
const mBtnFilter = document.getElementById('mBtnFilter');
const mBtnFilterLabel = document.getElementById('mBtnFilterLabel');
const mBtnSettings = document.getElementById('mBtnSettings');

const quickAddSheet = document.getElementById('quickAddSheet');
const qaTitle = document.getElementById('qaTitle');
const qaDateKhmer = document.getElementById('qaDateKhmer');
const qaProductSelect = document.getElementById('qaProductSelect');
const qaProductInput = document.getElementById('qaProductInput');
const qaPriceInput = document.getElementById('qaPriceInput');
const qaCurrKhr = document.getElementById('qaCurrKhr');
const qaCurrUsd = document.getElementById('qaCurrUsd');
const qaPricePresets = document.getElementById('qaPricePresets');
const qaUsdPreview = document.getElementById('qaUsdPreview');
const qaNoteInput = document.getElementById('qaNoteInput');

const qaState = {
  day: 1,
  currency: 'KHR'
};

function qaRefreshHeader() {
  const dayKey = String(qaState.day).padStart(2, '0');
  const mm = String(state.month).padStart(2, '0');
  qaTitle.textContent = `${dayKey}-${mm}-${state.year}`;
  qaDateKhmer.textContent = `ថ្ងៃទី ${toKhmerDigits(dayKey)} ខែ ${KHMER_MONTHS[state.month - 1]}`;
}

function qaRefreshCurrencyUI() {
  qaCurrKhr.classList.toggle('active', qaState.currency === 'KHR');
  qaCurrUsd.classList.toggle('active', qaState.currency === 'USD');
  qaPriceInput.placeholder = qaState.currency === 'KHR' ? '60000' : '5.00';

  const presets = qaState.currency === 'KHR'
    ? [10000, 20000, 40000, 50000, 60000]
    : [2.5, 5, 10, 20, 50];
  qaPricePresets.innerHTML = '';
  for (const val of presets) {
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'qa-preset-btn';
    btn.textContent = qaState.currency === 'KHR' ? val.toLocaleString('en-US') : `$${val}`;
    btn.addEventListener('click', () => {
      qaPriceInput.value = val;
      qaRefreshUsdPreview();
    });
    qaPricePresets.appendChild(btn);
  }
  qaRefreshUsdPreview();
}

function qaRefreshUsdPreview() {
  const amt = parseFloat(qaPriceInput.value) || 0;
  const usd = computeUsd({ amount: amt, currency: qaState.currency });
  qaUsdPreview.textContent = formatUsd(usd);
}

function qaRenderProductDropdown() {
  if (!qaProductSelect) return;
  qaProductSelect.innerHTML = '';
  const placeholder = document.createElement('option');
  placeholder.value = '';
  placeholder.textContent = '-- Select Product (ជ្រើសរើសទំនិញ) --';
  qaProductSelect.appendChild(placeholder);

  for (const name of allSuggestionsList) {
    const opt = document.createElement('option');
    opt.value = name;
    opt.textContent = name;
    qaProductSelect.appendChild(opt);
  }
  qaProductSelect.value = '';
}

function openQuickAddSheet(dayKey = null) {
  const daysInMonth = new Date(state.year, state.month, 0).getDate();
  const initialDay = dayKey
    ? parseInt(dayKey, 10)
    : state.selectedDay
      ? parseInt(state.selectedDay, 10)
      : Math.min(new Date().getDate(), daysInMonth);
  qaState.day = Math.max(1, Math.min(initialDay, daysInMonth));
  qaState.currency = state.settings.defaultCurrency || 'KHR';

  qaProductInput.value = '';
  qaPriceInput.value = '';
  qaNoteInput.value = '';
  qaRefreshHeader();
  qaRenderProductDropdown();
  qaRefreshCurrencyUI();
  quickAddSheet.classList.remove('hidden');
}

function closeQuickAddSheet() {
  quickAddSheet.classList.add('hidden');
}

function qaCommitItem(keepOpen) {
  const product = qaProductInput.value.trim();
  const amount = parseFloat(qaPriceInput.value);
  const note = qaNoteInput.value.trim();
  if (!product && (isNaN(amount) || amount === 0)) {
    showToast('Please select a product or enter price', 'error');
    return;
  }

  const dayKey = String(qaState.day).padStart(2, '0');
  if (!state.days[dayKey]) state.days[dayKey] = [];
  state.days[dayKey].push({
    id: makeId(),
    product: product || '(Unnamed)',
    amount: isNaN(amount) ? 0 : amount,
    currency: qaState.currency,
    note
  });

  if (isMobileViewport() && state.selectedDay !== null) {
    state.selectedDay = dayKey;
  }
  renderAll();
  scheduleSave();

  if (keepOpen) {
    qaProductInput.value = '';
    qaPriceInput.value = '';
    qaNoteInput.value = '';
    qaRenderProductDropdown();
    qaRefreshUsdPreview();
    showToast(`Added to ${dayKey}-${String(state.month).padStart(2, '0')}!`, 'success');
  } else {
    closeQuickAddSheet();
    showToast(`Saved item to ${dayKey}-${String(state.month).padStart(2, '0')}!`, 'success');
  }
}

if (mBtnQuickAdd) mBtnQuickAdd.addEventListener('click', () => openQuickAddSheet());
document.getElementById('qaClose').addEventListener('click', closeQuickAddSheet);
quickAddSheet.querySelector('.modal-backdrop').addEventListener('click', closeQuickAddSheet);
document.getElementById('qaPrevDay').addEventListener('click', () => {
  if (qaState.day > 1) {
    qaState.day -= 1;
    qaRefreshHeader();
  }
});
document.getElementById('qaNextDay').addEventListener('click', () => {
  const maxD = new Date(state.year, state.month, 0).getDate();
  if (qaState.day < maxD) {
    qaState.day += 1;
    qaRefreshHeader();
  }
});
qaCurrKhr.addEventListener('click', () => {
  qaState.currency = 'KHR';
  qaRefreshCurrencyUI();
});
qaCurrUsd.addEventListener('click', () => {
  qaState.currency = 'USD';
  qaRefreshCurrencyUI();
});
qaPriceInput.addEventListener('input', qaRefreshUsdPreview);
if (qaProductSelect) {
  qaProductSelect.addEventListener('change', () => {
    if (qaProductSelect.value) {
      qaProductInput.value = qaProductSelect.value;
      qaPriceInput.focus();
    }
  });
}
qaProductInput.addEventListener('input', () => {
  if (qaProductSelect && !allSuggestionsList.includes(qaProductInput.value.trim())) {
    qaProductSelect.value = '';
  }
});
document.getElementById('qaSaveNext').addEventListener('click', () => qaCommitItem(true));
document.getElementById('qaSaveClose').addEventListener('click', () => qaCommitItem(false));

if (mBtnExcel) {
  mBtnExcel.addEventListener('click', () => document.getElementById('btnDownload').click());
}
if (mBtnPdf) {
  mBtnPdf.addEventListener('click', openPdfPreview);
}
if (mBtnSettings) {
  mBtnSettings.addEventListener('click', openSettings);
}
if (mBtnFilter) {
  mBtnFilter.addEventListener('click', () => {
    if (state.filterMode === 'filled' && state.selectedDay === null) {
      state.filterMode = 'all';
      state.selectedDay = String(new Date().getDate()).padStart(2, '0');
      mBtnFilter.classList.remove('m-bar-active');
      if (mBtnFilterLabel) mBtnFilterLabel.textContent = 'Filled';
    } else {
      state.filterMode = 'filled';
      state.selectedDay = null;
      mBtnFilter.classList.add('m-bar-active');
      if (mBtnFilterLabel) mBtnFilterLabel.textContent = 'Today';
    }
    renderAll();
  });
}

// Boot
(async function boot() {
  initSelectors();
  if (isMobileViewport()) {
    state.selectedDay = String(new Date().getDate()).padStart(2, '0');
  }
  await detectBackendMode();
  await loadSuggestions();
  await loadMonth(state.year, state.month);
})();
