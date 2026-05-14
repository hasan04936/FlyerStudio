// ─── CONSTANTS ───────────────────────────────────────
const STORAGE_KEY    = 'growgreen_flyer_studio_pro_v3';
const SESSIONS_KEY   = 'growgreen_sessions_v1';
const FIRST_PAGE_ROWS  = 3;
const OTHER_PAGE_ROWS  = 5;
const FIXED_GRID_COLS  = 3;

// ─── STATE ─────────────────────────────────────────
let autosaveEnabled = true;
let bannerImage = "";
let flyerItems = [];
let tempItemImage = "";
let selectedEditIndex = null;
let pyBackend = null;
let currentSessionName = null;
let backendSessions = null;
let canvasMode = 'catalog';
let singleFlyerImage = '';
let singleFlyerBgImage = '';

// ─── PYQT BRIDGE ─────────────────────────────────────
if (typeof qt !== 'undefined') {
  new QWebChannel(qt.webChannelTransport, function(channel) {
    pyBackend = channel.objects.backend;

    // Listen for Excel Drops
    pyBackend.excel_data_parsed.connect(function(jsonString) {
      try {
        const newItems = JSON.parse(jsonString);
        if (!newItems.length) { notify('No valid products found in the Excel file.', 'error'); return; }
        newItems.forEach(item => {
          flyerItems.push(item);
          pyBackend.save_new_product(JSON.stringify(item));
          database.push({ id: item.id, name_en: item.name_en, name_ar: item.name_ar, sku: item.id, volumes: [item.vol], image_url: item.image, new_price: item.new_price, old_price: item.old_price, offer_label: item.offer_label, badge_text: item.badge_text });
        });
        updateItemsUI();
        renderPages();
        saveStudioState();
        notify(`Imported ${newItems.length} products from Excel.`, 'success');
      } catch(err) { notify('Failed to parse Excel data.', 'error'); }
    });

    // Listen for AI Background Removal Success
    if (typeof pyBackend.bg_removed_success !== 'undefined') {
      pyBackend.bg_removed_success.connect(function(base64img) {
          tempItemImage = base64img;
          document.getElementById('selImg').value = tempItemImage;
          document.getElementById('btn-remove-bg').innerText = 'Remove BG';

          if (selectedEditIndex !== null && flyerItems[selectedEditIndex]) {
             flyerItems[selectedEditIndex].image = tempItemImage;
             renderPages();
          }
          notify("Background removed successfully!", "success");
      });
    }

    if (typeof pyBackend.export_finished !== 'undefined') {
      pyBackend.export_finished.connect(function(type, ok, message) {
        if (ok) notify(`${type} saved: ${message}`, 'success');
        else notify(`${type} export: ${message}`, message === 'Save cancelled.' ? 'info' : 'error');
      });
    }

    if (typeof pyBackend.backend_notice !== 'undefined') {
      pyBackend.backend_notice.connect(function(type, message) {
        notify(message, type || 'info');
      });
    }

    if (typeof pyBackend.sessions_loaded !== 'undefined') {
      pyBackend.sessions_loaded.connect(function(jsonString) {
        try {
          backendSessions = JSON.parse(jsonString) || {};
          renderSessionsList();
        } catch(e) {
          backendSessions = {};
        }
      });
    }

    if (typeof pyBackend.session_loaded !== 'undefined') {
      pyBackend.session_loaded.connect(function(name, stateJson) {
        try {
          applyState(JSON.parse(stateJson));
          currentSessionName = name;
          renderSessionsList();
          notify(`Session "${name}" loaded.`, 'success');
        } catch(e) {
          notify('Failed to load session data.', 'error');
        }
      });
    }

    if (typeof pyBackend.session_operation_finished !== 'undefined') {
      pyBackend.session_operation_finished.connect(function(operation, ok, name, message) {
        if (ok && operation === 'save') currentSessionName = name;
        if (ok && operation === 'delete' && currentSessionName === name) currentSessionName = null;
        renderSessionsList();
        notify(message, ok ? 'success' : 'error');
      });
    }

    if (typeof pyBackend.list_sessions !== 'undefined') {
      pyBackend.list_sessions();
    }
  });
}

// ─── DATABASE ─────────────────────────────────────────
function safeParseProducts() {
  const node = document.getElementById('products-data');
  if (!node) return [];
  try {
    const parsed = JSON.parse(node.textContent);
    return Array.isArray(parsed) ? parsed : [];
  } catch(e) { return []; }
}
const database = safeParseProducts();

// ─── PANEL SWITCHING ──────────────────────────────────
function switchPanel(name) {
  canvasMode = name === 'single' ? 'single' : 'catalog';
  document.querySelectorAll('.panel-section').forEach(s => s.classList.remove('active'));
  document.querySelectorAll('.rail-btn').forEach(b => b.classList.remove('active'));
  const sec = document.getElementById('section-' + name);
  const btn = document.getElementById('rail-' + name);
  if (sec) sec.classList.add('active');
  if (btn) btn.classList.add('active');
  renderPages();
}

function switchTray(name) {
  document.querySelectorAll('.tray-pane').forEach(p => p.classList.remove('active'));
  document.querySelectorAll('.tray-tab').forEach(t => t.classList.remove('active'));
  document.getElementById('tray-pane-' + name).classList.add('active');
  document.getElementById('tab-' + name).classList.add('active');
}

function adjustZoom(delta, mode) {
  const slider = document.getElementById('previewZoom');
  let val = parseInt(slider.value, 10);
  if (mode === 'fit') { val = 78; }
  else { val = Math.max(45, Math.min(100, val + delta)); }
  slider.value = val;
  updateTypography();
}

function notify(msg, type = 'info') {
  const c = document.getElementById('notif-container');
  const el = document.createElement('div');
  el.className = 'notif ' + type;
  el.textContent = msg;
  c.appendChild(el);
  setTimeout(() => { el.style.opacity = '0'; el.style.transition = 'opacity 0.3s'; setTimeout(() => el.remove(), 300); }, 3200);
}

function openModal(id) { document.getElementById(id).classList.add('visible'); }
function closeModal(id) { document.getElementById(id).classList.remove('visible'); }

function openDbManager() {
    const list = document.getElementById('db-manager-list');
    if (!database.length) {
        list.innerHTML = '<div style="padding:20px;text-align:center;color:var(--text-muted);">Database is empty.</div>';
    } else {
        const reversedDb = [...database].reverse();
        list.innerHTML = reversedDb.map(p => `
            <div style="display:flex; justify-content:space-between; align-items:center; padding:10px; background:var(--bg-raised); border:1px solid var(--border-subtle); border-radius:var(--radius-sm);">
                <div style="display:flex; align-items:center; gap:12px;">
                    ${p.image_url ? `<img src="${p.image_url}" style="width:36px; height:36px; border-radius:4px; object-fit:contain; background:white;">` : `<div style="width:36px; height:36px; border-radius:4px; background:var(--bg-overlay);"></div>`}
                    <div>
                        <div style="font-size:12px; font-weight:600; color:var(--text-primary); max-width: 200px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis;">${escapeHTML(p.name_en)}</div>
                        <div style="font-size:10px; color:var(--text-muted);">${escapeHTML(p.name_ar)}</div>
                    </div>
                </div>
                <button class="btn btn-sm btn-danger" onclick="deleteFromDb('${p.id}')">Delete</button>
            </div>
        `).join('');
    }
    openModal('dbManagerModal');
}

function deleteFromDb(id) {
    if(!confirm("Are you sure you want to permanently delete this product?")) return;
    const index = database.findIndex(p => String(p.id) === String(id));
    if (index > -1) database.splice(index, 1);
    if (pyBackend && pyBackend.delete_product) { pyBackend.delete_product(String(id)); }
    openDbManager();
    searchProducts();
    notify("Product deleted from database.", "success");
}

function triggerBgRemoval() {
    if (!tempItemImage) { notify("Please upload an image first.", "error"); return; }
    if (pyBackend && pyBackend.remove_background) {
        notify("Removing background... Please wait.", "info");
        document.getElementById('btn-remove-bg').innerText = 'Processing...';
        pyBackend.remove_background(tempItemImage);

        setTimeout(() => {
            if (document.getElementById('btn-remove-bg').innerText.includes('Processing')) {
                document.getElementById('btn-remove-bg').innerText = 'Remove BG';
            }
        }, 15000);
    } else {
        notify("AI function not available in this build.", "error");
    }
}

// ─── SESSIONS ─────────────────────────────────────────
function getSessions() {
  try { return JSON.parse(localStorage.getItem(SESSIONS_KEY)) || {}; }
  catch(e) { return {}; }
}
function saveSessions(sessions) {
  localStorage.setItem(SESSIONS_KEY, JSON.stringify(sessions));
}

function saveNewSession() {
  const nameInput = document.getElementById('newSessionName');
  const name = nameInput.value.trim();
  if (!name) { notify('Please enter a session name.', 'error'); return; }
  if (pyBackend && pyBackend.save_session) {
    pyBackend.save_session(name, JSON.stringify(getStudioState()), flyerItems.length);
    nameInput.value = '';
    return;
  }
  const sessions = getSessions();
  sessions[name] = { state: getStudioState(), savedAt: new Date().toISOString(), itemCount: flyerItems.length };
  saveSessions(sessions);
  currentSessionName = name;
  nameInput.value = '';
  renderSessionsList();
  notify(`Session "${name}" saved.`, 'success');
}

function loadSession(name) {
  if (pyBackend && pyBackend.load_session) {
    pyBackend.load_session(name);
    return;
  }
  const sessions = getSessions();
  const s = sessions[name];
  if (!s) return;
  applyState(s.state);
  currentSessionName = name;
  renderSessionsList();
  notify(`Session "${name}" loaded.`, 'success');
}

function deleteSession(name) {
  if (pyBackend && pyBackend.delete_session) {
    pyBackend.delete_session(name);
    return;
  }
  const sessions = getSessions();
  delete sessions[name];
  saveSessions(sessions);
  if (currentSessionName === name) currentSessionName = null;
  renderSessionsList();
  notify(`Session "${name}" deleted.`);
}

function renderSessionsList() {
  const sessions = backendSessions || getSessions();
  const container = document.getElementById('sessions-list');
  const names = Object.keys(sessions);
  if (!names.length) {
    container.innerHTML = '<p style="font-size:10px;color:var(--text-muted);text-align:center;padding:12px 0;">No saved sessions yet.</p>';
    return;
  }
  container.innerHTML = names.map(name => {
    const s = sessions[name];
    const date = s.savedAt ? new Date(s.savedAt).toLocaleDateString('en-GB', {day:'numeric',month:'short',year:'numeric'}) : '';
    const isCur = name === currentSessionName;
    return `
      <div class="session-card ${isCur ? 'active-session' : ''}">
        <div class="session-name">${escapeHTML(name)}</div>
        <div class="session-meta">${s.itemCount || 0} items · ${date}</div>
        <div class="session-actions">
          <button class="session-action-btn" onclick="loadSession('${escapeHTML(name)}')">Load</button>
          <button class="session-action-btn del" onclick="deleteSession('${escapeHTML(name)}')">Delete</button>
        </div>
      </div>
    `;
  }).join('');
}

// ─── DESIGN UPDATE ────────────────────────────────────
function updateDesign() {
  const r = document.documentElement.style;
  r.setProperty('--theme-color', document.getElementById('themeColor').value);
  r.setProperty('--theme-dark', document.getElementById('themeDarkColor').value);
  r.setProperty('--price-color', document.getElementById('priceColor').value);
  r.setProperty('--card-text-color', document.getElementById('cardTextColor').value);
  r.setProperty('--banner-text-color', document.getElementById('bannerTextColor').value);
  r.setProperty('--hf-text-color', document.getElementById('hfTextColor').value);
  r.setProperty('--gold-start', document.getElementById('goldStartColor').value);
  r.setProperty('--gold-end', document.getElementById('goldEndColor').value);
  r.setProperty('--flyer-font', document.getElementById('fontFamily').value);
  updateTypography(false);
}

function syncRangeValue(sliderId, labelId, suffix, transform) {
  suffix = suffix || 'px';
  transform = transform || (v => v);
  const value = transform(document.getElementById(sliderId).value);
  document.getElementById(labelId).innerText = `${value}${suffix}`;
}

function getControlValue(id, fallback = '') {
  const node = document.getElementById(id);
  return node ? node.value : fallback;
}

function cleanShapeValue(id, allowed, fallback) {
  const raw = getControlValue(id, fallback);
  return allowed.includes(raw) ? raw : fallback;
}

function resolveJsPDFClass() {
  return (window.jspdf && window.jspdf.jsPDF) || window.jsPDF || null;
}

function formatPrice(value) {
  const raw = String(value ?? '').trim();
  if (!raw) return '';
  const normalized = raw.replace(/,/g, '');
  if (!/^-?\d+(\.\d+)?$/.test(normalized)) return raw;
  const numeric = Number(normalized);
  if (!Number.isFinite(numeric)) return raw;
  if (Number.isInteger(numeric)) return String(numeric);
  return normalized.replace(/(\.\d*?[1-9])0+$/, '$1').replace(/\.0+$/, '');
}

function updateTypography(shouldPersist) {
  if (shouldPersist === undefined) shouldPersist = true;
  const root = document.documentElement.style;
  const value = (id) => document.getElementById(id).value;

  document.getElementById('gridCols').value = FIXED_GRID_COLS;
  document.getElementById('valGridCols').innerText = FIXED_GRID_COLS;

  syncRangeValue('sizeBanner', 'valBanner');
  syncRangeValue('sizeHF', 'valHF');
  syncRangeValue('sizePrice', 'valPrice');
  syncRangeValue('sizeOldPrice', 'valOldPrice');
  syncRangeValue('sizeEn', 'valEn');
  syncRangeValue('sizeAr', 'valAr');
  syncRangeValue('sizeWeight', 'valWeight');
  syncRangeValue('sizeBadge', 'valBadge');
  syncRangeValue('cardHeight', 'valCardHeight');
  syncRangeValue('cardRadius', 'valCardRadius');
  syncRangeValue('gapX', 'valGapX');
  syncRangeValue('gapY', 'valGapY');
  syncRangeValue('pagePadding', 'valPagePad');
  syncRangeValue('waveHeight', 'valWaveHeight');
  syncRangeValue('weightWidth', 'valWeightWidth');
  syncRangeValue('weightHeight', 'valWeightHeight');
  syncRangeValue('pricePanelHeight', 'valPricePanelHeight');
  syncRangeValue('pricePanelTop', 'valPriceTop');
  syncRangeValue('oldPriceTop', 'valOldPriceTop');
  syncRangeValue('titleBottom', 'valTitleBottom');
  syncRangeValue('badgeWidth', 'valBadgeWidth');
  syncRangeValue('badgeHeight', 'valBadgeHeight');
  syncRangeValue('badgeRadius', 'valBadgeRadius');
  syncRangeValue('headerHeight', 'valHeaderHeight');
  syncRangeValue('footerHeight', 'valFooterHeight');

  document.getElementById('valPricePanelWidth').innerText = `${value('pricePanelWidth')}%`;
  document.getElementById('valPreviewZoom').innerText = `${value('previewZoom')}%`;
  document.getElementById('valBannerHeight').innerText = `${value('bannerHeight')}%`;
  document.getElementById('valItemImageScale').innerText = `${value('itemImageScale')}%`;
  document.getElementById('valItemImageX').innerText = `${value('itemImageX')}px`;
  document.getElementById('valItemImageY').innerText = `${value('itemImageY')}px`;
  document.getElementById('zoomDisplay').innerText = `${value('previewZoom')}%`;

  root.setProperty('--fs-banner', `${value('sizeBanner')}px`);
  root.setProperty('--fs-header', `${value('sizeHF')}px`);
  root.setProperty('--fs-footer', `${Math.max(9, value('sizeHF') - 4)}px`);
  root.setProperty('--fs-price', `${value('sizePrice')}px`);
  root.setProperty('--fs-old-price', `${value('sizeOldPrice')}px`);
  root.setProperty('--fs-title-en', `${value('sizeEn')}px`);
  root.setProperty('--fs-title-ar', `${value('sizeAr')}px`);
  root.setProperty('--fs-weight', `${value('sizeWeight')}px`);
  root.setProperty('--fs-badge', `${value('sizeBadge')}px`);
  root.setProperty('--grid-cols', FIXED_GRID_COLS);
  root.setProperty('--grid-gap-x', `${value('gapX')}px`);
  root.setProperty('--grid-gap-y', `${value('gapY')}px`);
  root.setProperty('--card-height', `${value('cardHeight')}px`);
  root.setProperty('--card-radius', `${value('cardRadius')}px`);
  root.setProperty('--page-padding-x', `${value('pagePadding')}px`);
  root.setProperty('--page-padding-top', `${value('pagePadding')}px`);
  root.setProperty('--page-padding-bottom', `${parseInt(value('footerHeight'), 10) + 18}px`);
  root.setProperty('--wave-height', `${value('waveHeight')}px`);
  root.setProperty('--weight-badge-width', `${value('weightWidth')}px`);
  root.setProperty('--weight-badge-height', `${value('weightHeight')}px`);
  root.setProperty('--price-panel-width', `${value('pricePanelWidth')}%`);
  root.setProperty('--price-panel-height', `${value('pricePanelHeight')}px`);
  root.setProperty('--price-panel-top', `${value('pricePanelTop')}px`);
  root.setProperty('--old-price-top', `${value('oldPriceTop')}px`);
  root.setProperty('--title-block-bottom', `${value('titleBottom')}px`);
  root.setProperty('--bottom-badge-width', `${value('badgeWidth')}px`);
  root.setProperty('--bottom-badge-height', `${value('badgeHeight')}px`);
  root.setProperty('--bottom-badge-radius', `${value('badgeRadius')}px`);
  root.setProperty('--header-height', `${value('headerHeight')}px`);
  root.setProperty('--footer-height', `${value('footerHeight')}px`);
  root.setProperty('--banner-height', `${value('bannerHeight')}%`);
  root.setProperty('--preview-zoom', `${value('previewZoom') / 100}`);

  renderPages();
  if (shouldPersist) saveStudioState();
}

function loadBanner(event) {
  const file = event.target.files[0];
  if (!file) return;
  const reader = new FileReader();
  reader.onload = e => { bannerImage = e.target.result; renderPages(); saveStudioState(); };
  reader.readAsDataURL(file);
}

function loadProductImage(event) {
  const file = event.target.files[0];
  if (!file) return;
  const reader = new FileReader();
  reader.onload = e => { tempItemImage = e.target.result; document.getElementById('selImg').value = tempItemImage; };
  reader.readAsDataURL(file);
}

function loadSingleFlyerImage(event) {
  const file = event.target.files[0];
  if (!file) return;
  const reader = new FileReader();
  reader.onload = e => { singleFlyerImage = e.target.result; renderPages(); saveStudioState(); };
  reader.readAsDataURL(file);
}

function loadSingleFlyerBg(event) {
  const file = event.target.files[0];
  if (!file) return;
  const reader = new FileReader();
  reader.onload = e => { singleFlyerBgImage = e.target.result; renderPages(); saveStudioState(); };
  reader.readAsDataURL(file);
}

function useFirstFlyerItemForSingle() {
  const item = flyerItems[0];
  if (!item) { notify('Add one product first, then use it for the single flyer.', 'error'); return; }
  document.getElementById('singleProductName').value = item.name_en || '';
  document.getElementById('singleProductSub').value = item.name_ar || item.offer_label || '';
  document.getElementById('singlePrice').value = formatPrice(item.new_price);
  document.getElementById('singleOldPrice').value = formatPrice(item.old_price);
  document.getElementById('singleBadge').value = item.offer_label || item.badge_text || '';
  singleFlyerImage = item.image || '';
  renderPages();
  saveStudioState();
  notify('First product copied to single flyer.', 'success');
}

function searchProducts() {
  const query = document.getElementById('productSearch').value.toLowerCase().trim();
  const box = document.getElementById('searchResults');
  box.innerHTML = '';
  if (query.length < 2 || !database.length) { box.classList.remove('visible'); return; }

  const matches = database.filter(p => {
    return (p.name_en||'').toLowerCase().includes(query) || (p.name_ar||'').includes(query) || (p.sku||'').toLowerCase().includes(query);
  }).slice(0, 12);

  if (!matches.length) {
    box.innerHTML = '<div style="padding:10px 12px;font-size:11px;color:var(--text-muted);">No products found.</div>';
    box.classList.add('visible');
    return;
  }

  box.innerHTML = matches.map(p => `
    <div class="search-result-item" onclick="selectProduct('${p.id}')">
      ${p.image_url
        ? `<img src="${p.image_url}" class="search-result-img">`
        : `<div class="search-result-placeholder"></div>`}
      <div style="min-width:0;">
        <div class="search-result-en">${escapeHTML(p.name_en||'')}</div>
        <div class="search-result-ar">${escapeHTML(p.name_ar||'')}</div>
      </div>
    </div>
  `).join('');
  box.classList.add('visible');
}

document.addEventListener('click', e => {
  if (!e.target.closest('#tray-search-area')) {
    document.getElementById('searchResults').classList.remove('visible');
  }
});

function selectProduct(id) {
  const p = database.find(item => String(item.id) === String(id));
  if (!p) return;
  document.getElementById('searchResults').classList.remove('visible');
  document.getElementById('productSearch').value = '';

  const newItem = {
    id: `auto-${Date.now()}`,
    name_en: p.name_en || '',
    name_ar: p.name_ar || '',
    image: p.image_url || '',
    old_price: p.old_price || '',
    new_price: p.new_price || '',
    offer_label: p.offer_label || (p.volumes && p.volumes.length ? p.volumes[0] : ''),
    vol: p.volumes && p.volumes.length ? p.volumes[0] : '',
    badge_text: p.badge_text || '',
    image_scale: p.image_scale || 1,
    image_x: p.image_x || 0,
    image_y: p.image_y || 0
  };

  flyerItems.push(newItem);
  updateItemsUI();
  renderPages();
  saveStudioState();
  switchTray('items');
  notify(`"${p.name_en}" added to flyer.`, 'success');
}

function prepareManualForm() {
  document.getElementById('selId').value = '';
  document.getElementById('selNameAr').value = '';
  document.getElementById('selImg').value = '';
  document.getElementById('manualNameEn').value = '';
  document.getElementById('manualNameAr').value = '';
  document.getElementById('offerLabel').value = '';
  document.getElementById('badgeText').value = '';
  document.getElementById('oldPrice').value = '';
  document.getElementById('offerPrice').value = '';
  document.getElementById('itemImageScale').value = 100;
  document.getElementById('itemImageX').value = 0;
  document.getElementById('itemImageY').value = 0;
  syncManualPreview();
}

function syncManualPreview() {
  document.getElementById('valItemImageScale').innerText = `${document.getElementById('itemImageScale').value}%`;
  document.getElementById('valItemImageX').innerText = `${document.getElementById('itemImageX').value}px`;
  document.getElementById('valItemImageY').innerText = `${document.getElementById('itemImageY').value}px`;

  if (selectedEditIndex !== null && flyerItems[selectedEditIndex]) {
      const item = flyerItems[selectedEditIndex];
      item.image_scale = parseInt(document.getElementById('itemImageScale').value, 10) / 100;
      item.image_x = parseInt(document.getElementById('itemImageX').value, 10);
      item.image_y = parseInt(document.getElementById('itemImageY').value, 10);

      item.name_en = document.getElementById('manualNameEn').value;
      item.name_ar = document.getElementById('manualNameAr').value;
      item.offer_label = document.getElementById('offerLabel').value;
      item.badge_text = document.getElementById('badgeText').value;
      item.old_price = document.getElementById('oldPrice').value;
      item.new_price = document.getElementById('offerPrice').value;

      const volSelect = document.getElementById('selVolume');
      item.vol = volSelect ? volSelect.value : '';

      renderPages();
  }
}

function cancelEdit() {
  selectedEditIndex = null;
  tempItemImage = '';
  document.getElementById('editingBanner').style.display = 'none';
  document.getElementById('cancelEditBtn').style.display = 'none';
  prepareManualForm();
  renderPages();
}

function readItemForm() {
  const newP = document.getElementById('offerPrice').value;
  if (!newP) { notify('Please enter an Offer Price.', 'error'); return null; }
  const offerLabel = document.getElementById('offerLabel').value.trim();
  const volumeVal = document.getElementById('selVolume').value;
  return {
    id: document.getElementById('selId').value || `manual-${Date.now()}`,
    name_en: document.getElementById('manualNameEn').value.trim() || 'PRODUCT NAME',
    name_ar: document.getElementById('manualNameAr').value.trim() || 'اسم المنتج',
    image: document.getElementById('selImg').value || tempItemImage || '',
    old_price: document.getElementById('oldPrice').value ? formatPrice(document.getElementById('oldPrice').value) : '',
    new_price: formatPrice(newP),
    offer_label: offerLabel || volumeVal || '',
    vol: volumeVal || '',
    badge_text: document.getElementById('badgeText').value.trim(),
    image_scale: parseInt(document.getElementById('itemImageScale').value, 10) / 100,
    image_x: parseInt(document.getElementById('itemImageX').value, 10),
    image_y: parseInt(document.getElementById('itemImageY').value, 10)
  };
}

function addToFlyer() {
  const item = readItemForm();
  if (!item) return;

  if (selectedEditIndex !== null) {
    flyerItems[selectedEditIndex] = item;
    notify(`"${item.name_en}" updated.`, 'success');
    selectedEditIndex = null;
    document.getElementById('editingBanner').style.display = 'none';
    document.getElementById('cancelEditBtn').style.display = 'none';

    if (pyBackend && String(item.id).startsWith('manual-')) {
      pyBackend.save_new_product(JSON.stringify(item));
      const dbIndex = database.findIndex(p => String(p.id) === String(item.id));
      if (dbIndex > -1) {
          database[dbIndex] = { id: item.id, name_en: item.name_en, name_ar: item.name_ar, sku: `MANUAL-${item.id}`, volumes: [item.vol], image_url: item.image, new_price: item.new_price, old_price: item.old_price, offer_label: item.offer_label, badge_text: item.badge_text, image_scale: item.image_scale, image_x: item.image_x, image_y: item.image_y };
      }
    }
  } else {
    flyerItems.push(item);
    notify(`"${item.name_en}" added to flyer.`, 'success');
    if (pyBackend && String(item.id).startsWith('manual-')) {
      pyBackend.save_new_product(JSON.stringify(item));
      database.push({ id: item.id, name_en: item.name_en, name_ar: item.name_ar, sku: `MANUAL-${item.id}`, volumes: [item.vol], image_url: item.image, new_price: item.new_price, old_price: item.old_price, offer_label: item.offer_label, badge_text: item.badge_text, image_scale: item.image_scale, image_x: item.image_x, image_y: item.image_y });
    }
  }

  tempItemImage = '';
  prepareManualForm();
  updateItemsUI();
  renderPages();
  saveStudioState();
  switchTray('items');
}

function editFlyerItem(index) {
  const item = flyerItems[index];
  if (!item) return;
  selectedEditIndex = index;

  document.getElementById('selId').value = item.id || '';
  document.getElementById('manualNameEn').value = item.name_en || '';
  document.getElementById('manualNameAr').value = item.name_ar || '';
  document.getElementById('selImg').value = item.image || '';
  document.getElementById('offerLabel').value = item.offer_label || '';
  document.getElementById('badgeText').value = item.badge_text || '';
  document.getElementById('oldPrice').value = item.old_price || '';
  document.getElementById('offerPrice').value = item.new_price || '';
  document.getElementById('itemImageScale').value = Math.round((item.image_scale || 1) * 100);
  document.getElementById('itemImageX').value = item.image_x || 0;
  document.getElementById('itemImageY').value = item.image_y || 0;
  document.getElementById('selVolume').value = item.vol || '';
  syncManualPreview();
  const banner = document.getElementById('editingBanner');
  banner.textContent = `Editing: ${item.name_en}`;
  banner.style.display = 'block';
  document.getElementById('cancelEditBtn').style.display = '';
  switchTray('manual');
}

function duplicateFlyerItem(index) {
  const item = flyerItems[index];
  if (!item) return;
  flyerItems.splice(index + 1, 0, { ...item, id: `${item.id}-copy-${Date.now()}` });
  updateItemsUI(); renderPages(); saveStudioState();
  notify('Item duplicated.');
}

function moveFlyerItem(index, direction) {
  const newIndex = index + direction;
  if (newIndex < 0 || newIndex >= flyerItems.length) return;
  [flyerItems[index], flyerItems[newIndex]] = [flyerItems[newIndex], flyerItems[index]];
  updateItemsUI(); renderPages(); saveStudioState();
}

function removeFlyerItem(index) {
  const name = flyerItems[index]?.name_en || 'Item';
  flyerItems.splice(index, 1);
  updateItemsUI(); renderPages(); saveStudioState();
  notify(`"${name}" removed.`);
}

let dragSrcIndex = null;

function updateItemsUI() {
  const count = flyerItems.length;
  document.getElementById('tray-item-count').textContent = `(${count})`;
  document.getElementById('totalItemsStat').textContent = `${count} Items`;

  const list = document.getElementById('flyer-items-list');

  if (!count) {
    list.innerHTML = `
      <div class="empty-tray">
        <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5"><rect x="3" y="3" width="7" height="7"/><rect x="14" y="3" width="7" height="7"/><rect x="14" y="14" width="7" height="7"/><rect x="3" y="14" width="7" height="7"/></svg>
        <h3>No Items Yet</h3>
        <p>Search the database or use Manual Builder to add products</p>
      </div>`;
    return;
  }

  list.innerHTML = flyerItems.map((item, i) => `
    <div class="item-card" draggable="true" data-index="${i}"
      ondragstart="onDragStart(event,${i})"
      ondragover="onDragOver(event,${i})"
      ondrop="onDrop(event,${i})"
      ondragleave="onDragLeave(event)"
      ondragend="onDragEnd(event)">
      <div class="item-card-top">
        <span class="item-drag-handle" title="Drag to reorder">⠿</span>
        <div class="item-thumb">
          ${item.image
            ? `<img src="${item.image}" alt="">`
            : `<span class="item-thumb-placeholder">IMG</span>`}
        </div>
        <div class="item-info">
          <div class="item-name">${escapeHTML(item.name_en)}</div>
          <div class="item-price">SAR ${formatPrice(item.new_price)}</div>
          <div class="item-sub">${escapeHTML(item.offer_label || item.vol || '')}</div>
        </div>
      </div>
      <div class="item-actions">
        <button class="item-btn up" onclick="moveFlyerItem(${i},-1)" title="Move Up">↑</button>
        <button class="item-btn down" onclick="moveFlyerItem(${i},1)" title="Move Down">↓</button>
        <button class="item-btn" onclick="editFlyerItem(${i})">Edit</button>
        <button class="item-btn" onclick="duplicateFlyerItem(${i})">Copy</button>
        <button class="item-btn del" onclick="removeFlyerItem(${i})">Del</button>
      </div>
    </div>
  `).join('');
}

function onDragStart(e, index) {
  dragSrcIndex = index;
  e.target.classList.add('dragging');
  e.dataTransfer.effectAllowed = 'move';
}
function onDragOver(e, index) {
  e.preventDefault();
  e.dataTransfer.dropEffect = 'move';
  document.querySelectorAll('.item-card').forEach(c => c.classList.remove('drag-over'));
  e.currentTarget.classList.add('drag-over');
}
function onDragLeave(e) { e.currentTarget.classList.remove('drag-over'); }
function onDrop(e, targetIndex) {
  e.preventDefault();
  if (dragSrcIndex === null || dragSrcIndex === targetIndex) return;
  const moved = flyerItems.splice(dragSrcIndex, 1)[0];
  flyerItems.splice(targetIndex, 0, moved);
  dragSrcIndex = null;
  updateItemsUI(); renderPages(); saveStudioState();
}
function onDragEnd(e) {
  e.target.classList.remove('dragging');
  document.querySelectorAll('.item-card').forEach(c => c.classList.remove('drag-over'));
  dragSrcIndex = null;
}

function escapeHTML(str) {
  return String(str || '')
    .replace(/&/g, '&amp;').replace(/</g, '&lt;')
    .replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}

function formatDate(dateStr) {
  if (!dateStr) return "";
  return new Date(dateStr).toLocaleDateString('en-GB', { day:'numeric', month:'short', year:'numeric' }).toUpperCase();
}

function createTitleShapeSVG() {
  const shape = cleanShapeValue('titleShape', ['wave', 'curve', 'solid', 'swoosh', 'diagonal', 'double', 'none'], 'wave');
  if (shape === 'none') return '';
  if (shape === 'solid') return '<div class="bottom-shape bottom-shape-solid" aria-hidden="true"></div>';
  if (shape === 'diagonal') return '<div class="bottom-shape bottom-shape-diagonal" aria-hidden="true"></div>';
  if (shape === 'double') {
    return `<svg class="bottom-shape bottom-shape-double" viewBox="0 0 1000 140" preserveAspectRatio="none" aria-hidden="true">
    <path d="M0,76 C220,38 358,112 548,78 C706,50 826,78 1000,34 L1000,140 L0,140 Z" fill="var(--gold-start)"></path>
    <path d="M0,96 C220,58 368,124 552,94 C712,68 838,92 1000,52 L1000,140 L0,140 Z" fill="var(--theme-dark)"></path>
  </svg>`;
  }
  if (shape === 'swoosh') {
    return `<svg class="bottom-shape bottom-shape-swoosh" viewBox="0 0 1000 140" preserveAspectRatio="none" aria-hidden="true">
    <path d="M0,118 C220,42 422,50 608,82 C760,108 890,112 1000,76 L1000,140 L0,140 Z" fill="var(--gold-start)"></path>
    <path d="M0,130 C224,58 418,68 610,96 C768,120 896,126 1000,92 L1000,140 L0,140 Z" fill="var(--theme-dark)"></path>
  </svg>`;
  }
  if (shape === 'curve') {
    return `<svg class="bottom-shape bottom-shape-curve" viewBox="0 0 1000 140" preserveAspectRatio="none" aria-hidden="true">
    <path d="M0,88 C205,130 364,40 542,84 C697,122 823,92 1000,42 L1000,140 L0,140 Z" fill="var(--gold-start)"></path>
    <path d="M0,102 C205,136 374,56 548,92 C705,125 828,104 1000,58 L1000,140 L0,140 Z" fill="var(--theme-dark)"></path>
  </svg>`;
  }
  return `<svg class="bottom-shape bottom-shape-wave" viewBox="0 0 1000 140" preserveAspectRatio="none" aria-hidden="true">
    <path d="M0,116 C120,74 210,116 334,108 C472,98 621,36 736,42 C839,47 911,108 1000,94 L1000,140 L0,140 Z" fill="var(--gold-start)"></path>
    <path d="M0,110 C118,71 217,116 342,105 C486,93 617,28 744,38 C855,46 925,104 1000,88 L1000,140 L0,140 Z" fill="var(--theme-dark)"></path>
  </svg>`;
}

function createCardHTML(item, cardScale, slotHeight) {
  const imageBlock = item.image
    ? `<img src="${item.image}" alt="${escapeHTML(item.name_en)}" style="--image-scale:${item.image_scale||1}; --image-x:${item.image_x||0}px; --image-y:${item.image_y||0}px;">`
    : '<div class="product-placeholder">No Image</div>';
  const priceShape = cleanShapeValue('priceShape', ['rounded', 'tag', 'pill', 'block', 'circle', 'hex', 'cut', 'none'], 'rounded');
  const weightShape = cleanShapeValue('weightShape', ['ribbon', 'pill', 'ticket', 'circle', 'corner', 'fold', 'slant', 'none'], 'ribbon');
  const oldPriceHtml = item.old_price ? `<div class="old-price">SAR ${escapeHTML(formatPrice(item.old_price))}</div>` : '';

  const pagePadding = parseInt(document.getElementById('pagePadding').value, 10);
  const gapX = parseInt(document.getElementById('gapX').value, 10);
  const colWidth = (794 - (pagePadding * 2) - (gapX * (FIXED_GRID_COLS - 1))) / FIXED_GRID_COLS;
  const cardHeightSetting = parseInt(document.getElementById('cardHeight').value, 10);
  const cardWidthRender = colWidth / cardScale;

  const weightText = (item.offer_label || item.vol || '').trim();
  const weightHtml = weightText ? `<div class="weight-badge shape-${weightShape}">${escapeHTML(weightText)}</div>` : '';
  const badgeText = (item.badge_text || '').trim();
  const badgeHtml = badgeText ? `<div class="bottom-badge">${escapeHTML(badgeText)}</div>` : '';
  const enLen = String(item.name_en || '').length;
  const arLen = String(item.name_ar || '').length;
  const titleClass = enLen > 28 || arLen > 18 ? ' title-compact' : (enLen > 20 || arLen > 13 ? ' title-balanced' : '');

  return `
    <div class="flyer-card-slot" style="height:${slotHeight}px; display:flex; justify-content:center; align-items:flex-start;">
      <div class="flyer-card" style="width:${cardWidthRender}px; height:${cardHeightSetting}px; transform:scale(${cardScale}); transform-origin:top center;">
        ${weightHtml}
        <div class="price-panel shape-${priceShape}">
          <span class="currency">SAR</span>
          <div class="price-value">${escapeHTML(formatPrice(item.new_price))}</div>
        </div>
        ${oldPriceHtml}
        <div class="product-visual">${imageBlock}</div>
        <div class="title-block${titleClass}">
          <div class="title-en line-clamp-2">${escapeHTML(item.name_en)}</div>
          <div class="title-ar line-clamp-2" dir="rtl">${escapeHTML(item.name_ar)}</div>
        </div>
        ${createTitleShapeSVG()}
        ${badgeHtml}
      </div>
    </div>`;
}

function createHeader(pageNum) {
  return `<div class="header-bar">
    <div class="header-left">
      <h2>${escapeHTML(document.getElementById('headerText').value)}</h2>
      <p>Page ${pageNum}</p>
    </div>
    <h2 class="header-right">${escapeHTML(document.getElementById('headerRightText').value)}</h2>
  </div>`;
}

function createFooter(pageNum, totalPages) {
  return `<div class="footer-bar" style="position:absolute;bottom:0;left:0;right:0;height:var(--footer-height);display:flex;align-items:center;justify-content:space-between;padding:0 32px;font-weight:700;letter-spacing:0.12em;font-size:var(--fs-footer);z-index:20;">
    <span>${escapeHTML(document.getElementById('footerText').value)}</span>
    <span>${pageNum}/${totalPages}</span>
  </div>`;
}

function singleValue(id, fallback = '') {
  return getControlValue(id, fallback).trim() || fallback;
}

function getSingleFlyerImage() {
  return singleFlyerImage || flyerItems[0]?.image || '';
}

function renderSingleFlyer() {
  const captureArea = document.getElementById('pdf-capture-area');
  const template = cleanShapeValue('singleTemplate', ['emerald', 'gold', 'midnight', 'minimal'], 'emerald');
  const size = cleanShapeValue('singleSize', ['status', 'square', 'a4'], 'status');
  const image = getSingleFlyerImage();
  const bgStyle = singleFlyerBgImage ? ` style="--single-bg-image:url('${singleFlyerBgImage}')"` : '';
  const company = singleValue('singleCompany', 'GROW GREEN TRADING CO.');
  const contact = singleValue('singleContact', '+966 000 000 000');
  const email = singleValue('singleEmail', 'sales@example.com');
  const heading = singleValue('singleHeading', 'AVAILABLE NOW');
  const name = singleValue('singleProductName', flyerItems[0]?.name_en || 'PREMIUM PRODUCT');
  const sub = singleValue('singleProductSub', flyerItems[0]?.name_ar || 'New arrival');
  const price = formatPrice(singleValue('singlePrice', flyerItems[0]?.new_price || '45'));
  const oldPrice = formatPrice(singleValue('singleOldPrice', flyerItems[0]?.old_price || ''));
  const badge = singleValue('singleBadge', flyerItems[0]?.offer_label || 'NEW');

  captureArea.innerHTML = `
    <div class="page-shell single-shell single-${size}">
      <div class="single-flyer-page export-page template-${template} size-${size}"${bgStyle}>
        <div class="single-bg-media"></div>
        <div class="single-glow single-glow-a"></div>
        <div class="single-glow single-glow-b"></div>
        <div class="single-topline">
          <div class="single-brand">${escapeHTML(company)}</div>
          <div class="single-tag">${escapeHTML(heading)}</div>
        </div>
        <div class="single-product-wrap">
          ${image ? `<img class="single-product-img" src="${image}" alt="">` : '<div class="single-product-placeholder">PRODUCT IMAGE</div>'}
        </div>
        <div class="single-copy">
          <div class="single-badge">${escapeHTML(badge)}</div>
          <h1>${escapeHTML(name)}</h1>
          <p>${escapeHTML(sub)}</p>
        </div>
        <div class="single-price-card">
          <span>SAR</span>
          <strong>${escapeHTML(price)}</strong>
          ${oldPrice ? `<em>SAR ${escapeHTML(oldPrice)}</em>` : ''}
        </div>
        <div class="single-contact">
          <span>${escapeHTML(contact)}</span>
          <span>${escapeHTML(email)}</span>
        </div>
      </div>
    </div>`;
  document.getElementById('pageCountStat').innerText = 'Single Flyer';
}

function renderPages() {
  if (canvasMode === 'single') {
    renderSingleFlyer();
    return;
  }
  const captureArea = document.getElementById('pdf-capture-area');
  captureArea.innerHTML = '';

  const bannerText = document.getElementById('bannerText').value.trim();
  const bannerSubText = document.getElementById('bannerSubText').value.trim();

  const validDateRaw = document.getElementById('validUntil').value;
  const validDateFormatted = formatDate(validDateRaw);
  const dateLabel = document.getElementById('validUntilLabel').value.trim() || 'VALID UNTIL';

  let countdownHtml = '';
  if (validDateRaw) {
      const targetDate = new Date(validDateRaw);
      targetDate.setHours(23, 59, 59, 999);
      const diffTime = Math.ceil((targetDate - new Date()) / (1000 * 60 * 60 * 24));

      if (diffTime > 0) {
          countdownHtml = `<div style="margin-top:8px; display:inline-block; background:var(--price-color); color:white; font-size:10px; font-weight:800; padding:5px 12px; border-radius:99px; letter-spacing:0.1em; text-transform:uppercase; box-shadow:0 4px 12px rgba(0,0,0,0.4);">⏳ Ends in ${diffTime} Days</div>`;
      } else if (diffTime === 0) {
          countdownHtml = `<div style="margin-top:8px; display:inline-block; background:var(--price-color); color:white; font-size:10px; font-weight:800; padding:5px 12px; border-radius:99px; letter-spacing:0.1em; text-transform:uppercase; box-shadow:0 4px 12px rgba(0,0,0,0.4);">🔥 Ends Today!</div>`;
      }
  }

  if (!flyerItems.length && !bannerImage) {
    captureArea.innerHTML = `
      <div class="page-shell" style="display:flex;align-items:center;justify-content:center;">
        <div class="canvas-empty">
          <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1"><rect x="2" y="2" width="20" height="28" rx="2"/><line x1="6" y1="8" x2="18" y2="8"/><line x1="6" y1="12" x2="18" y2="12"/><line x1="6" y1="16" x2="14" y2="16"/></svg>
          <h3>Premium Flyer Canvas</h3>
          <p>Search products from the database or use the Manual Builder to create your A4 flyer</p>
        </div>
      </div>`;
    document.getElementById('pageCountStat').innerText = '0 Pages';
    return;
  }

  const pagePadding = parseInt(document.getElementById('pagePadding').value, 10);
  const gapY = parseInt(document.getElementById('gapY').value, 10);
  const gapX = parseInt(document.getElementById('gapX').value, 10);
  const headerHeight = parseInt(document.getElementById('headerHeight').value, 10);
  const footerHeight = parseInt(document.getElementById('footerHeight').value, 10);
  const bannerHeight = parseInt(document.getElementById('bannerHeight').value, 10);
  const cardHeight = parseInt(document.getElementById('cardHeight').value, 10);

  const pageHeightPx = 1122;
  const firstPageTopArea = (pageHeightPx * bannerHeight) / 100;
  const usableWithBanner = pageHeightPx - firstPageTopArea - footerHeight - (pagePadding * 2);
  const usableStandard = pageHeightPx - headerHeight - footerHeight - (pagePadding * 2);

  const firstPageRowHeight = Math.max(1, (usableWithBanner - (gapY * (FIRST_PAGE_ROWS - 1))) / FIRST_PAGE_ROWS);
  const otherPageRowHeight = Math.max(1, (usableStandard - (gapY * (OTHER_PAGE_ROWS - 1))) / OTHER_PAGE_ROWS);

  const firstPageScale = Math.min(1.0, firstPageRowHeight / cardHeight);
  const otherPageScale = Math.min(1.0, otherPageRowHeight / cardHeight);

  const itemsPerPage1 = FIRST_PAGE_ROWS * FIXED_GRID_COLS;
  const itemsPerOtherPages = OTHER_PAGE_ROWS * FIXED_GRID_COLS;

  const remainingItems = [...flyerItems];
  const totalPages = Math.max(1,
    flyerItems.length === 0 ? 1 :
    Math.ceil(Math.max(0, flyerItems.length - itemsPerPage1) / Math.max(1, itemsPerOtherPages)) + 1
  );

  let pageNum = 1;
  while (remainingItems.length > 0 || pageNum === 1) {
    const isPage1 = pageNum === 1;
    const limit = isPage1 ? itemsPerPage1 : itemsPerOtherPages;
    const pageItems = remainingItems.splice(0, limit);
    const rowCount = isPage1 ? FIRST_PAGE_ROWS : OTHER_PAGE_ROWS;
    const slotHeight = isPage1 ? firstPageRowHeight : otherPageRowHeight;
    const cardScale = isPage1 ? firstPageScale : otherPageScale;

    let pageHtml = `<div class="page-shell"><div class="a4-page export-page">`;

    if (isPage1 && bannerImage) {
      pageHtml += `
        <div class="hero-banner hero-banner-image-wrap">
          <img src="${bannerImage}" class="hero-banner-image" alt="">
          ${bannerText ? `<div class="hero-banner-copy">
            <h1>${escapeHTML(bannerText)}</h1>
            ${bannerSubText ? `<p>${escapeHTML(bannerSubText)}</p>` : ''}
            ${countdownHtml}
          </div>` : ''}
          ${validDateFormatted ? `<div class="valid-date-pill">
            <span>${escapeHTML(dateLabel)}:</span>
            <strong>${escapeHTML(validDateFormatted)}</strong>
          </div>` : ''}
        </div>`;
    } else if (isPage1) {
      pageHtml += `<div class="hero-banner hero-banner-fallback">
        <h1>${escapeHTML(bannerText || 'SPECIAL OFFERS')}</h1>
        ${bannerSubText ? `<p>${escapeHTML(bannerSubText)}</p>` : ''}
        ${countdownHtml}
      </div>`;
    } else {
      pageHtml += createHeader(pageNum);
    }

    pageHtml += `<div class="flex-1 content-start" style="
      padding-left:var(--page-padding-x);
      padding-right:var(--page-padding-x);
      padding-top:var(--page-padding-top);
      padding-bottom:var(--page-padding-bottom);
      display:grid;
      grid-template-columns:repeat(${FIXED_GRID_COLS},minmax(0,1fr));
      grid-template-rows:repeat(${rowCount},${slotHeight}px);
      gap:${gapY}px ${gapX}px;
      align-content:start;">`;

    pageItems.forEach(item => { pageHtml += createCardHTML(item, cardScale, slotHeight); });

    pageHtml += `</div>`;
    pageHtml += createFooter(pageNum, totalPages);
    pageHtml += `</div></div>`;
    captureArea.innerHTML += pageHtml;

    if (!remainingItems.length) break;
    pageNum += 1;
  }

  document.getElementById('pageCountStat').innerText = `${captureArea.children.length} Pages`;
}

function getStudioState() {
  const val = id => { const el = document.getElementById(id); return el ? el.value : ''; };
  return {
    form: {
      themeColor: val('themeColor'), themeDarkColor: val('themeDarkColor'),
      priceColor: val('priceColor'), cardTextColor: val('cardTextColor'),
      goldStartColor: val('goldStartColor'), goldEndColor: val('goldEndColor'),
      bannerTextColor: val('bannerTextColor'), hfTextColor: val('hfTextColor'),
      fontFamily: val('fontFamily'), previewZoom: val('previewZoom'),
      gridCols: FIXED_GRID_COLS,
      sizeBanner: val('sizeBanner'), sizeHF: val('sizeHF'),
      sizePrice: val('sizePrice'), sizeOldPrice: val('sizeOldPrice'),
      sizeEn: val('sizeEn'), sizeAr: val('sizeAr'),
      sizeWeight: val('sizeWeight'), sizeBadge: val('sizeBadge'),
      cardHeight: val('cardHeight'), cardRadius: val('cardRadius'),
      gapX: val('gapX'), gapY: val('gapY'),
      pagePadding: val('pagePadding'), waveHeight: val('waveHeight'),
      weightWidth: val('weightWidth'), weightHeight: val('weightHeight'),
      pricePanelWidth: val('pricePanelWidth'), pricePanelHeight: val('pricePanelHeight'),
      pricePanelTop: val('pricePanelTop'), oldPriceTop: val('oldPriceTop'), titleBottom: val('titleBottom'),
      badgeWidth: val('badgeWidth'), badgeHeight: val('badgeHeight'), badgeRadius: val('badgeRadius'),
      weightShape: val('weightShape'), priceShape: val('priceShape'), titleShape: val('titleShape'),
      bannerText: val('bannerText'), bannerSubText: val('bannerSubText'),
      validUntil: val('validUntil'), validUntilLabel: val('validUntilLabel'),
      headerText: val('headerText'), headerRightText: val('headerRightText'),
      footerText: val('footerText'), bannerHeight: val('bannerHeight'),
      headerHeight: val('headerHeight'), footerHeight: val('footerHeight'),
      singleTemplate: val('singleTemplate'), singleSize: val('singleSize'),
      singleCompany: val('singleCompany'), singleContact: val('singleContact'), singleEmail: val('singleEmail'),
      singleHeading: val('singleHeading'), singleProductName: val('singleProductName'), singleProductSub: val('singleProductSub'),
      singlePrice: val('singlePrice'), singleOldPrice: val('singleOldPrice'), singleBadge: val('singleBadge')
    },
    flyerItems, bannerImage, singleFlyerImage, singleFlyerBgImage, canvasMode, autosaveEnabled
  };
}

function applyState(state) {
  if (!state) return;
  Object.entries(state.form || {}).forEach(([key, val]) => {
    const node = document.getElementById(key);
    if (node && val !== undefined && val !== null) {
      node.value = key === 'gridCols' ? FIXED_GRID_COLS : val;
    }
  });
  flyerItems = Array.isArray(state.flyerItems) ? state.flyerItems : [];
  bannerImage = state.bannerImage || '';
  singleFlyerImage = state.singleFlyerImage || '';
  singleFlyerBgImage = state.singleFlyerBgImage || '';
  canvasMode = state.canvasMode || canvasMode || 'catalog';
  autosaveEnabled = state.autosaveEnabled !== false;
  updateAutosaveUI();
  updateItemsUI();
  updateDesign();
}

function saveStudioState(showNotif) {
  if (!autosaveEnabled && !showNotif) return;
  localStorage.setItem(STORAGE_KEY, JSON.stringify(getStudioState()));
  if (showNotif) notify('Studio state saved.', 'success');
}

function restoreStudioState() {
  const raw = localStorage.getItem(STORAGE_KEY);
  if (!raw) return false;
  try { applyState(JSON.parse(raw)); return true; } catch(e) { console.warn('Restore failed', e); return false; }
}

function toggleAutosave() {
  autosaveEnabled = !autosaveEnabled;
  updateAutosaveUI();
  if (autosaveEnabled) { saveStudioState(); notify('Autosave enabled.', 'success'); }
  else { notify('Autosave disabled.'); }
}

function updateAutosaveUI() {
  document.getElementById('storageStat').textContent = autosaveEnabled ? 'Autosave On' : 'Autosave Off';
  const btn = document.getElementById('autosaveRailBtn');
  btn.style.color = autosaveEnabled ? 'var(--gold)' : 'var(--text-muted)';
}

function applyPreset(name, silent) {
  const presets = {
    classic: {
      themeColor:'#18a26a', themeDarkColor:'#56634c', priceColor:'#e20c18', cardTextColor:'#243d86', goldStartColor:'#caa04f', goldEndColor:'#c48512',
      previewZoom:78, sizeBanner:25, sizeHF:17, sizePrice:36, sizeOldPrice:13, sizeEn:9, sizeAr:10, sizeWeight:15, sizeBadge:19,
      cardHeight:220, cardRadius:14, gapX:8, gapY:8, pagePadding:8, waveHeight:49, weightWidth:80, weightHeight:51,
      pricePanelWidth:36, pricePanelHeight:79, pricePanelTop:30, oldPriceTop:118, titleBottom:35, badgeWidth:110, badgeHeight:54, badgeRadius:20,
      weightShape:'ribbon', priceShape:'rounded', titleShape:'wave', bannerHeight:40, headerHeight:56, footerHeight:51
    },
    reference: {
      themeColor:'#0d8b55', themeDarkColor:'#062e61', priceColor:'#00640d', cardTextColor:'#062b64', goldStartColor:'#e4c568', goldEndColor:'#957100',
      previewZoom:78, sizeBanner:36, sizeHF:18, sizePrice:46, sizeOldPrice:17, sizeEn:10, sizeAr:11, sizeWeight:19, sizeBadge:18,
      cardHeight:232, cardRadius:28, gapX:10, gapY:17, pagePadding:15, waveHeight:46, weightWidth:122, weightHeight:48,
      pricePanelWidth:36, pricePanelHeight:82, pricePanelTop:30, oldPriceTop:112, titleBottom:48, badgeWidth:88, badgeHeight:38, badgeRadius:18,
      weightShape:'fold', priceShape:'tag', titleShape:'none', bannerHeight:34, headerHeight:57, footerHeight:36
    }
  };
  const p = presets[name];
  if (!p) return;
  Object.entries(p).forEach(([id, val]) => {
    const node = document.getElementById(id);
    if (node) node.value = id === 'gridCols' ? FIXED_GRID_COLS : val;
  });
  updateDesign();
  saveStudioState();
  if (!silent) notify(`Preset "${name}" applied.`);
}

function loadReferencePreset() {
  document.getElementById('offerLabel').value = '';
  document.getElementById('badgeText').value = '';
  document.getElementById('oldPrice').value = '48.00';
  document.getElementById('offerPrice').value = '45.00';
  if (!document.getElementById('manualNameEn').value) document.getElementById('manualNameEn').value = 'EXTRA WHITE';
  if (!document.getElementById('manualNameAr').value) document.getElementById('manualNameAr').value = 'اكسترا وايت';
  document.getElementById('selVolume').value = '';
  applyPreset('reference');
}

function resetStudio() {
  if (!confirm('Reset the studio and clear all items?')) return;
  localStorage.removeItem(STORAGE_KEY);
  flyerItems = []; bannerImage = ''; tempItemImage = ''; selectedEditIndex = null;
  currentSessionName = null;
  prepareManualForm();
  updateItemsUI();
  renderPages();
  applyPreset('reference', true);
  notify('Studio reset to defaults.');
}

function exportStudioJSON() {
  const blob = new Blob([JSON.stringify(getStudioState(), null, 2)], { type: 'application/json' });
  const link = document.createElement('a');
  link.href = URL.createObjectURL(blob);
  link.download = `growgreen-studio-${Date.now()}.json`;
  link.click();
  URL.revokeObjectURL(link.href);
  notify('Studio JSON exported.');
}

function importStudioJSON(event) {
  const file = event.target.files[0];
  if (!file) return;
  const reader = new FileReader();
  reader.onload = function(e) {
    try {
      applyState(JSON.parse(e.target.result));
      saveStudioState();
      notify('Studio JSON imported.', 'success');
    } catch(err) { notify('Invalid JSON file.', 'error'); }
  };
  reader.readAsText(file);
}

function legacyGeneratePDF() {
  if (!flyerItems.length && !bannerImage) { notify('Add a banner or at least one product first.', 'error'); return; }
  const element = document.getElementById('pdf-capture-area');
  const btn = document.querySelector('.btn-export-pdf');
  const original = btn.innerHTML;
  btn.innerHTML = 'Generating…';

  const oldZoom = document.documentElement.style.getPropertyValue('--preview-zoom');
  document.documentElement.style.setProperty('--preview-zoom', '1');
  element.querySelectorAll('.page-shell').forEach(s => { s.style.width = '210mm'; s.style.height = '297mm'; s.style.marginBottom = '0'; });

  const opt = {
    margin: 0,
    filename: `GrowGreen_Offers_${Date.now()}.pdf`,
    image: { type: 'jpeg', quality: 1 },
    html2canvas: { scale: 2, useCORS: true, letterRendering: true },
    jsPDF: { unit: 'mm', format: 'a4', orientation: 'portrait' },
    pagebreak: { mode: ['css', 'legacy'] }
  };

  html2pdf().set(opt).from(element).save().then(() => {
    btn.innerHTML = original;
    document.documentElement.style.setProperty('--preview-zoom', oldZoom || '0.78');
    element.querySelectorAll('.page-shell').forEach(s => { s.style.width = ''; s.style.height = ''; s.style.marginBottom = ''; });
    notify('PDF exported successfully!', 'success');
  }).catch(() => {
    btn.innerHTML = original;
    document.documentElement.style.setProperty('--preview-zoom', oldZoom || '0.78');
    notify('PDF generation failed.', 'error');
  });
}

async function legacyDownloadPNG() {
  if (!flyerItems.length && !bannerImage) { notify('Add content first.', 'error'); return; }
  const pages = document.querySelectorAll('.a4-page');
  if (!pages.length) return;
  const btn = document.querySelector('.btn-export-png');
  const original = btn.innerHTML;
  btn.innerHTML = 'Exporting…';
  btn.disabled = true;
  const oldZoom = document.documentElement.style.getPropertyValue('--preview-zoom');
  document.documentElement.style.setProperty('--preview-zoom', '1');
  try {
    const timestamp = Date.now();
    const bundle = [];
    for (let i = 0; i < pages.length; i += 1) {
      const canvas = await html2canvas(pages[i], { scale: 2, useCORS: true, backgroundColor: '#ffffff' });
      bundle.push({
        name: `GrowGreen_Page${i + 1}_${timestamp}.png`,
        dataUrl: canvas.toDataURL('image/png')
      });
    }

    if (pyBackend && pyBackend.save_png_exports) {
      pyBackend.save_png_exports(JSON.stringify(bundle));
    } else {
      bundle.forEach((file, index) => {
        const link = document.createElement('a');
        link.href = file.dataUrl;
        link.download = file.name;
        setTimeout(() => link.click(), index * 150);
      });
      notify(`Exported ${bundle.length} PNG page(s).`, 'success');
    }
  } catch (e) {
    notify('PNG export failed.', 'error');
  } finally {
    btn.innerHTML = original;
    btn.disabled = false;
    document.documentElement.style.setProperty('--preview-zoom', oldZoom || '0.78');
  }
}

function getExportScale(page) {
  return page && page.classList.contains('single-flyer-page') ? 1.5 : 3.125;
}

function waitForPaint() {
  return new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)));
}

async function renderPageToCanvas(page) {
  return html2canvas(page, {
    scale: getExportScale(page),
    useCORS: true,
    allowTaint: true,
    backgroundColor: '#ffffff',
    letterRendering: true,
    logging: false
  });
}

function restoreExportLayout(oldZoom) {
  document.documentElement.style.setProperty('--preview-zoom', oldZoom || '0.78');
  document.querySelectorAll('.page-shell').forEach(s => {
    s.style.width = '';
    s.style.height = '';
    s.style.marginBottom = '';
  });
}

async function prepareExportLayout() {
  const oldZoom = document.documentElement.style.getPropertyValue('--preview-zoom');
  document.documentElement.style.setProperty('--preview-zoom', '1');
  document.querySelectorAll('.page-shell').forEach(s => {
    if (s.classList.contains('single-status')) {
      s.style.width = '1080px';
      s.style.height = '1920px';
    } else if (s.classList.contains('single-square')) {
      s.style.width = '1080px';
      s.style.height = '1080px';
    } else {
      s.style.width = '210mm';
      s.style.height = '297mm';
    }
    s.style.marginBottom = '0';
  });
  await waitForPaint();
  return oldZoom;
}

async function generatePDF() {
  if (!flyerItems.length && !bannerImage) { notify('Add a banner or at least one product first.', 'error'); return; }
  if (typeof html2canvas === 'undefined') { notify('Export library is not loaded.', 'error'); return; }
  const pages = Array.from(document.querySelectorAll('.export-page'));
  if (!pages.length) return;
  const btn = document.querySelector('.btn-export-pdf');
  const original = btn.innerHTML;
  btn.innerHTML = 'Generating...';
  btn.disabled = true;
  let oldZoom = '';

  try {
    oldZoom = await prepareExportLayout();
    const timestamp = Date.now();
    if (pyBackend && pyBackend.save_pdf_pages) {
      const bundle = [];
      for (let i = 0; i < pages.length; i += 1) {
        const canvas = await renderPageToCanvas(pages[i]);
        bundle.push({
          name: `GrowGreen_Page${i + 1}_${timestamp}.png`,
          dataUrl: canvas.toDataURL('image/png')
        });
      }
      pyBackend.save_pdf_pages(JSON.stringify(bundle), `GrowGreen_Offers_${timestamp}.pdf`);
      return;
    }

    const jsPDFClass = resolveJsPDFClass();
    if (!jsPDFClass) throw new Error('PDF library is not loaded');
    const pdf = new jsPDFClass({ unit: 'mm', format: 'a4', orientation: 'portrait', compress: true });
    for (let i = 0; i < pages.length; i += 1) {
      const canvas = await renderPageToCanvas(pages[i]);
      const imageData = canvas.toDataURL('image/jpeg', 0.98);
      if (i > 0) pdf.addPage('a4', 'portrait');
      pdf.addImage(imageData, 'JPEG', 0, 0, 210, 297, undefined, 'FAST');
    }
    pdf.save(`GrowGreen_Offers_${timestamp}.pdf`);
    notify('PDF exported successfully!', 'success');
  } catch (e) {
    console.error(e);
    notify('PDF generation failed.', 'error');
  } finally {
    btn.innerHTML = original;
    btn.disabled = false;
    restoreExportLayout(oldZoom);
  }
}

async function downloadPNG() {
  if (!flyerItems.length && !bannerImage) { notify('Add content first.', 'error'); return; }
  if (typeof html2canvas === 'undefined') { notify('Export library is not loaded.', 'error'); return; }
  const pages = Array.from(document.querySelectorAll('.export-page'));
  if (!pages.length) return;
  const btn = document.querySelector('.btn-export-png');
  const original = btn.innerHTML;
  btn.innerHTML = 'Exporting...';
  btn.disabled = true;
  let oldZoom = '';

  try {
    oldZoom = await prepareExportLayout();
    const timestamp = Date.now();
    const bundle = [];
    for (let i = 0; i < pages.length; i += 1) {
      const canvas = await renderPageToCanvas(pages[i]);
      bundle.push({
        name: `GrowGreen_Page${i + 1}_${timestamp}.png`,
        dataUrl: canvas.toDataURL('image/png')
      });
    }

    if (pyBackend && pyBackend.save_png_exports) {
      pyBackend.save_png_exports(JSON.stringify(bundle));
    } else {
      bundle.forEach((file, index) => {
        const link = document.createElement('a');
        link.href = file.dataUrl;
        link.download = file.name;
        setTimeout(() => link.click(), index * 150);
      });
      notify(`Exported ${bundle.length} PNG page(s).`, 'success');
    }
  } catch (e) {
    console.error(e);
    notify('PNG export failed.', 'error');
  } finally {
    btn.innerHTML = original;
    btn.disabled = false;
    restoreExportLayout(oldZoom);
  }
}

prepareManualForm();
if (!restoreStudioState()) applyPreset('reference', true);
updateAutosaveUI();
renderSessionsList();
updateDesign();
