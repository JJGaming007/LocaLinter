window.addEventListener('DOMContentLoaded', () => {
  const dropzone = document.getElementById('dropzone');
  const fileInput = document.getElementById('file-input');
  const browseBtn = document.getElementById('browse-btn');
  const resultsContainer = document.getElementById('results-container');
  const resultsHeader = document.querySelector('.results-header');
  const resultsBody = document.getElementById('results-body');
  const missingBody = document.getElementById('missing-body');
  const statScanned = document.getElementById('stat-scanned');
  const statIssues = document.getElementById('stat-issues');
  const statScannedContainer = document.getElementById('stat-scanned-container');
  const statIssuesContainer = document.getElementById('stat-issues-container');
  const badgeFormat = document.getElementById('badge-format');
  const badgeMissing = document.getElementById('badge-missing');
  const tabBtns = document.querySelectorAll('.tab-btn');
  const tabContents = document.querySelectorAll('.tab-content');
  const dropText = document.querySelector('#drop-content-idle p');
  const dropContentIdle = document.getElementById('drop-content-idle');
  const loadedContent = document.getElementById('loaded-content');
  const loadedFileName = document.getElementById('loaded-file-name');
  const removeFileBtn = document.getElementById('remove-file-btn');
  const ignoreListInput = document.getElementById('ignore-list');
  const saveIgnoreBtn = document.getElementById('save-ignore-btn');
  const langFilter = document.getElementById('lang-filter');

  // ── Search tab DOM refs ──
  const searchQueryInput = document.getElementById('search-query');
  const searchClearX = document.getElementById('search-clear-x');
  const searchOptionsBtn = document.getElementById('search-options-btn');
  const searchOptionsPanel = document.getElementById('search-options-panel');
  const searchModesEl = document.getElementById('searchModes');
  const sCaseChk = document.getElementById('s-case');
  const sWrapChk = document.getElementById('s-wrap');
  const searchColChips = document.getElementById('searchColChips');
  const searchSummary = document.getElementById('searchSummary');
  const searchTableWrap = document.getElementById('searchTableWrap');
  const searchThead = document.getElementById('search-thead');
  const searchTbody = document.getElementById('search-tbody');
  const searchPagination = document.getElementById('searchPagination');
  
  const formatTableWrap = document.getElementById('format-table-wrap');
  const missingTableWrap = document.getElementById('missing-table-wrap');
  const formatSummary = document.getElementById('format-summary');
  const missingSummary = document.getElementById('missing-summary');
  const validationInfoGroup = document.getElementById('validation-info-group');
  const formatPagination = document.getElementById('format-pagination');
  const missingPagination = document.getElementById('missing-pagination');
  
  const globalSettingsBtn = document.getElementById('global-settings-btn');
  const settingsModal = document.getElementById('settings-modal');
  const modalOverlay = document.getElementById('modal-overlay');
  const modalClose = document.getElementById('modal-close');
  
  const container = document.querySelector('.container');
  const formatSearchInput = document.getElementById('format-search');
  const formatSearchClear = document.getElementById('format-search-clear');
  const missingSearchInput = document.getElementById('missing-search');
  const missingSearchClear = document.getElementById('missing-search-clear');

  // ── Search state ──
  const srch = {
    query: '',
    mode: 'contains',
    caseSensitive: false,
    cols: [],         // active columns to search
    allCols: [],      // all columns from sheet
    rows: [],         // flat object rows derived from currentRows
    page: 1,
    pageSize: 50,
  };

  let allFormatIssues = [];
  let allMissingIssues = [];
  let currentScannedCount = 0;
  
  const scanResults = {
    format: { page: 1, pageSize: 25, query: '' },
    missing: { page: 1, pageSize: 25, query: '' }
  };

  langFilter.addEventListener('change', () => {
    filterResults();
  });

  // Handle inline translations in the missing table
  missingBody.addEventListener('click', async (e) => {
    const copyBtn = e.target.closest('.inline-copy-btn');
    if (copyBtn) {
      const input = copyBtn.previousElementSibling;
      const textToCopy = input ? input.value : copyBtn.dataset.translation;

      navigator.clipboard.writeText(textToCopy).then(() => {
        copyBtn.classList.add('copied');
        setTimeout(() => copyBtn.classList.remove('copied'), 2000);
        showToast('Translation copied!');
      });
      return;
    }

    const btn = e.target.closest('.inline-translate-btn');
    if (!btn) return;

    const englishText = btn.dataset.text;
    const langCode = btn.dataset.lang;

    // Use default 'auto' if language wasn't matched properly
    const safeLangCode = (langCode === 'auto') ? btn.closest('tr').children[1].textContent : langCode;

    btn.textContent = 'Translating…';
    btn.disabled = true;
    btn.classList.remove('did-fail');   // a retry starts clean

    const responseObj = await fetchTranslation(englishText, 'en', safeLangCode === 'auto' ? '' : langCode);

    // Branch on the explicit error, never on what the translated text says.
    if (responseObj.error || !responseObj.text) {
      btn.textContent = 'Failed — retry';
      btn.classList.add('did-fail');
      btn.disabled = false;
      showToast(`Could not translate — ${responseObj.error || 'empty response'}.`, 'error');
      return;
    }

    const translation = responseObj.text;
    const td = btn.closest('td');
    const showSave = !!currentSheetRef;
    td.innerHTML = `
      <div class="inline-trans-result">
        <input type="text" class="inline-translation-input is-new" dir="auto" value="${escapeHtml(translation).replace(/"/g, '&quot;')}" />
        <button class="qt-copy-btn inline-copy-btn" title="Copy">
          <svg xmlns="http://www.w3.org/2000/svg" width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="9" y="9" width="13" height="13" rx="2" ry="2"/><path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"/></svg>
        </button>
        ${showSave ? `<button class="btn sm-btn inline-save-btn" title="Save to Google Sheet">
          <svg xmlns="http://www.w3.org/2000/svg" width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M19 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11l5 5v11a2 2 0 0 1-2 2z"></path><polyline points="17 21 17 13 7 13 7 21"></polyline><polyline points="7 3 7 8 15 8"></polyline></svg>
          Save
        </button>` : ''}
      </div>
    `;
  });

  // Inline save-to-sheet handler
  missingBody.addEventListener('click', async (e) => {
    const saveBtn = e.target.closest('.inline-save-btn');
    if (!saveBtn) return;
    if (!currentSheetRef) {
      showToast('No Google Sheet is loaded.', 'error');
      return;
    }
    const tr = saveBtn.closest('tr');
    const input = tr.querySelector('.inline-translation-input');
    if (!input) return;
    const value = input.value;
    const rowNum = Number(tr.dataset.rowNum);
    const colIndex = Number(tr.dataset.colIndex);
    if (!rowNum || Number.isNaN(colIndex)) {
      showToast('Cannot determine target cell.', 'error');
      return;
    }
    const originalLabel = saveBtn.innerHTML;
    saveBtn.disabled = true;
    saveBtn.textContent = 'Saving…';
    try {
      await writeSheetCell({
        spreadsheetId: currentSheetRef.spreadsheetId,
        sheetTitle: currentSheetRef.sheetTitle,
        rowNum,
        colIndex,
        value,
      });
      // Update local cache so re-validation reflects the change
      if (currentRows && currentRows[rowNum - 1]) {
        currentRows[rowNum - 1][colIndex] = value;
        saveToDB(currentFileName, currentRows, currentSheetRef);
      }
      input.style.borderColor = 'var(--success)';
      saveBtn.classList.add('saved');
      saveBtn.innerHTML = `
        <svg xmlns="http://www.w3.org/2000/svg" width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polyline points="20 6 9 17 4 12"></polyline></svg>
        Saved
      `;
      showToast('Saved to Google Sheet.');
    } catch (err) {
      saveBtn.disabled = false;
      saveBtn.innerHTML = originalLabel;
      showToast(err.message || 'Failed to save.', 'error');
    }
  });

  let currentRows = null;
  let currentFileName = "";
  const DB_NAME = 'LocaLinterDB';
  const STORE_NAME = 'cache';

  function saveToDB(fileName, rows, sheetRef = null) {
    const request = indexedDB.open(DB_NAME, 1);
    request.onupgradeneeded = (e) => e.target.result.createObjectStore(STORE_NAME);
    request.onsuccess = (e) => e.target.result.transaction(STORE_NAME, 'readwrite').objectStore(STORE_NAME).put({ fileName, rows, sheetRef }, 'currentFile');
  }

  function loadFromDB(callback) {
    const request = indexedDB.open(DB_NAME, 1);
    request.onupgradeneeded = (e) => e.target.result.createObjectStore(STORE_NAME);
    request.onsuccess = (e) => {
      const db = e.target.result;
      if (!db.objectStoreNames.contains(STORE_NAME)) return;
      const getReq = db.transaction(STORE_NAME, 'readonly').objectStore(STORE_NAME).get('currentFile');
      getReq.onsuccess = () => { if (getReq.result) callback(getReq.result); };
    };
  }

  function clearDB() {
    const request = indexedDB.open(DB_NAME, 1);
    request.onsuccess = (e) => {
      const db = e.target.result;
      if (!db.objectStoreNames.contains(STORE_NAME)) return;
      db.transaction(STORE_NAME, 'readwrite').objectStore(STORE_NAME).delete('currentFile');
    };
  }

  // Load Ignore List from LocalStorage
  const savedIgnoreList = localStorage.getItem('localinter_ignore_list') || '';
  if (savedIgnoreList) {
    ignoreListInput.value = savedIgnoreList;
  }

  // ── Toast helper ──
  function showToast(message, type = 'success') {
    const container = document.getElementById('toast-container');
    const toast = document.createElement('div');
    toast.className = `toast ${type}`;
    toast.innerHTML = `<span class="toast-dot"></span>${message}`;
    container.appendChild(toast);
    setTimeout(() => {
      toast.classList.add('hide');
      toast.addEventListener('animationend', () => toast.remove());
    }, 2500);
  }

  saveIgnoreBtn.addEventListener('click', () => {
    localStorage.setItem('localinter_ignore_list', ignoreListInput.value);
    showToast('Ignore list saved!');
    closeSettings();
    if (currentRows) {
      validateData(currentRows);
    }
  });

  function openSettings() {
    settingsModal.classList.remove('hidden');
    modalOverlay.classList.remove('hidden');
    document.body.style.overflow = 'hidden';
  }

  function closeSettings() {
    settingsModal.classList.add('hidden');
    modalOverlay.classList.add('hidden');
    document.body.style.overflow = '';
  }

  globalSettingsBtn.addEventListener('click', openSettings);
  modalClose.addEventListener('click', closeSettings);
  modalOverlay.addEventListener('click', closeSettings);

  document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') closeSettings();
  });

  removeFileBtn.addEventListener('click', () => {
    clearDB();
    currentRows = null;
    currentFileName = "";
    currentSheetRef = null;
    const refreshBtn = document.getElementById('refresh-sheet-btn');
    if (refreshBtn) refreshBtn.classList.add('hidden');
    const linkWrap = document.getElementById('link-sync-wrap');
    if (linkWrap) linkWrap.classList.add('hidden');
    container.classList.remove('has-results');
    dropzone.classList.remove('file-loaded');
    dropContentIdle.classList.remove('hidden');
    loadedContent.classList.add('hidden');
    resultsContainer.classList.add('hidden');
    fileInput.value = '';
    
    // Clear tab searches
    formatSearchInput.value = '';
    scanResults.format.query = '';
    missingSearchInput.value = '';
    scanResults.missing.query = '';
  });

  function switchTab(tabId) {
    const targetBtn = document.querySelector(`.tab-btn[data-tab="${tabId}"]`);
    if (!targetBtn) return;
    tabBtns.forEach(b => b.classList.remove('active'));
    tabContents.forEach(c => c.classList.remove('active'));
    targetBtn.classList.add('active');
    const content = document.getElementById('tab-' + tabId);
    if (content) content.classList.add('active');

    // UI isolation: Search and Device Scan own the full width, no validation header
    const isolated = tabId === 'search' || tabId === 'device-scan';
    if (globalSettingsBtn) {
      if (isolated) globalSettingsBtn.classList.add('v-hidden');
      else globalSettingsBtn.classList.remove('v-hidden');
    }
    if (resultsHeader) {
      if (isolated) resultsHeader.classList.add('hidden');
      else resultsHeader.classList.remove('hidden');
    }

    localStorage.setItem('locaLinterActiveTab', tabId);
    document.dispatchEvent(new CustomEvent('localinter:tab', { detail: { tabId } }));
  }

  // ── Bridge to device-scan.js ──
  // The Device Scan tab needs the sheet that is already loaded here, and the
  // agent needs to be told when it changes.
  window.LocaLinter = {
    getSheet() {
      if (!currentRows || currentRows.length < 2) return null;
      return {
        name: currentFileName || 'sheet',
        headers: currentRows[0].map(h => (h == null ? '' : String(h))),
        rows: currentRows.slice(1),
      };
    },
    // A scan is only as correct as the sheet it compares against, so the
    // Device Scan tab lets you pick one rather than inheriting whatever
    // happens to be open.
    getPresets() {
      return Object.entries(SHEET_PRESETS).map(([key, p]) => ({ key, label: p.label, id: p.id, pkg: p.pkg }));
    },
    getCurrentPresetKey() {
      return presetKeyForSpreadsheetId(currentSheetRef && currentSheetRef.spreadsheetId);
    },
    loadPreset(key) {
      const preset = SHEET_PRESETS[key];
      if (!preset) return Promise.reject(new Error('Unknown sheet.'));
      return loadFromSheetUrl(`https://docs.google.com/spreadsheets/d/${preset.id}/edit?gid=0#gid=0`);
    },
    showToast,
    switchTab,
  };

  tabBtns.forEach(btn => {
    btn.addEventListener('click', () => {
      switchTab(btn.dataset.tab);
    });
  });

  // ── Tab Search Listeners ──
  formatSearchInput.addEventListener('input', () => {
    scanResults.format.query = formatSearchInput.value;
    formatSearchClear.style.display = scanResults.format.query ? 'flex' : 'none';
    filterResults();
  });

  formatSearchClear.addEventListener('click', () => {
    formatSearchInput.value = '';
    scanResults.format.query = '';
    formatSearchClear.style.display = 'none';
    filterResults();
    formatSearchInput.focus();
  });

  missingSearchInput.addEventListener('input', () => {
    scanResults.missing.query = missingSearchInput.value;
    missingSearchClear.style.display = scanResults.missing.query ? 'flex' : 'none';
    filterResults();
  });

  missingSearchClear.addEventListener('click', () => {
    missingSearchInput.value = '';
    scanResults.missing.query = '';
    missingSearchClear.style.display = 'none';
    filterResults();
    missingSearchInput.focus();
  });

  browseBtn.addEventListener('click', (e) => {
    e.preventDefault();
    fileInput.click();
  });

  dropzone.addEventListener('dragover', (e) => {
    e.preventDefault();
    dropzone.classList.add('dragover');
  });

  ['dragleave', 'dragend'].forEach(type => {
    dropzone.addEventListener(type, () => {
      dropzone.classList.remove('dragover');
    });
  });

  dropzone.addEventListener('drop', (e) => {
    e.preventDefault();
    dropzone.classList.remove('dragover');
    if (e.dataTransfer.files.length) {
      handleFile(e.dataTransfer.files[0]);
    }
  });

  fileInput.addEventListener('change', (e) => {
    if (e.target.files.length) {
      handleFile(e.target.files[0]);
    }
  });

  function handleFile(file) {
    const reader = new FileReader();
    reader.onload = (e) => {
      const data = new Uint8Array(e.target.result);
      const workbook = window.XLSX.read(data, { type: 'array' });
      const firstSheetName = workbook.SheetNames[0];
      const worksheet = workbook.Sheets[firstSheetName];
      const json = window.XLSX.utils.sheet_to_json(worksheet, { header: 1 });

      currentFileName = file.name;
      currentRows = json;
      currentSheetRef = null;
      const refreshBtn = document.getElementById('refresh-sheet-btn');
      if (refreshBtn) refreshBtn.classList.add('hidden');
      saveToDB(currentFileName, currentRows);

      showLoadedState(currentFileName);
      validateData(currentRows);
      initSearchTab(currentRows);
    };
    reader.readAsArrayBuffer(file);
  }

  function showLoadedState(name) {
    dropzone.classList.add('file-loaded');
    dropContentIdle.classList.add('hidden');
    loadedContent.classList.remove('hidden');
    loadedFileName.textContent = `Loaded: ${name}`;
    if (typeof updateLinkSyncUI === 'function') updateLinkSyncUI();
    document.dispatchEvent(new CustomEvent('localinter:sheet', { detail: { name } }));
  }

  // ── Google Sheets loader (OAuth via Google Identity Services) ──
  const gsheetUrlInput = document.getElementById('gsheet-url');
  const gsheetLoadBtn = document.getElementById('gsheet-load-btn');
  const gsheetSignInBtn = document.getElementById('gsheet-signin-btn');
  const gsheetAuthStatus = document.getElementById('gsheet-auth-status');
  const headerSignInBtn = document.getElementById('header-signin-btn');
  const accountWidget = document.getElementById('account-widget');
  const accountBtn = document.getElementById('account-btn');
  const accountAvatar = document.getElementById('account-avatar');
  const accountInitials = document.getElementById('account-initials');
  const accountMenu = document.getElementById('account-menu');
  const accountMenuAvatar = document.getElementById('account-menu-avatar');
  const accountMenuInitials = document.getElementById('account-menu-initials');
  const accountMenuName = document.getElementById('account-menu-name');
  const accountMenuEmail = document.getElementById('account-menu-email');
  const accountSignOutBtn = document.getElementById('account-signout-btn');
  const appShell = document.getElementById('app');
  const authGate = document.getElementById('auth-gate');
  const gateSignInBtn = document.getElementById('gate-signin-btn');
  const gateStatus = document.getElementById('gate-status');
  const gateGuestBtn = document.getElementById('gate-guest-btn');
  const sbUserName = document.getElementById('sb-user-name');
  const SHEETS_SCOPE = 'https://www.googleapis.com/auth/userinfo.email https://www.googleapis.com/auth/userinfo.profile https://www.googleapis.com/auth/spreadsheets';
  // Sessions live in localStorage so closing a tab or restarting the browser
  // does not sign you out. Google's access token still expires after an hour,
  // so it is renewed silently in the background while the app is open.
  const TOKEN_STORAGE_KEY = 'localinter_gsheet_token_v4';
  const USER_STORAGE_KEY = 'localinter_gsheet_user_v4';
  // Records that this browser has consented before, which is what makes a
  // no-prompt renewal safe to attempt: without a prior grant it would pop a
  // window the user never asked for.
  const GRANT_STORAGE_KEY = 'localinter_gsheet_granted_v4';
  // Guest mode: past the gate with no Google session. Local files, public
  // ("anyone with the link") sheets and device scans work; private sheets and
  // write-back ask for Google when used. Offered when the agent says so
  // (no Google client configured, or a dev build) or when there is no agent
  // to ask at all (the static `npm run dev` server).
  const GUEST_STORAGE_KEY = 'localinter_guest_v1';
  const GUEST_USER = { name: 'Guest', email: 'Not signed in to Google', guest: true };
  // Whether the agent has a Google client. Assumed yes until it says otherwise,
  // so a slow agent never hides the normal sign-in.
  let googleConfigured = true;
  // Whether a local agent answered at all. Without one (the static dev server)
  // Google sign-in has nothing to run it, so the button explains instead.
  let agentAvailable = true;
  const gateClientFile = document.getElementById('gate-client-file');

  function isGuest() {
    try { return localStorage.getItem(GUEST_STORAGE_KEY) === '1'; } catch { return false; }
  }
  function setGuest(on) {
    try {
      if (on) localStorage.setItem(GUEST_STORAGE_KEY, '1');
      else localStorage.removeItem(GUEST_STORAGE_KEY);
    } catch { /* storage unavailable: guest lasts until reload */ }
  }

  function getOAuthClientId() {
    const meta = document.querySelector('meta[name="google-oauth-client-id"]');
    return meta ? (meta.getAttribute('content') || '').trim() : '';
  }

  function getAllowedDomains() {
    const meta = document.querySelector('meta[name="google-allowed-domains"]');
    const raw = meta ? (meta.getAttribute('content') || '') : '';
    return raw.split(',').map(d => d.trim().toLowerCase()).filter(Boolean);
  }

  // Workspace accounts carry an `hd` claim; fall back to the email's domain
  // for anything that doesn't (personal accounts, which are rejected anyway).
  function isAllowedUser(user) {
    const allowed = getAllowedDomains();
    if (!allowed.length) return true;
    if (!user || !user.email || user.email_verified === false) return false;
    const domain = (user.hd || user.email.split('@')[1] || '').toLowerCase();
    return allowed.includes(domain);
  }

  function domainRejectionMessage() {
    const allowed = getAllowedDomains();
    const list = allowed.length > 1
      ? allowed.slice(0, -1).join(', ') + ' or ' + allowed[allowed.length - 1]
      : allowed[0];
    return `Only @${list} accounts can use LocaLinter. Sign in with your work account.`;
  }

  /* ── sign-in, via the agent ───────────────────────────────────────────────
     The desktop build has no Google Identity Services: a bundled app is not a
     browser origin. The agent runs the installed-app flow instead — system
     browser, loopback redirect, PKCE — and holds the refresh token. The UI
     only ever asks it for an access token that is already valid. */

  const AUTH_POLL_MS = 1500;
  const AUTH_TIMEOUT_MS = 3 * 60 * 1000;   // long enough to pick an account and consent

  async function agentAuth(path, options) {
    const res = await fetch(`/api/auth/${path}`, {
      headers: { 'content-type': 'application/json' },
      ...options,
    });
    return { ok: res.ok, status: res.status, body: await res.json().catch(() => ({})) };
  }

  function revokeToken() {
    // The agent owns the grant, so revoking is its job; nothing to send it.
    agentAuth('signout', { method: 'POST' }).catch(() => {});
  }

  /** Pull the current session out of the agent and mirror it into local UI state. */
  async function syncAuthFromAgent() {
    let r;
    try {
      r = await agentAuth('token');
    } catch {
      return null;   // agent not up yet; the caller decides what that means
    }
    if (!r.ok) {
      if (r.status === 401) clearToken();
      return null;
    }
    const tok = { access_token: r.body.access_token, expires_at: r.body.expires_at };
    if (r.body.user && !isAllowedUser(r.body.user)) {
      revokeToken();
      clearToken({ forget: true });
      throw new Error(domainRejectionMessage());
    }
    storeToken(tok);
    if (r.body.user) storeUser(r.body.user);
    return tok;
  }

  function loadStoredToken() {
    try {
      const raw = localStorage.getItem(TOKEN_STORAGE_KEY);
      if (!raw) return null;
      const t = JSON.parse(raw);
      if (!t.access_token || !t.expires_at || Date.now() >= t.expires_at) {
        localStorage.removeItem(TOKEN_STORAGE_KEY);
        return null;
      }
      return t;
    } catch { return null; }
  }

  function storeToken(tok) {
    localStorage.setItem(TOKEN_STORAGE_KEY, JSON.stringify(tok));
    localStorage.setItem(GRANT_STORAGE_KEY, '1');
    setGuest(false);   // a real session replaces guest mode
  }

  function hasPriorGrant() {
    try { return localStorage.getItem(GRANT_STORAGE_KEY) === '1'; } catch { return false; }
  }

  // Signing out drops the grant flag too, so the next visit asks properly
  // instead of silently signing the same person back in.
  function clearToken({ forget = false } = {}) {
    localStorage.removeItem(TOKEN_STORAGE_KEY);
    localStorage.removeItem(USER_STORAGE_KEY);
    if (forget) localStorage.removeItem(GRANT_STORAGE_KEY);
  }

  function loadStoredUser() {
    try {
      const raw = localStorage.getItem(USER_STORAGE_KEY);
      return raw ? JSON.parse(raw) : null;
    } catch { return null; }
  }

  function storeUser(user) {
    localStorage.setItem(USER_STORAGE_KEY, JSON.stringify(user));
  }

  function getInitials(name, email) {
    const src = (name || email || '?').trim();
    const parts = src.split(/\s+/).filter(Boolean);
    if (parts.length >= 2) return (parts[0][0] + parts[1][0]).toUpperCase();
    return src.slice(0, 2).toUpperCase();
  }

  function setAvatar(imgEl, initialsEl, user) {
    const initials = getInitials(user.name, user.email);
    initialsEl.textContent = initials;
    if (user.picture) {
      imgEl.src = user.picture;
      imgEl.classList.remove('hidden');
      initialsEl.classList.add('hidden');
      imgEl.onerror = () => {
        imgEl.classList.add('hidden');
        initialsEl.classList.remove('hidden');
      };
    } else {
      imgEl.classList.add('hidden');
      initialsEl.classList.remove('hidden');
    }
  }

  // The app stays behind the gate until Google hands back a session.
  function setGated(gated) {
    document.documentElement.classList.remove('pre-auth');
    authGate.classList.toggle('hidden', !gated);
    document.body.classList.toggle('gated', gated);
    if (gated) appShell.setAttribute('inert', ''); else appShell.removeAttribute('inert');
  }

  function setGateStatus(msg, isError = false) {
    gateStatus.textContent = msg;
    gateStatus.classList.toggle('error', isError);
  }

  function updateAuthUI() {
    let tok = loadStoredToken();
    let user = loadStoredUser();
    // A stored session from outside the allowed domain (stale storage, or the
    // domain list changed) is dropped rather than trusted.
    if (tok && !isAllowedUser(user)) {
      revokeToken(tok.access_token);
      clearToken();
      tok = null;
      user = null;
    }
    const authRow = document.querySelector('.gsheet-auth-row');
    const guest = !tok && isGuest();
    setGated(!tok && !guest);
    if (guest) {
      if (authRow) authRow.classList.remove('signed-in');
      gsheetAuthStatus.textContent = 'Guest — public sheets only. Sign in for private sheets';
      gsheetSignInBtn.classList.toggle('hidden', !agentAvailable);
      headerSignInBtn.classList.toggle('hidden', !agentAvailable);
      accountWidget.classList.remove('hidden');
      setAvatar(accountAvatar, accountInitials, GUEST_USER);
      setAvatar(accountMenuAvatar, accountMenuInitials, GUEST_USER);
      accountMenuName.textContent = GUEST_USER.name;
      if (sbUserName) sbUserName.textContent = GUEST_USER.name;
      accountMenuEmail.textContent = GUEST_USER.email;
    } else if (tok && user) {
      if (authRow) authRow.classList.add('signed-in');
      gsheetSignInBtn.classList.add('hidden');
      headerSignInBtn.classList.add('hidden');
      accountWidget.classList.remove('hidden');
      setAvatar(accountAvatar, accountInitials, user);
      setAvatar(accountMenuAvatar, accountMenuInitials, user);
      accountMenuName.textContent = user.name || 'Google account';
      if (sbUserName) sbUserName.textContent = user.name || user.email || 'Signed in';
      accountMenuEmail.textContent = user.email || '';
    } else {
      if (authRow) authRow.classList.remove('signed-in');
      gsheetAuthStatus.textContent = 'Sign in to access private sheets';
      gsheetSignInBtn.classList.toggle('hidden', !agentAvailable);
      headerSignInBtn.classList.toggle('hidden', !agentAvailable);
      accountWidget.classList.add('hidden');
      accountMenu.classList.add('hidden');
      accountBtn.setAttribute('aria-expanded', 'false');
    }
  }

  async function fetchUserInfo(accessToken) {
    const res = await fetch('https://www.googleapis.com/oauth2/v3/userinfo', {
      headers: { Authorization: `Bearer ${accessToken}` },
    });
    if (!res.ok) throw new Error('Failed to fetch user profile.');
    const data = await res.json();
    return {
      name: data.name,
      email: data.email,
      picture: data.picture,
      hd: data.hd,
      email_verified: data.email_verified,
    };
  }

  /**
   * Opens the system browser and waits for the agent to report a session.
   * `silent` means "use what is already there" — the agent renews with its
   * refresh token and never shows UI, so unlike the web build this is safe to
   * call on startup without a user gesture.
   */
  async function requestAccessToken({ silent = false } = {}) {
    const existing = await syncAuthFromAgent();
    if (existing || silent) {
      if (!existing && silent) return null;
      updateAuthUI();
      return existing;
    }

    // Opening the browser is a visible, interrupting act, so it must be
    // something the user asked for. Any background path that needs a token —
    // the sheet auto-refresh on startup, most of all — has to fail quietly and
    // let the gate ask instead. The web build guarded this the same way.
    if (navigator.userActivation && !navigator.userActivation.hasBeenActive) {
      throw new Error('Sign in to continue.');
    }

    const allowed = getAllowedDomains();
    const started = await agentAuth('start', {
      method: 'POST',
      body: JSON.stringify({ hint: allowed.length === 1 ? allowed[0] : '' }),
    });
    if (!started.ok) throw new Error(started.body.error || 'Could not start sign-in.');

    setGateStatus('Finishing sign-in in your browser…');
    const deadline = Date.now() + AUTH_TIMEOUT_MS;
    for (;;) {
      await new Promise((r) => setTimeout(r, AUTH_POLL_MS));

      const tok = await syncAuthFromAgent();
      if (tok) {
        updateAuthUI();
        return tok;
      }

      // Google redirects the *browser*, not this window, so a cancelled sign-in
      // would otherwise be indistinguishable from a slow one — the agent
      // records how the attempt ended and we stop as soon as it knows.
      const state = await agentAuth('session');
      const f = state.ok ? state.body.flow : null;
      if (f && (f.status === 'cancelled' || f.status === 'error')) {
        throw new Error(f.message || 'Sign-in did not complete.');
      }

      if (Date.now() > deadline) throw new Error('Sign-in timed out. Try again.');
    }
  }

  // Google's access tokens last about an hour, and the browser-side flow has
  // no refresh token to lean on. Renewal is therefore only ever attempted
  // from inside something the user started — a save, a sheet load, a click on
  // the gate. A renewal fired on page load looks identical to Google, but
  // when it cannot complete without UI it opens a window nobody asked for,
  // which is worse than the sign-in it was trying to avoid.
  // No prior-grant guard any more: the agent holds a refresh token, so a
  // renewal is a background HTTP call that can never surprise anyone with a
  // popup. That was the whole reason the web build had to be so careful here.
  async function renewSilently() {
    try {
      return await syncAuthFromAgent();
    } catch {
      return null;
    }
  }

  async function getValidToken() {
    const cached = loadStoredToken();
    if (cached) return cached;
    const renewed = await renewSilently();
    if (renewed) return renewed;
    if (isGuest() && (!googleConfigured || !agentAvailable)) {
      throw new Error('You are using LocaLinter as a guest. This needs a Google sign-in — use "Sign in with Google" first.');
    }
    return requestAccessToken({ silent: false });
  }

  /** A token if there is one to be had without asking; null for a guest. */
  async function tokenOrGuest() {
    const cached = loadStoredToken() || await renewSilently();
    if (cached) return cached;
    if (isGuest()) return null;
    return getValidToken();
  }

  /**
   * Guest path: read a sheet shared as "anyone with the link" through Google's
   * CSV export, which needs no credentials. Only the one tab (by gid) comes
   * back and the workbook title is not available.
   */
  async function fetchPublicSheetRows({ spreadsheetId, gid }) {
    const tab = gid == null ? 0 : gid;
    const notPublic = new Error('This sheet is not public. Share it as "Anyone with the link can view", or sign in with Google to open it.');
    let res;
    try {
      res = await fetch(`https://docs.google.com/spreadsheets/d/${encodeURIComponent(spreadsheetId)}/export?format=csv&gid=${tab}`);
    } catch {
      // A private sheet redirects to Google's login page, which the browser
      // reports as a network/CORS failure rather than a status code.
      throw notPublic;
    }
    const type = res.headers.get('content-type') || '';
    if (!res.ok || type.includes('text/html')) throw notPublic;
    const text = await res.text();
    const wb = XLSX.read(text, { type: 'string', raw: true });
    const ws = wb.Sheets[wb.SheetNames[0]];
    const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', raw: false, blankrows: false });
    return { rows, sheetTitle: `Tab ${tab}`, workbookTitle: 'Public sheet', sheetId: tab };
  }

  function parseSheetUrl(url) {
    if (!url) return null;
    const idMatch = url.match(/\/spreadsheets\/d\/([a-zA-Z0-9-_]+)/);
    if (!idMatch) return null;
    const gidMatch = url.match(/[#?&]gid=([0-9]+)/);
    return { spreadsheetId: idMatch[1], gid: gidMatch ? Number(gidMatch[1]) : null };
  }

  function colIndexToA1(idx) {
    let n = idx + 1, s = '';
    while (n > 0) {
      const r = (n - 1) % 26;
      s = String.fromCharCode(65 + r) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  }

  async function writeSheetCell({ spreadsheetId, sheetTitle, rowNum, colIndex, value }, retry = true) {
    const token = await getValidToken();
    const a1 = `${sheetTitle}!${colIndexToA1(colIndex)}${rowNum}`;
    const res = await fetch(
      `https://sheets.googleapis.com/v4/spreadsheets/${spreadsheetId}/values/${encodeURIComponent(a1)}?valueInputOption=RAW`,
      {
        method: 'PUT',
        headers: {
          Authorization: `Bearer ${token.access_token}`,
          'Content-Type': 'application/json',
        },
        body: JSON.stringify({ values: [[value]] }),
      },
    );
    if (res.status === 401) {
      // A token Google retired early: renew quietly and retry once before
      // making this the user's problem.
      if (retry && await renewSilently()) {
        return writeSheetCell({ spreadsheetId, sheetTitle, rowNum, colIndex, value }, false);
      }
      clearToken();
      updateAuthUI();
      throw new Error('Session expired. Please sign in again.');
    }
    if (res.status === 403) {
      let msg = 'Access denied. You may not have edit access to this sheet.';
      try {
        const err = await res.json();
        if (err.error && err.error.message) {
          if (err.error.message.toLowerCase().includes('insufficient')) {
            clearToken();
            updateAuthUI();
            msg = 'Insufficient permissions. Please sign in again and ensure you check the box to grant Google Sheets access.';
          } else {
            msg = err.error.message;
          }
        }
      } catch {}
      throw new Error(msg);
    }
    if (!res.ok) {
      let msg = `Sheets write failed (${res.status})`;
      try {
        const err = await res.json();
        if (err.error && err.error.message) msg = err.error.message;
      } catch {}
      throw new Error(msg);
    }
    return res.json();
  }

  async function sheetsApi(path, token, retry = true) {
    const res = await fetch(`https://sheets.googleapis.com/v4/spreadsheets${path}`, {
      headers: { Authorization: `Bearer ${token.access_token}` },
    });
    if (res.status === 401) {
      const renewed = retry ? await renewSilently() : null;
      if (renewed) return sheetsApi(path, renewed, false);
      clearToken();
      updateAuthUI();
      throw new Error('Session expired. Please sign in again.');
    }
    if (res.status === 403) {
      let msg = 'Access denied. You may not have view access to this sheet.';
      try {
        const err = await res.json();
        if (err.error && err.error.message) {
          if (err.error.message.toLowerCase().includes('insufficient')) {
            clearToken();
            updateAuthUI();
            msg = 'Insufficient permissions. Please sign in again and ensure you check the box to grant Google Sheets access.';
          } else {
            msg = err.error.message;
          }
        }
      } catch {}
      throw new Error(msg);
    }
    if (!res.ok) {
      let msg = `Sheets API error (${res.status})`;
      try {
        const err = await res.json();
        if (err.error && err.error.message) msg = err.error.message;
      } catch {}
      throw new Error(msg);
    }
    return res.json();
  }

  const refreshSheetBtn = document.getElementById('refresh-sheet-btn');
  let currentSheetRef = null; // { spreadsheetId, gid, sheetTitle }

  async function fetchSheetRows({ spreadsheetId, gid, preferredTitle }) {
    const token = await tokenOrGuest();
    if (!token) return fetchPublicSheetRows({ spreadsheetId, gid });
    let sheetTitle = preferredTitle;
    let workbookTitle = '';
    const meta = await sheetsApi(
      `/${spreadsheetId}?fields=properties.title,sheets.properties(title,sheetId)`,
      token,
    );
    workbookTitle = meta.properties.title;
    let chosen = null;
    if (preferredTitle) {
      chosen = (meta.sheets || []).find(s => s.properties.title === preferredTitle);
    }
    if (!chosen && gid != null) {
      chosen = (meta.sheets || []).find(s => s.properties.sheetId === gid);
    }
    if (!chosen) chosen = (meta.sheets || [])[0];
    if (!chosen) throw new Error('Spreadsheet has no sheets.');
    sheetTitle = chosen.properties.title;
    const data = await sheetsApi(
      `/${spreadsheetId}/values/${encodeURIComponent(sheetTitle)}`,
      token,
    );
    return { rows: data.values || [], sheetTitle, workbookTitle, sheetId: chosen.properties.sheetId };
  }

  function setLoadBtnLoading(isLoading) {
    const def = gsheetLoadBtn.querySelector('.gsheet-icon-default');
    const ld = gsheetLoadBtn.querySelector('.gsheet-icon-loading');
    const label = gsheetLoadBtn.querySelector('.gsheet-load-label');
    if (isLoading) {
      gsheetLoadBtn.classList.add('is-loading');
      gsheetLoadBtn.disabled = true;
      def && def.classList.add('hidden');
      ld && ld.classList.remove('hidden');
      if (label) label.textContent = 'Loading…';
    } else {
      gsheetLoadBtn.classList.remove('is-loading');
      gsheetLoadBtn.disabled = false;
      def && def.classList.remove('hidden');
      ld && ld.classList.add('hidden');
      if (label) label.textContent = 'Load Sheet';
    }
  }

  async function loadFromSheetUrl(rawUrl) {
    const parsed = parseSheetUrl(rawUrl);
    if (!parsed) {
      showToast('Invalid Google Sheets URL.', 'error');
      return;
    }
    if (!beginSheetLoad()) {
      showToast('Already loading a sheet — one moment.');
      return;
    }
    try {
      setLoadBtnLoading(true);
      showToast('Fetching sheet from Google…');
      const { rows, sheetTitle, workbookTitle, sheetId } = await fetchSheetRows({
        spreadsheetId: parsed.spreadsheetId,
        gid: parsed.gid,
      });
      if (!rows.length) {
        showToast('Sheet is empty.', 'error');
        return;
      }
      currentFileName = `${workbookTitle} — ${sheetTitle}`;
      currentRows = rows;
      currentSheetRef = { spreadsheetId: parsed.spreadsheetId, gid: sheetId, sheetTitle };
      saveToDB(currentFileName, currentRows, currentSheetRef);
      showLoadedState(currentFileName);
      validateData(currentRows);
      initSearchTab(currentRows);
      refreshSheetBtn.classList.remove('hidden');
      updateLinkSyncUI();
      showToast('Sheet loaded.');
    } catch (e) {
      showToast(e.message || 'Failed to load sheet.', 'error');
    } finally {
      setLoadBtnLoading(false);
      endSheetLoad();
    }
  }

  async function refreshCurrentSheet({ silent = false } = {}) {
    if (!currentSheetRef) return;
    try {
      refreshSheetBtn.disabled = true;
      refreshSheetBtn.classList.add('is-loading');
      const { rows, sheetTitle, workbookTitle, sheetId } = await fetchSheetRows({
        spreadsheetId: currentSheetRef.spreadsheetId,
        gid: currentSheetRef.gid,
        preferredTitle: currentSheetRef.sheetTitle,
      });
      if (!rows.length) {
        showToast('Sheet is empty.', 'error');
        return;
      }
      currentFileName = `${workbookTitle} — ${sheetTitle}`;
      currentRows = rows;
      currentSheetRef = { spreadsheetId: currentSheetRef.spreadsheetId, gid: sheetId, sheetTitle };
      saveToDB(currentFileName, currentRows, currentSheetRef);
      loadedFileName.textContent = `Loaded: ${currentFileName}`;
      validateData(currentRows);
      initSearchTab(currentRows);
      linkedSheetCache.delete(currentSheetRef.spreadsheetId);
      updateLinkSyncUI();
      if (!silent) showToast('Sheet refreshed.');
    } catch (e) {
      showToast(e.message || 'Failed to refresh.', 'error');
    } finally {
      refreshSheetBtn.disabled = false;
      refreshSheetBtn.classList.remove('is-loading');
    }
  }

  refreshSheetBtn.addEventListener('click', refreshCurrentSheet);

  gsheetLoadBtn.addEventListener('click', () => loadFromSheetUrl(gsheetUrlInput.value.trim()));
  gsheetUrlInput.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') {
      e.preventDefault();
      loadFromSheetUrl(gsheetUrlInput.value.trim());
    }
  });

  // ── Sheet presets (Dev / Staging / Global Prod / Latam Prod) ──
  const SHEET_PRESETS = {
    // Each environment is a sheet *and* the build it belongs to. Keeping the
    // package here means picking an environment points the device scan at the
    // right APK too, instead of leaving it to be typed correctly every time.
    dev:     { id: '1yyDiN-QlqXXNzFKVSA1NOINMBQyEex-0VYcnRwzZKzY', label: 'Dev',         pkg: 'com.indusgame.dev' },
    staging: { id: '17lZ5oMqMuCxX6dig--YvsmAM-MuP3w_nBtDgu3_z45A', label: 'Staging',     pkg: 'com.indusgame.staging' },
    prod:    { id: '1ucDqgNFb74WZCYbTVQSoUW2cTfBDZodR5ypSfC-fBBQ', label: 'Global Prod', pkg: 'com.indusgame.play' },
    latam:   { id: '1NdRYDmh-BxuQbfgaoeLeLcfSDalvISzOpbRxKkH1kPI', label: 'Latam Prod',  pkg: 'gg.primerush.play' },
    mena:    { id: '1XBJIQ9D1qbugTB3C8yk4KSTMjeuIiI4vsHQ1krCzghA', label: 'Mena Prod',   pkg: 'com.playhera.primerush' },
  };

  function presetKeyForSpreadsheetId(id) {
    if (!id) return null;
    const found = Object.entries(SHEET_PRESETS).find(([, p]) => p.id === id);
    return found ? found[0] : null;
  }

  document.querySelectorAll('.quick-open-btn').forEach(btn => {
    btn.addEventListener('click', () => {
      const preset = SHEET_PRESETS[btn.dataset.preset];
      if (!preset) return;
      loadFromSheetUrl(`https://docs.google.com/spreadsheets/d/${preset.id}/edit?gid=0#gid=0`);
    });
  });

  // One fetch at a time, whichever control started it. Two overlapping loads
  // resolve in completion order rather than click order, so the sheet you end
  // up on is not necessarily the one you asked for last.
  let sheetLoadInFlight = false;
  function beginSheetLoad() {
    if (sheetLoadInFlight) return false;
    sheetLoadInFlight = true;
    document.querySelectorAll('.quick-open-btn, #gsheet-load-btn').forEach(b => { b.disabled = true; });
    return true;
  }
  function endSheetLoad() {
    sheetLoadInFlight = false;
    document.querySelectorAll('.quick-open-btn, #gsheet-load-btn').forEach(b => { b.disabled = false; });
  }

  // ── Linked-sheet edit propagation ──
  const linkedSheetCache = new Map(); // spreadsheetId -> { sheetTitle, headerRow, keyToRowNum }
  const linkedSheetDenied = new Set(); // spreadsheetIds we've confirmed are inaccessible (403/404)
  const linkSyncToggle = document.getElementById('link-sync-toggle');
  const linkSyncWrap = document.getElementById('link-sync-wrap');
  const linkSyncCurrent = document.getElementById('link-sync-current');
  const linkSyncRefreshBtn = document.getElementById('link-sync-refresh-btn');

  if (linkSyncToggle) {
    linkSyncToggle.checked = localStorage.getItem('locaLinterLinkSync') === '1';
    linkSyncToggle.addEventListener('change', () => {
      localStorage.setItem('locaLinterLinkSync', linkSyncToggle.checked ? '1' : '0');
      if (linkSyncToggle.checked) linkedSheetCache.clear();
    });
  }
  if (linkSyncRefreshBtn) {
    linkSyncRefreshBtn.addEventListener('click', () => {
      linkedSheetCache.clear();
      linkedSheetDenied.clear();
      showToast('Linked sheets cache cleared.');
    });
  }

  function linkSyncEnabled() {
    return !!(linkSyncToggle && linkSyncToggle.checked);
  }

  function updateLinkSyncUI() {
    if (!linkSyncWrap) return;
    const presetKey = currentSheetRef && presetKeyForSpreadsheetId(currentSheetRef.spreadsheetId);
    if (presetKey) {
      linkSyncWrap.classList.remove('hidden');
      const others = Object.entries(SHEET_PRESETS)
        .filter(([k]) => k !== presetKey)
        .map(([, p]) => p.label)
        .join(' & ');
      if (linkSyncCurrent) {
        linkSyncCurrent.textContent = `Current: ${SHEET_PRESETS[presetKey].label} → mirrors to ${others}`;
      }
    } else {
      linkSyncWrap.classList.add('hidden');
    }
  }

  function normalizeKey(s) {
    return ((s || '') + '').trim().toLowerCase();
  }
  function normalizeHeader(s) {
    return ((s || '') + '').trim().replace(/^\$+/, '').toLowerCase();
  }

  async function getLinkedSheetData(spreadsheetId) {
    if (linkedSheetCache.has(spreadsheetId)) return linkedSheetCache.get(spreadsheetId);
    const { rows, sheetTitle } = await fetchSheetRows({ spreadsheetId, gid: 0 });
    const headerRow = rows[0] || [];
    const keyToRowNums = new Map(); // key -> [rowNum, ...]
    for (let i = 1; i < rows.length; i++) {
      const k = normalizeKey(rows[i] && rows[i][0]);
      if (!k) continue;
      const list = keyToRowNums.get(k);
      if (list) list.push(i + 1);
      else keyToRowNums.set(k, [i + 1]);
    }
    const data = { sheetTitle, headerRow, keyToRowNums };
    linkedSheetCache.set(spreadsheetId, data);
    return data;
  }

  function findHeaderColIndex(headerRow, target) {
    const t = normalizeHeader(target);
    if (!t) return -1;
    for (let i = 0; i < headerRow.length; i++) {
      if (normalizeHeader(headerRow[i]) === t) return i;
    }
    return -1;
  }

  async function propagateEditToLinkedSheets({ rowNum, colIndex, value, sourceKey }) {
    if (!linkSyncEnabled() || !currentSheetRef) return;
    const presetKey = presetKeyForSpreadsheetId(currentSheetRef.spreadsheetId);
    if (!presetKey) return;
    if (!currentRows || !currentRows[rowNum - 1] || !currentRows[0]) return;
    if (colIndex === 0) {
      showToast('Linked sync skipped — editing the key column is not propagated.', 'error');
      return;
    }

    const key = sourceKey != null
      ? ((sourceKey + '').trim())
      : ((currentRows[rowNum - 1][0] || '') + '').trim();
    const langHeader = ((currentRows[0][colIndex] || '') + '').trim();
    if (!key) { showToast('Linked sync skipped — row has no key.', 'error'); return; }
    if (!langHeader) { showToast('Linked sync skipped — column has no header.', 'error'); return; }

    const targets = Object.entries(SHEET_PRESETS).filter(([k]) => k !== presetKey);
    const results = [];
    for (const [, target] of targets) {
      if (linkedSheetDenied.has(target.id)) {
        results.push(`${target.label}: no access (skipped)`);
        continue;
      }
      try {
        const data = await getLinkedSheetData(target.id);
        const targetRows = data.keyToRowNums.get(normalizeKey(key));
        const targetCol = findHeaderColIndex(data.headerRow, langHeader);
        if (!targetRows || !targetRows.length) { results.push(`${target.label}: key not found`); continue; }
        if (targetCol < 0) { results.push(`${target.label}: language not found`); continue; }
        for (const rn of targetRows) {
          await writeSheetCell({
            spreadsheetId: target.id,
            sheetTitle: data.sheetTitle,
            rowNum: rn,
            colIndex: targetCol,
            value,
          });
        }
        const suffix = targetRows.length > 1 ? ` (${targetRows.length} rows)` : '';
        results.push(`${target.label} ✓${suffix}`);
      } catch (e) {
        const msg = (e && e.message) || 'error';
        if (/permission|403|not found|404/i.test(msg)) {
          linkedSheetDenied.add(target.id);
          results.push(`${target.label}: no access — won't retry this session`);
        } else {
          results.push(`${target.label}: ${msg}`);
        }
      }
    }
    if (results.length) {
      const ok = results.every(r => r.includes('✓'));
      showToast('Linked sync — ' + results.join(', '), ok ? undefined : 'error');
    }
  }

  /** Ask for the OAuth client JSON and hand it to the agent. Resolves true once saved. */
  function setUpGoogleClient() {
    return new Promise((resolve) => {
      gateClientFile.value = '';
      gateClientFile.onchange = async () => {
        const file = gateClientFile.files && gateClientFile.files[0];
        if (!file) return resolve(false);
        try {
          const parsed = JSON.parse(await file.text());
          const r = await agentAuth('client', { method: 'POST', body: JSON.stringify(parsed) });
          if (!r.ok) throw new Error(r.body.error || 'Could not save the client file.');
          googleConfigured = true;
          resolve(true);
        } catch (e) {
          const msg = e instanceof SyntaxError ? 'That file is not valid JSON.' : (e.message || String(e));
          if (!authGate.classList.contains('hidden')) setGateStatus(msg, true);
          else showToast(msg, 'error');
          resolve(false);
        }
      };
      gateClientFile.click();
    });
  }

  async function doSignIn() {
    const gated = !authGate.classList.contains('hidden');
    if (!agentAvailable) {
      const msg = 'Google sign-in runs through the desktop app. Start it with: cd desktop && npx electron .';
      if (gated) setGateStatus(msg, true); else showToast(msg, 'error');
      return;
    }
    if (!googleConfigured) {
      if (gated) setGateStatus('Choose your Google OAuth client file (google-client.json)…');
      if (!(await setUpGoogleClient())) return;
    }
    if (gated) {
      gateSignInBtn.disabled = true;
      setGateStatus('Opening Google…');
    }
    try {
      await requestAccessToken({ silent: false });
      showToast('Signed in to Google.');
    } catch (e) {
      if (gated) setGateStatus(e.message || 'Sign-in failed. Try again.', true);
      else showToast(e.message || 'Sign-in failed.', 'error');
    } finally {
      gateSignInBtn.disabled = false;
    }
  }
  function doSignOut() {
    const tok = loadStoredToken();
    const wasGuest = !tok && isGuest();
    if (tok) revokeToken(tok.access_token);
    clearToken({ forget: true });
    setGuest(false);
    updateAuthUI();
    showToast(wasGuest ? 'Left guest mode.' : 'Signed out.');
    if (wasGuest) prepareGate();
  }

  function doGuest() {
    setGuest(true);
    updateAuthUI();
    showToast('Continuing as guest.');
  }

  gsheetSignInBtn.addEventListener('click', doSignIn);
  headerSignInBtn.addEventListener('click', doSignIn);
  gateSignInBtn.addEventListener('click', doSignIn);
  gateGuestBtn.addEventListener('click', doGuest);
  accountSignOutBtn.addEventListener('click', () => {
    accountMenu.classList.add('hidden');
    accountBtn.setAttribute('aria-expanded', 'false');
    doSignOut();
  });
  accountBtn.addEventListener('click', (e) => {
    e.stopPropagation();
    const isHidden = accountMenu.classList.toggle('hidden');
    accountBtn.setAttribute('aria-expanded', String(!isHidden));
  });
  document.addEventListener('click', (e) => {
    if (!accountMenu.classList.contains('hidden') && !accountWidget.contains(e.target)) {
      accountMenu.classList.add('hidden');
      accountBtn.setAttribute('aria-expanded', 'false');
    }
  });
  document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape' && !accountMenu.classList.contains('hidden')) {
      accountMenu.classList.add('hidden');
      accountBtn.setAttribute('aria-expanded', 'false');
    }
  });
  updateAuthUI();

  prepareGate();

  async function prepareGate() {
    // The agent is the source of truth now, and it can renew from a refresh
    // token with no UI — so a returning user is simply signed in, rather than
    // being shown a gate and asked to click through one they already passed.
    gateSignInBtn.disabled = true;
    gateSignInBtn.classList.remove('hidden');
    gateGuestBtn.classList.add('hidden');
    setGateStatus('Checking your session…');

    const offerGuest = (msg, isError = false) => {
      gateGuestBtn.classList.remove('hidden');
      gateGuestBtn.disabled = false;
      setGateStatus(msg, isError);
    };

    let status;
    try {
      status = await agentAuth('session');
    } catch {
      status = null;
    }
    // No agent behind this page (static dev server) or an agent too old to
    // answer: Google sign-in cannot work here, guest can.
    if (!status || !status.ok) {
      agentAvailable = false;
      googleConfigured = false;
      updateAuthUI();
      gateSignInBtn.disabled = false;   // clicking explains where sign-in works
      offerGuest('Google sign-in needs the desktop app (the local service is not running here). Continue as a guest.');
      return;
    }
    agentAvailable = true;
    googleConfigured = !!status.body.configured;
    updateAuthUI();
    if (!googleConfigured) {
      gateSignInBtn.disabled = false;   // clicking asks for the OAuth client file
      const msg = 'Google sign-in is not set up yet — continuing with Google will ask for your OAuth client file.';
      if (status.body.guestAllowed) offerGuest(msg + ' Or continue as a guest.');
      else setGateStatus(msg);
      return;
    }
    if (status.body.guestAllowed) gateGuestBtn.classList.remove('hidden');

    try {
      if (await syncAuthFromAgent()) {
        updateAuthUI();
        return;                       // already signed in; the gate never shows
      }
    } catch (e) {
      setGateStatus(e.message, true); // wrong domain — say so and stop
      return;
    }

    const returning = status.body.session && status.body.session.user;
    if (returning && returning.email) {
      gateSignInBtn.querySelector('span').textContent = `Continue as ${returning.email}`;
      setGateStatus('Your session expired. One click puts you back.');
    } else {
      setGateStatus('Sign-in opens in your browser, then come back here.');
    }
    gateSignInBtn.disabled = false;
  }

  // Initial load check
  loadFromDB((data) => {
    currentFileName = data.fileName;
    currentRows = data.rows;
    currentSheetRef = data.sheetRef || null;
    showLoadedState(currentFileName);

    // Always validate the cached rows first. Validation used to be skipped
    // whenever an auto-refresh was going to run, on the assumption the refresh
    // would do it — so any failed refresh (expired token, no network, an empty
    // response) left a named sheet on screen with no results, no counts and
    // nothing but a toast that had already faded. The refresh is an upgrade,
    // never a prerequisite: you get the cached sheet immediately, and fresher
    // numbers a moment later if the network agrees.
    validateData(currentRows);
    initSearchTab(currentRows);

    if (currentSheetRef) {
      refreshSheetBtn.classList.remove('hidden');
      if (loadStoredToken()) {
        // Yield two frames so the spinner reaches the compositor before the
        // refresh's own validate pass blocks the main thread.
        requestAnimationFrame(() => requestAnimationFrame(() => refreshCurrentSheet({ silent: true })));
      }
    }

    // Restore active tab after data is ready
    const savedTab = localStorage.getItem('locaLinterActiveTab');
    if (savedTab) {
      switchTab(savedTab);
    }
  });

  function checkBrackets(text) {
    const stack = [];
    const pairs = { ')': '(', ']': '[', '}': '{' };
    const opening = ['(', '[', '{'];
    for (let i = 0; i < text.length; i++) {
      const char = text[i];
      if (opening.includes(char)) {
        stack.push({ char, index: i });
      } else if (pairs[char]) {
        if (stack.length === 0) {
          return `Unmatched closing bracket '${char}'`;
        }
        const last = stack.pop();
        if (last.char !== pairs[char]) {
          return `Mismatched bracket '${char}' (expected closing for '${last.char}')`;
        }
      }
    }
    if (stack.length > 0) {
      return `Unclosed bracket '${stack[stack.length - 1].char}'`;
    }
    return null;
  }

  function extractVars(text) {
    const varRegex = /{[a-zA-Z0-9_.]+}/g;
    return text.match(varRegex) || [];
  }

  function extractTags(text) {
    const tagRegex = /<[^>]+>/g;
    return text.match(tagRegex) || [];
  }

  function countLineBreaks(text) {
    return (text.match(/\n/g) || []).length;
  }

  function getCoalescedHeaders(rows) {
    if (!rows || rows.length === 0) return [];
    const headerRow = rows[0] || [];

    // Use only columns that have a named header in Row 0.
    // Data extending beyond the last named header is stray/phantom data and should be ignored.
    let namedLen = headerRow.length;
    while (namedLen > 0 && (!headerRow[namedLen - 1] || String(headerRow[namedLen - 1]).trim() === '')) {
      namedLen--;
    }

    const headers = Array.from({ length: namedLen }, (_, i) => {
      const h = headerRow[i];
      return (h != null && String(h).trim()) ? String(h).trim() : `Col ${i + 1}`;
    });
    return headers;
  }

  function validateData(rows) {
    if (!rows || rows.length < 2) return;
    const headers = getCoalescedHeaders(rows);

    // Get current ignore list
    const ignoreVal = (ignoreListInput.value || '').toLowerCase();
    const ignoredTermsList = ignoreVal.split(',').map(s => s.trim()).filter(Boolean);

    // Find base language (English)
    let englishColIndex = -1;
    for (let i = 0; i < headers.length; i++) {
      if (headers[i] && headers[i].toLowerCase() === 'english') {
        englishColIndex = i;
        break;
      }
    }

    if (englishColIndex === -1) {
      // Fallback: assume column 1 is English
      englishColIndex = 1;
    }

    const formatIssues = [];
    const missingIssues = [];
    let rowsScanned = rows.length - 1;

    for (let rowIndex = 1; rowIndex < rows.length; rowIndex++) {
      const row = rows[rowIndex];
      if (!row || row.length === 0) continue;

      const keyInfo = row[0] || `Row ${rowIndex + 1}`;
      const englishText = row[englishColIndex] ? String(row[englishColIndex]) : "";
      const englishVars = extractVars(englishText);

      // Check if row has ANY target translations
      let hasAnyTranslation = false;
      for (let col = 1; col < headers.length; col++) {
        if (col === englishColIndex) continue;
        if (row[col] && String(row[col]).trim() !== "") {
          hasAnyTranslation = true;
          break;
        }
      }

      // Validate base language first (English)
      if (englishText) {
        let baseBracketErr = checkBrackets(englishText);
        if (baseBracketErr) {
          formatIssues.push({ key: keyInfo, rowNum: rowIndex + 1, lang: headers[englishColIndex] || "English", err: `Base text err: ${baseBracketErr}`, snippet: englishText });
        }
      }

      // If there are zero translations for this string across all languages, it's likely a non-localized string (character name, weapon skin, etc.). Skip flagging missing languages.
      if (!hasAnyTranslation) {
        continue;
      }

      // Ignore specifically requested terms (matching english text or keyInfo substring)
      const isIgnored = ignoredTermsList.some(term =>
        (keyInfo && keyInfo.toLowerCase().includes(term)) ||
        (englishText && englishText.toLowerCase() === term)
      );

      // Hardcode exclusion for voice comms (e.g. Config.AudioEmitter.VoiceComms)
      const isConfigVoiceComm = keyInfo && keyInfo.toLowerCase().startsWith('config.');

      if (isIgnored || isConfigVoiceComm) {
        continue;
      }

      for (let col = 1; col < headers.length; col++) {
        if (col === englishColIndex) continue;

        let targetText = row[col];
        // Strictly evaluate if the cell is completely empty or just whitespace
        if (targetText === undefined || targetText === null || String(targetText).trim() === "") {
          if (englishText && String(englishText).trim() !== "") {
            missingIssues.push({
              key: keyInfo,
              rowNum: rowIndex + 1,
              colIndex: col,
              lang: headers[col] || `Col ${col}`,
              englishText: englishText
            });
          }
          continue;
        }

        // It has text, ensure we operate on a string
        targetText = String(targetText);

        // 1. Check Brackets (General nesting/mismatch)
        let bracketErr = checkBrackets(targetText);
        let formatErrs = [];
        if (bracketErr) formatErrs.push(bracketErr);

        // 2. Check Variables match
        if (englishText) {
          const englishVars = extractVars(englishText);
          const targetVars = extractVars(targetText);
          const missingVars = englishVars.filter(v => !targetVars.includes(v));
          const extraVars = targetVars.filter(v => !englishVars.includes(v));

          if (missingVars.length > 0) formatErrs.push(`Missing vars: ${missingVars.join(', ')}`);
          if (extraVars.length > 0) formatErrs.push(`Extra vars: ${extraVars.join(', ')}`);

          // 3. Check Tags match (e.g. <color=red>)
          const englishTags = extractTags(englishText);
          const targetTags = extractTags(targetText);
          const missingTags = englishTags.filter(t => !targetTags.includes(t));
          const extraTags = targetTags.filter(t => !englishTags.includes(t));

          if (missingTags.length > 0) formatErrs.push(`Missing tags: ${missingTags.join(' ')}`);
          if (extraTags.length > 0) formatErrs.push(`Extra tags: ${extraTags.join(' ')}`);

          // 4. Check Newlines (\n)
          const englishNL = countLineBreaks(englishText);
          const targetNL = countLineBreaks(targetText);
          if (englishNL !== targetNL) {
            formatErrs.push(`Newline mismatch: expected ${englishNL}, found ${targetNL}`);
          }

          // 5. Check Leading/Trailing Whitespace
          if (englishText.startsWith(' ') && !targetText.startsWith(' ')) formatErrs.push('Missing leading space');
          if (!englishText.startsWith(' ') && targetText.startsWith(' ')) formatErrs.push('Extra leading space');
          if (englishText.endsWith(' ') && !targetText.endsWith(' ')) formatErrs.push('Missing trailing space');
          if (!englishText.endsWith(' ') && targetText.endsWith(' ')) formatErrs.push('Extra trailing space');
        }

        // 6. Check for Double Spaces (Internal consistency)
        if (targetText.includes('  ')) {
          formatErrs.push('Contains double spaces');
        }

        if (formatErrs.length > 0) {
          formatIssues.push({
            key: keyInfo,
            rowNum: rowIndex + 1,
            lang: headers[col] || `Col ${col}`,
            err: formatErrs.join('; '),
            snippet: targetText
          });
        }
      }
    }

    allFormatIssues = formatIssues;
    allMissingIssues = missingIssues;
    currentScannedCount = rowsScanned;

    populateFilter(formatIssues, missingIssues);
    renderResults(rowsScanned, formatIssues, missingIssues);
  }

  function populateFilter(formatIssues, missingIssues) {
    const allIssues = [...formatIssues, ...missingIssues];
    const languages = [...new Set(allIssues.map(i => i.lang))].sort();
    const currentValue = langFilter.value;

    // Clear except "All"
    langFilter.innerHTML = '<option value="all">All Languages</option>';

    languages.forEach(lang => {
      const option = document.createElement('option');
      option.value = lang;
      option.textContent = lang;
      langFilter.appendChild(option);
    });

    // Restore value if it still exists
    if ([...langFilter.options].some(o => o.value === currentValue)) {
      langFilter.value = currentValue;
    }
  }

  function filterResults() {
    const selectedLang = langFilter.value;
    const fQuery = scanResults.format.query.toLowerCase();
    const mQuery = scanResults.missing.query.toLowerCase();

    const filteredFormat = allFormatIssues.filter(i => {
      const matchLang = selectedLang === 'all' || i.lang === selectedLang;
      const matchQuery = !fQuery || i.key.toLowerCase().includes(fQuery) || i.err.toLowerCase().includes(fQuery) || i.snippet.toLowerCase().includes(fQuery);
      return matchLang && matchQuery;
    });

    const filteredMissing = allMissingIssues.filter(i => {
      const matchLang = selectedLang === 'all' || i.lang === selectedLang;
      const matchQuery = !mQuery || i.key.toLowerCase().includes(mQuery) || i.englishText.toLowerCase().includes(mQuery);
      return matchLang && matchQuery;
    });

    // Reset pagination on filter
    scanResults.format.page = 1;
    scanResults.missing.page = 1;

    renderResults(currentScannedCount, filteredFormat, filteredMissing, true);
  }

  function renderPagination(container, currentPage, totalPages, totalItems, pageSize, onPageChange) {
    container.innerHTML = '';
    if (totalPages <= 1) {
      container.style.display = 'none';
      return;
    }
    container.style.display = 'flex';

    const mk = (label, pg, disabled, active) => {
      const b = document.createElement('button');
      b.className = 'spg-btn' + (active ? ' active' : '');
      b.textContent = label;
      b.disabled = !!disabled;
      b.addEventListener('click', () => onPageChange(pg));
      return b;
    };

    container.appendChild(mk('‹', currentPage - 1, currentPage === 1));
    const range = new Set([1, totalPages]);
    for (let i = Math.max(2, currentPage - 2); i <= Math.min(totalPages - 1, currentPage + 2); i++) range.add(i);
    let last = 0;
    [...range].sort((a, b) => a - b).forEach(p => {
      if (p - last > 1) {
        const el = document.createElement('span');
        el.className = 'spg-ellipsis';
        el.textContent = '…';
        container.appendChild(el);
      }
      container.appendChild(mk(p, p, false, p === currentPage));
      last = p;
    });
    container.appendChild(mk('›', currentPage + 1, currentPage === totalPages));

    const info = document.createElement('span');
    info.className = 'spg-info';
    info.textContent = `${(currentPage - 1) * pageSize + 1}–${Math.min(currentPage * pageSize, totalItems)} of ${totalItems.toLocaleString()}`;
    container.appendChild(info);
  }

  function renderFormatPage(issues, isFiltered) {
    const total = issues.length;
    const pageSize = scanResults.format.pageSize;
    const totalPg = Math.max(1, Math.ceil(total / pageSize));
    scanResults.format.page = Math.min(scanResults.format.page, totalPg);
    const start = (scanResults.format.page - 1) * pageSize;
    const pageIssues = issues.slice(start, start + pageSize);

    const filters = [];
    if (langFilter.value !== 'all') filters.push(`<strong>${escapeHtml(langFilter.value)}</strong>`);
    if (scanResults.format.query) filters.push(`"<strong>${escapeHtml(scanResults.format.query)}</strong>"`);
    
    formatSummary.innerHTML = `Found <span class="srch-count">${total.toLocaleString()}</span> issue${total !== 1 ? 's' : ''}${filters.length ? ` for ${filters.join(' and ')}` : ''}`;

    resultsBody.innerHTML = '';
    if (total === 0) {
      resultsBody.innerHTML = `<tr><td colspan="4" class="success-state"><h3>No formatting issues!</h3></td></tr>`;
    } else {
      pageIssues.forEach(issue => {
        const tr = document.createElement('tr');
        const rowSpan = issue.rowNum ? ` <span class="row-num" title="Excel Row Number">(Row ${issue.rowNum})</span>` : '';
        tr.innerHTML = `
          <td><strong>${escapeHtml(issue.key)}</strong>${rowSpan}</td>
          <td>${escapeHtml(issue.lang)}</td>
          <td class="issue-cell">${escapeHtml(issue.err)}</td>
          <td><span class="text-snippet" dir="auto">${escapeHtml(issue.snippet)}</span></td>
        `;
        resultsBody.appendChild(tr);
      });
    }

    renderPagination(formatPagination, scanResults.format.page, totalPg, total, pageSize, (pg) => {
      scanResults.format.page = pg;
      renderFormatPage(issues, isFiltered);
      document.getElementById('format-table-wrap').scrollIntoView({ behavior: 'smooth' });
    });
  }

  function renderMissingPage(issues, isFiltered) {
    const total = issues.length;
    const pageSize = scanResults.missing.pageSize;
    const totalPg = Math.max(1, Math.ceil(total / pageSize));
    scanResults.missing.page = Math.min(scanResults.missing.page, totalPg);
    const start = (scanResults.missing.page - 1) * pageSize;
    const pageIssues = issues.slice(start, start + pageSize);

    const filters = [];
    if (langFilter.value !== 'all') filters.push(`<strong>${escapeHtml(langFilter.value)}</strong>`);
    if (scanResults.missing.query) filters.push(`"<strong>${escapeHtml(scanResults.missing.query)}</strong>"`);
    
    missingSummary.innerHTML = `Found <span class="srch-count">${total.toLocaleString()}</span> missing item${total !== 1 ? 's' : ''}${filters.length ? ` for ${filters.join(' and ')}` : ''}`;

    missingBody.innerHTML = '';
    if (total === 0) {
      missingBody.innerHTML = `<tr><td colspan="4" class="success-state"><h3>All localizations present!</h3></td></tr>`;
    } else {
      pageIssues.forEach(issue => {
        const tr = document.createElement('tr');
        const langCode = getLangCodeForName(issue.lang);
        const rowSpan = issue.rowNum ? ` <span class="row-num" title="Excel Row Number">(Row ${issue.rowNum})</span>` : '';
        tr.dataset.rowNum = issue.rowNum;
        tr.dataset.colIndex = issue.colIndex != null ? issue.colIndex : '';
        tr.innerHTML = `
          <td><strong>${escapeHtml(issue.key)}</strong>${rowSpan}</td>
          <td>${escapeHtml(issue.lang)}</td>
          <td><span class="text-snippet" dir="auto">${escapeHtml(issue.englishText)}</span></td>
          <td class="inline-trans-cell">
            <button class="btn sm-btn inline-translate-btn" data-text="${escapeHtml(issue.englishText)}" data-lang="${langCode}">
              <svg xmlns="http://www.w3.org/2000/svg" width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M18 13v6a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V8a2 2 0 0 1 2-2h6"></path><polyline points="15 3 21 3 21 9"></polyline><line x1="10" y1="14" x2="21" y2="3"></line></svg>
              Translate
            </button>
          </td>
        `;
        missingBody.appendChild(tr);
      });
    }

    renderPagination(missingPagination, scanResults.missing.page, totalPg, total, pageSize, (pg) => {
      scanResults.missing.page = pg;
      renderMissingPage(issues, isFiltered);
      document.getElementById('missing-table-wrap').scrollIntoView({ behavior: 'smooth' });
    });
  }

  function renderResults(scannedCount, formatIssues, missingIssues, isFiltered = false) {
    resultsContainer.classList.remove('hidden');
    container.classList.add('has-results');
    dropzone.classList.add('file-loaded');
    statScanned.textContent = scannedCount.toLocaleString();

    const totalFormat = allFormatIssues.length;
    const totalMissing = allMissingIssues.length;
    const totalIssues = totalFormat + totalMissing;

    setBadge(badgeFormat, allFormatIssues.length);
    setBadge(badgeMissing, allMissingIssues.length);

    // If it's a fresh scan (not filtered), reset pages
    if (!isFiltered) {
      scanResults.format.page = 1;
      scanResults.missing.page = 1;
    }

    renderFormatPage(formatIssues, isFiltered);
    renderMissingPage(missingIssues, isFiltered);

    const breakdown = document.getElementById('stat-issues-breakdown');

    if (totalIssues === 0) {
      statIssuesContainer.className = 'stat-pill success';
      statIssues.textContent = 'None';
      if (breakdown) breakdown.textContent = 'Nothing to fix in this sheet';
      return;
    }

    statIssuesContainer.className = 'stat-pill danger';
    let issuesText = `${totalIssues.toLocaleString()}`;
    if (isFiltered) {
      issuesText += ` · ${(formatIssues.length + missingIssues.length).toLocaleString()} in ${langFilter.value}`;
    }
    statIssues.textContent = issuesText;
    // Spelling out the split is what stops the pill reading as a contradiction
    // of the count on the tab you are looking at.
    if (breakdown) {
      breakdown.textContent =
        `${totalFormat.toLocaleString()} format · ${totalMissing.toLocaleString()} missing`;
    }
  }

  function getLangCodeForName(langName) {
    const langMap = {
      'french': 'fr', 'spanish': 'es', 'german': 'de', 'italian': 'it',
      'portuguese': 'pt', 'russian': 'ru', 'japanese': 'ja', 'korean': 'ko',
      'chinese': 'zh-CN', 'arabic': 'ar', 'hindi': 'hi', 'turkish': 'tr',
      'dutch': 'nl', 'polish': 'pl', 'vietnamese': 'vi', 'thai': 'th',
      'indonesian': 'id', 'swedish': 'sv', 'danish': 'da', 'finnish': 'fi'
    };

    let tl = 'auto';
    const langLower = (langName || "").toLowerCase();
    for (const [key, val] of Object.entries(langMap)) {
      if (langLower.includes(key)) {
        tl = val;
        break;
      }
    }
    return tl;
  }

  /**
   * Returns { text, detected, error }. `error` is null on success and a short
   * reason otherwise — callers must branch on it rather than sniffing the text,
   * or a translation that legitimately begins with "Error" reads as a failure.
   *
   * Two sources are tried in order. /api/translate is a serverless function
   * that adds a User-Agent and a day of caching, so it is preferred wherever
   * it exists; a static dev server (`npm run dev`) has no such route and
   * answers 404, so we fall through to Google directly, which serves
   * `Access-Control-Allow-Origin: *` and works from the browser.
   */
  async function fetchTranslation(text, sourceLang, targetLang) {
    if (!text.trim()) return { text: '', detected: '', error: null };
    const leadMatch = text.match(/^\s*/);
    const trailMatch = text.match(/\s*$/);
    const lead = leadMatch ? leadMatch[0] : '';
    const trail = trailMatch ? trailMatch[0] : '';
    const trimmed = text.slice(lead.length, text.length - trail.length);
    const q = encodeURIComponent(trimmed);

    const direct = `https://translate.googleapis.com/translate_a/single?client=gtx&sl=${sourceLang}&tl=${targetLang}&dt=t&q=${q}`;
    const isHttp = location.protocol === 'http:' || location.protocol === 'https:';
    const sources = isHttp
      ? [`/api/translate?sl=${sourceLang}&tl=${targetLang}&q=${q}`, direct]
      : [direct];

    let reason = '';
    for (const url of sources) {
      try {
        const response = await fetch(url);
        if (!response.ok) {
          reason = `the translation service returned ${response.status}`;
          continue;
        }
        const data = await response.json();
        const segments = data && data[0];
        if (!Array.isArray(segments)) {
          reason = 'the translation service sent something unexpected';
          continue;
        }
        const transText = segments.map(x => x[0]).join('');
        const detected = sourceLang === 'auto' && data[2] ? data[2] : '';
        return { text: lead + transText + trail, detected, error: null };
      } catch (e) {
        // A dead network or a non-JSON body both land here.
        reason = e && e.message ? e.message : String(e);
      }
    }
    console.error('Translation failed:', reason);
    return { text: '', detected: '', error: reason || 'the translation service could not be reached' };
  }

  function escapeHtml(unsafe) {
    return (unsafe || "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;").replace(/'/g, "&#039;");
  }

  /* ============================================================
     SEARCH TAB
     ============================================================ */

  function initSearchTab(rows) {
    if (!rows || rows.length < 1) return;
    const headers = getCoalescedHeaders(rows);
    srch.allCols = headers;

    const savedColsStr = localStorage.getItem('locaLinterSearchCols');
    if (savedColsStr) {
      try {
        const savedCols = JSON.parse(savedColsStr);
        srch.cols = headers.filter(h => savedCols.includes(h));
        if (srch.cols.length === 0) srch.cols = [...headers];
      } catch (e) {
        srch.cols = [...headers];
      }
    } else {
      srch.cols = [...headers];
    }

    const savedCase = localStorage.getItem('locaLinterSearchCase');
    if (savedCase) {
      sCaseChk.checked = savedCase === 'true';
      srch.caseSensitive = sCaseChk.checked;
    }

    // Search owns its own wrap setting now; re-apply it when the sheet loads,
    // because the table wrapper is rebuilt along with the results.
    setSearchWrap(localStorage.getItem('locaLinterSearchWrap') !== 'false');

    srch.rows = buildFlatRows(rows, headers);

    // Restore search query
    const savedQuery = localStorage.getItem('locaLinterSearchQuery');
    if (savedQuery !== null && savedQuery !== undefined) {
      srch.query = savedQuery;
      searchQueryInput.value = savedQuery;
      searchClearX.style.display = srch.query ? 'flex' : 'none';
    } else {
      srch.query = '';
      searchQueryInput.value = '';
      searchClearX.style.display = 'none';
    }

    // Restore match mode
    const savedMode = localStorage.getItem('locaLinterSearchMode');
    if (savedMode) {
      srch.mode = savedMode;
      searchModesEl.querySelectorAll('.smode').forEach(btn => {
        btn.classList.toggle('active', btn.dataset.mode === savedMode);
      });
    }

    srch.page = 1;
    buildColChips(headers);
    renderSearch();
  }

  function buildFlatRows(rawRows, headers) {
    const flat = [];
    for (let i = 1; i < rawRows.length; i++) {
      const r = rawRows[i];
      if (!r || r.every(c => c == null || String(c).trim() === '')) continue;
      const obj = {};
      headers.forEach((h, idx) => { obj[h] = r[idx] != null ? String(r[idx]) : ''; });
      obj.__rowNum = i + 1;
      flat.push(obj);
    }
    return flat;
  }

  function buildColChips(headers) {
    searchColChips.innerHTML = '';
    if (headers.length <= 1) {
      searchColChips.parentElement.style.display = 'none';
      return;
    }
    searchColChips.parentElement.style.display = 'flex';

    const actions = document.createElement('div');
    actions.style.display = 'flex';
    actions.style.gap = '0.5rem';
    actions.style.marginBottom = '0.6rem';

    const selectAll = document.createElement('button');
    selectAll.className = 'smode';
    selectAll.style.padding = '0.15rem 0.5rem';
    selectAll.textContent = 'Select All';

    const clearAll = document.createElement('button');
    clearAll.className = 'smode';
    clearAll.style.padding = '0.15rem 0.5rem';
    clearAll.textContent = 'Clear All';

    actions.appendChild(selectAll);
    actions.appendChild(clearAll);
    searchColChips.appendChild(actions);

    const grid = document.createElement('div');
    grid.className = 'cols-grid';

    const checkboxes = [];

    function updateAll() {
      checkboxes.forEach(cb => {
        cb.checked = srch.cols.includes(cb.dataset.col);
      });
      localStorage.setItem('locaLinterSearchCols', JSON.stringify(srch.cols));
      srch.page = 1;
      renderSearch();
    }

    selectAll.onclick = () => { srch.cols = [...headers]; updateAll(); };
    clearAll.onclick = () => { srch.cols = []; updateAll(); };

    headers.forEach(col => {
      const label = document.createElement('label');
      label.className = 'col-checkbox';

      const checkbox = document.createElement('input');
      checkbox.type = 'checkbox';
      checkbox.dataset.col = col;
      checkbox.checked = srch.cols.includes(col);

      const text = document.createElement('span');
      text.textContent = col;

      label.appendChild(checkbox);
      label.appendChild(text);

      checkbox.addEventListener('change', () => {
        if (checkbox.checked) {
          srch.cols.push(col);
        } else {
          if (srch.cols.length === 1) {
            checkbox.checked = true;
            return;
          }
          srch.cols = srch.cols.filter(c => c !== col);
        }
        updateAll();
      });

      checkboxes.push(checkbox);
      grid.appendChild(label);
    });

    searchColChips.appendChild(grid);
  }

  // ── Search matcher ──
  function buildMatcher(query, mode, cs) {
    const q = cs ? query : query.toLowerCase();
    const esc = s => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    switch (mode) {
      case 'exact': return v => (cs ? v : v.toLowerCase()) === q;
      case 'startsWith': return v => (cs ? v : v.toLowerCase()).startsWith(q);
      case 'endsWith': return v => (cs ? v : v.toLowerCase()).endsWith(q);
      case 'word': try { const wr = new RegExp(`\\b${esc(query)}\\b`, cs ? 'g' : 'gi'); return v => wr.test(v); } catch (_) { return () => false; }
      case 'regex': try { const rr = new RegExp(query, cs ? 'g' : 'gi'); return v => rr.test(v); } catch (_) { return () => false; }
      default: return v => (cs ? v : v.toLowerCase()).includes(q);
    }
  }

  function getSearchResults() {
    if (!srch.query.trim()) return srch.rows;
    const matcher = buildMatcher(srch.query, srch.mode, srch.caseSensitive);
    return srch.rows.filter(row => srch.cols.some(col => matcher(row[col] ?? '')));
  }

  // ── Highlight matches ──
  function hlMatch(text, query, mode, cs) {
    if (!query) return escapeHtml(text);
    const esc = s => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    try {
      let pat;
      if (mode === 'regex') pat = query;
      else if (mode === 'word') pat = `\\b${esc(query)}\\b`;
      else if (mode === 'startsWith') pat = `^${esc(query)}`;
      else if (mode === 'endsWith') pat = `${esc(query)}$`;
      else if (mode === 'exact') pat = `^${esc(query)}$`;
      else pat = esc(query);
      const re = new RegExp(`(${pat})`, cs ? 'g' : 'gi');
      return text.split(re).map((p, i) =>
        i % 2 === 1 ? `<mark class="srch-hl">${escapeHtml(p)}</mark>` : escapeHtml(p)
      ).join('');
    } catch (_) { return escapeHtml(text); }
  }

  // ── Render search results ──
  function renderSearch() {
    const query = srch.query.trim();
    const matched = getSearchResults();
    const total = matched.length;
    const totalPg = Math.max(1, Math.ceil(total / srch.pageSize));
    srch.page = Math.min(srch.page, totalPg);
    const start = (srch.page - 1) * srch.pageSize;
    const pageRows = matched.slice(start, start + srch.pageSize);

    // Summary
    if (!srch.rows.length) {
      searchSummary.textContent = 'Load a file and type a query to search.';
      searchTableWrap.style.display = 'none';
      searchPagination.innerHTML = '';
      return;
    }
    if (!query) {
      searchSummary.innerHTML = `<span class="srch-count">${srch.rows.length.toLocaleString()}</span> rows loaded — type a query above.`;
      searchTableWrap.style.display = 'none';
      searchPagination.innerHTML = '';
      return;
    }

    searchSummary.innerHTML =
      `<span class="srch-count">${total.toLocaleString()}</span> result${total !== 1 ? 's' : ''} for
       <strong>&ldquo;${escapeHtml(query)}&rdquo;</strong>
       <span class="srch-mode-tag">${srch.mode}</span>
       <span class="srch-of">of ${srch.rows.length.toLocaleString()} rows</span>`;

    // Determine which columns to display (Always show Key [idx 0], plus any selected columns)
    const displayCols = srch.allCols.filter((col, idx) => idx === 0 || srch.cols.includes(col));

    // Build table head. The column count drives the wrapped layout's
    // per-column floor, so it has to travel with the head.
    searchTableWrap.style.setProperty('--cols', displayCols.length);
    searchThead.innerHTML = '';
    const hr = document.createElement('tr');
    displayCols.forEach(col => {
      const th = document.createElement('th');
      th.textContent = col;
      hr.appendChild(th);
    });
    searchThead.appendChild(hr);

    // Build table body
    searchTbody.innerHTML = '';
    if (!pageRows.length) {
      const tr = document.createElement('tr');
      tr.innerHTML = `<td colspan="${displayCols.length}" class="empty-result"><h3>No matches found</h3><p>Try a different mode or query.</p></td>`;
      searchTbody.appendChild(tr);
    } else {
      const editable = !!currentSheetRef;
      pageRows.forEach(row => {
        const tr = document.createElement('tr');
        if (row.__rowNum) tr.dataset.rowNum = row.__rowNum;
        displayCols.forEach(col => {
          const td = document.createElement('td');
          const val = row[col] ?? '';
          td.setAttribute('dir', 'auto');
          td.innerHTML = srch.cols.includes(col) && query
            ? hlMatch(val, query, srch.mode, srch.caseSensitive)
            : escapeHtml(val);
          td.title = val;
          if (editable) {
            const colIdx = srch.allCols.indexOf(col);
            if (colIdx >= 0) {
              td.contentEditable = 'true';
              td.spellcheck = false;
              td.classList.add('editable-cell');
              td.dataset.colIndex = colIdx;
              td.dataset.original = val;
            }
          }
          tr.appendChild(td);
        });
        searchTbody.appendChild(tr);
      });
    }
    searchTableWrap.style.display = '';

    // Pagination
    renderPagination(searchPagination, srch.page, totalPg, total, srch.pageSize, (pg) => {
      srch.page = pg;
      renderSearch();
      document.getElementById('tab-search').scrollIntoView({ behavior: 'smooth' });
    });
  }


  // ── Search event listeners ──
  let srchDebounce;
  searchQueryInput.addEventListener('input', () => {
    srch.query = searchQueryInput.value;
    localStorage.setItem('locaLinterSearchQuery', srch.query);
    searchClearX.style.display = srch.query ? 'flex' : 'none';
    srch.page = 1;
    clearTimeout(srchDebounce);
    srchDebounce = setTimeout(renderSearch, 150);
  });
  searchQueryInput.addEventListener('keydown', e => {
    if (e.key === 'Escape') { searchQueryInput.value = ''; srch.query = ''; searchClearX.style.display = 'none'; srch.page = 1; renderSearch(); }
  });
  searchClearX.addEventListener('click', () => {
    searchQueryInput.value = ''; srch.query = '';
    localStorage.setItem('locaLinterSearchQuery', '');
    searchClearX.style.display = 'none'; srch.page = 1; renderSearch(); searchQueryInput.focus();
  });

  searchOptionsBtn.addEventListener('click', () => {
    searchOptionsPanel.classList.toggle('hidden');
    if (!searchOptionsPanel.classList.contains('hidden')) {
      searchOptionsBtn.style.color = 'var(--text)';
    } else {
      searchOptionsBtn.style.color = 'var(--muted)';
    }
  });

  let searchDebounce;
  searchModesEl.addEventListener('click', e => {
    const btn = e.target.closest('.smode');
    if (!btn) return;
    searchModesEl.querySelectorAll('.smode').forEach(b => b.classList.remove('active'));
    btn.classList.add('active');
    srch.mode = btn.dataset.mode;
    localStorage.setItem('locaLinterSearchMode', srch.mode);
    srch.page = 1;
    renderSearch();
  });
  sCaseChk.addEventListener('change', () => {
    srch.caseSensitive = sCaseChk.checked;
    localStorage.setItem('locaLinterSearchCase', sCaseChk.checked);
    srch.page = 1;
    renderSearch();
  });

  // ── Inline edit on Search tab cells ──
  const editUndoStack = []; // { rowNum, colIndex, prev, next }

  async function pushSheetEdit({ rowNum, colIndex, value, prev }) {
    const sourceKey = currentRows && currentRows[rowNum - 1]
      ? ((currentRows[rowNum - 1][0] || '') + '')
      : '';
    await writeSheetCell({
      spreadsheetId: currentSheetRef.spreadsheetId,
      sheetTitle: currentSheetRef.sheetTitle,
      rowNum,
      colIndex,
      value,
    });
    if (currentRows && currentRows[rowNum - 1]) {
      currentRows[rowNum - 1][colIndex] = value;
      saveToDB(currentFileName, currentRows, currentSheetRef);
    }
    editUndoStack.push({ rowNum, colIndex, prev, next: value, sourceKey });
    if (editUndoStack.length > 50) editUndoStack.shift();
    propagateEditToLinkedSheets({ rowNum, colIndex, value, sourceKey }).catch(() => {});
  }

  async function commitSearchCellEdit(td) {
    if (!currentSheetRef) return false;
    const tr = td.closest('tr');
    const rowNum = Number(tr && tr.dataset.rowNum);
    const colIndex = Number(td.dataset.colIndex);
    const original = td.dataset.original ?? '';
    const newValue = td.innerText.replace(/ /g, ' ');
    if (!rowNum || Number.isNaN(colIndex)) return false;
    if (newValue === original) return false;
    td.classList.add('saving');
    try {
      await pushSheetEdit({ rowNum, colIndex, value: newValue, prev: original });
      td.dataset.original = newValue;
      td.title = newValue;
      td.classList.remove('saving');
      td.classList.add('saved');
      setTimeout(() => td.classList.remove('saved'), 1200);
      showToast('Saved. Press Ctrl+Z to undo.');
      return true;
    } catch (err) {
      td.classList.remove('saving');
      td.classList.add('save-error');
      setTimeout(() => td.classList.remove('save-error'), 2000);
      td.innerText = original;
      showToast(err.message || 'Failed to save.', 'error');
      return false;
    }
  }

  searchTbody.addEventListener('keydown', async (e) => {
    const td = e.target.closest('td.editable-cell');
    if (!td) return;
    if (e.key === 'Enter' && !e.shiftKey) {
      e.preventDefault();
      const saved = await commitSearchCellEdit(td);
      if (saved) {
        td.dataset.skipRevert = '1';
        td.blur();
      }
    } else if (e.key === 'Escape') {
      e.preventDefault();
      td.innerText = td.dataset.original ?? '';
      td.dataset.skipRevert = '1';
      td.blur();
    }
  });
  // On blur (without Enter), silently revert — never save by mistake.
  searchTbody.addEventListener('focusout', (e) => {
    const td = e.target.closest && e.target.closest('td.editable-cell');
    if (!td) return;
    if (td.dataset.skipRevert === '1') { delete td.dataset.skipRevert; return; }
    const original = td.dataset.original ?? '';
    if (td.innerText !== original) td.innerText = original;
  });

  // Global undo for sheet edits (Ctrl/Cmd + Z when not focused inside an editable element)
  document.addEventListener('keydown', async (e) => {
    if (!(e.ctrlKey || e.metaKey) || e.shiftKey) return;
    if (e.key !== 'z' && e.key !== 'Z') return;
    const t = e.target;
    if (t && t.matches && (t.matches('input, textarea') || t.isContentEditable)) return;
    if (!editUndoStack.length || !currentSheetRef) return;
    e.preventDefault();
    const last = editUndoStack.pop();
    try {
      await writeSheetCell({
        spreadsheetId: currentSheetRef.spreadsheetId,
        sheetTitle: currentSheetRef.sheetTitle,
        rowNum: last.rowNum,
        colIndex: last.colIndex,
        value: last.prev,
      });
      if (currentRows && currentRows[last.rowNum - 1]) {
        currentRows[last.rowNum - 1][last.colIndex] = last.prev;
        saveToDB(currentFileName, currentRows, currentSheetRef);
      }
      renderSearch();
      showToast('Edit undone.');
      propagateEditToLinkedSheets({
        rowNum: last.rowNum,
        colIndex: last.colIndex,
        value: last.prev,
        sourceKey: last.sourceKey,
      }).catch(() => {});
    } catch (err) {
      editUndoStack.push(last); // restore on failure
      showToast(err.message || 'Undo failed.', 'error');
    }
  });

  /**
   * A sidebar count carries its own verdict: green when a check came back
   * clean, red when it did not. Grey is reserved for "nothing scanned yet",
   * which is why an unscanned badge gets neither class.
   */
  function setBadge(el, count) {
    if (!el) return;
    el.textContent = count;
    el.classList.toggle('has-issues', count > 0);
    el.classList.toggle('is-clear', count === 0);
  }
  window.locaLinterSetBadge = setBadge;   // device-scan.js owns its own badge

  /**
   * Format issues and Missing locales are always wrapped.
   *
   * Unwrapped, auto table layout sizes the key column to the longest key in the
   * sheet — and these keys are whole sentences — so the first column alone runs
   * past the window and pushes language, issue and snippet off the right edge.
   * There is no reading of that table worth offering, so the global toggle that
   * used to sit in the toolbar is gone and these two are simply always on.
   */
  [formatTableWrap, missingTableWrap].forEach(el => {
    if (el) el.classList.add('wrap-text');
  });

  /**
   * Search keeps a wrap control, because there it is genuinely a choice: you
   * are usually scanning many short values and the compact one-line view is
   * easier to skim. It is scoped to the search table alone — it used to drive
   * all three, so turning it off here quietly broke the other two tabs.
   */
  function setSearchWrap(enabled) {
    if (sWrapChk) sWrapChk.checked = enabled;
    if (searchTableWrap) searchTableWrap.classList.toggle('wrap-text', enabled);
    localStorage.setItem('locaLinterSearchWrap', enabled);
  }
  if (sWrapChk) sWrapChk.addEventListener('change', () => setSearchWrap(sWrapChk.checked));
  setSearchWrap(localStorage.getItem('locaLinterSearchWrap') !== 'false');

  // Double-click to copy for all result tables
  [resultsBody, missingBody, searchTbody].forEach(tbody => {
    tbody.addEventListener('dblclick', e => {
      const td = e.target.closest('td');
      if (!td) return;
      if (td.classList.contains('editable-cell')) return; // dblclick selects word for editing
      navigator.clipboard.writeText(td.textContent).then(() => {
        showToast('Copied to clipboard!');
      }).catch(() => { });
    });
  });

  /* ============================================================
     QUICK TRANSLATOR WIDGET
     ============================================================ */
  const qtToggle = document.getElementById('qt-toggle');
  const qtPanel = document.getElementById('qt-panel');
  const qtClose = document.getElementById('qt-close');
  const qtInput = document.getElementById('qt-input');
  const qtSourceLang = document.getElementById('qt-source-lang');
  const qtLang = document.getElementById('qt-lang');
  const qtBtn = document.getElementById('qt-translate-btn');
  const qtOutput = document.getElementById('qt-output');
  const qtCopy = document.getElementById('qt-copy');

  // Convert selects to searchable custom dropdowns
  function makeSearchableSelect(selectEl) {
    selectEl.style.display = 'none';

    const wrapper = document.createElement('div');
    wrapper.className = 'cs-wrapper';

    const selectedBox = document.createElement('div');
    selectedBox.className = 'cs-selected';

    const dropdown = document.createElement('div');
    dropdown.className = 'cs-dropdown hidden';

    const searchInput = document.createElement('input');
    searchInput.type = 'text';
    searchInput.className = 'cs-search';
    searchInput.placeholder = 'Search language...';

    const list = document.createElement('ul');
    list.className = 'cs-list';

    const options = Array.from(selectEl.options);

    function renderList(filter = '') {
      list.innerHTML = '';
      const f = filter.toLowerCase();
      options.forEach(opt => {
        if (opt.text.toLowerCase().includes(f) || opt.value.toLowerCase().includes(f)) {
          const li = document.createElement('li');
          li.textContent = opt.text;
          li.dataset.value = opt.value;
          if (opt.value === selectEl.value) {
            li.classList.add('active');
            selectedBox.textContent = opt.text;
          }
          li.addEventListener('click', () => {
            selectEl.value = opt.value;
            selectEl.dispatchEvent(new Event('change'));
            dropdown.classList.add('hidden');
            selectedBox.textContent = opt.text;
            renderList(); // reset filter
            searchInput.value = '';
          });
          list.appendChild(li);
        }
      });
    }

    renderList();

    selectedBox.addEventListener('click', (e) => {
      e.stopPropagation();
      const isHidden = dropdown.classList.contains('hidden');
      document.querySelectorAll('.cs-dropdown').forEach(d => d.classList.add('hidden'));
      if (isHidden) {
        dropdown.classList.remove('hidden');
        searchInput.focus();
        
        // Scroll active item into view
        const activeItem = list.querySelector('.active');
        if (activeItem) {
          activeItem.scrollIntoView({ block: 'nearest' });
        }
      }
    });

    searchInput.addEventListener('input', (e) => renderList(e.target.value));
    searchInput.addEventListener('click', e => e.stopPropagation());

    document.addEventListener('click', (e) => {
      if (!wrapper.contains(e.target)) dropdown.classList.add('hidden');
    });

    // Update custom UI when original select changes via JS
    selectEl.addEventListener('change', () => {
      options.forEach(o => o.selected = (o.value === selectEl.value));
      renderList();
    });

    dropdown.appendChild(searchInput);
    dropdown.appendChild(list);
    wrapper.appendChild(selectedBox);
    wrapper.appendChild(dropdown);
    selectEl.parentNode.insertBefore(wrapper, selectEl.nextSibling);
  }

  // Restore QT languages from localStorage
  const savedSource = localStorage.getItem('locaLinterQTSource');
  const savedTarget = localStorage.getItem('locaLinterQTTarget');
  if (savedSource) qtSourceLang.value = savedSource;
  if (savedTarget) qtLang.value = savedTarget;

  makeSearchableSelect(qtSourceLang);
  makeSearchableSelect(qtLang);

  qtSourceLang.addEventListener('change', () => {
    localStorage.setItem('locaLinterQTSource', qtSourceLang.value);
  });
  qtLang.addEventListener('change', () => {
    localStorage.setItem('locaLinterQTTarget', qtLang.value);
  });

  qtToggle.addEventListener('click', () => {
    qtPanel.classList.toggle('hidden');
    if (!qtPanel.classList.contains('hidden')) {
      qtInput.focus();
    }
  });

  qtClose.addEventListener('click', () => {
    qtPanel.classList.add('hidden');
  });

  async function triggerTranslation() {
    const text = qtInput.value;
    const sourceLang = qtSourceLang.value;
    const targetLang = qtLang.value;
    if (!text.trim()) {
      qtOutput.value = '';
      setQtError('');
      return;
    }

    qtBtn.textContent = '...';
    qtBtn.disabled = true;
    setQtError('');
    // In-flight state goes in the placeholder, not the value — otherwise Copy
    // happily puts "Translating…" on the clipboard.
    qtOutput.value = '';
    qtOutput.placeholder = 'Translating…';

    const translation = await fetchTranslation(text, sourceLang, targetLang);
    qtBtn.disabled = false;
    qtOutput.placeholder = 'Translation will appear here…';

    // The failure has to stay out of the output box: text in there is
    // copyable, and copying an error message as if it were a translation is
    // worse than showing nothing.
    if (translation.error) {
      qtOutput.value = '';
      qtBtn.textContent = 'Retry';
      setQtError(`Could not translate — ${translation.error}.`);
      return;
    }

    qtOutput.value = translation.text;
    if (translation.detected && sourceLang === 'auto') {
      const detectedName = qtSourceLang.querySelector(`option[value="${translation.detected}"]`)?.textContent || translation.detected.toUpperCase();
      qtBtn.textContent = `Detected: ${detectedName}`;
    } else {
      qtBtn.textContent = 'Translate';
    }
  }

  function setQtError(message) {
    const box = document.getElementById('qt-error');
    if (!box) return;
    box.textContent = message;
    box.classList.toggle('hidden', !message);
  }

  qtBtn.addEventListener('click', triggerTranslation);

  let translateDebounce;
  qtInput.addEventListener('input', () => {
    qtBtn.textContent = 'Translate';
    clearTimeout(translateDebounce);
    translateDebounce = setTimeout(triggerTranslation, 600);
  });

  // Also translate automatically when language changes
  qtSourceLang.addEventListener('change', () => {
    if (qtInput.value.trim()) triggerTranslation();
  });
  qtLang.addEventListener('change', () => {
    if (qtInput.value.trim()) triggerTranslation();
  });

  qtInput.addEventListener('keydown', (e) => {
    if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) {
      triggerTranslation();
    }
  });

  qtCopy.addEventListener('click', () => {
    if (!qtOutput.value.trim()) return;
    navigator.clipboard.writeText(qtOutput.value).then(() => {
      qtCopy.classList.add('copied');
      setTimeout(() => qtCopy.classList.remove('copied'), 2000);
      showToast('Translation copied!');
    });
  });

});
