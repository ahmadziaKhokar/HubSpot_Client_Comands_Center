/* HubSpot Client Commands Center — Client Controller
 * Local-first persistence (localStorage) + Gmail read-only startup sync
 * + Gemini AI email summaries + Google Sheets auto-sync + Excel (.xlsx) import/export.
 */

const COLS = [
  { key: 'backlog', label: 'Backlog', color: 'var(--c-backlog)', statuses: ['queue', 'next'] },
  { key: 'progress', label: 'In Progress', color: 'var(--c-progress)', statuses: ['progress'] },
  { key: 'review', label: 'Revision', color: 'var(--c-review)', statuses: ['review'] },
  { key: 'blocked', label: 'Blocked', color: 'var(--c-blocked)', statuses: ['blocked'] },
  { key: 'done', label: 'Done', color: 'var(--c-done)', statuses: ['done'] },
];
const DEFAULT_COL_LABELS = COLS.map((c) => c.label);
const DEFAULT_COL_COLORS = {
  backlog: '#e66a19',
  progress: '#d97706',
  review: '#7c3aed',
  blocked: '#dc2626',
  done: '#16a34a',
};
const COL_KEY = 'hubCols';
const COL_COLOR_KEY = 'hubColColors';
const CUSTOM_COL_KEY = 'hubCustomCols';
const STYLE_KEY = 'hubStyle';
const DEFAULT_STYLE = { theme: 'classic', mode: 'light', hue: 12, titleFs: 18, bodyFs: 14, textColor: null, titleColor: null };

const STATUS_LABEL = {
  queue: 'Backlog',
  next: 'Next',
  progress: 'In Progress',
  review: 'Revision',
  blocked: 'Blocked',
  done: 'Done',
};
const VIEW_TITLES = {
  overview: 'Daily Overview',
  cockpit: 'Client Cockpit',
  board: 'Task Board',
  list: 'Task List',
  calendar: 'Calendar',
  gantt: 'Gantt',
  table: 'Table',
  cli: 'HubSpot CLI',
  'cms-bulk': 'CMS Bulk Editor',
  daily: 'Daily Checklist',
  activity: 'Email Activity',
  updates: 'Updates & Reports',
  'ai-audit': 'AI Audit Log',
  docs: 'Docs & Assets',
  tools: 'Tools & Commands',
  flowchart: 'System Flowchart',
  support: 'Critical & Support',
  vault: 'Trash & Archive',
  settings: 'Settings & Rules',
  help: 'Help Guide & Manual',
};

let STORE = null;
let STYLE = { ...DEFAULT_STYLE };
let COL_COLORS = {};
let CUSTOM_COLS = [];
let activeClient = 'all';
let currentView = 'overview';
let currentSort = 'default';
let currentDetailId = null;
let emailFilter = 'all';
let emailGroupMode = 'client';
let expandedEmailIds = new Set();
let cliCategoryFilter = 'all';
let cliSelectedClient = '';
let isSyncingGmail = false;
let isSummarizingAi = false;
let gmailError = null;
let aiError = null;
let aiConfigured = null; // null (unknown) | true | false
let calendarsList = [];
let selectedCalendarId = 'primary';
let calendarEvents = [];
let isSyncingCalendar = false;
let calendarError = null;
let calendarLoadedKey = '';
let editingCalendarEvent = null;
let isLocalMode = false;
let isConnectingGoogle = false;
let gmailPollTimer = null;
let nextScheduledSyncAt = null;
let startupEmailChecked = false;
let newEmailAlerts = [];
let newEmailIds = new Set();
let dismissedAlertIds = new Set();
let prevCriticalTaskKeys = new Set();
let criticalBaselineSet = false;
let notifTab = 'all';
let notifPopoverOpen = false;
let sheetSyncState = 'idle'; // idle | pending | syncing | ok | error
let sheetSyncError = null;
let sheetAutoSyncTimer = null;
let startupSyncDone = false;
let tableSort = { key: 'due', dir: 'asc' };
let calMonth = new Date();
calMonth.setDate(1);
let ganttZoom = 28;
let pointerDrag = null;
let justDragged = false;
let delAction = null;
let delArchiveAction = null;
let delHoldLabel = 'Hold to Trash';
let delHolding = false;
let delTimer = null;
let delTickTimer = null;
let delStartedAt = 0;
const TRASH_RETENTION_DAYS = 30;
let undoStack = [];
let vaultTab = 'trash';
let vaultTypeFilter = 'all';
let vaultSearch = '';
let promptResolve = null;
let confirmResolve = null;
let lastFocus = null;
let ncTemplate = null;
let lastReviewedFileName = 'AGENTS.md';
let overviewTaskFilter = 'all';
const CLI_COPY_LOG_KEY = 'hubCliCopyLogV1';
let cliCopyLog = [];
let pendingBackupFileText = '';
let cmdPaletteItems = [];
let cmdPaletteIdx = 0;
let selectedTaskIds = new Set();
let focusedTaskId = null;
let liveTimerTick = null;
let reportClient = 'all';
let reportRange = '7d';
let reportFormat = 'email';
let reportOpts = { done: true, active: true, subtasks: true, time: true, meetings: true };
let subtaskTreeTaskId = null;
let focusedSubtaskId = null;
let wtResizeObserver = null;
let wtInlineChildParentId = null;
const COL_ORDER_KEY = 'hubColOrderV1';
const HIDDEN_COLS_KEY = 'hubHiddenColsV1';
const DETAIL_SEC_ORDER_KEY = 'hubDetailSecOrderV1';
let COL_ORDER = [];
let HIDDEN_COLS = new Set();
let dragColKey = null;
let dragSubtaskId = null;
let dragDetailSec = null;
let docsTab = 'editor'; // 'editor' | 'assets'
let activeDocId = null;
let docCatFilter = 'all';
let docSearch = '';
let docDirty = false;
let assetFolderFilter = 'all';
let assetViewMode = 'grid';
let assetSearch = '';
let assetUploadTargetTaskId = null;
let assetUploadTargetClient = null;
const MAX_INLINE_ASSET_BYTES = 1200 * 1024; // ~1.2 MB safe localStorage cap per file
const NEON_SPECTRUM = [
  '#00f0ff', // electric cyan
  '#ff2cf7', // neon magenta
  '#39ff14', // plasma lime
  '#ffbe0b', // solar amber
  '#a855f7', // hyper violet
  '#ff3b6b', // laser coral
  '#00ffa3', // aurora mint
  '#3898ff', // electric blue
];

// App Lock (strictly local-only — NEVER synced to Sheets/Excel, NEVER stores plaintext password)
const APP_LOCK_KEY = 'hubAppLockV1';
let appLockConfig = {
  enabled: false,
  saltHex: '',
  hashHex: '',
  recoverySaltHex: '',
  recoveryHashHex: '',
  idleMinutes: 15,
  hiddenMinutes: 5,
  clearTokenOnLock: false,
  lockNotifyPrivacy: true,
};
let serverLockManaged = false;
let serverRecoveryConfigured = false;
let pendingRecoveryKeyPlain = ''; // Held strictly in JS memory while modal is open
let isAppLocked = false;
let lastActivityAt = Date.now();
let tabHiddenAt = null;
let lockWatchTimer = null;
let priorityAlertTimer = null;
let lockFailCount = 0;
let lockCooldownUntil = 0;
let lastLockedDesktopSig = '';

// ---------------------------------------------------------------- utilities

function esc(s) {
  return String(s == null ? '' : s).replace(/[&<>"']/g, (c) => (
    { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]
  ));
}

function safeHref(raw) {
  const s = String(raw || '').trim();
  if (!s) return '#';
  try {
    const u = new URL(s, window.location.origin);
    if (u.protocol === 'https:' || u.protocol === 'http:') return u.href;
  } catch {}
  return '#';
}

function linkifySafeHtml(raw) {
  const src = String(raw == null ? '' : raw);
  if (!src) return '';
  const re = /\[([^\]\n]+)\]\((https?:\/\/[^\s)<>]+)\)|(https?:\/\/[^\s<>()]+|www\.[^\s<>()]+)/gi;
  let out = '';
  let lastIdx = 0;
  let m;
  while ((m = re.exec(src)) !== null) {
    out += esc(src.slice(lastIdx, m.index));
    if (m[1] && m[2]) {
      const href = safeHref(m[2]);
      out += href !== '#'
        ? `<a class="auto-link" href="${esc(href)}" target="_blank" rel="noopener noreferrer" onclick="event.stopPropagation()">${esc(m[1])}</a>`
        : esc(m[0]);
    } else if (m[3]) {
      let urlRaw = m[3];
      let trail = '';
      while (/[.,;:!?'"\]]$/.test(urlRaw)) {
        trail = urlRaw.slice(-1) + trail;
        urlRaw = urlRaw.slice(0, -1);
      }
      const candidate = /^www\./i.test(urlRaw) ? `https://${urlRaw}` : urlRaw;
      const href = safeHref(candidate);
      out += href !== '#'
        ? `<a class="auto-link" href="${esc(href)}" target="_blank" rel="noopener noreferrer" onclick="event.stopPropagation()">${esc(urlRaw)}</a>${esc(trail)}`
        : esc(m[3]);
    }
    lastIdx = m.index + m[0].length;
  }
  out += esc(src.slice(lastIdx));
  return out;
}

function handleSmartUrlPaste(e) {
  try {
    const el = e?.currentTarget;
    if (!el || typeof el.selectionStart !== 'number') return;
    const start = el.selectionStart;
    const end = el.selectionEnd;
    if (end <= start) return;
    const pasted = (e.clipboardData || window.clipboardData)?.getData('text/plain')?.trim() || '';
    if (!/^(https?:\/\/|www\.)\S+$/i.test(pasted)) return;
    const normalized = /^www\./i.test(pasted) ? `https://${pasted}` : pasted;
    if (safeHref(normalized) === '#') return;
    e.preventDefault();
    const selected = el.value.slice(start, end);
    const wrapped = `[${selected}](${normalized})`;
    el.setRangeText(wrapped, start, end, 'end');
  } catch {}
}

// ---------------------------------------------------------------- App Lock & Session Timeout

function loadAppLockConfig() {
  try {
    const raw = localStorage.getItem(APP_LOCK_KEY);
    if (!raw) return;
    const p = JSON.parse(raw);
    if (!p || typeof p !== 'object') return;
    appLockConfig = {
      enabled: Boolean(p.enabled && p.saltHex && p.hashHex),
      saltHex: String(p.saltHex || ''),
      hashHex: String(p.hashHex || ''),
      recoverySaltHex: String(p.recoverySaltHex || ''),
      recoveryHashHex: String(p.recoveryHashHex || ''),
      idleMinutes: Math.max(0, Number(p.idleMinutes ?? 15) || 0),
      hiddenMinutes: Math.max(0, Number(p.hiddenMinutes ?? 5) || 0),
      clearTokenOnLock: Boolean(p.clearTokenOnLock),
      lockNotifyPrivacy: p.lockNotifyPrivacy !== false,
    };
  } catch {}
}

function saveAppLockConfig() {
  try {
    localStorage.setItem(APP_LOCK_KEY, JSON.stringify(appLockConfig));
  } catch {}
}

function isLockActive() {
  return Boolean(serverLockManaged || appLockConfig.enabled);
}

function bytesToHex(bytes) {
  return [...bytes].map((b) => b.toString(16).padStart(2, '0')).join('');
}

function hexToBytes(hex) {
  const clean = String(hex || '').replace(/[^0-9a-f]/gi, '');
  const out = new Uint8Array(clean.length / 2);
  for (let i = 0; i < out.length; i++) {
    out[i] = Number.parseInt(clean.slice(i * 2, i * 2 + 2), 16);
  }
  return out;
}

async function deriveLockHashHex(password, saltBytes) {
  if (!window.crypto?.subtle) {
    throw new Error('Secure password hashing requires HTTPS or localhost.');
  }
  const enc = new TextEncoder();
  const keyMat = await window.crypto.subtle.importKey('raw', enc.encode(password), 'PBKDF2', false, ['deriveBits']);
  const bits = await window.crypto.subtle.deriveBits(
    { name: 'PBKDF2', salt: saltBytes, iterations: 150000, hash: 'SHA-256' },
    keyMat,
    256
  );
  return bytesToHex(new Uint8Array(bits));
}

function constantTimeHexEqual(a, b) {
  if (a.length !== b.length) return false;
  let diff = 0;
  for (let i = 0; i < a.length; i++) diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return diff === 0;
}

function syncLockButtonUI() {
  const btn = document.getElementById('btnTopLock');
  if (btn) btn.hidden = !isLockActive();
}

function lockWorkspace(reason = 'manual') {
  if (!isLockActive()) return;
  isAppLocked = true;
  if (typeof serverLockToken !== 'undefined') serverLockToken = '';
  if (typeof closeQuickTerminal === 'function') closeQuickTerminal();
  if (appLockConfig.clearTokenOnLock && window.HubServices?.clearAccessToken) {
    window.HubServices.clearAccessToken();
    stopGmailPolling();
    updateConnectionControls(null);
  }
  const lockEl = document.getElementById('appLockOverlay');
  const mainEl = document.getElementById('mainContent');
  const authEl = document.getElementById('authScreen');
  const reasonEl = document.getElementById('lockReasonText');
  const errEl = document.getElementById('lockError');
  const pwEl = document.getElementById('lockPasswordInput');
  const pop = document.getElementById('notifPopover');
  if (pop) { pop.hidden = true; notifPopoverOpen = false; }
  document.querySelectorAll('.overlay.show').forEach((ov) => ov.classList.remove('show'));
  document.getElementById('newEmailAlerts')?.replaceChildren();

  if (mainEl) mainEl.hidden = true;
  if (authEl) authEl.hidden = true;
  if (lockEl) lockEl.hidden = false;
  if (errEl) { errEl.hidden = true; errEl.textContent = ''; }
  if (pwEl) pwEl.value = '';
  if (reasonEl) {
    reasonEl.textContent = reason === 'idle'
      ? `Locked after ${appLockConfig.idleMinutes} min of inactivity`
      : reason === 'hidden'
        ? `Locked after tab was inactive for ${appLockConfig.hiddenMinutes} min`
        : reason === 'startup'
          ? 'Protected workspace — unlock to view client tasks'
          : 'Workspace locked to protect client data';
  }
  refreshPriorityLockAndAuthAlerts({ notifyDesktop: false });
  setTimeout(() => pwEl?.focus(), 40);
}

async function submitUnlockPassword() {
  const pwEl = document.getElementById('lockPasswordInput');
  const errEl = document.getElementById('lockError');
  const btn = document.getElementById('btnUnlockSubmit');
  const password = pwEl?.value || '';
  if (errEl) { errEl.hidden = true; errEl.textContent = ''; }
  if (!password) {
    if (errEl) { errEl.hidden = false; errEl.textContent = 'Enter your unlock password.'; }
    return;
  }
  const now = Date.now();
  if (!serverLockManaged && lockCooldownUntil > now) {
    const waitSec = Math.ceil((lockCooldownUntil - now) / 1000);
    if (errEl) { errEl.hidden = false; errEl.textContent = `Too many attempts. Wait ${waitSec}s and try again.`; }
    return;
  }

  if (btn) btn.disabled = true;
  try {
    let ok = false;
    if (serverLockManaged) {
      const resp = await fetch('/api/lock/verify', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ password }),
      });
      const data = await resp.json().catch(() => ({}));
      if (!resp.ok || !data.ok) {
        if (errEl) { errEl.hidden = false; errEl.textContent = data.error || 'Incorrect password.'; }
        if (pwEl) { pwEl.value = ''; pwEl.focus(); }
        return;
      }
      serverLockToken = String(data.lockToken || '');
      ok = true;
    } else if (appLockConfig.enabled) {
      const salt = hexToBytes(appLockConfig.saltHex);
      const actual = await deriveLockHashHex(password, salt);
      ok = constantTimeHexEqual(actual, appLockConfig.hashHex);
    }

    if (!ok) {
      lockFailCount += 1;
      if (lockFailCount >= 5) {
        lockCooldownUntil = Date.now() + 15000;
        lockFailCount = 0;
        if (errEl) { errEl.hidden = false; errEl.textContent = 'Too many failed attempts. Wait 15s and try again.'; }
      } else if (errEl) {
        errEl.hidden = false;
        errEl.textContent = 'Incorrect password.';
      }
      if (pwEl) { pwEl.value = ''; pwEl.focus(); }
      return;
    }

    lockFailCount = 0;
    lockCooldownUntil = 0;
    isAppLocked = false;
    lastActivityAt = Date.now();
    tabHiddenAt = null;
    if (pwEl) pwEl.value = '';
    const lockEl = document.getElementById('appLockOverlay');
    if (lockEl) lockEl.hidden = true;
    const connected = Boolean(window.HubServices?.getAccessToken());
    if (connected || isLocalMode) {
      showAppShell(window.HubServices?.getCurrentUser() || null);
      renderAllUI();
    } else {
      showAuthScreen({ checking: false });
    }
    toast('Workspace unlocked');
  } catch (err) {
    if (errEl) { errEl.hidden = false; errEl.textContent = err?.message || 'Unable to verify password.'; }
  } finally {
    if (btn) btn.disabled = false;
  }
}

function generateRecoveryKeyCode() {
  const alphabet = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
  const bytes = window.crypto.getRandomValues(new Uint8Array(16));
  const chars = [...bytes].map((b) => alphabet[b % alphabet.length]).join('');
  return `HS-${chars.slice(0, 4)}-${chars.slice(4, 8)}-${chars.slice(8, 12)}-${chars.slice(12, 16)}`;
}

function normalizeRecoveryKey(raw) {
  return String(raw || '').trim().toUpperCase().replace(/\s+/g, '');
}

async function generateAndStoreLocalRecoveryKey() {
  const plainKey = generateRecoveryKeyCode();
  const rSalt = window.crypto.getRandomValues(new Uint8Array(16));
  const rHash = await deriveLockHashHex(plainKey, rSalt);
  appLockConfig.recoverySaltHex = bytesToHex(rSalt);
  appLockConfig.recoveryHashHex = rHash;
  return plainKey;
}

function showRecoveryKeyModal(plainKey, titleText = 'Save Your Recovery Key') {
  pendingRecoveryKeyPlain = String(plainKey || '');
  const titleEl = document.getElementById('rkModalTitle');
  const disp = document.getElementById('rkKeyDisplay');
  const chk = document.getElementById('rkSavedCheck');
  const doneBtn = document.getElementById('rkDoneBtn');
  if (titleEl) titleEl.textContent = titleText;
  if (disp) disp.textContent = pendingRecoveryKeyPlain;
  if (chk) chk.checked = false;
  if (doneBtn) doneBtn.disabled = true;
  showModal('recoveryKeyModalOverlay');
}

function closeRecoveryKeyModal() {
  pendingRecoveryKeyPlain = '';
  const disp = document.getElementById('rkKeyDisplay');
  if (disp) disp.textContent = 'HS-XXXX-XXXX-XXXX-XXXX';
  closeModal('recoveryKeyModalOverlay');
}

function copyRecoveryKeyOnce() {
  if (!pendingRecoveryKeyPlain) return;
  copyTextToClipboard(pendingRecoveryKeyPlain, 'Recovery key copied — store it offline safely');
}

function downloadRecoveryKeyOnce() {
  if (!pendingRecoveryKeyPlain) return;
  const txt = [
    'HubSpot Client Commands Center — App Lock Recovery Key',
    `Generated: ${new Date().toISOString()}`,
    '',
    `Recovery Key: ${pendingRecoveryKeyPlain}`,
    '',
    'Keep this file somewhere safe and offline.',
    'Use this key under "Forgot password?" on the lock screen to reset your password.',
    'Only a salted hash is stored in the app — this key cannot be viewed again.',
  ].join('\n');
  const blob = new Blob([txt], { type: 'text/plain;charset=utf-8' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = 'hubspot-workspace-recovery-key.txt';
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
  toast('Recovery key file downloaded');
}

function openLockRecoveryPanel() {
  const unlockForm = document.getElementById('lockUnlockForm');
  const panel = document.getElementById('lockRecoveryPanel');
  const infoBox = document.getElementById('lockRecoveryInfoBox');
  const recForm = document.getElementById('lockRecoveryForm');
  const legacyForm = document.getElementById('lockLegacyResetForm');
  const errEl = document.getElementById('lockRecoveryError');
  const legErr = document.getElementById('lockLegacyError');
  if (unlockForm) unlockForm.hidden = true;
  if (panel) panel.hidden = false;
  if (errEl) { errEl.hidden = true; errEl.textContent = ''; }
  if (legErr) { legErr.hidden = true; legErr.textContent = ''; }
  if (recForm) recForm.hidden = true;
  if (legacyForm) legacyForm.hidden = true;

  if (serverLockManaged) {
    if (serverRecoveryConfigured) {
      if (infoBox) {
        infoBox.innerHTML = 'Enter your server <b>APP_LOCK_RECOVERY_KEY</b> to set a new temporary unlock password for this session. To change it permanently across restarts, update <code>APP_LOCK_PASSWORD</code> in <b>Settings → Secrets</b>.';
      }
      if (recForm) recForm.hidden = false;
      setTimeout(() => document.getElementById('lockRecoveryKeyInput')?.focus(), 40);
    } else {
      if (infoBox) {
        infoBox.innerHTML = 'This workspace uses a server-managed <code>APP_LOCK_PASSWORD</code> and no server recovery key is configured.<br><br>To reset it safely: open <b>Settings → Secrets</b>, update <code>APP_LOCK_PASSWORD</code> (and optionally set <code>APP_LOCK_RECOVERY_KEY</code> for future self-service recovery), then restart the server.';
      }
    }
    return;
  }

  // Local browser App Lock
  if (appLockConfig.recoverySaltHex && appLockConfig.recoveryHashHex) {
    if (infoBox) {
      infoBox.innerHTML = 'Enter the one-time <b>Recovery Key</b> (<code>HS-XXXX-XXXX-XXXX-XXXX</code>) saved when you enabled App Lock. Resetting issues a fresh recovery key automatically.';
    }
    if (recForm) recForm.hidden = false;
    setTimeout(() => document.getElementById('lockRecoveryKeyInput')?.focus(), 40);
  } else {
    if (infoBox) {
      infoBox.innerHTML = 'This local browser lock was created before recovery keys were added, so no recovery key is attached yet. You can clear the legacy local lock below and set a new password (with a recovery key) in <b>Settings</b>. Your tasks and local data stay intact.';
    }
    if (legacyForm) legacyForm.hidden = false;
    setTimeout(() => document.getElementById('lockLegacyConfirmInput')?.focus(), 40);
  }
}

function closeLockRecoveryPanel() {
  const unlockForm = document.getElementById('lockUnlockForm');
  const panel = document.getElementById('lockRecoveryPanel');
  const recErr = document.getElementById('lockRecoveryError');
  const legErr = document.getElementById('lockLegacyError');
  if (panel) panel.hidden = true;
  if (unlockForm) unlockForm.hidden = false;
  if (recErr) recErr.hidden = true;
  if (legErr) legErr.hidden = true;
  const k = document.getElementById('lockRecoveryKeyInput');
  const p1 = document.getElementById('lockRecoveryNewPw1');
  const p2 = document.getElementById('lockRecoveryNewPw2');
  const lg = document.getElementById('lockLegacyConfirmInput');
  if (k) k.value = '';
  if (p1) p1.value = '';
  if (p2) p2.value = '';
  if (lg) lg.value = '';
  setTimeout(() => document.getElementById('lockPasswordInput')?.focus(), 40);
}

async function submitLockRecovery() {
  const keyInput = document.getElementById('lockRecoveryKeyInput');
  const pw1El = document.getElementById('lockRecoveryNewPw1');
  const pw2El = document.getElementById('lockRecoveryNewPw2');
  const errEl = document.getElementById('lockRecoveryError');
  const btn = document.getElementById('btnLockRecoverSubmit');
  if (errEl) { errEl.hidden = true; errEl.textContent = ''; }

  const recoveryKey = normalizeRecoveryKey(keyInput?.value || '');
  const pw1 = pw1El?.value || '';
  const pw2 = pw2El?.value || '';

  if (!recoveryKey) {
    if (errEl) { errEl.hidden = false; errEl.textContent = 'Enter your recovery key.'; }
    return;
  }
  if (pw1.length < 6) {
    if (errEl) { errEl.hidden = false; errEl.textContent = 'Choose a new password with at least 6 characters.'; }
    return;
  }
  if (pw1 !== pw2) {
    if (errEl) { errEl.hidden = false; errEl.textContent = 'New passwords do not match.'; }
    return;
  }

  const now = Date.now();
  if (!serverLockManaged && lockCooldownUntil > now) {
    const waitSec = Math.ceil((lockCooldownUntil - now) / 1000);
    if (errEl) { errEl.hidden = false; errEl.textContent = `Too many attempts. Wait ${waitSec}s and try again.`; }
    return;
  }

  if (btn) btn.disabled = true;
  try {
    if (serverLockManaged) {
      const resp = await fetch('/api/lock/recover', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ recoveryKey, newPassword: pw1 }),
      });
      const data = await resp.json().catch(() => ({}));
      if (!resp.ok || !data.ok) {
        if (errEl) { errEl.hidden = false; errEl.textContent = data.error || 'Invalid recovery key.'; }
        return;
      }
      serverLockToken = String(data.lockToken || '');
      lockFailCount = 0;
      lockCooldownUntil = 0;
      closeLockRecoveryPanel();
      isAppLocked = false;
      lastActivityAt = Date.now();
      tabHiddenAt = null;
      const lockEl = document.getElementById('appLockOverlay');
      if (lockEl) lockEl.hidden = true;
      const connected = Boolean(window.HubServices?.getAccessToken());
      if (connected || isLocalMode) {
        showAppShell(window.HubServices?.getCurrentUser() || null);
        renderAllUI();
      } else {
        showAuthScreen({ checking: false });
      }
      toast('Password reset for this session — update APP_LOCK_PASSWORD in Secrets to make it permanent.');
      return;
    }

    // Verify local PBKDF2 recovery key hash
    if (!appLockConfig.recoverySaltHex || !appLockConfig.recoveryHashHex) {
      if (errEl) { errEl.hidden = false; errEl.textContent = 'No recovery key is configured for this browser lock.'; }
      return;
    }
    const rSalt = hexToBytes(appLockConfig.recoverySaltHex);
    const actualHash = await deriveLockHashHex(recoveryKey, rSalt);
    if (!constantTimeHexEqual(actualHash, appLockConfig.recoveryHashHex)) {
      lockFailCount += 1;
      if (lockFailCount >= 5) {
        lockCooldownUntil = Date.now() + 15000;
        lockFailCount = 0;
        if (errEl) { errEl.hidden = false; errEl.textContent = 'Too many failed attempts. Wait 15s and try again.'; }
      } else if (errEl) {
        errEl.hidden = false;
        errEl.textContent = 'Invalid recovery key.';
      }
      return;
    }

    // Valid key: save new password hash + rotate to a brand-new recovery key
    const newSalt = window.crypto.getRandomValues(new Uint8Array(16));
    const newPwHash = await deriveLockHashHex(pw1, newSalt);
    appLockConfig.enabled = true;
    appLockConfig.saltHex = bytesToHex(newSalt);
    appLockConfig.hashHex = newPwHash;
    const rotatedKey = await generateAndStoreLocalRecoveryKey();
    saveAppLockConfig();

    lockFailCount = 0;
    lockCooldownUntil = 0;
    closeLockRecoveryPanel();
    isAppLocked = false;
    lastActivityAt = Date.now();
    tabHiddenAt = null;
    const lockEl = document.getElementById('appLockOverlay');
    if (lockEl) lockEl.hidden = true;
    const connected = Boolean(window.HubServices?.getAccessToken());
    if (connected || isLocalMode) {
      showAppShell(window.HubServices?.getCurrentUser() || null);
      renderAllUI();
    } else {
      showAuthScreen({ checking: false });
    }
    syncLockButtonUI();
    showRecoveryKeyModal(rotatedKey, 'New Recovery Key Generated');
    toast('Password reset & workspace unlocked');
  } catch (err) {
    if (errEl) { errEl.hidden = false; errEl.textContent = err?.message || 'Could not reset password.'; }
  } finally {
    if (btn) btn.disabled = false;
  }
}

function resetLegacyLocalLock() {
  if (serverLockManaged || (appLockConfig.recoverySaltHex && appLockConfig.recoveryHashHex)) return;
  const val = String(document.getElementById('lockLegacyConfirmInput')?.value || '').trim().toUpperCase();
  const errEl = document.getElementById('lockLegacyError');
  if (val !== 'RESET LOCK') {
    if (errEl) { errEl.hidden = false; errEl.textContent = 'Type RESET LOCK exactly to confirm.'; }
    return;
  }
  appLockConfig.enabled = false;
  appLockConfig.saltHex = '';
  appLockConfig.hashHex = '';
  appLockConfig.recoverySaltHex = '';
  appLockConfig.recoveryHashHex = '';
  saveAppLockConfig();
  if (window.HubServices?.clearAccessToken) {
    window.HubServices.clearAccessToken();
  }
  closeLockRecoveryPanel();
  isAppLocked = false;
  const lockEl = document.getElementById('appLockOverlay');
  if (lockEl) lockEl.hidden = true;
  syncLockButtonUI();
  showAppShell(window.HubServices?.getCurrentUser() || null);
  renderAllUI();
  toast('Legacy local lock cleared — set a new password in Settings to get a recovery key.');
}

async function saveAppLockPasswordFromSettings() {
  const pw1 = document.getElementById('secLockPw1')?.value || '';
  const pw2 = document.getElementById('secLockPw2')?.value || '';
  if (pw1.length < 6) {
    showNotice('Choose a password with at least 6 characters.');
    return;
  }
  if (pw1 !== pw2) {
    showNotice('Passwords do not match. Re-enter both fields.');
    return;
  }
  try {
    const salt = window.crypto.getRandomValues(new Uint8Array(16));
    const hashHex = await deriveLockHashHex(pw1, salt);
    appLockConfig.enabled = true;
    appLockConfig.saltHex = bytesToHex(salt);
    appLockConfig.hashHex = hashHex;
    const plainRecoveryKey = await generateAndStoreLocalRecoveryKey();
    saveAppLockConfig();
    lastActivityAt = Date.now();
    syncLockButtonUI();
    renderSettings();
    showRecoveryKeyModal(plainRecoveryKey, 'Save Your Recovery Key');
    toast('App lock password saved (with one-time recovery key)');
  } catch (err) {
    showNotice(err?.message || 'Could not enable password lock in this browser.');
  }
}

async function regenerateAppLockRecoveryKey() {
  if (!appLockConfig.enabled || serverLockManaged) return;
  try {
    const plainKey = await generateAndStoreLocalRecoveryKey();
    saveAppLockConfig();
    renderSettings();
    showRecoveryKeyModal(plainKey, 'Recovery Key Regenerated');
    toast('Previous recovery key invalidated — save this new key');
  } catch (err) {
    showNotice(err?.message || 'Could not generate a recovery key.');
  }
}

function removeAppLockPassword() {
  const prevLock = { ...appLockConfig };
  openDeleteModal(
    'Remove local lock password?',
    'This disables the local password screen and inactivity lock on this browser. Your tasks stay intact.',
    () => {
      appLockConfig.enabled = false;
      appLockConfig.saltHex = '';
      appLockConfig.hashHex = '';
      appLockConfig.recoverySaltHex = '';
      appLockConfig.recoveryHashHex = '';
      saveAppLockConfig();
      syncLockButtonUI();
      pushUndo('Remove lock password', () => {
        appLockConfig = { ...prevLock };
        saveAppLockConfig();
        syncLockButtonUI();
        renderSettings();
      });
      renderSettings();
      toast('Local lock password removed', { undo: true });
    },
    { permanent: true, holdLabel: 'Hold to Remove', eyebrow: 'SECURITY SETTING' }
  );
}

function updateAppLockOption(key, val) {
  appLockConfig[key] = val;
  saveAppLockConfig();
  toast('Security setting saved');
}

function startSessionLockMonitors() {
  const markActive = () => {
    if (!isAppLocked) lastActivityAt = Date.now();
  };
  ['mousemove', 'mousedown', 'keydown', 'scroll', 'touchstart'].forEach((ev) => {
    document.addEventListener(ev, markActive, { passive: true });
  });

  document.addEventListener('visibilitychange', () => {
    if (!isLockActive()) return;
    if (document.hidden) {
      tabHiddenAt = Date.now();
    } else if (tabHiddenAt !== null) {
      const elapsedMin = (Date.now() - tabHiddenAt) / 60000;
      tabHiddenAt = null;
      if (!isAppLocked && appLockConfig.hiddenMinutes > 0 && elapsedMin >= appLockConfig.hiddenMinutes) {
        lockWorkspace('hidden');
      } else if (!isAppLocked && appLockConfig.idleMinutes > 0 && ((Date.now() - lastActivityAt) / 60000) >= appLockConfig.idleMinutes) {
        lockWorkspace('idle');
      }
      refreshPriorityLockAndAuthAlerts({ notifyDesktop: true });
    }
  });

  clearInterval(lockWatchTimer);
  lockWatchTimer = setInterval(() => {
    if (!isLockActive() || isAppLocked) return;
    if (appLockConfig.idleMinutes > 0 && ((Date.now() - lastActivityAt) / 60000) >= appLockConfig.idleMinutes) {
      lockWorkspace('idle');
    }
    if (document.hidden && tabHiddenAt !== null && appLockConfig.hiddenMinutes > 0 && ((Date.now() - tabHiddenAt) / 60000) >= appLockConfig.hiddenMinutes) {
      lockWorkspace('hidden');
    }
  }, 15000);

  // Priority critical task alert watcher — keeps running even while locked or signed out
  clearInterval(priorityAlertTimer);
  priorityAlertTimer = setInterval(() => {
    refreshPriorityLockAndAuthAlerts({ notifyDesktop: true });
    if (!isAppLocked && STORE) {
      evaluateCriticalTaskAlerts();
      renderBadges();
      renderNotifUI();
    }
  }, 60000);
}

function getLocalTasksForPriorityAlerts() {
  if (STORE?.tasks?.length) return STORE.tasks;
  try {
    const raw = window.HubServices?.loadStore?.();
    return Array.isArray(raw?.tasks) ? raw.tasks : [];
  } catch {
    return [];
  }
}

function computeCriticalSummaryCounts() {
  const tasks = getLocalTasksForPriorityAlerts();
  let blocked = 0; let overdue = 0; let urgent = 0; let total = 0;
  for (const t of tasks) {
    if (!t || t.status === 'done') continue;
    const isB = t.status === 'blocked' || Boolean(String(t.blocker || '').trim());
    const dd = t.due ? daysDiffFromToday(t.due) : null;
    const isO = dd !== null && dd < 0;
    const isU = String(t.priority || '').toLowerCase() === 'urgent';
    if (isB) blocked += 1;
    if (isO) overdue += 1;
    if (isU) urgent += 1;
    if (isB || isO || isU) total += 1;
  }
  return { total, blocked, overdue, urgent };
}

function refreshPriorityLockAndAuthAlerts({ notifyDesktop = false } = {}) {
  const s = computeCriticalSummaryCounts();
  const msg = s.total > 0
    ? `${s.total} critical task${s.total === 1 ? '' : 's'} need attention`
    : '';
  const sub = s.total > 0
    ? `${s.blocked} blocked · ${s.overdue} overdue · ${s.urgent} urgent — details stay hidden until unlocked.`
    : '';

  ['lockCriticalAlert', 'authCriticalAlert'].forEach((id) => {
    const el = document.getElementById(id);
    if (!el) return;
    if (s.total > 0) {
      el.hidden = false;
      el.innerHTML = `${esc(msg)}<small>${esc(sub)}</small>`;
    } else {
      el.hidden = true;
      el.innerHTML = '';
    }
  });

  if (notifyDesktop && s.total > 0 && (isAppLocked || (!isLocalMode && !window.HubServices?.getAccessToken()))) {
    const desktopAllowed = Boolean(STORE?.settings?.desktopAlerts) && 'Notification' in window && Notification.permission === 'granted';
    const sig = `${s.total}:${s.blocked}:${s.overdue}:${s.urgent}`;
    if (desktopAllowed && sig !== lastLockedDesktopSig) {
      lastLockedDesktopSig = sig;
      try {
        const privacyMode = appLockConfig.lockNotifyPrivacy !== false;
        const n = new Notification(
          privacyMode ? `${s.total} critical task${s.total === 1 ? '' : 's'} need attention` : `HubSpot Workspace: ${s.total} critical`,
          {
            body: privacyMode
              ? 'Open the workspace and unlock to review blocked, overdue, or urgent items.'
              : `${s.blocked} blocked, ${s.overdue} overdue, ${s.urgent} urgent`,
            tag: 'hub-critical-priority',
            requireInteraction: true,
          }
        );
        n.onclick = () => { window.focus(); n.close(); };
      } catch {}
    }
  }
}

async function checkServerLockStatus() {
  try {
    const res = await fetch('/api/lock/status');
    if (res.ok) {
      const data = await res.json();
      serverLockManaged = Boolean(data.serverManaged);
      serverRecoveryConfigured = Boolean(data.recoveryConfigured);
    }
  } catch {
    serverLockManaged = false;
    serverRecoveryConfigured = false;
  }
  syncLockButtonUI();
}

function todayStr() {
  return new Date().toISOString().slice(0, 10);
}

function parseISO(s) {
  if (!s) return null;
  const m = String(s).match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (!m) return null;
  const d = new Date(+m[1], +m[2] - 1, +m[3]);
  return Number.isNaN(d.getTime()) ? null : d;
}

function toISO(d) {
  const p = (n) => String(n).padStart(2, '0');
  return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}`;
}

function shortDate(s) {
  const d = parseISO(s);
  return d ? d.toLocaleDateString('en-US', { month: 'short', day: 'numeric' }) : (s || '—');
}

function relTime(iso) {
  if (!iso) return 'Never';
  const ts = Date.parse(iso);
  if (Number.isNaN(ts)) return String(iso);
  const mins = Math.round((Date.now() - ts) / 60000);
  if (mins < 1) return 'Just now';
  if (mins < 60) return `${mins}m ago`;
  const hrs = Math.round(mins / 60);
  if (hrs < 24) return `${hrs}h ago`;
  return new Date(ts).toLocaleDateString('en-US', { month: 'short', day: 'numeric' });
}

function sanitizeSlug(raw) {
  let s = String(raw || '').trim().toLowerCase().replace(/[^a-z0-9-]+/g, '-').replace(/^-+|-+$/g, '');
  while (s.includes('--')) s = s.replace('--', '-');
  return s;
}

function syncUndoButtonUI() {
  const btn = document.getElementById('btnTopUndo');
  if (!btn) return;
  const top = undoStack[undoStack.length - 1];
  btn.disabled = !top;
  btn.title = top ? `Undo: ${top.label} (Ctrl+Z)` : 'Undo last action (Ctrl+Z)';
}

function pushUndo(label, undoFn) {
  if (typeof undoFn !== 'function') return;
  undoStack.push({ label: String(label || 'Last action'), undoFn, at: Date.now() });
  if (undoStack.length > 25) undoStack.shift();
  syncUndoButtonUI();
}

function undoLastAction() {
  if (isAppLocked) return;
  const entry = undoStack.pop();
  syncUndoButtonUI();
  if (!entry) {
    toast('Nothing to undo');
    return;
  }
  try {
    entry.undoFn();
    toast(`Undid: ${entry.label}`);
  } catch (err) {
    toast(`Could not undo: ${err?.message || 'error'}`);
  }
}

function toast(msg, opts = {}) {
  const el = document.getElementById('toast');
  if (!el) return;
  const txtEl = document.getElementById('toastText');
  const undoBtn = document.getElementById('toastUndoBtn');
  if (txtEl) txtEl.textContent = msg;
  else el.textContent = msg;
  const showUndo = Boolean(opts.undo && undoStack.length > 0);
  if (undoBtn) undoBtn.hidden = !showUndo;
  el.classList.add('show');
  clearTimeout(el._t);
  el._t = setTimeout(() => el.classList.remove('show'), showUndo ? 6500 : 2800);
}

function logActivity(type, message, client = '', meta = {}) {
  if (!STORE) return;
  STORE.activityFeed = STORE.activityFeed || [];
  const actor = meta && meta.actor === 'assistant' ? 'assistant' : 'human';
  STORE.activityFeed.unshift({
    id: `act-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 5)}`,
    type,
    message,
    client,
    actor,
    taskId: meta?.taskId || null,
    fromStatus: meta?.fromStatus || null,
    toStatus: meta?.toStatus || null,
    actionKind: meta?.actionKind || null,
    runId: meta?.runId || null,
    timestamp: new Date().toISOString(),
  });
  if (STORE.activityFeed.length > 200) STORE.activityFeed.length = 200;
}

function persistLocal({ triggerAutoSync = true } = {}) {
  if (!STORE || !window.HubServices) return;
  const connected = Boolean(window.HubServices.getAccessToken());
  if (triggerAutoSync && STORE.settings.spreadsheetId) {
    if (connected && STORE.settings.autoSyncSheet) {
      STORE.settings.pendingSheetSync = false;
      window.HubServices.saveStore(STORE);
      scheduleAutoSheetSync();
      updateSheetStatusLabel();
      return;
    }
    if (!connected) {
      STORE.settings.pendingSheetSync = true;
    }
  }
  window.HubServices.saveStore(STORE);
  updateSheetStatusLabel();
}

function scheduleAutoSheetSync() {
  sheetSyncState = 'pending';
  updateSheetStatusLabel();
  clearTimeout(sheetAutoSyncTimer);
  sheetAutoSyncTimer = setTimeout(() => {
    pushToGoogleSheet({ silent: true });
  }, 2000);
}

function updateSheetStatusLabel() {
  const el = document.getElementById('sheetSyncStatus');
  if (!el || !STORE) return;
  const connected = Boolean(window.HubServices?.getAccessToken());
  el.className = 'sync-meta';
  if (!connected) {
    if (STORE.settings.spreadsheetId && STORE.settings.pendingSheetSync) {
      el.textContent = 'Local · sync queued';
      el.classList.add('warn');
    } else if (STORE.settings.spreadsheetId) {
      el.textContent = 'Local · sheet linked';
      el.classList.add('warn');
    } else {
      el.textContent = 'Local mode';
    }
    return;
  }
  if (!STORE.settings.spreadsheetId) {
    el.textContent = 'Sheet not linked';
    return;
  }
  if (sheetSyncState === 'syncing') {
    el.textContent = 'Syncing sheet…';
    el.classList.add('warn');
  } else if (sheetSyncState === 'pending') {
    el.textContent = 'Sheet pending…';
    el.classList.add('warn');
  } else if (sheetSyncState === 'error') {
    el.textContent = 'Sheet sync error';
    el.classList.add('err');
  } else if (STORE.settings.lastSheetSyncAt) {
    el.textContent = `Sheet ${relTime(STORE.settings.lastSheetSyncAt)}`;
    el.classList.add('ok');
  } else {
    el.textContent = 'Sheet linked';
  }
}

// ---------------------------------------------------------------- Auth Gate & Local Fallback

function showAuthScreen({ checking = false, notice = null } = {}) {
  if (isAppLocked) {
    refreshPriorityLockAndAuthAlerts({ notifyDesktop: false });
    return;
  }
  const screen = document.getElementById('authScreen');
  const app = document.getElementById('mainContent');
  const checkBox = document.getElementById('authCheckingBox');
  const readyBox = document.getElementById('authReadyBox');
  const noticeEl = document.getElementById('authNotice');
  if (screen) screen.hidden = false;
  if (app) app.hidden = true;
  if (checkBox) checkBox.hidden = !checking;
  if (readyBox) readyBox.hidden = checking;
  if (noticeEl) {
    if (notice) {
      noticeEl.hidden = false;
      noticeEl.textContent = notice;
    } else {
      noticeEl.hidden = true;
      noticeEl.textContent = '';
    }
  }
  refreshPriorityLockAndAuthAlerts({ notifyDesktop: false });
}

function updateConnectionControls(user) {
  const connected = Boolean(window.HubServices?.getAccessToken());
  const emailEl = document.getElementById('signedInEmail');
  const authBtn = document.getElementById('userAuthActionBtn');
  const topBtnLabel = document.getElementById('btnTopGmailSyncLabel');
  if (emailEl) {
    emailEl.textContent = connected
      ? (user?.email || user?.displayName || 'Signed in')
      : 'Local storage mode';
  }
  if (authBtn) {
    authBtn.textContent = connected ? 'Sign out' : 'Connect Google';
  }
  if (topBtnLabel) {
    topBtnLabel.textContent = connected ? 'Sync Email' : 'Connect Google';
  }
}

function showAppShell(user) {
  if (isAppLocked) {
    updateConnectionControls(user);
    return;
  }
  const screen = document.getElementById('authScreen');
  const app = document.getElementById('mainContent');
  if (screen) screen.hidden = true;
  if (app) app.hidden = false;
  updateConnectionControls(user);
}

function enterLocalMode(reason = 'manual') {
  isLocalMode = true;
  if (!STORE) {
    STORE = window.HubServices.loadStore();
  }
  if (purgeExpiredTrash() > 0) window.HubServices.saveStore(STORE);
  gmailError = null;
  aiError = null;
  calendarError = null;
  showAppShell(null);
  renderAllUI();
  updateSheetStatusLabel();
  if (reason === 'manual') {
    toast('Working in local storage. Connect Google anytime to sync.');
  } else if (reason === 'error') {
    toast('Using local storage until Google is available.');
  }
}

function handleUserAuthAction() {
  if (window.HubServices?.getAccessToken()) {
    handleSignOut();
  } else {
    connectGoogleFromLocalMode();
  }
}

function handleTopSyncOrConnect() {
  if (window.HubServices?.getAccessToken()) {
    runStartupGmailSync(true);
  } else {
    connectGoogleFromLocalMode();
  }
}

async function connectGoogleFromLocalMode() {
  if (isConnectingGoogle) return;
  isConnectingGoogle = true;
  const topBtn = document.getElementById('btnTopGmailSync');
  const topLabel = document.getElementById('btnTopGmailSyncLabel');
  const authBtn = document.getElementById('userAuthActionBtn');
  if (topBtn) topBtn.disabled = true;
  if (topLabel) topLabel.textContent = 'Connecting…';
  if (authBtn) authBtn.disabled = true;
  try {
    const res = await window.HubServices.googleSignIn();
    if (res?.user) {
      isLocalMode = false;
      updateConnectionControls(res.user);
      toast('Google connected — syncing your workspace…');
      await onAuthenticatedStartup({ isReconnect: true });
    }
  } catch (err) {
    const msg = err?.message?.includes('popup-closed')
      ? 'Sign-in cancelled. Staying in local storage mode.'
      : (err?.message || 'Unable to connect Google right now. Continuing in local storage mode.');
    toast(msg);
  } finally {
    isConnectingGoogle = false;
    if (topBtn) topBtn.disabled = false;
    if (authBtn) authBtn.disabled = false;
    updateConnectionControls(window.HubServices?.getCurrentUser());
    updateSheetStatusLabel();
  }
}

async function handleGoogleSignIn() {
  const btn = document.getElementById('btnGoogleSignIn');
  const label = document.getElementById('googleSignInLabel');
  const notice = document.getElementById('authNotice');
  if (notice) { notice.hidden = true; notice.textContent = ''; }
  if (btn) btn.disabled = true;
  if (label) label.textContent = 'Connecting…';
  try {
    const res = await window.HubServices.googleSignIn();
    if (res?.user) {
      isLocalMode = false;
      showAppShell(res.user);
      await onAuthenticatedStartup({ isReconnect: false });
    }
  } catch (err) {
    console.warn('Google sign-in unavailable:', err?.message || err);
    if (notice) {
      notice.hidden = false;
      notice.textContent = err?.message?.includes('popup-closed')
        ? 'Sign-in was cancelled. Try again or choose Cancel & Use Local Storage below.'
        : `${err?.message || 'No Google account available or sign-in failed.'} You can continue in local storage and connect later to sync automatically.`;
    }
  } finally {
    if (btn) btn.disabled = false;
    if (label) label.textContent = 'Sign in with Google';
  }
}

async function handleSignOut() {
  clearTimeout(sheetAutoSyncTimer);
  stopGmailPolling();
  startupSyncDone = false;
  startupEmailChecked = false;
  isLocalMode = false;
  gmailError = null;
  aiError = null;
  calendarError = null;
  calendarEvents = [];
  calendarsList = [];
  calendarLoadedKey = '';
  newEmailAlerts = [];
  newEmailIds.clear();
  renderNotifUI();
  await window.HubServices.logout();
  showAuthScreen({ checking: false, notice: null });
  refreshPriorityLockAndAuthAlerts({ notifyDesktop: false });
}

function handleUnauthorized(contextMsg) {
  window.HubServices.clearAccessToken();
  stopGmailPolling();
  isLocalMode = true;
  updateConnectionControls(null);
  updateSheetStatusLabel();
  renderAllUI();
  toast(contextMsg || 'Google session expired — switched to local storage. Click Connect Google to resume sync.');
}

async function onAuthenticatedStartup({ isReconnect = false } = {}) {
  isLocalMode = false;
  if (!STORE) {
    STORE = window.HubServices.loadStore();
  }
  if (purgeExpiredTrash() > 0) window.HubServices.saveStore(STORE);
  ensureNotificationSettings();
  updateConnectionControls(window.HubServices.getCurrentUser());
  syncScheduleDropdownUI();
  renderAllUI();
  updateSheetStatusLabel();
  restartGmailPolling();

  const shouldUploadSheet = Boolean(
    STORE.settings.spreadsheetId &&
    (isReconnect || STORE.settings.pendingSheetSync || STORE.settings.autoSyncSheet)
  );
  const mode = String(STORE.settings.emailSyncInterval || 'manual');
  const shouldSyncGmailNow = (mode === 'startup' && !startupEmailChecked) || ['15', '30', '60', '240'].includes(mode);

  if (isReconnect || !startupSyncDone) {
    startupSyncDone = true;
    const tasks = [];
    if (shouldUploadSheet) {
      tasks.push(
        pushToGoogleSheet({ silent: true }).then(() => {
          if (sheetSyncState === 'ok') {
            toast('Local data uploaded & synced to Google Sheet');
          }
        })
      );
    }
    if (shouldSyncGmailNow) {
      startupEmailChecked = true;
      tasks.push(runStartupGmailSync(false));
    }
    tasks.push(loadCalendarsAndEvents(false));
    await Promise.allSettled(tasks);
  }
}

// ---------------------------------------------------------------- Theme & Custom Styling

function clampNum(v, min, max, def) {
  const n = Number(v);
  return Number.isFinite(n) && n >= min && n <= max ? n : def;
}
function hexOrNull(v) {
  return typeof v === 'string' && /^#[0-9a-f]{6}$/i.test(v) ? v : null;
}

const THEME_PRESETS = ['classic', 'plum', 'monday', 'ocean'];

function normalizeThemePreset(p) {
  return THEME_PRESETS.includes(p) ? p : 'classic';
}

function normalizeTheme(t) {
  return t === 'dark' ? 'dark' : 'light';
}

function getThemeMetaColor(theme, mode) {
  const dark = mode === 'dark';
  if (theme === 'plum') return dark ? '#110820' : '#1E0F35';
  if (theme === 'monday') return dark ? '#181B34' : '#292F4C';
  if (theme === 'ocean') return dark ? '#06111B' : '#0F2940';
  return dark ? '#0b1120' : '#eef2f7';
}

function syncThemeControlsUI(theme, mode) {
  const dark = mode === 'dark';
  document.getElementById('btnLight')?.classList.toggle('active', !dark);
  document.getElementById('btnDark')?.classList.toggle('active', dark);
  document.getElementById('styleLight')?.classList.toggle('active', !dark);
  document.getElementById('styleDark')?.classList.toggle('active', dark);
  document.getElementById('settingsModeLight')?.classList.toggle('active', !dark);
  document.getElementById('settingsModeDark')?.classList.toggle('active', dark);
  const sideSel = document.getElementById('sideThemePreset');
  if (sideSel && sideSel.value !== theme) sideSel.value = theme;
  const styleSel = document.getElementById('styleThemePreset');
  if (styleSel && styleSel.value !== theme) styleSel.value = theme;
  THEME_PRESETS.forEach((p) => {
    document.getElementById(`settingsPreset_${p}`)?.classList.toggle('active', p === theme);
  });
}

function applyThemeAttributes(theme, mode) {
  const htmlEl = document.getElementById('htmlRoot');
  if (!htmlEl) return;
  htmlEl.dataset.theme = theme;
  htmlEl.classList.toggle('dark', mode === 'dark');
  htmlEl.classList.remove('theme-plum'); // superseded by data-theme="plum" + .dark
  const metaTheme = document.querySelector('meta[name="theme-color"]');
  if (metaTheme) metaTheme.setAttribute('content', getThemeMetaColor(theme, mode));
}

function setThemePreset(preset) {
  const nextPreset = normalizeThemePreset(preset);
  STYLE.theme = nextPreset;
  const mode = normalizeTheme(STYLE.mode);
  applyThemeAttributes(nextPreset, mode);
  syncThemeControlsUI(nextPreset, mode);
  try {
    localStorage.setItem('hubThemePreset', nextPreset);
    const saved = JSON.parse(localStorage.getItem(STYLE_KEY) || '{}');
    if (saved && typeof saved === 'object') {
      saved.theme = nextPreset;
      saved.mode = mode;
      localStorage.setItem(STYLE_KEY, JSON.stringify(saved));
    }
  } catch {}
  if (currentView === 'flowchart' && typeof drawFlowchartWires === 'function') {
    requestAnimationFrame(drawFlowchartWires);
  }
}

function setTheme(t) {
  // Support legacy setTheme('plum') calls cleanly by routing to Plum preset
  if (THEME_PRESETS.includes(t)) {
    setThemePreset(t);
    return;
  }
  const mode = normalizeTheme(t);
  const theme = normalizeThemePreset(STYLE.theme || localStorage.getItem('hubThemePreset'));
  STYLE.mode = mode;
  STYLE.theme = theme;
  applyThemeAttributes(theme, mode);
  syncThemeControlsUI(theme, mode);
  try {
    localStorage.setItem('hubTheme', mode);
    localStorage.setItem('hubThemePreset', theme);
    const saved = JSON.parse(localStorage.getItem(STYLE_KEY) || '{}');
    if (saved && typeof saved === 'object') {
      saved.mode = mode;
      saved.theme = theme;
      localStorage.setItem(STYLE_KEY, JSON.stringify(saved));
    }
  } catch {}
}

function loadStyle() {
  let legacyTheme = null;
  try {
    const rawTheme = localStorage.getItem('hubTheme');
    if (rawTheme === 'plum') legacyTheme = 'plum';
    const raw = localStorage.getItem(STYLE_KEY);
    if (raw) {
      const s = JSON.parse(raw);
      const migratedPreset = s.mode === 'plum' ? 'plum' : (s.theme || localStorage.getItem('hubThemePreset') || legacyTheme || 'classic');
      return {
        theme: normalizeThemePreset(migratedPreset),
        mode: s.mode === 'dark' ? 'dark' : 'light',
        hue: clampNum(s.hue, 0, 360, 12),
        titleFs: clampNum(s.titleFs, 14, 30, 18),
        bodyFs: clampNum(s.bodyFs, 12, 18, 14),
        textColor: hexOrNull(s.textColor),
        titleColor: hexOrNull(s.titleColor),
      };
    }
  } catch {}
  return {
    ...DEFAULT_STYLE,
    theme: normalizeThemePreset(localStorage.getItem('hubThemePreset') || legacyTheme || 'classic'),
    mode: localStorage.getItem('hubTheme') === 'dark' ? 'dark' : 'light',
  };
}

function applyStyle(s, persist) {
  STYLE = {
    theme: normalizeThemePreset(s.theme || STYLE.theme || 'classic'),
    mode: normalizeTheme(s.mode),
    hue: clampNum(s.hue, 0, 360, 12),
    titleFs: clampNum(s.titleFs, 14, 30, 18),
    bodyFs: clampNum(s.bodyFs, 12, 18, 14),
    textColor: hexOrNull(s.textColor),
    titleColor: hexOrNull(s.titleColor),
  };
  const root = document.documentElement;
  root.style.setProperty('--hue', STYLE.hue);
  root.style.setProperty('--title-fs', `${STYLE.titleFs}px`);
  root.style.setProperty('--body-fs', `${STYLE.bodyFs}px`);
  if (STYLE.textColor) root.style.setProperty('--text', STYLE.textColor);
  else root.style.removeProperty('--text');
  if (STYLE.titleColor) root.style.setProperty('--title-color', STYLE.titleColor);
  else root.style.removeProperty('--title-color');
  applyThemeAttributes(STYLE.theme, STYLE.mode);
  syncThemeControlsUI(STYLE.theme, STYLE.mode);
  if (persist) {
    try {
      localStorage.setItem('hubTheme', STYLE.mode);
      localStorage.setItem('hubThemePreset', STYLE.theme);
      localStorage.setItem(STYLE_KEY, JSON.stringify(STYLE));
    } catch {}
  }
}

function themeVar(name) {
  return (getComputedStyle(document.documentElement).getPropertyValue(name) || '').trim() || '#181c24';
}
function setPicker(id, hex, fallback) {
  const el = document.getElementById(id);
  if (!el) return;
  el.value = hex || fallback || '#181c24';
  el.dataset.custom = hex ? '1' : '0';
}
function getPicker(id) {
  const el = document.getElementById(id);
  return el && el.dataset.custom === '1' ? el.value : null;
}
function clearTitleColor() { setPicker('titleColor', null, themeVar('--text')); previewStyle(); }
function clearBodyColor() { setPicker('bodyColor', null, themeVar('--text')); previewStyle(); }
function previewStyle() {
  const h = +document.getElementById('hueRange').value;
  const t = +document.getElementById('titleFsRange').value;
  const b = +document.getElementById('bodyFsRange').value;
  document.getElementById('hueVal').textContent = `${h}°`;
  document.getElementById('titleFsVal').textContent = `${t}px`;
  document.getElementById('bodyFsVal').textContent = `${b}px`;
  document.getElementById('huePreview').style.background = `hsl(${h},92%,56%)`;
  document.getElementById('titleColorVal').textContent = getPicker('titleColor') || 'Theme default';
  document.getElementById('bodyColorVal').textContent = getPicker('bodyColor') || 'Theme default';
  const root = document.documentElement;
  root.style.setProperty('--hue', h);
  root.style.setProperty('--title-fs', `${t}px`);
  root.style.setProperty('--body-fs', `${b}px`);
  const tc = getPicker('titleColor');
  const bc = getPicker('bodyColor');
  if (tc) root.style.setProperty('--title-color', tc); else root.style.removeProperty('--title-color');
  if (bc) root.style.setProperty('--text', bc); else root.style.removeProperty('--text');
}
function setHue(h) { document.getElementById('hueRange').value = h; previewStyle(); }
function discardStyle() { applyStyle(STYLE, false); }
function openStyleModal() {
  document.getElementById('hueRange').value = STYLE.hue;
  document.getElementById('titleFsRange').value = STYLE.titleFs;
  document.getElementById('bodyFsRange').value = STYLE.bodyFs;
  syncThemeControlsUI(STYLE.theme || 'classic', STYLE.mode);
  setPicker('titleColor', STYLE.titleColor, themeVar('--title-color'));
  setPicker('bodyColor', STYLE.textColor, themeVar('--text'));
  previewStyle();
  showModal('styleOverlay');
}
function saveStyle() {
  const sel = document.getElementById('styleThemePreset');
  applyStyle({
    theme: sel ? normalizeThemePreset(sel.value) : (STYLE.theme || 'classic'),
    mode: STYLE.mode,
    hue: +document.getElementById('hueRange').value,
    titleFs: +document.getElementById('titleFsRange').value,
    bodyFs: +document.getElementById('bodyFsRange').value,
    textColor: getPicker('bodyColor'),
    titleColor: getPicker('titleColor'),
  }, true);
  closeModal('styleOverlay');
  toast('Styling saved');
}
function resetStyle() {
  document.getElementById('hueRange').value = DEFAULT_STYLE.hue;
  document.getElementById('titleFsRange').value = DEFAULT_STYLE.titleFs;
  document.getElementById('bodyFsRange').value = DEFAULT_STYLE.bodyFs;
  setPicker('titleColor', null, themeVar('--text'));
  setPicker('bodyColor', null, themeVar('--text'));
  setThemePreset(DEFAULT_STYLE.theme);
  setTheme(DEFAULT_STYLE.mode);
  previewStyle();
}

// ---------------------------------------------------------------- Columns

function loadColPrefs() {
  try {
    const names = JSON.parse(localStorage.getItem(COL_KEY) || '{}') || {};
    COLS.forEach((c) => {
      if (typeof names[c.key] === 'string' && names[c.key].trim()) c.label = names[c.key].trim();
    });
  } catch {}
  try {
    const colors = JSON.parse(localStorage.getItem(COL_COLOR_KEY) || '{}') || {};
    COL_COLORS = {};
    COLS.forEach((c) => {
      if (typeof colors[c.key] === 'string' && /^#[0-9a-f]{6}$/i.test(colors[c.key])) COL_COLORS[c.key] = colors[c.key];
    });
  } catch { COL_COLORS = {}; }
  try {
    CUSTOM_COLS = JSON.parse(localStorage.getItem(CUSTOM_COL_KEY) || '[]') || [];
  } catch { CUSTOM_COLS = []; }
  try {
    const ord = JSON.parse(localStorage.getItem(COL_ORDER_KEY) || '[]');
    COL_ORDER = Array.isArray(ord) ? ord.map(String) : [];
  } catch { COL_ORDER = []; }
  try {
    const hid = JSON.parse(localStorage.getItem(HIDDEN_COLS_KEY) || '[]');
    HIDDEN_COLS = new Set(Array.isArray(hid) ? hid.map(String) : []);
  } catch { HIDDEN_COLS = new Set(); }
}
function persistColNames() {
  const o = {};
  COLS.forEach((c) => { o[c.key] = c.label; });
  try { localStorage.setItem(COL_KEY, JSON.stringify(o)); } catch {}
}
function persistColColors() {
  try { localStorage.setItem(COL_COLOR_KEY, JSON.stringify(COL_COLORS)); } catch {}
}
function persistCustomCols() {
  try { localStorage.setItem(CUSTOM_COL_KEY, JSON.stringify(CUSTOM_COLS)); } catch {}
}
function persistColOrder() {
  try { localStorage.setItem(COL_ORDER_KEY, JSON.stringify(COL_ORDER)); } catch {}
}
function persistHiddenCols() {
  try { localStorage.setItem(HIDDEN_COLS_KEY, JSON.stringify([...HIDDEN_COLS])); } catch {}
}
function colColor(c) { return COL_COLORS[c.key] || c.color; }
function colColorHex(c) { return COL_COLORS[c.key] || DEFAULT_COL_COLORS[c.key] || '#6b7280'; }
function allColsOrdered() {
  const all = [...COLS, ...CUSTOM_COLS.filter((c) => activeClient === 'all' || c.client === 'all' || c.client === activeClient)];
  const orderIdx = (k) => {
    const i = COL_ORDER.indexOf(k);
    return i >= 0 ? i : 1000 + all.findIndex((x) => x.key === k);
  };
  return all.slice().sort((a, b) => orderIdx(a.key) - orderIdx(b.key));
}
function allVisibleCols() {
  return allColsOrdered().filter((c) => !HIDDEN_COLS.has(c.key));
}
function removeBoardColumn(key, ev) {
  if (ev) {
    ev.preventDefault?.();
    ev.stopPropagation?.();
  }
  const col = [...COLS, ...CUSTOM_COLS].find((c) => c.key === key);
  if (!col) return;
  if (allVisibleCols().length <= 1) {
    toast('Keep at least one visible column on the board');
    return;
  }
  if (col.custom) {
    deleteCustomColumn(key);
    return;
  }
  HIDDEN_COLS.add(key);
  persistHiddenCols();
  logActivity('column', `Removed column "${col.label}" from board`);
  pushUndo(`Remove column "${col.label}"`, () => {
    HIDDEN_COLS.delete(key);
    persistHiddenCols();
    renderAllUI();
  });
  renderAllUI();
  toast(`Removed "${col.label}" column (restore anytime)`, { undo: true });
}
function toggleColVisibilityFromModal(key) {
  if (HIDDEN_COLS.has(key)) {
    HIDDEN_COLS.delete(key);
    persistHiddenCols();
    syncRenameModalVisBtns();
    renderAllUI();
    const col = COLS.find((c) => c.key === key);
    if (col) toast(`Restored "${col.label}" column`);
    return;
  }
  if (allVisibleCols().length <= 1) {
    toast('Keep at least one visible column on the board');
    return;
  }
  HIDDEN_COLS.add(key);
  persistHiddenCols();
  syncRenameModalVisBtns();
  renderAllUI();
  const col = COLS.find((c) => c.key === key);
  if (col) toast(`Removed "${col.label}" column (restore anytime)`);
}
function syncRenameModalVisBtns() {
  COLS.forEach((c) => {
    const btn = document.getElementById(`rv-${c.key}`);
    if (!btn) return;
    const isHidden = HIDDEN_COLS.has(c.key);
    btn.textContent = isHidden ? 'Restore' : 'Remove';
    btn.classList.toggle('is-hidden', isHidden);
  });
}
function restoreAllColumns() {
  const prevHidden = [...HIDDEN_COLS];
  HIDDEN_COLS.clear();
  COL_ORDER = COLS.map((c) => c.key).concat(CUSTOM_COLS.map((c) => c.key));
  persistHiddenCols();
  persistColOrder();
  pushUndo('Restore all board columns', () => {
    HIDDEN_COLS = new Set(prevHidden);
    persistHiddenCols();
    renderAll();
  });
  renderAll();
  toast('All board columns restored', { undo: true });
}
function statusColor(status) {
  const col = [...COLS, ...CUSTOM_COLS].find((c) => c.statuses.includes(status));
  return col ? colColor(col) : 'var(--muted)';
}
function statusLabel(status) {
  const col = [...COLS, ...CUSTOM_COLS].find((c) => c.statuses.includes(status));
  return (col ? col.label : null) || STATUS_LABEL[status] || status || 'Backlog';
}
function setColColor(key, hex) {
  if (!/^#[0-9a-f]{6}$/i.test(hex)) return;
  COL_COLORS[key] = hex;
  persistColColors();
  renderAll();
  toast('Column color updated');
}
function inlineRename(key) {
  const span = document.querySelector(`.col-name[data-key="${key}"]`);
  if (!span || span.querySelector('input')) return;
  const input = document.createElement('input');
  input.className = 'col-rename-input';
  input.value = span.textContent || '';
  span.textContent = '';
  span.appendChild(input);
  input.focus();
  input.select();
  let done = false;
  const finish = (save) => {
    if (done) return;
    done = true;
    const v = input.value.trim();
    const col = COLS.find((c) => c.key === key);
    if (save && v && col) {
      col.label = v;
      persistColNames();
      toast(`Column renamed to ${v}`);
    }
    renderBoard();
  };
  input.onkeydown = (e) => {
    if (e.key === 'Enter') { e.preventDefault(); finish(true); }
    else if (e.key === 'Escape') { e.preventDefault(); finish(false); }
  };
  input.onblur = () => finish(true);
}
function openRenameModal() {
  COLS.forEach((c) => {
    document.getElementById(`rn-${c.key}`).value = c.label;
    document.getElementById(`rc-${c.key}`).value = colColorHex(c);
  });
  syncRenameModalVisBtns();
  showModal('renameOverlay');
}
function saveAllColNames() {
  for (const c of COLS) {
    const v = document.getElementById(`rn-${c.key}`).value.trim();
    if (!v) { showNotice('Column names cannot be empty.'); return; }
    c.label = v;
    const hex = document.getElementById(`rc-${c.key}`).value;
    if (/^#[0-9a-f]{6}$/i.test(hex)) COL_COLORS[c.key] = hex;
  }
  persistColNames();
  persistColColors();
  closeModal('renameOverlay');
  renderAll();
  toast('Column names & colors saved');
}
function resetColNames() {
  COLS.forEach((c, i) => { c.label = DEFAULT_COL_LABELS[i]; });
  COL_COLORS = {};
  HIDDEN_COLS.clear();
  COL_ORDER = COLS.map((c) => c.key).concat(CUSTOM_COLS.map((c) => c.key));
  persistColNames();
  persistColColors();
  persistHiddenCols();
  persistColOrder();
  closeModal('renameOverlay');
  renderAll();
  toast('Column names, colors, order & visibility restored');
}
function openAddColumnModal() {
  const sel = document.getElementById('aColClient');
  sel.innerHTML = `<option value="all">All Clients</option>${clientNames().map((n) => `<option value="${esc(n)}">${esc(n)}</option>`).join('')}`;
  document.getElementById('aColName').value = '';
  showModal('addColumnOverlay', 'aColName');
}
function saveNewColumn() {
  const label = document.getElementById('aColName').value.trim();
  const color = document.getElementById('aColColor').value;
  const client = document.getElementById('aColClient').value;
  if (!label) { showNotice('Enter a column name.'); return; }
  const key = `c-${Date.now().toString(36)}`;
  CUSTOM_COLS.push({ key, label, color, client, statuses: [key], custom: true });
  persistCustomCols();
  closeModal('addColumnOverlay');
  renderBoard();
  toast('Custom column added');
}
function deleteCustomColumn(key) {
  const col = CUSTOM_COLS.find((c) => c.key === key);
  if (!col) return;
  const colSnap = JSON.parse(JSON.stringify(col));
  const affectedTasks = (STORE?.tasks || []).filter((t) => col.statuses.includes(t.status)).map((t) => ({ id: t.id, status: t.status }));
  const exec = (bucket) => {
    affectedTasks.forEach(({ id }) => {
      const task = findTask(id);
      if (task) task.status = 'queue';
    });
    CUSTOM_COLS = CUSTOM_COLS.filter((c) => c.key !== key);
    persistCustomCols();
    const vId = moveToVault(bucket, { itemType: 'customColumn', label: colSnap.label, clientSlug: colSnap.client || 'all', payload: colSnap });
    logActivity('column', `${bucket === 'archive' ? 'Archived' : 'Trashed'} column "${colSnap.label}"`, colSnap.client || '');
    persistLocal({ triggerAutoSync: true });
    pushUndo(`${bucket === 'archive' ? 'Archive' : 'Trash'} column "${colSnap.label}"`, () => {
      removeVaultEntrySilent(bucket, vId);
      if (!CUSTOM_COLS.some((c) => c.key === colSnap.key)) CUSTOM_COLS.push(JSON.parse(JSON.stringify(colSnap)));
      affectedTasks.forEach(({ id, status }) => {
        const task = findTask(id);
        if (task) task.status = status;
      });
      persistCustomCols();
      persistLocal({ triggerAutoSync: true });
      renderAllUI();
    });
    renderAllUI();
    toast(bucket === 'archive' ? `Column "${colSnap.label}" archived` : `Column moved to Trash (30 days)`, { undo: true });
  };
  openDeleteModal(
    'Archive or trash column?',
    `Move column "${col.label}" to Archive or Trash (kept 30 days)? Tasks inside will shift to Backlog and can be restored with Undo.`,
    () => exec('trash'),
    { onArchive: () => exec('archive'), archiveLabel: 'Archive Column', holdLabel: 'Hold to Trash' }
  );
}

// ---------------------------------------------------------------- Clients & Tasks Helpers

function clientNames() {
  if (!STORE) return [];
  const set = new Set();
  STORE.clients.forEach((c) => set.add(c.slug));
  STORE.tasks.forEach((t) => set.add(t.client));
  STORE.emailRules.forEach((r) => { if (r.clientSlug && r.clientSlug !== 'unassigned') set.add(r.clientSlug); });
  return Array.from(set).sort();
}

function getEmailStats() {
  const list = STORE?.emailSummaries || [];
  let unread = 0;
  let urgent = 0;
  let needsReply = 0;
  let unassigned = 0;
  const byClient = {};

  for (const m of list) {
    const slug = m.clientSlug || 'unassigned';
    if (!byClient[slug]) byClient[slug] = { total: 0, unread: 0, urgent: 0 };
    byClient[slug].total += 1;
    if (m.unread) {
      unread += 1;
      byClient[slug].unread += 1;
    }
    if (m.urgency === 'high') {
      urgent += 1;
      byClient[slug].urgent += 1;
    }
    if (m.needsReply) needsReply += 1;
    if (slug === 'unassigned') unassigned += 1;
  }

  return { total: list.length, unread, urgent, needsReply, unassigned, byClient };
}

function nextTaskId() {
  let mx = 0;
  for (const t of STORE.tasks) {
    const v = String(t.id || '');
    if (v.startsWith('t-') && /^\d+$/.test(v.slice(2))) {
      mx = Math.max(mx, Number(v.slice(2)));
    }
  }
  return `t-${String(mx + 1).padStart(4, '0')}`;
}

function findTask(id) {
  return (STORE?.tasks || []).find((t) => t.id === id) || null;
}

function filteredTasks() {
  let t = (STORE?.tasks || []).slice();
  if (activeClient !== 'all') t = t.filter((x) => x.client === activeClient);
  const q = (document.getElementById('searchInput')?.value || '').toLowerCase().trim();
  if (q) t = t.filter((x) => `${x.title} ${x.client} ${x.notes || ''}`.toLowerCase().includes(q));
  if (currentSort === 'priority') {
    const rank = { urgent: 0, high: 1, normal: 2, low: 3 };
    t.sort((a, b) => (rank[a.priority?.toLowerCase()] ?? 9) - (rank[b.priority?.toLowerCase()] ?? 9));
  } else if (currentSort === 'title') {
    t.sort((a, b) => (a.title || '').localeCompare(b.title || ''));
  } else if (currentSort === 'due') {
    t.sort((a, b) => {
      const da = a.due ? new Date(a.due).getTime() : 8640000000000000;
      const db = b.due ? new Date(b.due).getTime() : 8640000000000000;
      return da - db;
    });
  } else if (currentSort === 'newest') {
    t.sort((a, b) => (b.id || '').localeCompare(a.id || ''));
  }
  // Default sort intentionally preserves exact manual drag-and-reorder sequence in STORE.tasks
  return t;
}

function changeSort(val) {
  currentSort = val;
  try { localStorage.setItem('hubSort', val); } catch {}
  updateFiltersToggleBadge();
  renderAll();
}

function getAllStatusOptions() {
  const seen = new Set();
  const out = [];
  const pushOpt = (value, label, color) => {
    const v = String(value || '').trim();
    if (!v || seen.has(v)) return;
    seen.add(v);
    out.push({ value: v, label: label || statusLabel(v), color: color || statusColor(v) });
  };
  COLS.forEach((c) => c.statuses.forEach((s) => pushOpt(s, s === 'next' ? 'Next' : (colColorHex(c) ? statusLabel(s) : STATUS_LABEL[s] || c.label), colColor(c))));
  // Ensure Next stays distinct from Backlog label
  out.forEach((o) => {
    if (o.value === 'next' && o.label === out.find((x) => x.value === 'queue')?.label) o.label = 'Next';
  });
  CUSTOM_COLS.forEach((c) => (c.statuses || []).forEach((s) => pushOpt(s, c.label, colColor(c))));
  return out;
}

function buildStatusOptionsHtml(selectedVal) {
  return getAllStatusOptions().map((o) => `<option value="${esc(o.value)}" ${o.value === selectedVal ? 'selected' : ''}>${esc(o.label)}</option>`).join('');
}

function populateStatusSelect(selId, selectedVal) {
  const el = document.getElementById(selId);
  if (!el) return;
  el.innerHTML = buildStatusOptionsHtml(selectedVal);
}

function updateClientDatalist() {
  const dl = document.getElementById('clientSlugList');
  if (!dl) return;
  dl.innerHTML = clientNames().map((n) => `<option value="${esc(n)}"></option>`).join('');
}

// ---------------------------------------------------------------- Gmail Startup Sync & AI Summarizer

function ensureNotificationSettings() {
  if (!STORE?.settings) return;
  if (!['manual', 'startup', '15', '30', '60', '240'].includes(String(STORE.settings.emailSyncInterval || ''))) {
    STORE.settings.emailSyncInterval = 'manual';
  }
  if (STORE.settings.taskAlertsEnabled === undefined) STORE.settings.taskAlertsEnabled = true;
  if (STORE.settings.cliIncludeAccountFlag === undefined) STORE.settings.cliIncludeAccountFlag = false;
  if (STORE.settings.desktopAlerts === undefined) STORE.settings.desktopAlerts = false;
  if (STORE.settings.emailSoundEnabled === undefined) STORE.settings.emailSoundEnabled = false;
  if (!Array.isArray(STORE.settings.seenEmailIds)) STORE.settings.seenEmailIds = [];
  if (STORE.settings.emailBaselineSet === undefined) STORE.settings.emailBaselineSet = false;
  if (!Array.isArray(STORE.cliCommands)) {
    STORE.cliCommands = (window.HubServices?.DEFAULT_CLI_COMMANDS || []).map((c) => ({ ...c }));
  }
}

function syncScheduleDropdownUI() {
  const el = document.getElementById('topSyncSchedule');
  if (el && STORE?.settings) {
    el.value = String(STORE.settings.emailSyncInterval || 'manual');
  }
}

function changeEmailSyncInterval(val) {
  const allowed = ['manual', 'startup', '15', '30', '60', '240'];
  const next = allowed.includes(String(val)) ? String(val) : 'manual';
  STORE.settings.emailSyncInterval = next;
  persistLocal({ triggerAutoSync: false });
  syncScheduleDropdownUI();
  restartGmailPolling();
  renderBriefingStrip();
  if (currentView === 'settings' || currentView === 'overview') renderAll();
  const labels = {
    manual: 'Email sync set to Manual only',
    startup: 'Email sync set to once on startup',
    15: 'Email sync scheduled every 15 minutes',
    30: 'Email sync scheduled every 30 minutes',
    60: 'Email sync scheduled every 1 hour',
    240: 'Email sync scheduled every 4 hours',
  };
  toast(labels[next]);
}

function ensureClientExists(slug) {
  if (!STORE || !slug || slug === 'unassigned') return;
  const clean = sanitizeSlug(slug);
  if (!clean) return;
  if (!STORE.clients.some((c) => c.slug === clean)) {
    STORE.clients.push({
      slug: clean,
      phase: 'active',
      status: 'in-progress',
      portal: 'unknown',
      blockers: 0,
      updated: todayStr(),
      notes: 'Auto-created from email routing rule.',
      hsAccount: '',
      hsPortalId: '',
      localFolder: '',
      themeName: '',
      defaultFile: '',
      hsAuthStatus: 'unchecked',
      hsFolderLinked: false,
      hsLastChecked: '',
      hsCheckNote: '',
    });
  }
}

function stopGmailPolling() {
  if (gmailPollTimer) {
    clearInterval(gmailPollTimer);
    gmailPollTimer = null;
  }
  nextScheduledSyncAt = null;
}

function restartGmailPolling() {
  stopGmailPolling();
  if (!STORE || !window.HubServices?.getAccessToken()) return;
  ensureNotificationSettings();
  const mode = String(STORE.settings.emailSyncInterval || 'manual');
  const mins = Number(mode);
  if (!['15', '30', '60', '240'].includes(mode) || !Number.isFinite(mins) || mins < 15) return;
  const ms = mins * 60 * 1000;
  nextScheduledSyncAt = new Date(Date.now() + ms).toISOString();
  gmailPollTimer = setInterval(() => {
    nextScheduledSyncAt = new Date(Date.now() + ms).toISOString();
    if (window.HubServices?.getAccessToken() && !isSyncingGmail) {
      runStartupGmailSync(false, { silentBackground: true });
    }
  }, ms);
}

// ---------------------------------------------------------------- Critical Task Notification Engine

function daysDiffFromToday(isoStr) {
  const d = parseISO(isoStr);
  if (!d) return null;
  const t = new Date();
  t.setHours(0, 0, 0, 0);
  d.setHours(0, 0, 0, 0);
  return Math.round((d.getTime() - t.getTime()) / 86400000);
}

function computeCriticalTasks() {
  if (!STORE?.tasks) return [];
  const items = [];
  for (const t of STORE.tasks) {
    if (t.status === 'done') continue;
    const reasons = [];
    const blkText = String(t.blocker || '').trim();
    if (t.status === 'blocked' || blkText) {
      reasons.push({ code: 'blocked', label: 'Blocked', rank: 0 });
    }
    const diff = t.due ? daysDiffFromToday(t.due) : null;
    if (diff !== null && diff < 0) {
      const absD = Math.abs(diff);
      reasons.push({ code: 'overdue', label: `Overdue ${absD}d`, rank: 1 });
    }
    if (String(t.priority || '').toLowerCase() === 'urgent') {
      reasons.push({ code: 'urgent', label: 'Urgent', rank: 2 });
    }
    if (reasons.length > 0) {
      reasons.sort((a, b) => a.rank - b.rank);
      items.push({
        task: t,
        reasons,
        primaryRank: reasons[0].rank,
        dueDiff: diff,
        alertKey: `task:${t.id}:${reasons.map((r) => r.code).join('+')}`,
      });
    }
  }
  items.sort((a, b) => a.primaryRank - b.primaryRank || (a.dueDiff ?? 999) - (b.dueDiff ?? 999));
  return items;
}

function evaluateCriticalTaskAlerts() {
  if (!STORE || !STORE.settings?.taskAlertsEnabled) return;
  const crits = computeCriticalTasks();
  const curKeys = new Set(crits.map((c) => c.alertKey));
  if (criticalBaselineSet) {
    const newlyCritical = crits.filter((c) => !prevCriticalTaskKeys.has(c.alertKey) && !dismissedAlertIds.has(c.alertKey));
    if (newlyCritical.length > 0) {
      renderFloatingCriticalAlerts(newlyCritical.slice(0, 2));
    }
  }
  prevCriticalTaskKeys = curKeys;
  criticalBaselineSet = true;
}

function renderFloatingCriticalAlerts(critItems) {
  if (isAppLocked) return;
  const stack = document.getElementById('newEmailAlerts');
  if (!stack) return;
  critItems.forEach((c) => {
    const id = `crit-${c.task.id.replace(/[^a-zA-Z0-9_-]/g, '')}`;
    if (document.getElementById(id)) return;
    const reasonText = c.reasons.map((r) => r.label).join(' · ');
    const card = document.createElement('div');
    card.className = 'email-alert-card crit';
    card.id = id;
    card.innerHTML = `<div class="eac-top">
      <span>CRITICAL TASK · ${esc(reasonText)}</span>
      <button class="eac-close" type="button" onclick="dismissFloatingAlert('${esc(id)}')" aria-label="Dismiss">×</button>
    </div>
    <div class="eac-subj">${esc(c.task.title)}</div>
    <div class="eac-from">${esc(c.task.client)}${c.task.blocker ? ` · ${esc(c.task.blocker)}` : ''}</div>
    <div class="eac-foot">
      <button class="dv-btn primary" type="button" onclick="dismissFloatingAlert('${esc(id)}');openDetail('${esc(c.task.id)}')">Open Task</button>
      <button class="dv-btn" type="button" onclick="dismissFloatingAlert('${esc(id)}');dismissCriticalAlert('${esc(c.alertKey)}')">Dismiss</button>
    </div>`;
    stack.prepend(card);
    setTimeout(() => card.remove(), 12000);
  });
}

function dismissCriticalAlert(alertKey) {
  dismissedAlertIds.add(alertKey);
  renderNotifUI();
  renderBadges();
}

function playNewEmailChime() {
  try {
    const AudioCtx = window.AudioContext || window.webkitAudioContext;
    if (!AudioCtx) return;
    const ctx = new AudioCtx();
    const osc = ctx.createOscillator();
    const gain = ctx.createGain();
    osc.type = 'sine';
    osc.frequency.setValueAtTime(660, ctx.currentTime);
    osc.frequency.setValueAtTime(880, ctx.currentTime + 0.1);
    gain.gain.setValueAtTime(0.06, ctx.currentTime);
    gain.gain.exponentialRampToValueAtTime(0.001, ctx.currentTime + 0.28);
    osc.connect(gain);
    gain.connect(ctx.destination);
    osc.start();
    osc.stop(ctx.currentTime + 0.3);
  } catch {}
}

function showBrowserEmailNotification(msgs) {
  if (!STORE?.settings?.desktopAlerts) return;
  if (!('Notification' in window) || Notification.permission !== 'granted') return;
  try {
    const first = msgs[0];
    const hideDetails = isAppLocked && appLockConfig.lockNotifyPrivacy !== false;
    const title = hideDetails
      ? `${msgs.length} new client email${msgs.length === 1 ? '' : 's'} received`
      : msgs.length === 1
        ? `New email${first.clientSlug !== 'unassigned' ? ` [${first.clientSlug}]` : ''}: ${first.fromName || first.fromEmail}`
        : `${msgs.length} new emails received`;
    const body = hideDetails
      ? 'Unlock workspace to read safely.'
      : msgs.length === 1
        ? (first.subject || '(No subject)')
        : msgs.slice(0, 3).map((m) => `${m.fromName || m.fromEmail}: ${m.subject}`).join('\n');
    const n = new Notification(title, { body, tag: `hub-email-${first.messageId}` });
    n.onclick = () => {
      window.focus();
      if (!isAppLocked) setView('activity');
      n.close();
    };
  } catch {}
}

async function enableDesktopNotifications() {
  if (!('Notification' in window)) {
    showNotice('This browser does not support desktop notifications. In-app alerts are still active.');
    return;
  }
  try {
    const perm = await Notification.requestPermission();
    if (perm === 'granted') {
      if (STORE?.settings) {
        STORE.settings.desktopAlerts = true;
        persistLocal({ triggerAutoSync: false });
      }
      toast('Desktop alerts enabled (stays prioritized when locked or signed out)');
      refreshPriorityLockAndAuthAlerts({ notifyDesktop: false });
    } else {
      if (STORE?.settings) {
        STORE.settings.desktopAlerts = false;
        persistLocal({ triggerAutoSync: false });
      }
      showNotice('Browser notifications were blocked. In-app alerts will still appear automatically.');
    }
  } catch {
    showNotice('Could not enable desktop notifications in this browser.');
  }
  if (!isAppLocked && STORE) renderAllUI();
}

function notifyNewIncomingEmails(newMsgs) {
  if (!Array.isArray(newMsgs) || newMsgs.length === 0) return;
  newMsgs.forEach((m) => {
    newEmailIds.add(m.messageId);
    if (!newEmailAlerts.some((a) => a.messageId === m.messageId)) {
      newEmailAlerts.unshift({ ...m, arrivedAt: new Date().toISOString() });
    }
  });
  if (newEmailAlerts.length > 30) newEmailAlerts.length = 30;
  if (STORE.settings.emailSoundEnabled) playNewEmailChime();
  showBrowserEmailNotification(newMsgs);
  if (isAppLocked) return;
  renderNotifUI();
  renderFloatingEmailAlerts(newMsgs.slice(0, 3));
}

function renderFloatingEmailAlerts(msgs) {
  const stack = document.getElementById('newEmailAlerts');
  if (!stack) return;
  msgs.forEach((m) => {
    const id = `eac-${m.messageId.replace(/[^a-zA-Z0-9_-]/g, '')}`;
    if (document.getElementById(id)) return;
    const card = document.createElement('div');
    card.className = 'email-alert-card';
    card.id = id;
    const clientLbl = m.clientSlug && m.clientSlug !== 'unassigned' ? m.clientSlug : 'Unassigned';
    card.innerHTML = `<div class="eac-top">
      <span>NEW EMAIL · ${esc(clientLbl)}</span>
      <button class="eac-close" type="button" onclick="dismissFloatingAlert('${esc(id)}')" aria-label="Dismiss">×</button>
    </div>
    <div class="eac-subj">${esc(m.subject || '(No subject)')}</div>
    <div class="eac-from">${esc(m.fromName || m.fromEmail)}</div>
    <div class="eac-foot">
      <button class="dv-btn primary" type="button" onclick="dismissFloatingAlert('${esc(id)}');openEmailFromNotif('${esc(m.messageId)}')">View</button>
      <button class="dv-btn" type="button" onclick="dismissFloatingAlert('${esc(id)}');createTaskFromEmail('${esc(m.messageId)}')">+ Task</button>
    </div>`;
    stack.prepend(card);
    setTimeout(() => card.remove(), 12000);
  });
}

function dismissFloatingAlert(elId) {
  document.getElementById(elId)?.remove();
}

function setNotifTab(tab) {
  notifTab = tab;
  renderNotifUI();
}

function renderNotifUI() {
  const badge = document.getElementById('notifBadge');
  const pop = document.getElementById('notifPopover');
  const activeCrits = computeCriticalTasks().filter((c) => !dismissedAlertIds.has(c.alertKey));
  const totalCount = activeCrits.length + newEmailIds.size;

  if (badge) {
    badge.textContent = totalCount > 99 ? '99+' : String(totalCount);
    badge.hidden = totalCount === 0;
  }
  if (!pop || pop.hidden) return;

  const desktopOn = 'Notification' in window && Notification.permission === 'granted' && STORE?.settings?.desktopAlerts;
  const showTasks = notifTab === 'all' || notifTab === 'tasks';
  const showEmails = notifTab === 'all' || notifTab === 'emails';

  const taskRows = showTasks ? activeCrits.slice(0, 12).map((c) => {
    const reasonStr = c.reasons.map((r) => r.label).join(' · ');
    return `<div class="notif-item">
      <div class="notif-item-meta">
        <span class="crit-label">${esc(reasonStr)}</span>
        <span>·</span>
        <b>${esc(c.task.client)}</b>
        ${c.task.due ? `<span>·</span><span class="mono">${esc(shortDate(c.task.due))}</span>` : ''}
      </div>
      <div class="notif-item-subj">${esc(c.task.title)}</div>
      ${c.task.blocker ? `<div style="font-size:11.5px;color:var(--sub)">${esc(c.task.blocker)}</div>` : ''}
      <div class="notif-item-foot">
        <button class="dv-btn primary" type="button" onclick="openDetail('${esc(c.task.id)}');toggleNotifPopover()">Open Task</button>
        <button class="dv-btn" type="button" onclick="dismissCriticalAlert('${esc(c.alertKey)}')">Dismiss</button>
      </div>
    </div>`;
  }).join('') : '';

  const emailRows = showEmails ? newEmailAlerts.slice(0, 12).map((m) => `<div class="notif-item">
    <div class="notif-item-meta">
      ${newEmailIds.has(m.messageId) ? '<span class="new-tag">NEW</span>' : ''}
      <b>${esc(m.clientSlug === 'unassigned' ? 'Unassigned' : m.clientSlug)}</b>
      <span>·</span>
      <span>${esc(m.fromName || m.fromEmail)}</span>
    </div>
    <div class="notif-item-subj">${esc(m.subject || '(No subject)')}</div>
    <div class="notif-item-foot">
      <button class="dv-btn" type="button" onclick="openEmailFromNotif('${esc(m.messageId)}')">Open</button>
      <button class="dv-btn" type="button" onclick="createTaskFromEmail('${esc(m.messageId)}');toggleNotifPopover()">+ Task</button>
    </div>
  </div>`).join('') : '';

  const combinedHtml = `${taskRows}${emailRows}`;

  pop.innerHTML = `<div class="notif-head">
    <span>Alerts (${totalCount})</span>
    <div class="notif-actions">
      ${!desktopOn && 'Notification' in window ? `<button class="notif-link" type="button" onclick="enableDesktopNotifications()">Desktop Alerts</button>` : ''}
      ${totalCount > 0 ? `<button class="notif-link" type="button" onclick="markAllNotifsRead()">Clear All</button>` : ''}
    </div>
  </div>
  <div class="notif-tabs">
    <button class="notif-tab ${notifTab === 'all' ? 'active' : ''}" type="button" onclick="setNotifTab('all')">All (${totalCount})</button>
    <button class="notif-tab ${notifTab === 'tasks' ? 'active' : ''}" type="button" onclick="setNotifTab('tasks')">Critical Tasks (${activeCrits.length})</button>
    <button class="notif-tab ${notifTab === 'emails' ? 'active' : ''}" type="button" onclick="setNotifTab('emails')">Emails (${newEmailIds.size})</button>
  </div>
  ${combinedHtml
    ? `<div class="notif-list">${combinedHtml}</div>`
    : '<div class="notif-empty">All clear — no blocked, overdue, urgent tasks or unread email alerts.</div>'}`;
}

function positionNotifPopover() {
  const pop = document.getElementById('notifPopover');
  const btn = document.getElementById('notifBellBtn');
  if (!pop || !btn || pop.hidden) return;
  const r = btn.getBoundingClientRect();
  pop.style.position = 'fixed';
  pop.style.top = `${Math.max(8, Math.round(r.bottom + 8))}px`;
  pop.style.right = `${Math.max(12, Math.round(window.innerWidth - r.right))}px`;
  pop.style.zIndex = '2147483647';
}

function toggleNotifPopover(ev) {
  if (ev) ev.stopPropagation();
  const pop = document.getElementById('notifPopover');
  if (!pop) return;
  // Portal popover to document.body once so no parent stacking context or overflow can hide it
  if (pop.parentElement !== document.body) {
    document.body.appendChild(pop);
  }
  notifPopoverOpen = pop.hidden;
  pop.hidden = !notifPopoverOpen;
  if (notifPopoverOpen) {
    renderNotifUI();
    positionNotifPopover();
  }
}

function markAllNotifsRead() {
  computeCriticalTasks().forEach((c) => dismissedAlertIds.add(c.alertKey));
  newEmailIds.clear();
  newEmailAlerts = [];
  renderNotifUI();
  renderAll();
}

function openEmailFromNotif(messageId) {
  newEmailIds.delete(messageId);
  const pop = document.getElementById('notifPopover');
  if (pop) pop.hidden = true;
  notifPopoverOpen = false;
  const m = STORE?.emailSummaries?.find((x) => x.messageId === messageId);
  if (m && m.clientSlug && m.clientSlug !== 'unassigned') {
    activeClient = m.clientSlug;
    renderClientsNav();
    renderChips();
  }
  emailFilter = 'all';
  expandedEmailIds.add(messageId);
  setView('activity');
  renderNotifUI();
}

async function runStartupGmailSync(manual = false, { silentBackground = false } = {}) {
  if (isSyncingGmail || !STORE) return;
  if (!window.HubServices.getAccessToken()) {
    if (manual) connectGoogleFromLocalMode();
    return;
  }

  ensureNotificationSettings();
  isSyncingGmail = true;
  if (!silentBackground) {
    gmailError = null;
    aiError = null;
  }
  const btn = document.getElementById('btnTopGmailSync');
  if (btn && !silentBackground) btn.disabled = true;
  if (!silentBackground) {
    renderBriefingStrip();
    if (currentView === 'activity') renderActivity();
  }

  try {
    const syncRes = await window.HubServices.syncGmailMessages({
      rules: STORE.emailRules,
      lookbackDays: STORE.settings.syncWindowDays,
      maxResults: STORE.settings.maxEmailsPerSync,
      scanAllRecent: STORE.settings.scanAllRecent,
    });

    STORE.settings.lastEmailSyncAt = syncRes.fetchedAt;

    if (syncRes.noRules) {
      persistLocal({ triggerAutoSync: false });
      if (manual) toast('Add email/domain rules in Settings or enable inbox scan');
      return;
    }

    const existingMap = new Map(STORE.emailSummaries.map((m) => [m.messageId, m]));
    const seenSet = new Set(STORE.settings.seenEmailIds || []);
    const dismissedSet = new Set(STORE.settings.dismissedEmailIds || []);
    const incoming = (syncRes.messages || []).filter((msg) => !dismissedSet.has(msg.messageId));
    const needSummary = [];
    const newlyArrived = [];

    const merged = incoming.map((msg) => {
      if (STORE.settings.emailBaselineSet && !seenSet.has(msg.messageId)) {
        newlyArrived.push(msg);
      }
      seenSet.add(msg.messageId);
      const prev = existingMap.get(msg.messageId);
      if (prev && prev.summary && prev.summarizedAt) {
        return {
          ...prev,
          unread: msg.unread,
          clientSlug: msg.clientSlug,
          matchedRuleId: msg.matchedRuleId,
          gmailUrl: msg.gmailUrl,
        };
      }
      needSummary.push(msg);
      return {
        messageId: msg.messageId,
        threadId: msg.threadId,
        clientSlug: msg.clientSlug,
        fromEmail: msg.fromEmail,
        fromName: msg.fromName,
        subject: msg.subject,
        date: msg.date,
        unread: msg.unread,
        snippet: msg.snippet,
        summary: '',
        urgency: 'normal',
        actionItems: [],
        needsReply: false,
        gmailUrl: msg.gmailUrl,
        summarizedAt: '',
      };
    });

    STORE.settings.seenEmailIds = Array.from(seenSet).slice(-400);
    STORE.settings.emailBaselineSet = true;
    STORE.emailSummaries = merged;

    if (newlyArrived.length > 0) {
      logActivity('email', `${newlyArrived.length} new email${newlyArrived.length === 1 ? '' : 's'} arrived`);
      notifyNewIncomingEmails(newlyArrived);
    } else if (!silentBackground) {
      logActivity('email', `Synced ${incoming.length} Gmail message${incoming.length === 1 ? '' : 's'} (${syncRes.stats.unread} unread)`);
    }

    persistLocal({ triggerAutoSync: true });
    renderAllUI();

    if (STORE.settings.autoSummarize && (needSummary.length > 0 || (merged.length > 0 && !STORE.globalBriefing.text))) {
      const configured = await checkAiConfigured();
      if (!configured) {
        aiError = 'AI summaries are paused until GEMINI_API_KEY is added in Settings > Secrets. Gmail messages and client sorting remain active.';
        if (manual) toast(`Gmail synced: ${incoming.length} message${incoming.length === 1 ? '' : 's'}`);
      } else if (needSummary.length > 0) {
        await summarizeMessagesBatch(needSummary);
      } else {
        await refreshBriefingOnly();
      }
    } else if (manual) {
      toast(`Gmail synced: ${incoming.length} message${incoming.length === 1 ? '' : 's'}`);
    }
  } catch (err) {
    console.error('Gmail sync error:', err);
    if (err.status === 401) {
      handleUnauthorized('Gmail access expired. Please sign in again.');
      return;
    }
    gmailError = err.message || 'Unable to reach Gmail.';
    if (manual) toast('Gmail sync failed');
  } finally {
    isSyncingGmail = false;
    if (btn) btn.disabled = false;
    renderAllUI();
  }
}

async function checkAiConfigured() {
  try {
    const defaults = await window.HubServices.fetchDefaults();
    aiConfigured = Boolean(defaults?.aiConfigured);
    return aiConfigured;
  } catch {
    return aiConfigured !== false;
  }
}

function isAiNotConfiguredError(err) {
  return err?.code === 'AI_NOT_CONFIGURED' || err?.status === 503;
}

async function retryAiSummaries() {
  if (isSummarizingAi || !STORE) return;
  aiError = null;
  const configured = await checkAiConfigured();
  if (!configured) {
    aiError = 'AI summaries are paused until GEMINI_API_KEY is added in Settings > Secrets. Gmail messages and client sorting remain active.';
    renderAllUI();
    toast('GEMINI_API_KEY not configured yet');
    return;
  }
  const unsummarized = STORE.emailSummaries.filter((m) => !m.summarizedAt);
  if (unsummarized.length > 0) {
    await summarizeMessagesBatch(unsummarized);
  } else if (STORE.emailSummaries.length > 0) {
    await refreshBriefingOnly();
  } else {
    renderAllUI();
  }
}

async function summarizeMessagesBatch(messagesToSummarize) {
  isSummarizingAi = true;
  aiError = null;
  renderBriefingStrip();
  try {
    const knownRecent = STORE.emailSummaries.filter((m) => m.summarizedAt);
    const res = await window.HubServices.summarizeNewEmails({
      messages: messagesToSummarize,
      existingBriefingInput: knownRecent,
    });

    aiConfigured = true;
    const summaryById = new Map((res.items || []).map((i) => [i.messageId, i]));
    const now = new Date().toISOString();
    STORE.emailSummaries = STORE.emailSummaries.map((m) => {
      const s = summaryById.get(m.messageId);
      if (!s) return m;
      return {
        ...m,
        summary: s.summary || m.snippet,
        urgency: ['high', 'normal', 'low'].includes(s.urgency) ? s.urgency : 'normal',
        actionItems: Array.isArray(s.actionItems) ? s.actionItems : [],
        needsReply: Boolean(s.needsReply),
        summarizedAt: now,
      };
    });

    if (res.globalBriefing) {
      STORE.globalBriefing = {
        text: res.globalBriefing,
        topPriorities: res.topPriorities || [],
        generatedAt: now,
      };
    }

    persistLocal({ triggerAutoSync: true });
    toast(`Summarized ${res.items?.length || 0} new email${(res.items?.length || 0) === 1 ? '' : 's'}`);
  } catch (err) {
    if (isAiNotConfiguredError(err)) {
      aiConfigured = false;
      const triaged = applyLocalTriageToMessages(messagesToSummarize);
      aiError = 'Gemini key not set — smart rule-based urgency triage is active (clearly labeled "Rule triage").';
      persistLocal({ triggerAutoSync: true });
      toast(`Triaged ${triaged} email${triaged === 1 ? '' : 's'} with local urgency rules`);
    } else {
      console.warn('AI summarization warning:', err.message || err);
      aiError = err.message || 'AI summary request failed.';
    }
  } finally {
    isSummarizingAi = false;
    renderAllUI();
  }
}

// ---------------------------------------------------------------- Smart Non-AI Local Email Triage

function classifyEmailLocally(m) {
  const text = `${m?.subject || ''} ${m?.snippet || ''} ${String(m?.bodyText || '').slice(0, 1200)}`.toLowerCase();
  const from = String(m?.fromEmail || '').toLowerCase();

  const highKeywords = [
    'urgent', 'asap', 'deadline', 'overdue', 'outage', 'site down', 'broken',
    'error 500', '500 error', '404', 'blocker', 'blocked', 'approve today',
    'approval needed', 'critical', 'live site', 'immediately', 'security',
    'breach', 'billing failed', 'payment failed', 'cancel', 'escalat',
  ];
  const lowKeywords = [
    'newsletter', 'receipt', 'invoice paid', 'unsubscribe', 'automated',
    'weekly digest', 'monthly digest', 'welcome to', 'no-reply', 'noreply',
    'do not reply', 'notification', 'fyi', 'digest', 'promotional',
  ];
  const replyKeywords = [
    '?', 'please confirm', 'let me know', 'can you', 'could you', 'would you',
    'waiting for', 'please review', 'approve', 'feedback', 'thoughts', 'reply',
    'when can', 'update on', 'status of', 'follow up',
  ];

  let urgency = 'normal';
  const matchedHigh = highKeywords.find((k) => text.includes(k));
  const matchedLow = lowKeywords.find((k) => text.includes(k) || from.includes(k));
  if (matchedHigh) urgency = 'high';
  else if (matchedLow) urgency = 'low';

  const needsReply = urgency !== 'low' && replyKeywords.some((k) => text.includes(k));
  const cleanSnippet = String(m?.snippet || m?.subject || '').replace(/\s+/g, ' ').trim();
  const summary = cleanSnippet
    ? `[Rule triage] ${cleanSnippet.slice(0, 180)}`
    : `[Rule triage] ${m?.subject || 'No preview text'}`;

  const actionItems = [];
  if (urgency === 'high' && matchedHigh) actionItems.push(`Flagged urgent ("${matchedHigh}")`);
  if (needsReply) actionItems.push('Check if a reply or approval is needed');

  return { urgency, needsReply, summary, actionItems };
}

function applyLocalTriageToMessages(messages = null) {
  if (!STORE?.emailSummaries) return 0;
  const targetIds = messages ? new Set(messages.map((m) => m.messageId)) : null;
  let count = 0;
  const now = new Date().toISOString();
  STORE.emailSummaries = STORE.emailSummaries.map((m) => {
    if (targetIds && !targetIds.has(m.messageId)) return m;
    if (m.summarizedAt && !String(m.summary || '').startsWith('[Rule triage]')) return m;
    const res = classifyEmailLocally(m);
    count += 1;
    return {
      ...m,
      summary: res.summary,
      urgency: res.urgency,
      actionItems: res.actionItems,
      needsReply: res.needsReply,
      summarizedAt: now,
    };
  });
  return count;
}

function runLocalTriageNow() {
  const count = applyLocalTriageToMessages(null);
  persistLocal({ triggerAutoSync: true });
  renderAllUI();
  toast(count > 0 ? `Applied local urgency rules to ${count} email${count === 1 ? '' : 's'}` : 'All emails already triaged');
}

async function refreshBriefingOnly() {
  const ready = (STORE?.emailSummaries || []).filter((m) => m.summary);
  if (ready.length === 0) {
    await retryAiSummaries();
    return;
  }
  isSummarizingAi = true;
  aiError = null;
  renderBriefingStrip();
  try {
    const res = await window.HubServices.refreshStartupBriefing({ summaries: ready });
    aiConfigured = true;
    STORE.globalBriefing = {
      text: res.globalBriefing || '',
      topPriorities: res.topPriorities || [],
      generatedAt: new Date().toISOString(),
    };
    persistLocal({ triggerAutoSync: false });
    toast('Startup briefing updated');
  } catch (err) {
    if (isAiNotConfiguredError(err)) {
      aiConfigured = false;
      aiError = 'AI summaries are paused until GEMINI_API_KEY is added in Settings > Secrets. Gmail messages and client sorting remain active.';
    } else {
      console.warn('AI briefing warning:', err.message || err);
      aiError = err.message || 'Could not update briefing.';
    }
  } finally {
    isSummarizingAi = false;
    renderBriefingStrip();
  }
}

function reclassifyEmailsByRules() {
  if (!STORE) return;
  STORE.emailSummaries = STORE.emailSummaries.map((m) => {
    const rule = window.HubServices.matchRuleForEmail(m.fromEmail, STORE.emailRules);
    return { ...m, clientSlug: rule ? rule.clientSlug : 'unassigned' };
  });
}

// ---------------------------------------------------------------- Google Sheets Auto-Sync

async function pushToGoogleSheet({ silent = false, confirmOverwrite = false } = {}) {
  const sid = STORE?.settings?.spreadsheetId;
  if (!sid) {
    if (!silent) showNotice('Connect or create a Google Sheet in Settings first.');
    return;
  }
  if (!window.HubServices.getAccessToken()) {
    STORE.settings.pendingSheetSync = true;
    persistLocal({ triggerAutoSync: false });
    if (!silent) {
      showNotice('You are in local storage mode. Your changes are queued and will upload automatically when you connect Google.', 'Saved Locally');
    }
    return;
  }
  if (confirmOverwrite) {
    let diffNote = `Local: ${STORE.tasks.length} task(s), ${STORE.clients.length} client(s), ${STORE.emailRules.length} email rule(s), ${(STORE.cliCommands || []).length} CLI button(s).`;
    try {
      const remote = await window.HubServices.sheetsPull(sid);
      const rc = remote.counts || {};
      diffNote = `Local vs. Google Sheet ("${remote.title}"):\n` +
        `• Tasks: ${STORE.tasks.length} local vs ${rc.tasks ?? 0} sheet\n` +
        `• Clients: ${STORE.clients.length} local vs ${rc.clients ?? 0} sheet\n` +
        `• Email rules: ${STORE.emailRules.length} local vs ${rc.emailRules ?? 0} sheet\n` +
        `• CLI buttons: ${(STORE.cliCommands || []).length} local vs ${rc.cliCommands ?? 0} sheet\n` +
        `• Emails: ${STORE.emailSummaries.length} local vs ${rc.emailSummaries ?? 0} sheet`;
      if ((rc.tasks ?? 0) > STORE.tasks.length) {
        diffNote += '\n\nWarning: The Google Sheet currently has MORE tasks than this browser. Consider Pull from Sheet first.';
      }
    } catch {
      diffNote += '\n(Could not read remote counts first.)';
    }
    const ok = await showConfirm(
      'Review diff & push to Google Sheet?',
      `${diffNote}\n\nOverwrite Google Sheet with local browser data?`,
      'Push to Sheet'
    );
    if (!ok) return;
  }

  sheetSyncState = 'syncing';
  sheetSyncError = null;
  updateSheetStatusLabel();
  if (currentView === 'settings' || currentView === 'updates') renderAll();

  try {
    const res = await window.HubServices.sheetsPush(sid, STORE);
    STORE.settings.spreadsheetId = res.spreadsheetId;
    STORE.settings.spreadsheetTitle = res.title;
    STORE.settings.spreadsheetUrl = res.url;
    STORE.settings.lastSheetSyncAt = res.syncedAt;
    STORE.settings.pendingSheetSync = false;
    sheetSyncState = 'ok';
    persistLocal({ triggerAutoSync: false });
    if (!silent) toast(`Synced to "${res.title}"`);
  } catch (err) {
    console.warn('Sheet push warning:', err?.message || err);
    if (err.status === 401) {
      STORE.settings.pendingSheetSync = true;
      persistLocal({ triggerAutoSync: false });
      handleUnauthorized('Google Sheets access expired — edits queued locally.');
      return;
    }
    sheetSyncState = 'error';
    sheetSyncError = err.message || 'Sheet sync failed.';
    if (!silent) showNotice(sheetSyncError, 'Sheet Sync Failed');
  } finally {
    updateSheetStatusLabel();
    if (currentView === 'settings' || currentView === 'updates') renderAll();
  }
}

async function createConnectedSheet() {
  if (!window.HubServices.getAccessToken()) {
    await connectGoogleFromLocalMode();
    if (!window.HubServices.getAccessToken()) return;
  }
  try {
    const res = await window.HubServices.sheetsCreate('HubSpot Client Commands Center');
    STORE.settings.spreadsheetId = res.spreadsheetId;
    STORE.settings.spreadsheetTitle = res.title;
    STORE.settings.spreadsheetUrl = res.url;
    STORE.settings.autoSyncSheet = true;
    STORE.settings.pendingSheetSync = false;
    logActivity('sync', `Created & connected Google Sheet "${res.title}"`);
    persistLocal({ triggerAutoSync: false });
    await pushToGoogleSheet({ silent: false });
    renderAllUI();
  } catch (err) {
    if (err.status === 401) return handleUnauthorized();
    showNotice(err.message || 'Could not create Google Sheet.', 'Sheets Error');
  }
}

async function linkExistingSheet() {
  if (!window.HubServices.getAccessToken()) {
    await connectGoogleFromLocalMode();
    if (!window.HubServices.getAccessToken()) return;
  }
  const inp = document.getElementById('sheetLinkInput');
  const raw = inp ? inp.value.trim() : '';
  if (!raw) { showNotice('Paste a Google Sheets URL or spreadsheet ID.'); return; }
  try {
    const meta = await window.HubServices.sheetsMetadata(raw);
    const ok = await showConfirm(
      'Link this Google Sheet?',
      `Connect "${meta.title}" (tabs: ${meta.tabs.join(', ') || 'none'}). Enabling auto-sync will keep its HubSpot command tabs updated when you make changes.`,
      'Connect Sheet'
    );
    if (!ok) return;
    STORE.settings.spreadsheetId = meta.spreadsheetId;
    STORE.settings.spreadsheetTitle = meta.title;
    STORE.settings.spreadsheetUrl = meta.url;
    STORE.settings.autoSyncSheet = true;
    STORE.settings.pendingSheetSync = true;
    logActivity('sync', `Linked Google Sheet "${meta.title}"`);
    persistLocal({ triggerAutoSync: false });
    updateSheetStatusLabel();
    toast(`Linked "${meta.title}"`);
    renderAll();
  } catch (err) {
    if (err.status === 401) return handleUnauthorized();
    showNotice(err.message || 'Could not inspect that spreadsheet.', 'Sheets Error');
  }
}

async function pullFromGoogleSheet() {
  const sid = STORE?.settings?.spreadsheetId;
  if (!sid) { showNotice('Link a Google Sheet first.'); return; }
  if (!window.HubServices.getAccessToken()) {
    await connectGoogleFromLocalMode();
    if (!window.HubServices.getAccessToken()) return;
  }
  try {
    const res = await window.HubServices.sheetsPull(sid);
    const c = res.counts;
    const pendingWarn = STORE.settings.pendingSheetSync
      ? '\n\nWarning: You have UNSYNCED local edits queued! Replacing local data will discard them.'
      : '';
    const ok = await showConfirm(
      'Review diff & replace local data?',
      `Google Sheet ("${res.title}") vs. Local:\n` +
        `• Tasks: ${c.tasks} sheet vs ${STORE.tasks.length} local\n` +
        `• Clients: ${c.clients} sheet vs ${STORE.clients.length} local\n` +
        `• Email rules: ${c.emailRules} sheet vs ${STORE.emailRules.length} local\n` +
        `• CLI buttons: ${c.cliCommands ?? 0} sheet vs ${(STORE.cliCommands || []).length} local\n` +
        `• Emails: ${c.emailSummaries} sheet vs ${STORE.emailSummaries.length} local${pendingWarn}`,
      'Replace Local Data'
    );
    if (!ok) return;
    STORE.tasks = res.data.tasks;
    STORE.clients = res.data.clients;
    STORE.emailRules = res.data.emailRules;
    STORE.emailSummaries = res.data.emailSummaries;
    STORE.dailyChecklists = res.data.dailyChecklists;
    STORE.dailyLogs = res.data.dailyLogs;
    if (Array.isArray(res.data.cliCommands) && res.data.cliCommands.length > 0) {
      STORE.cliCommands = res.data.cliCommands;
    }
    STORE.settings.lastSheetSyncAt = new Date().toISOString();
    logActivity('sync', `Pulled data from Google Sheet "${res.title}"`);
    persistLocal({ triggerAutoSync: false });
    renderAllUI();
    toast(`Imported from "${res.title}"`);
  } catch (err) {
    if (err.status === 401) return handleUnauthorized();
    showNotice(err.message || 'Could not read Google Sheet.', 'Sheets Error');
  }
}

function unlinkGoogleSheet() {
  const prev = {
    spreadsheetId: STORE.settings.spreadsheetId,
    spreadsheetTitle: STORE.settings.spreadsheetTitle,
    spreadsheetUrl: STORE.settings.spreadsheetUrl,
    autoSyncSheet: STORE.settings.autoSyncSheet,
    sheetSyncState,
  };
  openDeleteModal(
    'Unlink Google Sheet?',
    'Disconnect this Google Sheet from the dashboard? Your local browser data will stay intact, and the remote spreadsheet will not be deleted.',
    () => {
      STORE.settings.spreadsheetId = '';
      STORE.settings.spreadsheetTitle = '';
      STORE.settings.spreadsheetUrl = '';
      STORE.settings.autoSyncSheet = false;
      sheetSyncState = 'idle';
      persistLocal({ triggerAutoSync: false });
      pushUndo('Unlink Google Sheet', () => {
        STORE.settings.spreadsheetId = prev.spreadsheetId;
        STORE.settings.spreadsheetTitle = prev.spreadsheetTitle;
        STORE.settings.spreadsheetUrl = prev.spreadsheetUrl;
        STORE.settings.autoSyncSheet = prev.autoSyncSheet;
        sheetSyncState = prev.sheetSyncState;
        persistLocal({ triggerAutoSync: false });
        renderAllUI();
      });
      toast('Google Sheet unlinked (local data kept)', { undo: true });
      renderAll();
    },
    { permanent: true, holdLabel: 'Hold to Unlink', eyebrow: 'GOOGLE SHEETS' }
  );
}

// ---------------------------------------------------------------- Excel (.xlsx) Import / Export

function exportToExcel() {
  try {
    window.HubServices.exportExcelWorkbook(STORE);
    toast('Excel (.xlsx) workbook downloaded');
  } catch (err) {
    showNotice(err.message || 'Could not export Excel file.', 'Export Error');
  }
}

function triggerExcelImport() {
  const inp = document.getElementById('xlsxFileInput');
  if (inp) { inp.value = ''; inp.click(); }
}

async function handleExcelFileSelected(ev) {
  const file = ev.target?.files?.[0];
  if (!file) return;
  try {
    const parsed = await window.HubServices.parseExcelFile(file);
    const summary = Object.entries(parsed.counts)
      .map(([k, v]) => `${v} ${k}`)
      .join(', ');
    if (!summary) {
      showNotice(`No matching tabs found in "${file.name}". Expected tabs: Tasks, Clients, EmailRules, EmailSummaries, DailyChecklists, DailyLogs.`);
      return;
    }
    const ok = await showConfirm(
      'Import Excel workbook?',
      `Found ${summary} in "${file.name}". Replace your current local workspace data for these tabs?`,
      'Import Data'
    );
    if (!ok) return;
    if (parsed.data.tasks) STORE.tasks = parsed.data.tasks;
    if (parsed.data.clients) STORE.clients = parsed.data.clients;
    if (parsed.data.emailRules) STORE.emailRules = parsed.data.emailRules;
    if (parsed.data.emailSummaries) STORE.emailSummaries = parsed.data.emailSummaries;
    if (parsed.data.dailyChecklists) STORE.dailyChecklists = parsed.data.dailyChecklists;
    if (parsed.data.dailyLogs) STORE.dailyLogs = parsed.data.dailyLogs;
    if (parsed.data.cliCommands) STORE.cliCommands = parsed.data.cliCommands;
    reclassifyEmailsByRules();
    logActivity('import', `Imported Excel workbook "${file.name}" (${summary})`);
    persistLocal({ triggerAutoSync: true });
    renderAllUI();
    toast(`Imported from ${file.name}`);
  } catch (err) {
    showNotice(err.message || 'Could not parse Excel file.', 'Import Error');
  }
}

// ---------------------------------------------------------------- Reports & Actions

function buildTrackerMarkdown() {
  const lines = [
    '# Workspace Tracker — All Clients',
    '',
    `Updated: ${new Date().toISOString().replace('T', ' ').slice(0, 19)} UTC`,
    '',
    '## Client Overview',
    '',
    '| Client | Phase | Status | Portal | Blockers | Unread Emails | Updated |',
    '|---|---|---|---|---|---|---|',
  ];
  const emailStats = getEmailStats();
  for (const c of STORE.clients) {
    const es = emailStats.byClient[c.slug] || { unread: 0 };
    lines.push(`| \`${c.slug}\` | ${c.phase} | ${c.status} | ${c.portal} | ${c.blockers || 0} | ${es.unread} | ${c.updated || '—'} |`);
  }
  lines.push('', '## Task Queue', '', '| ID | Client | Title | Status | Priority | Due | Blocker / Notes |', '|---|---|---|---|---|---|---|');
  for (const t of STORE.tasks) {
    const blk = (t.blocker || t.notes || '—').replace(/\n/g, ' ').slice(0, 100);
    lines.push(`| \`${t.id}\` | \`${t.client}\` | ${t.title} | ${t.status} | ${t.priority} | ${t.due || '—'} | ${blk} |`);
  }
  lines.push('', '## Urgent / Unread Email Summary', '');
  const highlights = STORE.emailSummaries.filter((m) => m.unread || m.urgency === 'high');
  if (highlights.length === 0) {
    lines.push('- No unread or urgent tracked emails.');
  } else {
    for (const m of highlights.slice(0, 20)) {
      lines.push(`- **${m.clientSlug}** [${m.urgency}] ${m.subject} — ${m.summary || m.snippet}`);
    }
  }
  return `${lines.join('\n')}\n`;
}

function generateDailyLog() {
  const date = todayStr();
  const state = STORE.dailyChecklists[date] || {};
  const doneCount = STORE.routine.filter((_, i) => state[`check_${i + 1}`]?.done).length;
  const emailStats = getEmailStats();
  const lines = [
    `# Daily Log — ${date}`,
    '',
    `Routine Checklist: ${doneCount}/${STORE.routine.length} done`,
    `Emails: ${emailStats.total} tracked · ${emailStats.unread} unread · ${emailStats.urgent} urgent`,
    '',
    '## Checklist',
  ];
  STORE.routine.forEach((label, i) => {
    lines.push(`- [${state[`check_${i + 1}`]?.done ? 'x' : ' '}] ${label}`);
  });
  if (STORE.globalBriefing.text) {
    lines.push('', '## AI Email Briefing', '', STORE.globalBriefing.text);
  }
  lines.push('', '## Active Tasks', '', '| ID | Client | Title | Status | Priority |', '|---|---|---|---|---|');
  STORE.tasks.forEach((t) => {
    lines.push(`| \`${t.id}\` | \`${t.client}\` | ${t.title} | ${statusLabel(t.status)} | ${t.priority} |`);
  });
  const md = `${lines.join('\n')}\n`;
  const existingIdx = STORE.dailyLogs.findIndex((l) => l.date === date);
  const entry = { date, doneCount, totalCount: STORE.routine.length, markdown: md, createdAt: new Date().toISOString() };
  if (existingIdx >= 0) STORE.dailyLogs[existingIdx] = entry;
  else STORE.dailyLogs.unshift(entry);
  logActivity('report', `Generated daily log for ${date}`);
  persistLocal({ triggerAutoSync: true });
  setView('updates');
  toast(`Daily log generated for ${date}`);
}

function runAction(action) {
  if (action === 'daily') {
    generateDailyLog();
  } else if (action === 'sync') {
    if (STORE.settings.spreadsheetId) {
      pushToGoogleSheet({ silent: false });
    } else {
      setView('updates');
      toast('Tracker updated locally. Link a Google Sheet in Settings for auto-sync.');
    }
  }
}

function copyTextToClipboard(text, okMsg = 'Copied to clipboard') {
  if (navigator.clipboard?.writeText) {
    navigator.clipboard.writeText(text).then(() => toast(okMsg)).catch(() => toast('Copy failed'));
  } else {
    toast('Clipboard unavailable');
  }
}

function downloadMarkdownFile(filename, content) {
  const blob = new Blob([content], { type: 'text/markdown;charset=utf-8' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
}

// ---------------------------------------------------------------- Rendering

function renderAllUI() {
  if (!STORE) return;
  ensureNotificationSettings();
  evaluateCriticalTaskAlerts();
  syncScheduleDropdownUI();
  renderBadges();
  renderClientsNav();
  renderChips();
  updateClientDatalist();
  renderChecklist();
  renderBriefingStrip();
  renderNotifUI();
  renderAll();
  renderActiveTimerChip();
  syncLiveTimerTicker();
  renderBulkActionBar();
  syncDemoButtonUI();
  updateSheetStatusLabel();
  applyEnabledModulesUI();
  if (typeof applyQuickCmdBarUI === 'function') applyQuickCmdBarUI();
  requestAnimationFrame(() => wireCollapsibleBoxes(document.getElementById('mainContent')));
}

function renderBadges() {
  const stats = getEmailStats();
  const actEl = document.getElementById('activity-badge');
  if (actEl) {
    const count = stats.unread > 0 ? stats.unread : stats.urgent;
    actEl.textContent = String(count);
    actEl.classList.toggle('has-alert', stats.unread > 0 || stats.urgent > 0);
  }
  const crits = computeCriticalTasks().length;
  const supCount = crits + stats.urgent;
  const supEl = document.getElementById('support-badge');
  if (supEl) {
    supEl.textContent = String(supCount);
    supEl.classList.toggle('has-alert', supCount > 0);
  }
  const vaultEl = document.getElementById('vault-badge');
  if (vaultEl) {
    const trashN = (STORE?.trash || []).length;
    const archN = (STORE?.archive || []).length;
    vaultEl.textContent = String(trashN);
    vaultEl.title = `${trashN} in Trash (30d retention) · ${archN} archived`;
  }
  const docsEl = document.getElementById('docs-badge');
  if (docsEl) {
    const n = (STORE?.clientDocs || []).length + (STORE?.clientAssets || []).length;
    docsEl.textContent = String(n);
    docsEl.title = `${(STORE?.clientDocs || []).length} docs · ${(STORE?.clientAssets || []).length} client assets`;
  }
  const toolsEl = document.getElementById('tools-badge');
  if (toolsEl) {
    const tn = (STORE?.tools || []).length;
    toolsEl.textContent = String(tn);
    toolsEl.title = `${tn} attached tool(s), custom command(s) & shortcut(s)`;
  }
}

function getClientHsBadge(c) {
  if (!c) return { state: 'off', label: 'HS', title: 'HubSpot: Not configured' };
  const auth = c.hsAuthStatus || 'unchecked';
  const linked = Boolean(c.hsFolderLinked);
  if (auth === 'error') {
    return { state: 'red', label: 'HS', title: `HubSpot: Error / disconnected${c.hsCheckNote ? ` — ${c.hsCheckNote}` : ''}` };
  }
  if (auth === 'connected' && linked) {
    return { state: 'green', label: 'HS', title: `HubSpot: Live & folder linked${c.hsAccount ? ` (${c.hsAccount})` : ''}` };
  }
  if (auth === 'connected' && !linked) {
    return { state: 'orange', label: 'HS', title: `HubSpot: Connected, folder not linked${c.hsAccount ? ` (${c.hsAccount})` : ''}` };
  }
  if (auth === 'needs_auth') {
    return { state: 'orange', label: 'HS', title: 'HubSpot: Needs auth (run hs account auth)' };
  }
  if (c.hsAccount || c.hsPortalId || linked) {
    return { state: 'orange', label: 'HS', title: 'HubSpot: Configured, needs sync check' };
  }
  return { state: 'off', label: 'HS', title: 'HubSpot: Not connected yet' };
}

function gitStatusInfo(status, hasRepo = false, enabled = false) {
  if (!enabled && !hasRepo) return { label: 'Disabled', cls: 'muted', state: 'off' };
  switch (status) {
    case 'synced': return { label: 'Synced (Live)', cls: 'ok', state: 'green' };
    case 'local_only': return { label: 'Local Git Only', cls: 'warn', state: 'orange' };
    case 'dirty': return { label: 'Uncommitted Changes', cls: 'warn', state: 'orange' };
    case 'ahead': return { label: 'Ahead (Needs Human Push)', cls: 'warn', state: 'orange' };
    case 'behind': return { label: 'Behind (Needs Human Pull)', cls: 'warn', state: 'orange' };
    case 'conflict': return { label: 'Merge Conflict', cls: 'danger', state: 'red' };
    case 'error': return { label: 'Error / Out of Sync', cls: 'danger', state: 'red' };
    default: return { label: hasRepo ? 'Unchecked (Needs Sync)' : 'Local Git (Unchecked)', cls: 'warn', state: hasRepo ? 'orange' : 'off' };
  }
}

function getClientGitBadge(c) {
  if (!c) return { state: 'off', label: 'GH', title: 'Git: Disabled' };
  const hasRepo = Boolean(safeExternalUrl(c.gitRepoUrl || ''));
  const enabled = Boolean(c.gitEnabled || hasRepo);
  if (!enabled) return { state: 'off', label: 'GH', title: 'Git: Disabled for this client' };
  const info = gitStatusInfo(c.gitSyncStatus, hasRepo, enabled);
  const mode = hasRepo ? 'GitHub linked' : 'Local Git only (quick revert ready)';
  const note = c.gitNote ? ` — ${c.gitNote}` : '';
  return { state: info.state, label: 'GH', title: `Git: ${info.label} · ${mode}${note}` };
}

function renderClientsNav() {
  const nav = document.getElementById('clientsSubnav');
  if (!nav) return;
  const names = clientNames();
  const stats = getEmailStats();
  if (names.length === 0) {
    nav.innerHTML = '<div style="padding:6px 10px;font-size:12px;color:var(--muted)">No clients yet</div>';
    return;
  }
  nav.innerHTML = names.map((n) => {
    const c = getClientRecord(n);
    const hs = getClientHsBadge(c);
    const gh = getClientGitBadge(c);
    const es = stats.byClient[n] || { unread: 0, urgent: 0 };
    const badge = es.unread > 0 ? `<span class="nav-count ${es.urgent > 0 ? 'has-alert' : ''}">${es.unread}</span>` : '';
    const connBadges = `<span class="nav-conn-badges" aria-label="Connection status">
      <span class="conn-pill is-${hs.state}" data-conn-slug="${esc(n)}" data-conn-kind="hs" title="${esc(hs.title)}">HS</span>
      <span class="conn-pill is-${gh.state}" data-conn-slug="${esc(n)}" data-conn-kind="gh" title="${esc(gh.title)}">GH</span>
    </span>`;
    return `<div class="nav-client-row ${n === activeClient ? 'active' : ''}">
      <button type="button" class="nav-item ${n === activeClient ? 'active' : ''}" data-client="${esc(n)}">
        <span class="subnav-name">${esc(n)}</span>
        ${connBadges}
        ${badge}
      </button>
    </div>`;
  }).join('');
  nav.querySelectorAll('.nav-item[data-client]').forEach((b) => {
    b.onclick = (e) => {
      const pill = e.target.closest('.conn-pill');
      if (pill) {
        e.stopPropagation();
        const slug = pill.dataset.connSlug;
        setActiveClient(slug);
        if (pill.dataset.connKind === 'gh') {
          setView('cli');
          setTimeout(() => document.getElementById('gitClientPanel')?.scrollIntoView({ behavior: 'smooth', block: 'start' }), 60);
        } else {
          openClientDevModal(slug);
        }
        return;
      }
      setActiveClient(b.dataset.client);
      if (!['overview', 'cockpit', 'cli', 'cms-bulk', 'board', 'list', 'calendar', 'gantt', 'table', 'activity', 'docs', 'tools'].includes(currentView)) setView('cockpit');
    };
  });
}

function renderChips() {
  const wrap = document.getElementById('clientChips');
  if (!wrap) return;
  const names = clientNames();
  wrap.innerHTML = ['all', ...names]
    .map((n) => `<button class="chip ${n === activeClient ? 'active' : ''}" data-client="${esc(n)}">${n === 'all' ? 'All' : esc(n)}</button>`)
    .join('');
  wrap.querySelectorAll('.chip[data-client]').forEach((c) => {
    c.onclick = () => setActiveClient(c.dataset.client);
  });
}

function setActiveClient(name) {
  activeClient = name || 'all';
  renderClientsNav();
  renderChips();
  renderBriefingStrip();
  updateTitle();
  updateFiltersToggleBadge();
  applyTopAreaCollapseUI();
  renderAll();
}

function renderChecklist() {
  const list = document.getElementById('checkList');
  if (!list) return;
  const today = todayStr();
  const state = STORE.dailyChecklists[today] || {};
  const routine = STORE.routine || [];
  list.innerHTML = routine.map((label, i) => {
    const done = Boolean(state[`check_${i + 1}`]?.done);
    return `<label class="check-item ${done ? 'done' : 'pending'}"><input type="checkbox" ${done ? 'checked' : ''} onchange="toggleCheck(${i + 1},this.checked)"><span class="check-item-txt">${esc(label)}</span></label>`;
  }).join('');
  const doneCount = routine.filter((_, i) => state[`check_${i + 1}`]?.done).length;
  const countEl = document.getElementById('checkCount');
  countEl.textContent = `${doneCount}/${routine.length} done`;
  countEl.classList.toggle('is-complete', routine.length > 0 && doneCount === routine.length);
}

function toggleCheck(num, done) {
  const today = todayStr();
  if (!STORE.dailyChecklists[today]) STORE.dailyChecklists[today] = {};
  const key = `check_${num}`;
  const prev = STORE.dailyChecklists[today][key] ? { ...STORE.dailyChecklists[today][key] } : null;
  STORE.dailyChecklists[today][key] = {
    label: STORE.routine[num - 1] || '',
    done: Boolean(done),
    time: done ? new Date().toTimeString().slice(0, 8) : null,
  };
  pushUndo(`${done ? 'Check' : 'Uncheck'} "${STORE.routine[num - 1] || key}"`, () => {
    if (!STORE.dailyChecklists[today]) STORE.dailyChecklists[today] = {};
    if (prev) STORE.dailyChecklists[today][key] = prev;
    else delete STORE.dailyChecklists[today][key];
    persistLocal({ triggerAutoSync: true });
    renderChecklist();
    if (currentView === 'overview') renderOverview();
  });
  persistLocal({ triggerAutoSync: true });
  renderChecklist();
  if (currentView === 'overview') renderOverview();
  toast(done ? 'Checklist item done' : 'Checklist item unchecked', { undo: true });
}

function renderBriefingStrip() {
  const wrap = document.getElementById('briefWrap');
  if (!wrap || !STORE) return;
  const showBrief = ['board', 'list', 'calendar', 'gantt', 'table', 'daily'].includes(currentView);
  wrap.style.display = showBrief ? 'block' : 'none';
  if (!showBrief) return;

  const stats = getEmailStats();
  const clientsWithMail = Object.entries(stats.byClient)
    .filter(([k]) => k !== 'unassigned')
    .sort((a, b) => b[1].unread - a[1].unread || b[1].total - a[1].total);

  const briefing = STORE.globalBriefing;
  const syncLabel = STORE.settings.lastEmailSyncAt ? `Gmail ${relTime(STORE.settings.lastEmailSyncAt)}` : 'Not synced yet';

  let contentHtml = '';
  if (isSyncingGmail && STORE.emailSummaries.length === 0) {
    contentHtml = `<div class="brief-body" style="display:block"><div class="skeleton-line" style="width:72%;margin-bottom:8px"></div><div class="skeleton-line" style="width:48%"></div></div>`;
  } else if (isSummarizingAi) {
    contentHtml = `<div class="brief-body" style="display:block"><div class="brief-text">Summarizing new emails with AI…</div><div class="skeleton-line" style="width:60%;margin-top:8px"></div></div>`;
  } else if (briefing.text) {
    const prioHtml = (briefing.topPriorities || []).length
      ? `<ul class="brief-priorities">${briefing.topPriorities.map((p) => `<li>${esc(p)}</li>`).join('')}</ul>`
      : '';
    contentHtml = `<div class="brief-body"><div class="brief-text">${esc(briefing.text)}</div>${prioHtml}</div>`;
  } else if (STORE.emailSummaries.length === 0) {
    contentHtml = `<div class="inline-alert info"><span>No tracked emails loaded yet. Add exact email addresses or domain rules in Settings, or sync recent inbox messages.</span><button onclick="setView('settings')">Open Email Rules</button></div>`;
  }

  const connected = Boolean(window.HubServices?.getAccessToken());
  const errHtml = [
    !connected
      ? `<div class="inline-alert info is-local"><span class="ia-badge local">Local Mode</span><span class="ia-msg">Changes are saved locally${STORE.settings.spreadsheetId && STORE.settings.pendingSheetSync ? ' and queued for Google Sheet sync' : ''}. Connect Google to sync Gmail, Calendar, and Sheets automatically.</span><button type="button" class="ia-action-btn primary" onclick="connectGoogleFromLocalMode()" title="Connect your Google account for Gmail, Calendar, and Sheets sync">Connect Google</button></div>`
      : '',
    gmailError
      ? `<div class="inline-alert is-error"><span class="ia-badge error">Gmail Error</span><span class="ia-msg">${esc(gmailError)}</span><button type="button" class="ia-action-btn danger" onclick="runStartupGmailSync(true)" title="Retry syncing Gmail messages now">Retry</button></div>`
      : '',
    aiError
      ? `<div class="inline-alert ${aiConfigured === false ? 'info is-ai' : 'is-error'}"><span class="ia-badge ${aiConfigured === false ? 'ai' : 'error'}">AI Summary</span><span class="ia-msg">${esc(aiError)}</span><button type="button" class="ia-action-btn" onclick="retryAiSummaries()">${aiConfigured === false ? 'Check Again' : 'Retry Summary'}</button></div>`
      : '',
  ].join('');

  const clientStripHtml = clientsWithMail.length || stats.unassigned > 0
    ? `<div class="brief-clients">
        <span class="bc-label">By client</span>
        <div class="bc-list">
          ${clientsWithMail.map(([slug, c]) => {
            const stateCls = activeClient === slug ? 'is-active' : c.urgent > 0 ? 'is-urgent' : c.unread > 0 ? 'is-unread' : 'is-clear';
            return `<button type="button" class="bc-btn ${stateCls} ${activeClient === slug ? 'active' : ''}" onclick="openClientEmails('${esc(slug)}')" title="Open tracked emails for ${esc(slug)}"><span class="bc-slug">${esc(slug)}</span><span class="bc-count mono ${c.urgent > 0 ? 'urg' : ''}">${c.unread}/${c.total}</span></button>`;
          }).join('')}
          ${stats.unassigned > 0 ? `<button type="button" class="bc-btn is-unassigned" onclick="openFilteredEmails('unassigned')" title="Open emails not yet matched to a client"><span class="bc-slug">Unassigned</span><span class="bc-count mono">${stats.unassigned}</span></button>` : ''}
        </div>
      </div>`
    : '';

  wrap.innerHTML = `<div class="brief-panel">
    <div class="brief-top">
      <div class="brief-heading-group">
        <span class="brief-heading">Global Email Status</span>
        <span class="brief-sync-chip" title="Last Gmail sync timestamp">${esc(syncLabel)}</span>
      </div>
      <div class="brief-metrics">
        <button type="button" class="bm-item is-neutral" onclick="openFilteredEmails('all')" title="View all tracked emails"><span class="bm-num">${stats.total}</span><span class="bm-lbl">tracked</span></button>
        <button type="button" class="bm-item ${stats.unread > 0 ? 'warn is-warn' : 'is-neutral'}" onclick="openFilteredEmails('unread')" title="View unread tracked emails"><span class="bm-num">${stats.unread}</span><span class="bm-lbl">unread</span></button>
        <button type="button" class="bm-item ${stats.urgent > 0 ? 'urgent is-urgent' : 'is-neutral'}" onclick="openFilteredEmails('urgent')" title="View urgent client emails"><span class="bm-num">${stats.urgent}</span><span class="bm-lbl">urgent</span></button>
        <button type="button" class="bm-item ${stats.needsReply > 0 ? 'is-reply' : 'is-neutral'}" onclick="openFilteredEmails('reply')" title="View emails waiting for a reply"><span class="bm-num">${stats.needsReply}</span><span class="bm-lbl">needs reply</span></button>
        <button type="button" class="bm-item ${stats.unassigned > 0 ? 'is-unassigned' : 'is-neutral'}" onclick="openFilteredEmails('unassigned')" title="View unassigned emails"><span class="bm-num">${stats.unassigned}</span><span class="bm-lbl">unassigned</span></button>
      </div>
      <div class="brief-actions">
        ${STORE.emailSummaries.some((m) => m.summary) ? `<button type="button" class="dv-btn brief-btn-refresh" onclick="refreshBriefingOnly()" ${isSummarizingAi ? 'disabled' : ''} title="Regenerate the global email briefing summary">Refresh Briefing</button>` : ''}
        <button type="button" class="dv-btn brief-btn-inbox" onclick="openFilteredEmails('all')" title="Open full Email Activity inbox">Open Inbox</button>
      </div>
    </div>
    ${errHtml}
    ${contentHtml}
    ${clientStripHtml}
  </div>`;
}

function openFilteredEmails(filter) {
  emailFilter = filter || 'all';
  setView('activity');
}
function openClientEmails(slug) {
  activeClient = slug;
  emailFilter = 'all';
  renderClientsNav();
  renderChips();
  setView('activity');
}

function renderAll() {
  if (!STORE) return;
  const viewModuleMap = {
    cli: 'cli', 'cms-bulk': 'cms-bulk', activity: 'activity', updates: 'updates', 'ai-audit': 'ai-audit', docs: 'docs',
    tools: 'tools', flowchart: 'flowchart', support: 'support', vault: 'vault',
  };
  const wrapMap = {
    cli: 'cliWrap', 'cms-bulk': 'cmsBulkWrap', activity: 'activityWrap', updates: 'updatesWrap', 'ai-audit': 'aiAuditWrap', docs: 'docsWrap',
    tools: 'toolsWrap', flowchart: 'flowchartWrap', support: 'supportWrap', vault: 'vaultWrap',
  };
  // Clear DOM immediately for any disabled module so zero markup/SVG/listeners remain
  Object.keys(viewModuleMap).forEach((mKey) => {
    if (!isModuleEnabled(mKey)) {
      const el = document.getElementById(wrapMap[mKey]);
      if (el && el.innerHTML) el.innerHTML = '';
    }
  });
  if (viewModuleMap[currentView] && !isModuleEnabled(viewModuleMap[currentView])) {
    currentView = 'overview';
  }
  updateAiAuditBadge();
  updateFiltersToggleBadge();
  if (currentView === 'overview') renderOverview();
  else if (currentView === 'cockpit') renderClientCockpit();
  else if (currentView === 'board') renderBoard();
  else if (currentView === 'list') renderList();
  else if (currentView === 'calendar') renderCalendar();
  else if (currentView === 'gantt') renderGantt();
  else if (currentView === 'table') renderTable();
  else if (currentView === 'cli' && isModuleEnabled('cli')) renderCliHub();
  else if (currentView === 'cms-bulk' && isModuleEnabled('cms-bulk')) renderCmsBulkView();
  else if (currentView === 'activity' && isModuleEnabled('activity')) renderActivity();
  else if (currentView === 'updates' && isModuleEnabled('updates')) renderUpdates();
  else if (currentView === 'ai-audit' && isModuleEnabled('ai-audit')) renderAiAuditView();
  else if (currentView === 'docs' && isModuleEnabled('docs')) renderDocsView();
  else if (currentView === 'tools' && isModuleEnabled('tools')) renderToolsView();
  else if (currentView === 'flowchart' && isModuleEnabled('flowchart')) renderFlowchartView();
  else if (currentView === 'support' && isModuleEnabled('support')) renderSupport();
  else if (currentView === 'vault' && isModuleEnabled('vault')) renderVault();
  else if (currentView === 'settings') renderSettings();
  else if (currentView === 'help') renderHelpGuideView();
  requestAnimationFrame(() => wireCollapsibleBoxes(document.getElementById('mainContent')));
}

// ---------------------------------------------------------------- HubSpot CLI v8 Helpers, Connection Modal & Hub

function authStatusInfo(status) {
  switch (status) {
    case 'connected': return { label: 'Connected', cls: 'ok' };
    case 'needs_auth': return { label: 'Needs auth', cls: 'warn' };
    case 'error': return { label: 'Auth error', cls: '' };
    default: return { label: 'Not checked', cls: 'muted' };
  }
}

function getClientRecord(slug) {
  return (STORE?.clients || []).find((c) => c.slug === slug) || null;
}

function getActiveCliClientSlug() {
  if (activeClient !== 'all') return activeClient;
  if (cliSelectedClient && STORE?.clients?.some((c) => c.slug === cliSelectedClient)) return cliSelectedClient;
  return clientNames()[0] || '';
}

function selectCliClient(slug) {
  cliSelectedClient = slug;
  renderCliHub();
}

function setCliCategoryFilter(cat) {
  cliCategoryFilter = cat;
  renderCliHub();
}

function loadCliCopyLog() {
  try {
    const raw = localStorage.getItem(CLI_COPY_LOG_KEY);
    const parsed = raw ? JSON.parse(raw) : [];
    cliCopyLog = Array.isArray(parsed) ? parsed.slice(0, 30) : [];
  } catch {
    cliCopyLog = [];
  }
}

function recordCliCopyLog(entry) {
  cliCopyLog.unshift({
    id: `cpl-${Date.now().toString(36)}`,
    timestamp: new Date().toISOString(),
    clientSlug: String(entry.clientSlug || ''),
    label: String(entry.label || ''),
    riskLevel: String(entry.riskLevel || 'safe'),
    command: String(entry.command || ''),
  });
  if (cliCopyLog.length > 30) cliCopyLog.length = 30;
  try {
    localStorage.setItem(CLI_COPY_LOG_KEY, JSON.stringify(cliCopyLog));
  } catch {}
}

function clearCliCopyLog() {
  if (!cliCopyLog.length) return;
  const snap = JSON.parse(JSON.stringify(cliCopyLog));
  const exec = (bucket) => {
    const vId = moveToVault(bucket, { itemType: 'cliCopyLog', label: `CLI Copy Log (${snap.length} entries)`, clientSlug: 'all', payload: snap });
    cliCopyLog = [];
    try { localStorage.removeItem(CLI_COPY_LOG_KEY); } catch {}
    persistLocal({ triggerAutoSync: false });
    pushUndo(`${bucket === 'archive' ? 'Archive' : 'Trash'} CLI copy log`, () => {
      removeVaultEntrySilent(bucket, vId);
      cliCopyLog = JSON.parse(JSON.stringify(snap));
      try { localStorage.setItem(CLI_COPY_LOG_KEY, JSON.stringify(cliCopyLog)); } catch {}
      renderAllUI();
    });
    renderAllUI();
    toast(bucket === 'archive' ? 'CLI copy log archived' : 'CLI copy log moved to Trash (30 days)', { undo: true });
  };
  openDeleteModal(
    'Archive or clear CLI copy log?',
    `Save ${snap.length} command history entries in Archive, or hold to move them to Trash for 30 days.`,
    () => exec('trash'),
    { onArchive: () => exec('archive'), archiveLabel: 'Archive Log', holdLabel: 'Hold to Trash' }
  );
}

function recopyLogEntry(id) {
  const item = cliCopyLog.find((x) => x.id === id);
  if (!item) return;
  copyTextToClipboard(item.command, `Copied for ${item.clientSlug}: ${item.label}`);
}

function resolveCliCommand(cmd, clientObj, forceAccountFlag = null, opts = {}) {
  const slug = (clientObj?.slug || '').trim();
  const folder = (opts.folderOverride !== undefined ? String(opts.folderOverride).trim() : (clientObj?.localFolder || '').trim())
    || (slug ? `clients/${slug}` : '<client-folder>');
  const theme = (opts.themeOverride !== undefined && String(opts.themeOverride).trim() !== ''
    ? String(opts.themeOverride).trim()
    : (clientObj?.themeName || '').trim()) || '<theme-folder>';
  const file = (opts.fileOverride !== undefined && String(opts.fileOverride).trim() !== ''
    ? String(opts.fileOverride).trim()
    : (clientObj?.defaultFile || '').trim()) || 'css/main.css';
  const account = (clientObj?.hsAccount || '').trim() || slug || '<account-alias>';

  const quoteIfNeeded = (val) => (/\s/.test(val) && !val.startsWith('"') && !val.startsWith("'") ? `"${val}"` : val);

  let out = String(cmd?.commandTemplate || '')
    .replaceAll('{client}', quoteIfNeeded(slug || '<client-slug>'))
    .replaceAll('{folder}', quoteIfNeeded(folder))
    .replaceAll('{theme}', quoteIfNeeded(theme))
    .replaceAll('{file}', file)
    .replaceAll('{account}', quoteIfNeeded(account));

  const includeFlag = forceAccountFlag !== null ? forceAccountFlag : Boolean(STORE?.settings?.cliIncludeAccountFlag);
  const canAppendAccount = opts.alwaysAllowAccountFlag ? !/^\s*hs\s+account\s+(list|auth|use)\b/i.test(out) : Boolean(cmd?.useAccountFlag);
  const targetAccount = opts.alwaysAllowAccountFlag ? account : (clientObj?.hsAccount || '').trim();
  if (includeFlag && canAppendAccount && targetAccount && !out.includes('--account=')) {
    out = `${out} --account=${quoteIfNeeded(targetAccount)}`;
  }

  if (opts.includeFolderPrefix && !/^\s*cd\s+/i.test(out) && !/^\s*hs\s+account\s+(list|auth)\b/i.test(out)) {
    out = `cd ${quoteIfNeeded(folder)} && ${out}`;
  }
  return out;
}

function getAllConnectedCliClients() {
  const slugs = clientNames();
  return slugs.map((slug) => {
    const rec = getClientRecord(slug);
    return rec || {
      slug,
      hsAccount: '',
      localFolder: `clients/${slug}`,
      themeName: '',
      defaultFile: '',
      hsAuthStatus: 'unchecked',
      hsFolderLinked: false,
    };
  });
}

function copyCliCommand(cmdId, _preferredClientSlug) {
  const cmd = (STORE?.cliCommands || []).find((c) => c.id === cmdId);
  if (!cmd) return;

  const clients = getAllConnectedCliClients();
  const sel = document.getElementById('cpClientSelect');
  const noClientsHint = document.getElementById('cpNoClientsHint');
  const folderInput = document.getElementById('cpFolderInput');
  const accInput = document.getElementById('cpAccountDisplay');
  const copyBtn = document.getElementById('btnCopyCliConfirm');
  const preview = document.getElementById('cpCommandPreview');
  const riskBanner = document.getElementById('cpRiskBanner');

  document.getElementById('cpCmdId').value = cmd.id;
  document.getElementById('cpModalTitle').textContent = `Copy: ${cmd.label}`;
  document.getElementById('cpCmdDesc').textContent = cmd.description
    ? `${cmd.description} Choose a client below to add its name and folder path before copying.`
    : 'Choose a client below to add its name and folder path before copying.';

  if (sel) {
    sel.innerHTML = `<option value="">— Select a client —</option>${clients.map((c) => {
      const meta = [];
      if (c.hsAccount) meta.push(c.hsAccount);
      if (c.hsAuthStatus === 'connected') meta.push('connected');
      else if (c.hsFolderLinked) meta.push('linked');
      const suffix = meta.length ? ` (${meta.join(' · ')})` : '';
      return `<option value="${esc(c.slug)}">${esc(c.slug)}${esc(suffix)}</option>`;
    }).join('')}`;
    // Always start unselected so user must explicitly choose a client before copying
    sel.value = '';
    sel.disabled = clients.length === 0;
  }

  if (noClientsHint) noClientsHint.hidden = clients.length > 0;
  if (folderInput) {
    folderInput.value = '';
    folderInput.dataset.clientSlug = '';
    folderInput.disabled = true;
  }
  const themeInput = document.getElementById('cpThemeInput');
  const fileInput = document.getElementById('cpFileInput');
  if (themeInput) { themeInput.value = ''; themeInput.disabled = true; }
  if (fileInput) { fileInput.value = ''; fileInput.disabled = true; }
  const saveCb = document.getElementById('cpSaveClientPaths');
  if (saveCb) saveCb.checked = false;
  if (accInput) accInput.value = '';
  if (copyBtn) copyBtn.disabled = true;
  if (preview) preview.textContent = 'Select a client above to generate the command…';

  document.getElementById('cpIncludeFolder').checked = true;
  document.getElementById('cpIncludeAccount').checked = Boolean(cmd.useAccountFlag);

  if (riskBanner) {
    if (cmd.riskLevel === 'overwrite') {
      riskBanner.hidden = false;
      riskBanner.innerHTML = '<b>Overwrite warning:</b> This command can overwrite local edits or live HubSpot files. Fetch first if someone edited in Design Manager.';
    } else if (cmd.riskLevel === 'caution') {
      riskBanner.hidden = false;
      riskBanner.innerHTML = '<b>Caution:</b> Double-check the client name, folder path, and Sandbox vs. Production before running.';
    } else {
      riskBanner.hidden = true;
      riskBanner.innerHTML = '';
    }
  }

  showModal('cliCopyOverlay', clients.length > 0 ? 'cpClientSelect' : undefined);
}

function updateCliCopyPreview() {
  const cmdId = document.getElementById('cpCmdId')?.value || '';
  const cmd = (STORE?.cliCommands || []).find((c) => c.id === cmdId);
  const sel = document.getElementById('cpClientSelect');
  const folderInput = document.getElementById('cpFolderInput');
  const themeInput = document.getElementById('cpThemeInput');
  const fileInput = document.getElementById('cpFileInput');
  const accInput = document.getElementById('cpAccountDisplay');
  const preview = document.getElementById('cpCommandPreview');
  const copyBtn = document.getElementById('btnCopyCliConfirm');
  const includeFolder = Boolean(document.getElementById('cpIncludeFolder')?.checked);
  const includeAccount = Boolean(document.getElementById('cpIncludeAccount')?.checked);

  const selectedSlug = sel?.value || '';
  if (!cmd || !selectedSlug) {
    if (folderInput) { folderInput.value = ''; folderInput.disabled = true; }
    if (themeInput) { themeInput.value = ''; themeInput.disabled = true; }
    if (fileInput) { fileInput.value = ''; fileInput.disabled = true; }
    if (accInput) accInput.value = '';
    if (preview) preview.textContent = 'Select a client above to generate the command…';
    if (copyBtn) {
      copyBtn.disabled = true;
      copyBtn.title = 'Select a client above to enable copying';
    }
    return;
  }

  const clientObj = getAllConnectedCliClients().find((c) => c.slug === selectedSlug) || null;
  if (!clientObj) return;

  const prevClient = folderInput?.dataset?.clientSlug || '';
  if (prevClient !== selectedSlug) {
    if (folderInput) {
      folderInput.value = (clientObj.localFolder || '').trim() || `clients/${clientObj.slug}`;
      folderInput.dataset.clientSlug = selectedSlug;
    }
    if (themeInput) themeInput.value = (clientObj.themeName || '').trim();
    if (fileInput) fileInput.value = (clientObj.defaultFile || '').trim() || 'css/main.css';
  }
  if (folderInput) folderInput.disabled = false;
  if (themeInput) themeInput.disabled = false;
  if (fileInput) fileInput.disabled = false;

  const folderVal = (folderInput?.value || '').trim() || `clients/${clientObj.slug}`;
  const themeVal = (themeInput?.value || '').trim();
  const fileVal = (fileInput?.value || '').trim();
  const displayName = (clientObj.hsAccount || '').trim() || clientObj.slug;
  if (accInput) {
    accInput.value = clientObj.hsAccount && clientObj.hsAccount !== clientObj.slug
      ? `${clientObj.slug} (${clientObj.hsAccount})`
      : displayName;
  }

  const resolved = resolveCliCommand(cmd, clientObj, includeAccount, {
    includeFolderPrefix: includeFolder,
    folderOverride: folderVal,
    themeOverride: themeVal,
    fileOverride: fileVal,
    alwaysAllowAccountFlag: includeAccount,
  });

  if (preview) preview.textContent = resolved;
  if (copyBtn) {
    copyBtn.disabled = false;
    copyBtn.title = `Copy command scoped to ${clientObj.slug}`;
  }
}

function confirmCopyCliCommand() {
  const sel = document.getElementById('cpClientSelect');
  const selectedSlug = sel?.value || '';
  const cmdId = document.getElementById('cpCmdId')?.value || '';
  const cmd = (STORE?.cliCommands || []).find((c) => c.id === cmdId);
  if (!cmd || !selectedSlug) {
    showNotice('Select a client first to enable Copy to Clipboard.');
    return;
  }
  const clientObj = getAllConnectedCliClients().find((c) => c.slug === selectedSlug);
  const folderVal = (document.getElementById('cpFolderInput')?.value || '').trim() || `clients/${selectedSlug}`;
  const themeVal = (document.getElementById('cpThemeInput')?.value || '').trim();
  const fileVal = (document.getElementById('cpFileInput')?.value || '').trim();
  const includeFolder = Boolean(document.getElementById('cpIncludeFolder')?.checked);
  const includeAccount = Boolean(document.getElementById('cpIncludeAccount')?.checked);
  const shouldSave = Boolean(document.getElementById('cpSaveClientPaths')?.checked);

  if (shouldSave) {
    ensureClientExists(selectedSlug);
    const rec = getClientRecord(selectedSlug);
    if (rec) {
      rec.localFolder = folderVal;
      if (themeVal) rec.themeName = themeVal;
      if (fileVal) rec.defaultFile = fileVal;
      rec.updated = todayStr();
      persistLocal({ triggerAutoSync: true });
    }
  }

  const resolved = resolveCliCommand(cmd, clientObj, includeAccount, {
    includeFolderPrefix: includeFolder,
    folderOverride: folderVal,
    themeOverride: themeVal,
    fileOverride: fileVal,
    alwaysAllowAccountFlag: includeAccount,
  });

  const isRiskyHs = cmd.riskLevel === 'overwrite'
    || cmd.riskLevel === 'caution'
    || /\b(?:upload|watch|fetch\s+.*--overwrite|--clean|--remove|delete|push|pull|reset|revert|restore|checkout\s+--)\b/i.test(resolved);

  if (isRiskyHs) {
    closeModal('cliCopyOverlay');
    openHumanConsentGate({
      clientSlug: selectedSlug,
      target: 'HubSpot Portal',
      title: `Approve HubSpot Command: ${cmd.label}`,
      command: resolved,
      risk: cmd.riskLevel === 'overwrite' || /\b(?:upload|watch|--overwrite|--clean|--remove|delete)\b/i.test(resolved) ? 'remote' : 'local',
      desc: 'This HubSpot CLI command can overwrite local files or modify a live HubSpot portal. Human verification is required — AI agents cannot trigger or override this action.',
      impactText: 'I verified Sandbox vs. Production, the target client folder, and understand this can overwrite HubSpot or local files.',
      onApprove: (mode) => {
        recordCliCopyLog({ clientSlug: selectedSlug, label: cmd.label, riskLevel: cmd.riskLevel, command: resolved });
        logActivity('cli', `Human-consented (${mode}) HubSpot CLI "${cmd.label}" for ${selectedSlug}`, selectedSlug, { actor: 'human', actionKind: 'human_consent' });
        if (currentView === 'cli') renderCliHub();
      },
    });
    return;
  }

  recordCliCopyLog({ clientSlug: selectedSlug, label: cmd.label, riskLevel: cmd.riskLevel, command: resolved });
  logActivity('cli', `Copied CLI "${cmd.label}" for ${selectedSlug}`, selectedSlug, { actor: 'human' });
  copyTextToClipboard(resolved, `Copied for ${selectedSlug}: ${cmd.label}`);
  closeModal('cliCopyOverlay');
  if (currentView === 'cli') renderCliHub();
}

function getSortedCliCommands(filterClientSlug = null) {
  const list = (STORE?.cliCommands || []).slice().sort((a, b) => (a.order ?? 0) - (b.order ?? 0));
  if (!filterClientSlug) return list;
  return list.filter((c) => !c.clientSlug || c.clientSlug === '*' || c.clientSlug === filterClientSlug);
}

function openClientDevModal(slug) {
  const clean = slug || getActiveCliClientSlug();
  if (!clean) {
    openNewClientWizard();
    return;
  }
  ensureClientExists(clean);
  const c = getClientRecord(clean);
  if (!c) return;
  document.getElementById('cdSlug').value = c.slug;
  document.getElementById('cdModalTitle').textContent = `Local Dev — ${c.slug}`;
  document.getElementById('cdHsAccount').value = c.hsAccount || '';
  document.getElementById('cdHsPortalId').value = c.hsPortalId || '';
  document.getElementById('cdLocalFolder').value = c.localFolder || '';
  document.getElementById('cdThemeName').value = c.themeName || '';
  document.getElementById('cdDefaultFile').value = c.defaultFile || '';
  document.getElementById('cdAuthStatus').value = c.hsAuthStatus || 'unchecked';
  document.getElementById('cdFolderLinked').checked = Boolean(c.hsFolderLinked);
  document.getElementById('cdCheckNote').value = c.hsCheckNote || '';
  const gitOn = Boolean(c.gitEnabled || safeExternalUrl(c.gitRepoUrl || ''));
  if (document.getElementById('cdGitEnabled')) document.getElementById('cdGitEnabled').checked = gitOn;
  if (document.getElementById('cdGitRepoUrl')) document.getElementById('cdGitRepoUrl').value = c.gitRepoUrl || '';
  if (document.getElementById('cdGitBranch')) document.getElementById('cdGitBranch').value = c.gitBranch || 'main';
  if (document.getElementById('cdGitStatus')) document.getElementById('cdGitStatus').value = c.gitSyncStatus || (gitOn ? (c.gitRepoUrl ? 'unlinked' : 'local_only') : 'unlinked');
  if (document.getElementById('cdGitNote')) document.getElementById('cdGitNote').value = c.gitNote || '';
  toggleClientDevGitFields(gitOn);
  document.getElementById('cdPasteResult').value = '';
  renderClientDevQuickButtons();
  showModal('clientDevOverlay', 'cdHsAccount');
}

function toggleNewClientGitFields(checked) {
  const wrap = document.getElementById('ncGitFields');
  if (wrap) wrap.hidden = !checked;
}

function toggleClientDevGitFields(checked) {
  const wrap = document.getElementById('cdGitFieldsWrap');
  if (wrap) wrap.hidden = !checked;
}

let clientDevQuickCmds = [];

function renderClientDevQuickButtons() {
  const host = document.getElementById('cdQuickBtns');
  if (!host) return;
  const folder = document.getElementById('cdLocalFolder').value.trim() || '<client-folder>';
  const account = document.getElementById('cdHsAccount').value.trim();
  const linkCmd = account
    ? `cd "${folder}" && hs account link --account=${account}`
    : `cd "${folder}" && hs account link`;
  clientDevQuickCmds = [
    { label: 'Copy hs account list', cmd: 'hs account list' },
    { label: 'Copy hs account auth', cmd: 'hs account auth' },
    { label: 'Copy link folder', cmd: linkCmd },
    { label: 'Copy unlink folder', cmd: `cd "${folder}" && hs account unlink` },
  ];
  host.innerHTML = clientDevQuickCmds
    .map((b, i) => `<button type="button" class="dv-btn" onclick="copyClientDevQuickCmd(${i})">${esc(b.label)}</button>`)
    .join('');
}

function copyClientDevQuickCmd(idx) {
  const item = clientDevQuickCmds[idx];
  if (!item) return;
  copyTextToClipboard(item.cmd, `Copied: ${item.label}`);
}

function saveClientDevSettings() {
  const slug = document.getElementById('cdSlug').value;
  const c = getClientRecord(slug);
  if (!c) return;
  c.hsAccount = document.getElementById('cdHsAccount').value.trim();
  c.hsPortalId = document.getElementById('cdHsPortalId').value.trim();
  c.localFolder = document.getElementById('cdLocalFolder').value.trim();
  c.themeName = document.getElementById('cdThemeName').value.trim();
  c.defaultFile = document.getElementById('cdDefaultFile').value.trim();
  c.hsAuthStatus = document.getElementById('cdAuthStatus').value;
  c.hsFolderLinked = document.getElementById('cdFolderLinked').checked;
  c.hsCheckNote = document.getElementById('cdCheckNote').value.trim();
  c.hsLastChecked = new Date().toISOString();
  const rawGitUrl = (document.getElementById('cdGitRepoUrl')?.value || '').trim();
  const validGitUrl = rawGitUrl ? safeExternalUrl(rawGitUrl) : '';
  if (rawGitUrl && !validGitUrl) {
    showNotice('GitHub repo URL must start with https:// or http:// (or leave blank for Local Git only).');
    return;
  }
  const gitEnabled = Boolean(document.getElementById('cdGitEnabled')?.checked);
  c.gitEnabled = gitEnabled;
  c.gitRepoUrl = gitEnabled ? validGitUrl : '';
  c.gitBranch = (document.getElementById('cdGitBranch')?.value || '').trim().replace(/[^a-zA-Z0-9._\/-]/g, '') || 'main';
  let gitStatus = document.getElementById('cdGitStatus')?.value || 'unlinked';
  if (!gitEnabled) gitStatus = 'unlinked';
  else if (!validGitUrl && gitStatus === 'unlinked') gitStatus = 'local_only';
  c.gitSyncStatus = gitStatus;
  c.gitNote = (document.getElementById('cdGitNote')?.value || '').trim();
  c.gitLastChecked = new Date().toISOString();
  c.updated = todayStr();
  logActivity('cli', `Updated HubSpot & Git settings for ${slug}`, slug, { actor: 'human' });
  persistLocal({ triggerAutoSync: true });
  closeModal('clientDevOverlay');
  renderAllUI();
  toast(`Saved local dev & Git config for ${slug}`);
}

function applyHelperOutputLine() {
  const raw = document.getElementById('cdPasteResult')?.value.trim() || '';
  if (raw.startsWith('HUBCMD_GIT:')) {
    const pairs = {};
    raw.slice('HUBCMD_GIT:'.length).trim().split(/\s+/).forEach((tok) => {
      const idx = tok.indexOf('=');
      if (idx > 0) pairs[tok.slice(0, idx).toLowerCase()] = tok.slice(idx + 1);
    });
    const gitChk = document.getElementById('cdGitEnabled');
    if (gitChk) { gitChk.checked = true; toggleClientDevGitFields(true); }
    if (pairs.branch && document.getElementById('cdGitBranch')) document.getElementById('cdGitBranch').value = pairs.branch;
    if (pairs.status && document.getElementById('cdGitStatus')) {
      const allowed = ['unlinked', 'synced', 'local_only', 'dirty', 'ahead', 'behind', 'conflict', 'error'];
      if (allowed.includes(pairs.status)) document.getElementById('cdGitStatus').value = pairs.status;
    }
    if (pairs.dirty !== undefined && document.getElementById('cdGitNote')) {
      document.getElementById('cdGitNote').value = `Checked ${todayStr()} · ${pairs.dirty} dirty file(s)${pairs.ahead ? `, ${pairs.ahead} ahead` : ''}${pairs.behind ? `, ${pairs.behind} behind` : ''}`;
    }
    toast('Git status applied — click Save Connection to keep it');
    return;
  }
  if (!raw.startsWith('HUBCMD_STATUS:')) {
    showNotice('Paste the single line starting with HUBCMD_STATUS: or HUBCMD_GIT: printed by the helper script.');
    return;
  }
  const pairs = {};
  raw.slice('HUBCMD_STATUS:'.length).trim().split(/\s+/).forEach((tok) => {
    const idx = tok.indexOf('=');
    if (idx > 0) pairs[tok.slice(0, idx).toLowerCase()] = tok.slice(idx + 1);
  });
  if (pairs.cli === 'missing') {
    document.getElementById('cdAuthStatus').value = 'error';
    document.getElementById('cdCheckNote').value = 'HubSpot CLI (hs) not found in PATH';
  } else if (pairs.auth === 'connected') {
    document.getElementById('cdAuthStatus').value = 'connected';
    document.getElementById('cdCheckNote').value = `Verified ${todayStr()} via helper script`;
  } else if (pairs.auth === 'needs_auth') {
    document.getElementById('cdAuthStatus').value = 'needs_auth';
    document.getElementById('cdCheckNote').value = 'Account alias not found — run hs account auth';
  }
  if (pairs.folder === 'ok') {
    document.getElementById('cdCheckNote').value = `${document.getElementById('cdCheckNote').value || 'Checked'} · Folder exists`;
  }
  if (pairs.linked === 'yes') {
    document.getElementById('cdFolderLinked').checked = true;
  } else if (pairs.linked === 'no') {
    document.getElementById('cdFolderLinked').checked = false;
  }
  toast('Status applied — click Save Connection to keep it');
}

function downloadCliHelperScript(slug, overrides = {}) {
  const c = slug ? getClientRecord(slug) : null;
  const account = String(overrides.hsAccount ?? c?.hsAccount ?? '').trim().replace(/["`$\\]/g, '');
  const folder = String(overrides.localFolder ?? c?.localFolder ?? '').trim().replace(/["`$\\]/g, '');
  const safeSlug = sanitizeSlug(slug || 'client') || 'client';

  const script = `#!/usr/bin/env bash
# Read-only HubSpot CLI v8 connection check for client: ${safeSlug}
# Safe to run locally: NEVER reads, prints, or uploads ~/.hscli/config.yml keys.
set -u

ACCOUNT_ALIAS="${account}"
CLIENT_FOLDER="${folder}"
CLI_STATE="missing"
AUTH_STATE="needs_auth"
FOLDER_STATE="unset"
LINKED_STATE="unknown"

if command -v hs >/dev/null 2>&1; then
  CLI_STATE="ok"
  HS_LIST_OUT="$(hs account list 2>/dev/null || true)"
  if [ -n "$ACCOUNT_ALIAS" ]; then
    if printf '%s\\n' "$HS_LIST_OUT" | grep -Fqi "$ACCOUNT_ALIAS"; then
      AUTH_STATE="connected"
    fi
  elif printf '%s\\n' "$HS_LIST_OUT" | grep -q '[A-Za-z0-9]'; then
    AUTH_STATE="connected"
  fi
fi

if [ -n "$CLIENT_FOLDER" ]; then
  if [ -d "$CLIENT_FOLDER" ]; then
    FOLDER_STATE="ok"
    if [ -f "$CLIENT_FOLDER/.hscli.account" ] || [ -f "$CLIENT_FOLDER/.hsaccount" ]; then
      LINKED_STATE="yes"
    else
      LINKED_STATE="no"
    fi
  else
    FOLDER_STATE="missing"
  fi
fi

echo "HubSpot CLI v8 check for ${safeSlug}:"
echo "  CLI installed : $CLI_STATE"
echo "  Auth status   : $AUTH_STATE"
echo "  Folder exists : $FOLDER_STATE"
echo "  Folder linked : $LINKED_STATE"
echo ""
echo "Paste this line back into the dashboard modal:"
echo "HUBCMD_STATUS: cli=$CLI_STATE auth=$AUTH_STATE folder=$FOLDER_STATE linked=$LINKED_STATE"
`;

  const blob = new Blob([script], { type: 'text/x-shellscript;charset=utf-8' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `hubspot-check-${safeSlug}.sh`;
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
  toast(`Downloaded hubspot-check-${safeSlug}.sh`);
}

function downloadCliHelperScriptFromModal() {
  const slug = document.getElementById('cdSlug').value;
  downloadCliHelperScript(slug, {
    hsAccount: document.getElementById('cdHsAccount').value,
    localFolder: document.getElementById('cdLocalFolder').value,
  });
}

function openCliCmdModal(cmdId = null) {
  const sel = document.getElementById('ccClient');
  const names = clientNames();
  sel.innerHTML = `<option value="*">All Clients (global)</option>${names.map((n) => `<option value="${esc(n)}">${esc(n)}</option>`).join('')}`;
  const existing = cmdId ? (STORE?.cliCommands || []).find((c) => c.id === cmdId) : null;
  document.getElementById('ccId').value = existing ? existing.id : '';
  document.getElementById('ccModalTitle').textContent = existing ? 'Edit Command Button' : 'Add Command Button';
  document.getElementById('ccLabel').value = existing ? existing.label : '';
  document.getElementById('ccCategory').value = existing ? existing.category : 'custom';
  document.getElementById('ccTemplate').value = existing ? existing.commandTemplate : '';
  document.getElementById('ccDesc').value = existing ? (existing.description || '') : '';
  document.getElementById('ccClient').value = existing ? (existing.clientSlug || '*') : '*';
  document.getElementById('ccRisk').value = existing ? (existing.riskLevel || 'safe') : 'safe';
  document.getElementById('ccUseAccount').checked = existing ? Boolean(existing.useAccountFlag) : true;
  showModal('cliCmdOverlay', 'ccLabel');
}

function saveCliCommandForm() {
  const id = document.getElementById('ccId').value.trim();
  const label = document.getElementById('ccLabel').value.trim();
  const category = document.getElementById('ccCategory').value;
  const commandTemplate = document.getElementById('ccTemplate').value.trim();
  const description = document.getElementById('ccDesc').value.trim();
  const clientSlug = document.getElementById('ccClient').value || '*';
  const riskLevel = document.getElementById('ccRisk').value;
  const useAccountFlag = document.getElementById('ccUseAccount').checked;

  if (!label) { showNotice('Enter a button label.'); return; }
  if (!commandTemplate) { showNotice('Enter a HubSpot CLI command template.'); return; }
  if (!assertNoSecrets({ Label: label, 'Command Template': commandTemplate, Description: description }, 'HubSpot CLI command')) return;

  if (!Array.isArray(STORE.cliCommands)) STORE.cliCommands = [];
  if (id) {
    const target = STORE.cliCommands.find((c) => c.id === id);
    if (target) {
      Object.assign(target, { label, category, commandTemplate, description, clientSlug, riskLevel, useAccountFlag });
    }
    toast(`Updated "${label}"`);
  } else {
    const maxOrder = STORE.cliCommands.reduce((mx, c) => Math.max(mx, c.order ?? 0), -1);
    STORE.cliCommands.push({
      id: `cmd-${Date.now().toString(36)}`,
      label,
      category,
      commandTemplate,
      description,
      clientSlug,
      riskLevel,
      useAccountFlag,
      order: maxOrder + 1,
      isPreset: false,
      createdAt: new Date().toISOString(),
    });
    logActivity('cli', `Added CLI command button "${label}"`, clientSlug === '*' ? '' : clientSlug);
    toast(`Added "${label}"`);
  }
  persistLocal({ triggerAutoSync: true });
  closeModal('cliCmdOverlay');
  renderAllUI();
}

function duplicateCliCommand(cmdId) {
  const orig = (STORE?.cliCommands || []).find((c) => c.id === cmdId);
  if (!orig) return;
  const maxOrder = STORE.cliCommands.reduce((mx, c) => Math.max(mx, c.order ?? 0), -1);
  STORE.cliCommands.push({
    ...orig,
    id: `cmd-${Date.now().toString(36)}`,
    label: `${orig.label} (copy)`,
    isPreset: false,
    order: maxOrder + 1,
    createdAt: new Date().toISOString(),
  });
  persistLocal({ triggerAutoSync: true });
  renderAllUI();
  toast('Command duplicated');
}

function moveCliCommand(cmdId, dir) {
  const list = (STORE?.cliCommands || []).slice().sort((a, b) => (a.order ?? 0) - (b.order ?? 0));
  const idx = list.findIndex((c) => c.id === cmdId);
  const swapIdx = idx + dir;
  if (idx < 0 || swapIdx < 0 || swapIdx >= list.length) return;
  const tmp = list[idx];
  list[idx] = list[swapIdx];
  list[swapIdx] = tmp;
  list.forEach((c, i) => { c.order = i; });
  STORE.cliCommands = list;
  persistLocal({ triggerAutoSync: true });
  renderCliHub();
  if (currentView === 'overview') renderOverview();
}

function deleteCliCommand(cmdId) {
  const cmd = (STORE?.cliCommands || []).find((c) => c.id === cmdId);
  if (!cmd) return;
  const snap = JSON.parse(JSON.stringify(cmd));
  const exec = (bucket) => {
    STORE.cliCommands = (STORE.cliCommands || []).filter((c) => c.id !== cmdId);
    const vId = moveToVault(bucket, { itemType: 'cliCommand', label: snap.label, clientSlug: snap.clientSlug || 'all', payload: snap });
    logActivity('cli', `${bucket === 'archive' ? 'Archived' : 'Trashed'} CLI command "${snap.label}"`);
    persistLocal({ triggerAutoSync: true });
    pushUndo(`${bucket === 'archive' ? 'Archive' : 'Trash'} "${snap.label}"`, () => {
      removeVaultEntrySilent(bucket, vId);
      if (!(STORE.cliCommands || []).some((c) => c.id === snap.id)) STORE.cliCommands.push(JSON.parse(JSON.stringify(snap)));
      persistLocal({ triggerAutoSync: true });
      renderAllUI();
    });
    renderAllUI();
    toast(bucket === 'archive' ? `Archived "${snap.label}"` : `Moved "${snap.label}" to Trash (30 days)`, { undo: true });
  };
  openDeleteModal(
    'Archive or trash command button?',
    `Archive "${cmd.label}" for safekeeping, or hold to move it to Trash for 30 days.`,
    () => exec('trash'),
    { onArchive: () => exec('archive'), archiveLabel: 'Archive Button', holdLabel: 'Hold to Trash' }
  );
}

async function restoreDefaultCliCommands() {
  const ok = await showConfirm(
    'Restore default HubSpot CLI v8 presets?',
    'This adds back any missing default HubSpot CLI v8 commands while keeping your custom buttons.',
    'Restore Presets'
  );
  if (!ok) return;
  const existingIds = new Set((STORE.cliCommands || []).map((c) => c.id));
  let maxOrder = (STORE.cliCommands || []).reduce((mx, c) => Math.max(mx, c.order ?? 0), -1);
  (window.HubServices?.DEFAULT_CLI_COMMANDS || []).forEach((preset) => {
    if (!existingIds.has(preset.id)) {
      STORE.cliCommands.push({ ...preset, order: ++maxOrder });
    }
  });
  persistLocal({ triggerAutoSync: true });
  renderAllUI();
  toast('Default CLI v8 presets restored');
}

function renderCliHub() {
  const wrap = document.getElementById('cliWrap');
  if (!wrap || !STORE) return;
  const names = clientNames();
  const slug = getActiveCliClientSlug();
  const clientObj = slug ? getClientRecord(slug) : null;
  const authInfo = authStatusInfo(clientObj?.hsAuthStatus);
  const allCmds = getSortedCliCommands(slug || null);
  const shownCmds = cliCategoryFilter === 'all'
    ? allCmds
    : allCmds.filter((c) => c.category === cliCategoryFilter);
  const includeAcc = Boolean(STORE.settings.cliIncludeAccountFlag);

  const clientPicker = names.length
    ? `<select class="s-select" onchange="selectCliClient(this.value)" aria-label="Select client for CLI commands">${names.map((n) => `<option value="${esc(n)}" ${n === slug ? 'selected' : ''}>Client: ${esc(n)}</option>`).join('')}</select>`
    : '';

  const cmdRowsHtml = shownCmds.length ? shownCmds.map((cmd) => {
    const resolved = resolveCliCommand(cmd, clientObj);
    const riskLbl = cmd.riskLevel === 'overwrite'
      ? '<span class="crit-label">Overwrite</span>'
      : cmd.riskLevel === 'caution'
        ? '<span class="crit-label warn">Caution</span>'
        : '<span class="crit-label ok">Safe</span>';
    const scopeTxt = cmd.clientSlug && cmd.clientSlug !== '*' ? `· ${esc(cmd.clientSlug)}` : '';
    return `<div class="cli-cmd-row">
      <div class="cli-cmd-info">
        <div class="cli-cmd-head">
          <span>${esc(cmd.label)}</span>
          <span>·</span>
          ${riskLbl}
          <span class="ov-meta-text">${esc(cmd.category === 'setup' ? 'Accounts & Setup' : cmd.category === 'cms' ? 'Daily CMS' : 'Custom')} ${scopeTxt}</span>
        </div>
        <div class="cli-cmd-code">${esc(resolved)}</div>
        ${cmd.description ? `<div class="cli-cmd-desc">${esc(cmd.description)}</div>` : ''}
      </div>
      <div class="cli-cmd-actions">
        <button class="dv-btn primary" type="button" onclick="copyCliCommand('${esc(cmd.id)}','${esc(slug)}')" title="Opens client picker to add client name and folder path before copying to clipboard">Copy</button>
        <button class="dv-btn" type="button" onclick="openCliCmdModal('${esc(cmd.id)}')" title="Edit command label, template, safety level, or attached client">Edit</button>
        <button class="dv-btn" type="button" onclick="duplicateCliCommand('${esc(cmd.id)}')" title="Create an editable copy of this command button">Duplicate</button>
        <button class="dv-btn" type="button" onclick="moveCliCommand('${esc(cmd.id)}',-1)" title="Move this command button up" aria-label="Move up">▲</button>
        <button class="dv-btn" type="button" onclick="moveCliCommand('${esc(cmd.id)}',1)" title="Move this command button down" aria-label="Move down">▼</button>
        <button class="dv-btn danger" type="button" onclick="deleteCliCommand('${esc(cmd.id)}')" title="Hold-to-delete safeguard before removing this button">Delete</button>
      </div>
    </div>`;
  }).join('') : `<div style="color:var(--muted);font-size:13px;padding:12px 0">No commands in this category. Click <b>Add Command</b> to create your own button.</div>`;

  wrap.innerHTML = `<div class="dv-head">
    <div class="dv-title">HubSpot CLI v8 Command Hub</div>
    ${clientPicker}
    <button class="dv-btn" type="button" onclick="openAgentTemplateReview('AGENTS.md')" title="Review the hardened AI agent confidentiality policy before running agents on client folders">Review AGENTS.md</button>
    <button class="dv-btn" type="button" onclick="restoreDefaultCliCommands()" title="Add back any missing HubSpot CLI v8 presets without removing your custom buttons">Restore Defaults</button>
    <button class="dv-btn primary" type="button" onclick="openCliCmdModal()" title="Create a custom copy-only CLI action button">+ Add Command</button>
  </div>

  <div class="panel-box">
    <div class="ov-section-head">
      <h3>${clientObj ? `Local Dev Connection — ${esc(clientObj.slug)}` : 'No client configured yet'}</h3>
      <div style="display:flex;gap:8px;flex-wrap:wrap">
        ${clientObj
          ? `<button class="dv-btn" type="button" onclick="downloadCliHelperScript('${esc(clientObj.slug)}')" title="Downloads a read-only bash script that checks hs account list and folder link without reading ~/.hscli/config.yml">Download Helper (.sh)</button>
             <button class="dv-btn primary" type="button" onclick="openClientDevModal('${esc(clientObj.slug)}')" title="Edit HubSpot account alias, local folder path, and verify connection status">Check / Attach Folder</button>`
          : `<button class="dv-btn primary" type="button" onclick="openNewClientWizard()" title="Create a new isolated client record and download its security starter files">Create First Client</button>`}
      </div>
    </div>
    <p class="panel-sub" style="margin-bottom:0">Track whether <code>hs account auth</code> succeeded, link each client's local folder with <code>hs account link</code>, and keep login keys strictly inside <code>~/.hscli/config.yml</code>. <b>Nothing here runs automatically</b> — buttons only copy commands for your review.</p>
    ${clientObj ? `<div class="cli-status-grid">
      <div class="cli-stat-item"><span class="cli-stat-label">Auth / Portal</span><span class="cli-stat-val ${authInfo.cls === 'ok' ? 'ok' : ''}" style="color:${authInfo.cls === 'ok' ? 'var(--ok)' : authInfo.cls === 'warn' ? 'var(--warn)' : authInfo.cls === 'muted' ? 'var(--muted)' : 'var(--danger)'}">${esc(authInfo.label)}${clientObj.hsAccount ? ` (${esc(clientObj.hsAccount)})` : ''}</span></div>
      <div class="cli-stat-item"><span class="cli-stat-label">Folder Link</span><span class="cli-stat-val">${clientObj.hsFolderLinked ? 'Linked' : 'Not linked'}</span></div>
      <div class="cli-stat-item"><span class="cli-stat-label">Local Folder</span><span class="cli-stat-val" title="${esc(clientObj.localFolder || '')}">${esc(clientObj.localFolder || 'Not set')}</span></div>
      <div class="cli-stat-item"><span class="cli-stat-label">Theme Folder</span><span class="cli-stat-val">${esc(clientObj.themeName || 'Not set')}</span></div>
    </div>` : ''}
  </div>

  ${clientObj ? renderClientGitPanel(clientObj) : ''}

  <div class="panel-box">
    <div class="ov-section-head" style="margin-bottom:10px">
      <h3>CLI v8 Path Rule, Confidentiality &amp; Action Transparency</h3>
      <span class="ov-meta-text">Add <code>--help</code> to any command for options</span>
    </div>
    <div class="cli-rules-grid">
      <div class="cli-rule-cell"><b>fetch</b> — HubSpot Design Manager → your computer</div>
      <div class="cli-rule-cell"><b>upload</b> — your computer → HubSpot Design Manager</div>
      <div class="cli-rule-cell"><b>watch</b> — your computer → HubSpot (on every save)</div>
    </div>
    <div class="cli-safety-note">
      <b>Important:</b> <code>fetch --overwrite</code> replaces local edits. <code>upload</code> and <code>watch</code> overwrite files in HubSpot—fetch first if someone edited in Design Manager. Avoid <code>--clean</code> and <code>--remove</code> unless you intend to delete missing HubSpot files. Never share or commit <code>~/.hscli/config.yml</code> or <code>.env/</code> files.
    </div>
  </div>

  <div class="panel-box">
    <div class="ov-section-head">
      <div class="seg-bar">
        <button class="seg-btn ${cliCategoryFilter === 'all' ? 'active' : ''}" type="button" onclick="setCliCategoryFilter('all')">All (${allCmds.length})</button>
        <button class="seg-btn ${cliCategoryFilter === 'cms' ? 'active' : ''}" type="button" onclick="setCliCategoryFilter('cms')">Daily CMS</button>
        <button class="seg-btn ${cliCategoryFilter === 'setup' ? 'active' : ''}" type="button" onclick="setCliCategoryFilter('setup')">Accounts &amp; Setup</button>
        <button class="seg-btn ${cliCategoryFilter === 'custom' ? 'active' : ''}" type="button" onclick="setCliCategoryFilter('custom')">Custom</button>
      </div>
      <label class="ev-check-label" style="font-size:12px" title="Explicitly target one HubSpot portal account on CMS commands">
        <input type="checkbox" ${includeAcc ? 'checked' : ''} onchange="updateSetting('cliIncludeAccountFlag',this.checked);renderCliHub()">
        Add <code>--account=${esc(clientObj?.hsAccount || '<alias>')}</code> to CMS commands
      </label>
    </div>
    <div class="action-help-bar">Every button below is <b>copy-only</b>. Review paths, confirm you are in the right client folder, and verify Sandbox vs. Production before pasting into your terminal.</div>
    <div class="cli-cmd-list">${cmdRowsHtml}</div>
  </div>

  <div class="panel-box">
    <div class="ov-section-head">
      <h3>Recent Copied Commands (${cliCopyLog.length})</h3>
      ${cliCopyLog.length ? '<button class="dv-btn danger" type="button" onclick="clearCliCopyLog()" title="Clear local copy history log">Clear Log</button>' : ''}
    </div>
    ${cliCopyLog.length
      ? `<div class="cli-log-list">${cliCopyLog.slice(0, 10).map((item) => `<div class="cli-log-row">
          <div class="cli-log-main">
            <div class="cli-log-meta"><b>${esc(item.clientSlug)}</b><span>·</span><span>${esc(item.label)}</span><span>·</span><span>${esc(relTime(item.timestamp))}</span></div>
            <div class="cli-log-cmd">${esc(item.command)}</div>
          </div>
          <button class="dv-btn" type="button" onclick="recopyLogEntry('${esc(item.id)}')" title="Copy this exact command again">Re-copy</button>
        </div>`).join('')}</div>`
      : '<div style="color:var(--muted);font-size:12.5px">Commands you copy via the client selector popup will appear here for quick reference.</div>'}
  </div>`;
}

// ---------------------------------------------------------------- Daily Overview Dashboard

function setOverviewTaskFilter(f) {
  overviewTaskFilter = f || 'all';
  renderOverview();
}

function getUpcomingMeetingsForOverview() {
  const now = new Date();
  const todayIso = todayStr();
  const tomorrow = new Date(now);
  tomorrow.setDate(tomorrow.getDate() + 1);
  const tomorrowIso = toISO(tomorrow);

  return (calendarEvents || [])
    .filter((ev) => {
      const startDate = String(ev?.start || '').slice(0, 10);
      return startDate === todayIso || startDate === tomorrowIso;
    })
    .sort((a, b) => Date.parse(a.start || 0) - Date.parse(b.start || 0))
    .slice(0, 6);
}

function renderOverview() {
  const wrap = document.getElementById('overviewWrap');
  if (!wrap || !STORE) return;

  const allTasks = activeClient === 'all'
    ? STORE.tasks
    : STORE.tasks.filter((t) => t.client === activeClient);
  const crits = computeCriticalTasks().filter((c) => activeClient === 'all' || c.task.client === activeClient);
  const blockedCount = allTasks.filter((t) => t.status === 'blocked' || String(t.blocker || '').trim()).length;
  const overdueCount = allTasks.filter((t) => t.status !== 'done' && t.due && (daysDiffFromToday(t.due) ?? 1) < 0).length;
  const urgentCount = allTasks.filter((t) => t.status !== 'done' && String(t.priority || '').toLowerCase() === 'urgent').length;

  const allActiveTasks = allTasks
    .filter((t) => t.status !== 'done')
    .sort((a, b) => {
      const rank = (t) => {
        if (t.status === 'blocked' || String(t.blocker || '').trim()) return 0;
        const dd = t.due ? daysDiffFromToday(t.due) : null;
        if (dd !== null && dd < 0) return 1;
        if (String(t.priority || '').toLowerCase() === 'urgent') return 2;
        if (t.status === 'progress') return 3;
        return 4;
      };
      const ra = rank(a); const rb = rank(b);
      if (ra !== rb) return ra - rb;
      const da = a.due ? new Date(a.due).getTime() : 8640000000000000;
      const db = b.due ? new Date(b.due).getTime() : 8640000000000000;
      return da - db;
    });

  const activeTasks = allActiveTasks.filter((t) => {
    const isB = t.status === 'blocked' || Boolean(String(t.blocker || '').trim());
    const dd = t.due ? daysDiffFromToday(t.due) : null;
    const isO = dd !== null && dd < 0;
    const isU = String(t.priority || '').toLowerCase() === 'urgent';
    if (overviewTaskFilter === 'critical') return isB || isO || isU;
    if (overviewTaskFilter === 'blocked') return isB;
    if (overviewTaskFilter === 'overdue') return isO;
    if (overviewTaskFilter === 'urgent') return isU;
    if (overviewTaskFilter === 'progress') return t.status === 'progress';
    return true;
  });

  const inProgressCount = allTasks.filter((t) => t.status === 'progress').length;
  const dueSoonCount = allTasks.filter((t) => {
    if (t.status === 'done' || !t.due) return false;
    const diff = daysDiffFromToday(t.due);
    return diff !== null && diff >= 0 && diff <= 3;
  }).length;

  const emailStats = getEmailStats();
  const today = todayStr();
  const checkState = STORE.dailyChecklists[today] || {};
  const routine = STORE.routine || [];
  const checkDone = routine.filter((_, i) => checkState[`check_${i + 1}`]?.done).length;

  const recentEmails = (STORE.emailSummaries || [])
    .filter((m) => activeClient === 'all' || m.clientSlug === activeClient)
    .slice(0, 6);

  const meetings = getUpcomingMeetingsForOverview();
  const feed = (STORE.activityFeed || []).slice(0, 6);
  const cliSlug = getActiveCliClientSlug();
  const cliClient = cliSlug ? getClientRecord(cliSlug) : null;
  const authInfo = authStatusInfo(cliClient?.hsAuthStatus);
  const quickCmds = getSortedCliCommands(cliSlug || null).slice(0, 6);

  const criticalBannerHtml = crits.length > 0 ? `<div class="ov-critical-bar">
    <div class="ov-critical-text">
      <span>Critical Attention Needed</span>
      <span class="ov-critical-sub">${blockedCount} blocked · ${overdueCount} overdue · ${urgentCount} urgent</span>
    </div>
    <div style="display:flex;gap:8px;flex-wrap:wrap">
      <button class="dv-btn" type="button" onclick="setOverviewTaskFilter('critical')">Filter Here</button>
      <button class="dv-btn" type="button" onclick="setView('support')">Review All Critical</button>
    </div>
  </div>` : '';

  const filterBtns = [
    ['all', `All (${allActiveTasks.length})`],
    ['critical', `Critical (${crits.length})`],
    ['blocked', `Blocked (${blockedCount})`],
    ['overdue', `Overdue (${overdueCount})`],
    ['urgent', `Urgent (${urgentCount})`],
    ['progress', `In Progress (${inProgressCount})`],
  ].map(([k, lbl]) => `<button class="ov-filter-btn ${overviewTaskFilter === k ? 'active' : ''}" type="button" onclick="setOverviewTaskFilter('${k}')">${esc(lbl)}</button>`).join('');

  const taskRowsHtml = activeTasks.length ? activeTasks.slice(0, 10).map((t) => {
    const diff = t.due ? daysDiffFromToday(t.due) : null;
    const dueCls = diff !== null && diff < 0 ? 'overdue' : diff !== null && diff <= 2 ? 'soon' : '';
    const dueText = !t.due
      ? 'No due'
      : diff < 0
        ? `${Math.abs(diff)}d overdue`
        : diff === 0
          ? 'Due today'
          : diff === 1
            ? 'Tomorrow'
            : shortDate(t.due);
    const isBlocked = t.status === 'blocked' || String(t.blocker || '').trim();
    const isUrgent = String(t.priority || '').toLowerCase() === 'urgent';

    return `<div class="ov-task-row${t.aiTouched ? ' ai-touched' : ''}" draggable="true" data-task-id="${esc(t.id)}" ondragstart="onTaskRowDragStart(event,'${esc(t.id)}')" ondragover="onTaskRowDragOver(event,'${esc(t.id)}')" ondragleave="onTaskRowDragLeave(event)" ondrop="onTaskRowDrop(event,'${esc(t.id)}')" ondragend="onTaskRowDragEnd()">
      <span class="row-drag-grip" title="Drag to reorder task" aria-hidden="true">⋮⋮</span>
      <div class="ov-task-main" onclick="openDetail('${esc(t.id)}')">
        <div class="ov-task-title">${esc(t.title)} ${taskAiChipHtml(t)}</div>
        <div class="ov-task-meta">
          <span>${esc(t.client)}</span>
          <span>·</span>
          <span>${esc(statusLabel(t.status))}</span>
          ${isBlocked ? '<span>·</span><span class="crit-label">Blocked</span>' : ''}
          ${isUrgent ? '<span>·</span><span class="crit-label">Urgent</span>' : ''}
          ${t.blocker ? `<span>·</span><span>${esc(t.blocker)}</span>` : ''}
        </div>
      </div>
      <div class="ov-task-side">
        <span class="ov-due ${dueCls}">${esc(dueText)}</span>
        <select class="ov-mini-select" aria-label="Change status" onchange="moveTask('${esc(t.id)}',this.value)">
          ${['queue', 'next', 'progress', 'review', 'blocked', 'done'].map((st) => `<option value="${st}" ${t.status === st ? 'selected' : ''}>${esc(statusLabel(st))}</option>`).join('')}
        </select>
      </div>
    </div>`;
  }).join('') : `<div style="color:var(--muted);font-size:13px;padding:10px 0">${overviewTaskFilter === 'all' ? 'No active tasks yet. Add your first task or convert a client email.' : 'No tasks match this filter.'}</div>`;

  const combinedToday = getCombinedUpcomingForDate(today);
  const todayConflicts = detectDaySlotConflicts(today);
  const meetingsHtml = combinedToday.length ? `
    ${todayConflicts.length ? `<div class="slot-conflict-strip" title="Click to review overlapping meetings and tasks on the Calendar">⚠ ${todayConflicts.length} time-slot overlap${todayConflicts.length === 1 ? '' : 's'} today — <button type="button" onclick="setView('calendar')">Review Calendar</button></div>` : ''}
    ${combinedToday.slice(0, 7).map((item) => {
      if (item.kind === 'event') {
        const ev = item.raw;
        const mUrl = ev.meetLink || ev.hangoutLink || '';
        return `<div class="ov-meeting-row ${item.isConflict ? 'is-conflict' : ''}">
          <div class="ov-meeting-time ${ev.isMeet ? 'is-meet' : ''}">${esc(item.timeLabel)}</div>
          <div class="ov-meeting-main">
            <div class="ov-meeting-title">${ev.isMeet ? '<span class="cal-meet-pill">Meet</span> ' : '<span class="cal-ev-pill">Cal</span> '}${esc(ev.summary || '(Untitled event)')}${item.isConflict ? ' <span class="cal-conflict-pill">Overlap</span>' : ''}</div>
            ${ev.location ? `<div class="ov-meeting-sub">${esc(ev.location)}</div>` : ''}
          </div>
          <div style="display:flex;gap:5px;flex-shrink:0">
            ${mUrl ? `<a class="dv-btn primary" href="${esc(safeHref(mUrl))}" target="_blank" rel="noopener noreferrer" title="Join video meeting">Join Meet</a>` : ''}
            ${ev.htmlLink ? `<a class="dv-btn" href="${esc(safeHref(ev.htmlLink))}" target="_blank" rel="noopener noreferrer" title="Open in Google Calendar">Open</a>` : ''}
          </div>
        </div>`;
      }
      const t = item.raw;
      return `<div class="ov-meeting-row is-task-row ${item.isConflict ? 'is-conflict' : ''}" onclick="openDetail('${esc(t.id)}')" style="cursor:pointer" title="Open task details">
        <div class="ov-meeting-time is-task">${esc(item.timeLabel)}</div>
        <div class="ov-meeting-main">
          <div class="ov-meeting-title"><span class="cal-task-pill">Task</span> ${esc(t.title)}${item.isConflict ? ' <span class="cal-conflict-pill">Overlap</span>' : ''}</div>
          <div class="ov-meeting-sub">${esc(t.client)} · ${esc(statusLabel(t.status))}</div>
        </div>
        <button class="dv-btn" type="button" onclick="event.stopPropagation();openDetail('${esc(t.id)}')">View</button>
      </div>`;
    }).join('')}
  ` : `<div style="color:var(--muted);font-size:12.5px;padding:6px 0">${window.HubServices?.getAccessToken() ? 'No meetings or tasks scheduled for today.' : 'Connect Google Calendar to view live meetings & Google Meets alongside your tasks.'}</div>`;

  const emailRowsHtml = recentEmails.length ? recentEmails.map((m) => {
    const urgLbl = m.urgency === 'high' ? '<span class="crit-label">Urgent</span>' : m.urgency === 'low' ? '<span class="crit-label muted">Low</span>' : '';
    const isRuleTriage = String(m.summary || '').startsWith('[Rule triage]');
    const clientLbl = m.clientSlug === 'unassigned' ? 'Unassigned' : m.clientSlug;
    return `<div class="ov-email-row ${m.unread ? 'unread' : ''}">
      <div class="ov-email-top">
        <span><b>${esc(clientLbl)}</b> · ${esc(m.fromName || m.fromEmail)} ${urgLbl ? `· ${urgLbl}` : ''} ${isRuleTriage ? '· Rule triage' : ''} ${m.unread ? '· Unread' : ''}</span>
        <span class="mono">${m.date ? esc(relTime(m.date)) : ''}</span>
      </div>
      <div class="ov-email-subj">${esc(m.subject || '(No subject)')}</div>
      <div class="ov-email-sum">${esc((m.summary || m.snippet || '').replace(/^\[Rule triage\]\s*/, '').slice(0, 140))}</div>
      <div class="ov-email-actions">
        <button class="dv-btn" type="button" onclick="createTaskFromEmail('${esc(m.messageId)}')" title="Open New Task form prefilled with this email">+ Task</button>
        <button class="dv-btn" type="button" onclick="openRuleModalForEmail('${esc(m.fromEmail)}')" title="Map this sender or domain to a specific client">${m.clientSlug === 'unassigned' ? 'Assign Client' : 'Rule'}</button>
        <a class="dv-btn" href="${esc(safeHref(m.gmailUrl))}" target="_blank" rel="noopener noreferrer" title="Open original thread in Gmail (read-only)">Gmail</a>
        <button class="dv-btn danger" type="button" onclick="removeEmailFromDashboard('${esc(m.messageId)}')" title="Click to confirm (hold 3s to remove from dashboard; Gmail stays untouched)">Remove</button>
      </div>
    </div>`;
  }).join('') : `<div style="color:var(--muted);font-size:13px;padding:10px 0">${window.HubServices?.getAccessToken() ? 'No synced emails yet. Click Sync Email when you are ready.' : 'Connect Google to load Gmail updates, or manage tasks offline in local storage.'}</div>`;

  const cliQuickHtml = quickCmds.length ? `<div class="ov-cli-grid">${quickCmds.map((cmd) => {
    const resolved = resolveCliCommand(cmd, cliClient);
    const riskTxt = cmd.riskLevel === 'overwrite'
      ? '<span class="crit-label">Overwrite</span>'
      : cmd.riskLevel === 'caution'
        ? '<span class="crit-label warn">Caution</span>'
        : '';
    return `<button class="ov-cli-btn" type="button" onclick="copyCliCommand('${esc(cmd.id)}','${esc(cliSlug)}')" title="Select client to include name and folder path before copying">
      <div class="ov-cli-btn-title"><span>${esc(cmd.label)}</span>${riskTxt}</div>
      <div class="ov-cli-btn-cmd">${esc(resolved)}</div>
    </button>`;
  }).join('')}</div>` : '';

  const syncModeLabels = { manual: 'Manual', startup: 'On startup', 15: 'Every 15m', 30: 'Every 30m', 60: 'Every 1h', 240: 'Every 4h' };
  const syncMode = String(STORE.settings.emailSyncInterval || 'manual');

  wrap.innerHTML = `${criticalBannerHtml}
  <div class="ov-kpi-row">
    <button class="ov-kpi kpi-danger" type="button" onclick="setOverviewTaskFilter('critical')">
      <span class="ov-kpi-label">Critical Tasks</span>
      <span class="ov-kpi-val ${crits.length > 0 ? 'danger' : ''}">${crits.length}</span>
      <span class="ov-kpi-meta">${blockedCount} blocked · ${overdueCount} overdue</span>
    </button>
    <button class="ov-kpi kpi-cyan" type="button" onclick="setOverviewTaskFilter('progress')">
      <span class="ov-kpi-label">In Progress</span>
      <span class="ov-kpi-val">${inProgressCount}</span>
      <span class="ov-kpi-meta">${allActiveTasks.length} active total</span>
    </button>
    <button class="ov-kpi kpi-warn" type="button" onclick="setView('calendar')">
      <span class="ov-kpi-label">Due Within 3 Days</span>
      <span class="ov-kpi-val ${dueSoonCount > 0 ? 'warn' : ''}">${dueSoonCount}</span>
      <span class="ov-kpi-meta">${meetings.length} meeting${meetings.length === 1 ? '' : 's'} soon</span>
    </button>
    <button class="ov-kpi kpi-warn" type="button" onclick="openFilteredEmails('unread')">
      <span class="ov-kpi-label">Unread Emails</span>
      <span class="ov-kpi-val ${emailStats.unread > 0 ? 'warn' : ''}">${emailStats.unread}</span>
      <span class="ov-kpi-meta">${emailStats.urgent} urgent · ${esc(syncModeLabels[syncMode] || 'Manual')}</span>
    </button>
    <button class="ov-kpi kpi-ok" type="button" onclick="setView('daily')">
      <span class="ov-kpi-label">Daily Checklist</span>
      <span class="ov-kpi-val ${checkDone === routine.length && routine.length > 0 ? 'ok' : ''}">${checkDone}/${routine.length}</span>
      <span class="ov-kpi-meta">Today ${esc(today)}</span>
    </button>
  </div>

  <div class="ov-bento ov-bento-compact">
    <div class="panel-box bento-tile bento-span-8">
      <div class="ov-section-head">
        <h3>Priority Tasks &amp; Due Dates</h3>
        <div style="display:flex;gap:6px">
          <button class="dv-btn" type="button" onclick="setView('board')">Open Board</button>
          <button class="dv-btn primary" type="button" onclick="openAddTask()">+ Task</button>
        </div>
      </div>
      <div class="ov-filter-row">${filterBtns}</div>
      <div class="ov-task-list">${taskRowsHtml}</div>
    </div>

    <div class="panel-box bento-tile bento-span-4 ov-compact-widget" data-default-collapsed="0">
      <div class="ov-section-head">
        <h3>Schedule <span class="ov-count-chip">${combinedToday.length}</span></h3>
        <div style="display:flex;gap:5px;flex-wrap:wrap">
          ${window.HubServices?.getAccessToken()
            ? `<button class="dv-btn" type="button" onclick="syncCalendarEvents(true)" title="Fetch latest Google Calendar events &amp; Google Meets">Sync</button>`
            : `<button class="dv-btn" type="button" onclick="connectGoogleFromLocalMode()" title="Connect Google Calendar">Connect</button>`}
          <button class="dv-btn" type="button" onclick="setView('calendar')">Calendar</button>
        </div>
      </div>
      <div>${meetingsHtml}</div>
    </div>

    <div class="ov-compact-strip bento-span-12" aria-label="Compact workspace summary rows">
      <button type="button" class="ov-strip-item" onclick="openFilteredEmails('all')" title="Open Email Activity">
        <span class="ov-strip-title">Client Emails</span>
        <span class="ov-strip-meta">${emailStats.unread} unread · ${emailStats.urgent} urgent · ${recentEmails.length} recent</span>
        <span class="ov-strip-action">Open →</span>
      </button>
      <button type="button" class="ov-strip-item" onclick="setView('daily')" title="Open Daily Routine Checklist">
        <span class="ov-strip-title">Daily Routine</span>
        <span class="ov-strip-meta">${checkDone}/${routine.length} completed today</span>
        <span class="ov-strip-action">Checklist →</span>
      </button>
      <button type="button" class="ov-strip-item" onclick="setView('ai-audit')" title="Open AI Audit Log">
        <span class="ov-strip-title">Human vs AI Log</span>
        <span class="ov-strip-meta">${(STORE.activityFeed || []).filter((f) => f.actor === 'assistant').length} AI · ${(STORE.activityFeed || []).filter((f) => f.actor !== 'assistant').length} Human · ${(STORE.aiStatusReports || []).length} reports</span>
        <span class="ov-strip-action">Audit →</span>
      </button>
      <button type="button" class="ov-strip-item" onclick="setView('updates')" title="Generate Weekly Client Update">
        <span class="ov-strip-title">Weekly Client Update</span>
        <span class="ov-strip-meta">Executive summary ready to review &amp; copy</span>
        <span class="ov-strip-action">Generate →</span>
      </button>
    </div>

    <div class="panel-box bento-tile bento-span-6 ov-compact-widget">
      <div class="ov-section-head">
        <h3>Client Emails <span class="ov-count-chip">${recentEmails.length}</span></h3>
        <div style="display:flex;gap:5px;flex-wrap:wrap">
          ${aiConfigured === false ? `<button class="dv-btn" type="button" onclick="runLocalTriageNow()">Rule Triage</button>` : ''}
          <button class="dv-btn" type="button" onclick="runStartupGmailSync(true)" ${isSyncingGmail ? 'disabled' : ''}>${isSyncingGmail ? 'Syncing…' : 'Sync'}</button>
          <button class="dv-btn" type="button" onclick="openFilteredEmails('all')">Inbox</button>
        </div>
      </div>
      ${!window.HubServices?.getAccessToken() ? `<div class="inline-alert info" style="margin-bottom:8px"><span>Local mode — connect Google to sync Gmail &amp; Calendar.</span><button type="button" onclick="connectGoogleFromLocalMode()">Connect</button></div>` : ''}
      ${gmailError ? `<div class="inline-alert" style="margin-bottom:8px"><span>Gmail: ${esc(gmailError)}</span><button type="button" onclick="runStartupGmailSync(true)">Retry</button></div>` : ''}
      ${aiError ? `<div class="inline-alert ${aiConfigured === false ? 'info' : ''}" style="margin-bottom:8px"><span>${esc(aiError)}</span><button type="button" onclick="retryAiSummaries()">${aiConfigured === false ? 'Check AI' : 'Retry'}</button></div>` : ''}
      <div class="ov-email-list">${emailRowsHtml}</div>
    </div>

    <div class="panel-box bento-tile bento-span-6 ov-compact-widget">
      <div class="ov-section-head">
        <h3>Daily Routine &amp; Recent Activity</h3>
        <div style="display:flex;gap:5px">
          <button class="dv-btn" type="button" onclick="setView('updates')">Updates</button>
          <button class="dv-btn" type="button" onclick="generateDailyLog()">Daily Log</button>
        </div>
      </div>
      <div class="ov-checklist">
        ${routine.map((label, i) => {
          const done = Boolean(checkState[`check_${i + 1}`]?.done);
          return `<label class="ov-check-item ${done ? 'done' : ''}"><input type="checkbox" ${done ? 'checked' : ''} onchange="toggleCheck(${i + 1},this.checked)"><span>${esc(label)}</span></label>`;
        }).join('')}
      </div>
      ${feed.length ? `<hr class="panel-divider"><div class="feed-list">${feed.map((f) => renderActivityFeedItemHtml(f)).join('')}</div>` : ''}
    </div>

    <div class="panel-box bento-tile bento-span-12 ov-compact-widget">
      <div class="ov-section-head">
        <h3>HubSpot CLI Quick Launch</h3>
        <div style="display:flex;gap:6px">
          ${cliClient ? `<button class="dv-btn" type="button" onclick="openClientDevModal('${esc(cliClient.slug)}')">Check / Attach</button>` : ''}
          <button class="dv-btn" type="button" onclick="setView('cli')">Manage</button>
        </div>
      </div>
      <div class="ov-meta-text">
        ${cliClient
          ? `<b>${esc(cliClient.slug)}</b> · Auth: ${esc(authInfo.label)} · Folder: ${cliClient.hsFolderLinked ? 'Linked' : 'Not linked'}`
          : 'Add a client to configure HubSpot account aliases, local folders, and CLI v8 buttons.'}
      </div>
      ${cliQuickHtml}
    </div>
  </div>`;
}

// ---------------------------------------------------------------- Board / List / Calendar / Gantt / Table

function cardHtml(t) {
  const pri = (t.priority || 'normal').toLowerCase();
  const note = (t.notes || '').trim();
  const blk = (t.blocker || '').trim();
  const moveOpts = buildStatusOptionsHtml(t.status);
  const isSelected = selectedTaskIds.has(t.id);
  const isFocused = focusedTaskId === t.id;
  const sub = getTaskSubtaskStats(t);
  const loggedMin = getTaskLoggedMinutes(t);
  const isTiming = STORE?.activeTimer?.taskId === t.id;

  return `<div class="card${isSelected ? ' selected' : ''}${isFocused ? ' kb-focused' : ''}${t.aiTouched ? ' ai-touched' : ''}" id="card-${esc(t.id)}" tabindex="0" role="listitem" onmousedown="cardMouseDown(event,'${esc(t.id)}')" onkeydown="cardKey(event,'${esc(t.id)}')">
    <button class="card-del" onclick="event.stopPropagation();deleteTask('${esc(t.id)}')" title="Delete task" aria-label="Delete task">×</button>
    <div class="card-crumb" onclick="event.stopPropagation()">
      <label class="card-check-wrap" title="Select task for bulk action"><input type="checkbox" class="card-check" ${isSelected ? 'checked' : ''} onchange="toggleTaskSelect('${esc(t.id)}', event)"></label>
      <span>${esc(t.client)}</span><span>·</span><span class="mono">${esc(t.id)}</span>
      <span class="card-tools">
        <button class="card-move-btn" onclick="event.stopPropagation();moveCardUp('${esc(t.id)}')" title="Move up" aria-label="Move up">▲</button>
        <button class="card-move-btn" onclick="event.stopPropagation();moveCardDown('${esc(t.id)}')" title="Move down" aria-label="Move down">▼</button>
      </span>
    </div>
    <div class="card-main" role="button" tabindex="0" onclick="if(event.target.closest('a'))return;focusedTaskId='${esc(t.id)}';cardClick('${esc(t.id)}')">
      <div class="card-title">${esc(t.title)}</div>
      ${note ? `<div class="card-desc">${linkifySafeHtml(note)}</div>` : ''}
    </div>
    <div class="card-meta-line">
      <span class="pri-text-${esc(pri)}">${esc(pri)}</span>
      ${t.due ? `<span>·</span><span class="mono">${esc(shortDate(t.due))}</span>` : ''}
      ${blk ? `<span>·</span><span class="pri-text-high">Blocked</span>` : ''}
      ${t.sourceEmailId ? `<span>·</span><span>From email</span>` : ''}
    </div>
    <div class="card-badges-extra">
      ${taskAiChipHtml(t)}
      <button type="button" class="cb-chip cb-sub${sub.total > 0 && sub.done === sub.total ? ' done' : ''}" onclick="event.stopPropagation();focusedTaskId='${esc(t.id)}';openSubtaskTreeModal('${esc(t.id)}')" title="Open Waterfall Subtask Tree (W)">${sub.total > 0 ? `⑃ ${sub.done}/${sub.total}` : '⑃ Tree'}</button>
      ${(() => {
        const assetN = getTaskAttachedAssets(t.id).length;
        return assetN > 0 ? `<button type="button" class="cb-chip cb-asset" onclick="event.stopPropagation();openDetail('${esc(t.id)}')" title="${assetN} attached file(s)/artifact(s)">📎 ${assetN}</button>` : '';
      })()}
      ${isTiming ? `<span class="cb-chip cb-time live" data-live-task="${esc(t.id)}" title="Timer running">● ${formatElapsedMs(Date.now() - Date.parse(STORE.activeTimer.startedAt))}</span>`
        : (loggedMin > 0 ? `<span class="cb-chip cb-time" title="Time logged">${esc(formatMinutes(loggedMin))}</span>` : '')}
    </div>
    <select class="card-move" onclick="event.stopPropagation()" onchange="moveTask('${esc(t.id)}',this.value)" aria-label="Change status for ${esc(t.title)}">${moveOpts}</select>
  </div>`;
}

function renderBoardClientEmails() {
  const host = document.getElementById('boardClientEmails');
  if (!host || !STORE) return;
  if (activeClient === 'all') {
    host.innerHTML = '';
    return;
  }
  const clientEmails = (STORE.emailSummaries || [])
    .filter((m) => m.clientSlug === activeClient)
    .sort((a, b) => (b.unread ? 1 : 0) - (a.unread ? 1 : 0) || Date.parse(b.date || '') - Date.parse(a.date || ''));
  const unreadN = clientEmails.filter((m) => m.unread).length;
  const shown = clientEmails.slice(0, 6);

  host.innerHTML = `<section class="client-board-emails">
    <div class="cbe-head">
      <div>
        <span class="cbe-title">Client Emails — ${esc(activeClient)}</span>
        <span class="cbe-sub">${unreadN} unread · ${clientEmails.length} tracked</span>
      </div>
      <div style="display:flex;gap:6px">
        <button class="dv-btn" type="button" onclick="openClientEmails('${esc(activeClient)}')">Open Inbox</button>
        <button class="dv-btn" type="button" onclick="setView('settings')">Email Rules</button>
      </div>
    </div>
    ${shown.length
      ? `<div class="cbe-rows">${shown.map((m) => `<div class="cbe-row ${m.unread ? 'unread' : ''}">
          <div class="cbe-main">
            <div class="cbe-subj">
              ${newEmailIds.has(m.messageId) ? '<span class="new-tag">NEW</span>' : ''}
              <span>${esc(m.subject || '(No subject)')}</span>
            </div>
            <div class="cbe-meta">${esc(m.fromName || m.fromEmail)} · ${esc(m.summary || m.snippet || '')}</div>
          </div>
          <div class="cbe-actions">
            <button class="dv-btn primary" type="button" onclick="createTaskFromEmail('${esc(m.messageId)}')">+ Task</button>
            <a class="dv-btn" href="${esc(safeHref(m.gmailUrl))}" target="_blank" rel="noopener noreferrer">Gmail</a>
            <button class="dv-btn danger" type="button" onclick="removeEmailFromDashboard('${esc(m.messageId)}')" title="Hold to remove email from dashboard (Gmail stays untouched)">Remove</button>
          </div>
        </div>`).join('')}</div>`
      : `<div class="cbe-empty">
          <span>No emails mapped to <b>${esc(activeClient)}</b> yet. Add an exact email or <code>@domain</code> rule in Settings to route emails straight to this board.</span>
          <button class="dv-btn" type="button" onclick="openRuleModalForEmail('');document.getElementById('rlClient').value='${esc(activeClient)}'">Add Email Rule</button>
        </div>`}
    ${(() => {
      const c = getClientRecord(activeClient);
      const ai = authStatusInfo(c?.hsAuthStatus);
      const docN = (STORE.clientDocs || []).filter((d) => d.clientSlug === activeClient).length;
      const assetN = (STORE.clientAssets || []).filter((a) => a.clientSlug === activeClient).length;
      return `<div class="client-cli-strip">
        <span><b>Local Dev:</b> ${esc(ai.label)}${c?.hsAccount ? ` · ${esc(c.hsAccount)}` : ''} · Folder ${c?.hsFolderLinked ? 'linked' : 'not linked'}</span>
        <div style="display:flex;gap:6px;flex-wrap:wrap">
          <button class="dv-btn" type="button" onclick="openClientDocsManager('${esc(activeClient)}', 'editor')" title="Open client documents &amp; updates">Docs (${docN})</button>
          <button class="dv-btn" type="button" onclick="openClientDocsManager('${esc(activeClient)}', 'assets')" title="Open client assets file manager">Assets (${assetN})</button>
          <button class="dv-btn" type="button" onclick="openClientDevModal('${esc(activeClient)}')">Check / Attach Folder</button>
          <button class="dv-btn" type="button" onclick="setView('cli')">CLI Commands</button>
        </div>
      </div>`;
    })()}
  </section>`;
}

let colPlaceholderEl = null;
function ensureColPlaceholder(refEl) {
  if (!colPlaceholderEl) {
    colPlaceholderEl = document.createElement('div');
    colPlaceholderEl.className = 'dnd-col-placeholder';
    colPlaceholderEl.innerHTML = '<span>Drop column here</span>';
  }
  if (refEl) {
    const r = refEl.getBoundingClientRect();
    colPlaceholderEl.style.width = `${Math.max(220, Math.round(r.width))}px`;
    colPlaceholderEl.style.minWidth = `${Math.max(220, Math.round(r.width))}px`;
    colPlaceholderEl.style.height = `${Math.max(160, Math.round(r.height))}px`;
  }
  return colPlaceholderEl;
}
function flipMoveElements(container, selector, mutateFn, axis = 'xy') {
  if (!container || document.documentElement.classList.contains('lite-mode')) {
    mutateFn();
    return;
  }
  const els = [...container.querySelectorAll(selector)];
  const first = new Map();
  els.forEach((el) => first.set(el, el.getBoundingClientRect()));
  mutateFn();
  const last = new Map();
  els.forEach((el) => {
    if (el.isConnected) last.set(el, el.getBoundingClientRect());
  });
  const toAnimate = [];
  last.forEach((l, el) => {
    const f = first.get(el);
    if (!f) return;
    const dx = axis === 'y' ? 0 : (f.left - l.left);
    const dy = axis === 'x' ? 0 : (f.top - l.top);
    if (Math.abs(dx) < 1 && Math.abs(dy) < 1) return;
    el.style.transition = 'none';
    el.style.transform = `translate3d(${dx}px, ${dy}px, 0)`;
    toAnimate.push(el);
  });
  if (toAnimate.length) {
    // Force reflow once
    void toAnimate[0].offsetHeight;
    requestAnimationFrame(() => {
      toAnimate.forEach((el) => {
        el.style.transition = 'transform 0.19s cubic-bezier(0.22, 1, 0.36, 1)';
        el.style.transform = 'translate3d(0, 0, 0)';
        clearTimeout(el._flipClearT);
        el._flipClearT = setTimeout(() => {
          el.style.transition = '';
          el.style.transform = '';
        }, 210);
      });
    });
  }
}

function onColDragStart(e, key) {
  if (e.target.closest('button, input, select, label, a')) { e.preventDefault(); return; }
  e.stopPropagation();
  dragColKey = key;
  const col = document.getElementById(`col-${key}`);
  const board = document.getElementById('board');
  e.dataTransfer.effectAllowed = 'move';
  try { e.dataTransfer.setData('text/plain', `col:${key}`); } catch {}
  if (col && board) {
    const ph = ensureColPlaceholder(col);
    // Defer hiding source so browser captures clean drag image
    requestAnimationFrame(() => {
      if (!dragColKey) return;
      col.classList.add('col-dragging');
      board.insertBefore(ph, col);
      col.classList.add('is-col-source');
    });
  }
}
function onColDragOver(e, targetKey) {
  if (!dragColKey) return;
  const board = document.getElementById('board');
  const col = document.getElementById(`col-${targetKey}`);
  if (!board || !col || col.classList.contains('is-col-source')) return;
  e.preventDefault();
  e.stopPropagation();
  e.dataTransfer.dropEffect = 'move';
  const r = col.getBoundingClientRect();
  const after = e.clientX > r.left + r.width / 2;
  const ph = ensureColPlaceholder();
  const refNode = after ? col.nextSibling : col;
  if (ph.nextSibling === refNode && ph.parentNode === board) return;
  flipMoveElements(board, '.column:not(.is-col-source)', () => {
    board.insertBefore(ph, refNode);
  }, 'x');
}
function onColDragLeave(e, targetKey) {
  const col = document.getElementById(`col-${targetKey}`);
  if (col && (!e.relatedTarget || !col.contains(e.relatedTarget))) {
    col.classList.remove('col-drop-target', 'col-drop-before', 'col-drop-after');
  }
}
function onColDrop(e, targetKey) {
  let srcKey = dragColKey;
  if (!srcKey) {
    try {
      const raw = e.dataTransfer?.getData('text/plain') || '';
      if (raw.startsWith('col:')) srcKey = raw.slice(4);
    } catch {}
  }
  const board = document.getElementById('board');
  let nextBeforeKey = null;
  if (colPlaceholderEl && colPlaceholderEl.parentNode === board) {
    let cur = colPlaceholderEl.nextElementSibling;
    while (cur && (!cur.classList.contains('column') || cur.id === `col-${srcKey}`)) {
      cur = cur.nextElementSibling;
    }
    if (cur && cur.id?.startsWith('col-')) nextBeforeKey = cur.id.slice(4);
  } else if (targetKey && targetKey !== srcKey) {
    const col = document.getElementById(`col-${targetKey}`);
    const after = col ? (e.clientX > col.getBoundingClientRect().left + col.getBoundingClientRect().width / 2) : false;
    const ord = allColsOrdered().map((c) => c.key).filter((k) => k !== srcKey);
    const ti = ord.indexOf(targetKey);
    if (ti >= 0) nextBeforeKey = after ? (ord[ti + 1] || null) : ord[ti];
  }
  onColDragEnd();
  if (!srcKey) return;
  e.preventDefault();
  e.stopPropagation();
  const prevOrder = allColsOrdered().map((c) => c.key);
  const nextOrder = prevOrder.slice();
  const fromIdx = nextOrder.indexOf(srcKey);
  if (fromIdx < 0) return;
  const [moved] = nextOrder.splice(fromIdx, 1);
  if (nextBeforeKey) {
    const toIdx = nextOrder.indexOf(nextBeforeKey);
    if (toIdx >= 0) nextOrder.splice(toIdx, 0, moved);
    else nextOrder.push(moved);
  } else {
    nextOrder.push(moved);
  }
  if (nextOrder.join('|') === prevOrder.join('|')) return;
  COL_ORDER = nextOrder;
  persistColOrder();
  pushUndo('Reorder board columns', () => {
    COL_ORDER = prevOrder;
    persistColOrder();
    renderAll();
  });
  renderAll();
  toast('Column order updated', { undo: true });
}
function onColDragEnd() {
  dragColKey = null;
  if (colPlaceholderEl?.parentNode) colPlaceholderEl.parentNode.removeChild(colPlaceholderEl);
  document.querySelectorAll('#board .column').forEach((el) => {
    el.classList.remove('col-dragging', 'is-col-source', 'col-drop-target', 'col-drop-before', 'col-drop-after');
    el.style.transition = '';
    el.style.transform = '';
  });
}

function renderBoard() {
  renderBoardClientEmails();
  const tasks = filteredTasks();
  const board = document.getElementById('board');
  const allCols = allVisibleCols();
  const hiddenCount = allColsOrdered().filter((c) => HIDDEN_COLS.has(c.key)).length;
  const colsHtml = allCols.map((c) => {
    const items = tasks.filter((t) => c.statuses.includes(t.status));
    const isCustom = !!c.custom;
    const scope = (activeClient === 'all' && isCustom && c.client && c.client !== 'all') ? `<span class="col-scope">(${esc(c.client)})</span>` : '';
    return `<div class="column" id="col-${esc(c.key)}" ondragover="onColDragOver(event,'${esc(c.key)}')" ondragleave="onColDragLeave(event,'${esc(c.key)}')" ondrop="onColDrop(event,'${esc(c.key)}')">
      <div class="col-head" style="background:${colColor(c)}" draggable="true" ondragstart="onColDragStart(event,'${esc(c.key)}')" ondragend="onColDragEnd()">
        <span class="col-drag-grip" title="Drag to reorder column">⋮⋮</span>
        ${!isCustom ? `<label class="col-color-pick" draggable="false" onmousedown="event.stopPropagation()" onpointerdown="event.stopPropagation()" title="Change column color"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M2 22l1-4L13 8l3 3L6 21l-4 1z"/><path d="M16 2l6 6-3 3-6-6z"/></svg><input type="color" value="${colColorHex(c)}" onchange="setColColor('${c.key}',this.value)"></label>` : ''}
        <span class="col-name" data-key="${esc(c.key)}" ondblclick="inlineRename('${c.key}')">${esc(c.label)}</span>${scope}
        ${!isCustom ? `<button type="button" class="col-edit" draggable="false" onmousedown="event.stopPropagation()" onpointerdown="event.stopPropagation()" onclick="event.stopPropagation();inlineRename('${c.key}')" title="Rename column" aria-label="Rename ${esc(c.label)} column">✎</button>` : ''}
        <button type="button" class="col-edit col-remove-btn" draggable="false" onmousedown="event.stopPropagation()" onpointerdown="event.stopPropagation()" onclick="removeBoardColumn('${esc(c.key)}',event)" title="${isCustom ? 'Delete custom column' : 'Remove column from board (restore anytime)'}" aria-label="Remove ${esc(c.label)} column">×</button>
        <span class="col-count">${items.length}</span>
        <button type="button" class="col-add" draggable="false" onmousedown="event.stopPropagation()" onpointerdown="event.stopPropagation()" onclick="event.stopPropagation();quickAdd('${esc(c.statuses[0])}')" title="Add task to ${esc(c.label)}" aria-label="Add task to ${esc(c.label)}">+</button>
      </div>
      <div class="col-body" id="col-body-${esc(c.key)}" data-col="${esc(c.key)}" role="list">${items.length ? items.map(cardHtml).join('') : '<div class="empty-col">No tasks</div>'}</div>
      <div class="col-footer-add"><button type="button" class="add-card" onclick="quickAdd('${esc(c.statuses[0])}')">+ Add card</button></div>
    </div>`;
  }).join('');
  const restoreTile = hiddenCount > 0 ? `<button type="button" class="restore-cols-card" onclick="restoreAllColumns()">+ Restore ${hiddenCount} hidden column${hiddenCount > 1 ? 's' : ''}</button>` : '';
  board.innerHTML = colsHtml + restoreTile;
  renderClientQuickRail();
  applyTopAreaCollapseUI();
}

function renderList() {
  const tasks = filteredTasks();
  const wrap = document.getElementById('listWrap');
  if (!tasks.length) {
    wrap.innerHTML = '<div class="dv-empty"><h3>No tasks yet</h3><p>Add a task manually or convert a client email directly from Email Activity.</p><button class="dv-btn primary" onclick="openAddTask()">Add Task</button></div>';
    return;
  }
  const allChecked = tasks.length > 0 && tasks.every((t) => selectedTaskIds.has(t.id));
  wrap.innerHTML = `<table><thead><tr><th style="width:26px" aria-label="Reorder"></th><th style="width:36px"><input type="checkbox" class="card-check" ${allChecked ? 'checked' : ''} onchange="toggleSelectAllVisible(this.checked)" aria-label="Select all visible tasks"></th><th>ID</th><th>Client</th><th>Title</th><th>Priority</th><th>Status</th><th>Due</th><th>Progress / Time</th><th>Notes</th></tr></thead><tbody>${tasks.map((t) => {
    const pri = (t.priority || 'normal').toLowerCase();
    const sel = selectedTaskIds.has(t.id);
    const foc = focusedTaskId === t.id;
    const sub = getTaskSubtaskStats(t);
    const mins = getTaskLoggedMinutes(t);
    const isTiming = STORE?.activeTimer?.taskId === t.id;
    return `<tr class="${sel ? 'row-selected' : ''}${foc ? ' kb-focused' : ''}${t.aiTouched ? ' ai-touched' : ''}" data-task-id="${esc(t.id)}" draggable="true" ondragstart="onTaskRowDragStart(event,'${esc(t.id)}')" ondragover="onTaskRowDragOver(event,'${esc(t.id)}')" ondragleave="onTaskRowDragLeave(event)" ondrop="onTaskRowDrop(event,'${esc(t.id)}')" ondragend="onTaskRowDragEnd()" onclick="focusedTaskId='${esc(t.id)}';openDetail('${esc(t.id)}')">
      <td class="row-grip-cell" onclick="event.stopPropagation()"><span class="row-drag-grip" title="Drag to reorder task">⋮⋮</span></td>
      <td onclick="event.stopPropagation()"><input type="checkbox" class="card-check" ${sel ? 'checked' : ''} onchange="toggleTaskSelect('${esc(t.id)}', event)" aria-label="Select task ${esc(t.id)}"></td>
      <td class="mono" style="color:var(--muted)">${esc(t.id)}</td>
      <td>${esc(t.client)}</td>
      <td><b>${esc(t.title)}</b> ${taskAiChipHtml(t)}</td>
      <td class="pri-text-${esc(pri)}">${esc(pri)}</td>
      <td onclick="event.stopPropagation()"><select class="inline-status-sel" style="border-left:3px solid ${statusColor(t.status)}" onchange="moveTask('${esc(t.id)}',this.value)" aria-label="Change status for ${esc(t.title)}">${buildStatusOptionsHtml(t.status)}</select></td>
      <td class="mono">${esc(shortDate(t.due))}</td>
      <td class="mono" style="white-space:nowrap" onclick="event.stopPropagation()"><button type="button" class="cb-chip cb-sub${sub.total > 0 && sub.done === sub.total ? ' done' : ''}" onclick="focusedTaskId='${esc(t.id)}';openSubtaskTreeModal('${esc(t.id)}')" title="Open Waterfall Subtask Tree (W)">${sub.total > 0 ? `⑃ ${sub.done}/${sub.total}` : '⑃ Tree'}</button> ${isTiming ? `<span class="cb-chip cb-time live" data-live-task="${esc(t.id)}">● ${formatElapsedMs(Date.now() - Date.parse(STORE.activeTimer.startedAt))}</span>` : (mins > 0 ? `<span class="cb-chip cb-time">${esc(formatMinutes(mins))}</span>` : '')}</td>
      <td style="color:var(--muted);max-width:220px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap">${t.notes ? linkifySafeHtml(String(t.notes).slice(0, 120)) : '—'}</td>
    </tr>`;
  }).join('')}</tbody></table>`;
}

function calMonthKey() {
  return `${selectedCalendarId}|${calMonth.getFullYear()}-${String(calMonth.getMonth() + 1).padStart(2, '0')}`;
}

function getCalendarVisibleRange() {
  const y = calMonth.getFullYear();
  const m = calMonth.getMonth();
  const first = new Date(y, m, 1);
  const start = new Date(y, m, 1 - ((first.getDay() + 6) % 7));
  start.setHours(0, 0, 0, 0);
  const end = new Date(start.getFullYear(), start.getMonth(), start.getDate() + 42);
  end.setHours(23, 59, 59, 999);
  return { start, end };
}

async function loadCalendarsAndEvents(manual = false) {
  if (!window.HubServices?.getAccessToken()) return;
  try {
    const res = await window.HubServices.listCalendars();
    calendarsList = Array.isArray(res.calendars) ? res.calendars : [];
    if (calendarsList.length > 0 && !calendarsList.some((c) => c.id === selectedCalendarId)) {
      const prim = calendarsList.find((c) => c.primary) || calendarsList[0];
      selectedCalendarId = prim.id;
    }
  } catch (err) {
    if (err.status === 401) {
      handleUnauthorized('Google Calendar access expired. Please sign in again.');
      return;
    }
    calendarError = err.message || 'Could not load Google calendars.';
    if (currentView === 'calendar') renderCalendar();
    return;
  }
  await syncCalendarEvents(manual);
}

async function syncCalendarEvents(manual = false) {
  if (isSyncingCalendar || !window.HubServices?.getAccessToken()) return;
  isSyncingCalendar = true;
  calendarError = null;
  if (currentView === 'calendar') renderCalendar();

  const { start, end } = getCalendarVisibleRange();
  try {
    const res = await window.HubServices.fetchCalendarEvents({
      calendarId: selectedCalendarId,
      timeMin: start.toISOString(),
      timeMax: end.toISOString(),
      maxResults: 200,
    });
    calendarEvents = Array.isArray(res.events) ? res.events : [];
    calendarLoadedKey = calMonthKey();
    if (manual) {
      toast(`Synced ${calendarEvents.length} calendar event${calendarEvents.length === 1 ? '' : 's'}`);
    } else if (!window.__startupAgendaNotified && STORE?.settings?.showStartupAgenda !== false) {
      window.__startupAgendaNotified = true;
      const todayIso = todayStr();
      const todayEvs = calendarEvents.filter((e) => eventOccursDates(e).includes(todayIso));
      const meetCount = todayEvs.filter((e) => e.isMeet || e.meetLink || e.hangoutLink).length;
      const todayTasksCount = (STORE.tasks || []).filter((t) => t.status !== 'done' && String(t.due || '').slice(0, 10) === todayIso).length;
      const overlaps = detectDaySlotConflicts(todayIso).length;
      if (todayEvs.length || todayTasksCount) {
        const parts = [];
        if (todayEvs.length) parts.push(`${todayEvs.length} calendar booking${todayEvs.length === 1 ? '' : 's'}${meetCount ? ` (${meetCount} Meet)` : ''}`);
        if (todayTasksCount) parts.push(`${todayTasksCount} task${todayTasksCount === 1 ? '' : 's'}`);
        if (overlaps) parts.push(`⚠ ${overlaps} overlap${overlaps === 1 ? '' : 's'}`);
        toast(`Today: ${parts.join(' · ')}`);
      }
    }
    if (currentView === 'overview') renderOverview();
  } catch (err) {
    if (err.status === 401) {
      handleUnauthorized('Google Calendar access expired. Please sign in again.');
      return;
    }
    calendarError = err.message || 'Unable to load Google Calendar events.';
    if (manual) toast('Calendar sync failed');
  } finally {
    isSyncingCalendar = false;
    if (currentView === 'calendar') renderCalendar();
  }
}

function selectCalendarSource(calId) {
  selectedCalendarId = calId || 'primary';
  syncCalendarEvents(true);
}

function calShift(n) {
  calMonth = new Date(calMonth.getFullYear(), calMonth.getMonth() + n, 1);
  renderCalendar();
  syncCalendarEvents(false);
}
function calToday() {
  calMonth = new Date();
  calMonth.setDate(1);
  renderCalendar();
  syncCalendarEvents(false);
}

function formatEventTimeShort(ev) {
  if (ev.allDay) return 'All day';
  const d = new Date(ev.start);
  if (Number.isNaN(d.getTime())) return '';
  return d.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit', hour12: false });
}

function eventOccursDates(ev) {
  const dates = [];
  if (!ev.start) return dates;
  if (ev.allDay) {
    const startStr = String(ev.start).slice(0, 10);
    const endStr = String(ev.end || startStr).slice(0, 10);
    const cur = new Date(`${startStr}T00:00:00`);
    const endDt = new Date(`${endStr}T00:00:00`);
    let guard = 0;
    while (cur < endDt && guard < 45) {
      dates.push(toISO(cur));
      cur.setDate(cur.getDate() + 1);
      guard++;
    }
    if (dates.length === 0) dates.push(startStr);
    return dates;
  }
  const d = new Date(ev.start);
  if (!Number.isNaN(d.getTime())) dates.push(toISO(d));
  return dates;
}

function renderCalendar() {
  const tasks = filteredTasks();
  const wrap = document.getElementById('calWrap');
  const y = calMonth.getFullYear();
  const m = calMonth.getMonth();
  const { start } = getCalendarVisibleRange();
  const todayISO = toISO(new Date());

  const byDue = {};
  const unsched = [];
  tasks.forEach((t) => {
    const d = parseISO(t.due);
    if (d) { const k = toISO(d); (byDue[k] = byDue[k] || []).push(t); }
    else unsched.push(t);
  });

  const eventsByDay = {};
  calendarEvents.forEach((ev) => {
    eventOccursDates(ev).forEach((iso) => {
      (eventsByDay[iso] = eventsByDay[iso] || []).push(ev);
    });
  });

  let cells = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun'].map((x) => `<div class="cal-dow">${x}</div>`).join('');
  for (let i = 0; i < 42; i++) {
    const d = new Date(start.getFullYear(), start.getMonth(), start.getDate() + i);
    const iso = toISO(d);
    const dayTasks = (byDue[iso] || []).slice().sort((a, b) => String(a.dueTime || '99:99').localeCompare(String(b.dueTime || '99:99')));
    const dayEvents = eventsByDay[iso] || [];
    const dayOverlaps = detectDaySlotConflicts(iso).length;
    cells += `<div class="cal-cell ${d.getMonth() !== m ? 'out' : ''} ${dayOverlaps ? 'has-conflict' : ''}">
      <div class="cal-day ${iso === todayISO ? 'today' : ''}">
        <span>${d.getDate()}${dayOverlaps ? ` <span class="cal-dot-conflict" title="${dayOverlaps} overlapping time slot(s) on ${iso}">!</span>` : ''}</span>
        <button class="cal-add" title="Add task due ${iso}" onclick="quickAdd('queue',null,'${iso}')">+</button>
      </div>
      ${dayEvents.map((ev) => {
        const isMeet = Boolean(ev.isMeet || ev.meetLink || ev.hangoutLink);
        return `<button class="cal-ev-chip ${isMeet ? 'is-meet' : ''}" title="${esc(ev.summary)}${isMeet ? ' (Google Meet)' : ''}" onclick="openCalendarEventModal('${esc(ev.id)}')"><span class="cal-ev-time">${esc(formatEventTimeShort(ev))}</span><span class="cal-ev-title">${isMeet ? '● ' : ''}${esc(ev.summary)}</span></button>`;
      }).join('')}
      ${dayTasks.map((t) => `<button class="cal-chip" style="box-shadow:inset 2px 0 0 ${statusColor(t.status)}" title="Task: ${esc(t.title)}${t.dueTime ? ` at ${t.dueTime}` : ''}" onclick="openDetail('${esc(t.id)}')">${t.dueTime ? `<span class="cal-task-time">${esc(t.dueTime)}</span> ` : ''}${esc(t.title)}</button>`).join('')}
    </div>`;
  }

  const calOptions = calendarsList.length
    ? calendarsList.map((c) => `<option value="${esc(c.id)}" ${c.id === selectedCalendarId ? 'selected' : ''}>${esc(c.summary)}${c.primary ? ' (Primary)' : ''}</option>`).join('')
    : `<option value="primary">Primary Calendar</option>`;

  const todayCombined = getCombinedUpcomingForDate(todayISO);
  const todayOverlaps = detectDaySlotConflicts(todayISO).length;
  const upcomingStripHtml = `<div class="cal-today-strip">
    <div class="cal-today-head">
      <strong>Today's Schedule (${esc(todayISO)})</strong>
      <span class="cal-today-count">${todayCombined.length} item${todayCombined.length === 1 ? '' : 's'}${todayOverlaps ? ` · <span class="cal-conflict-pill">${todayOverlaps} Overlap${todayOverlaps === 1 ? '' : 's'}</span>` : ''}</span>
    </div>
    ${todayCombined.length ? `<div class="cal-today-list">${todayCombined.map((item) => {
      if (item.kind === 'event') {
        const ev = item.raw;
        const mUrl = ev.meetLink || ev.hangoutLink || '';
        return `<div class="cal-today-item is-event ${item.isConflict ? 'is-conflict' : ''}">
          <span class="ct-time mono">${esc(item.timeLabel)}</span>
          <span class="${ev.isMeet ? 'cal-meet-pill' : 'cal-ev-pill'}">${ev.isMeet ? 'Meet' : 'Event'}</span>
          <button type="button" class="ct-title" onclick="openCalendarEventModal('${esc(ev.id)}')">${esc(ev.summary)}</button>
          ${item.isConflict ? '<span class="cal-conflict-pill">Overlap</span>' : ''}
          ${mUrl ? `<a class="dv-btn primary" href="${esc(safeHref(mUrl))}" target="_blank" rel="noopener noreferrer">Join</a>` : ''}
        </div>`;
      }
      const t = item.raw;
      return `<div class="cal-today-item is-task ${item.isConflict ? 'is-conflict' : ''}">
        <span class="ct-time mono">${esc(item.timeLabel)}</span>
        <span class="cal-task-pill">Task</span>
        <button type="button" class="ct-title" onclick="openDetail('${esc(t.id)}')">${esc(t.title)}</button>
        ${item.isConflict ? '<span class="cal-conflict-pill">Overlap</span>' : ''}
      </div>`;
    }).join('')}</div>` : `<div class="cal-today-empty">Nothing booked yet today. Click <b>+</b> on any date to schedule a task or <b>+ New Event</b> for a meeting.</div>`}
  </div>`;

  wrap.innerHTML = `<div class="dv-head">
    <div class="dv-title">Calendar — ${calMonth.toLocaleDateString('en-US', { month: 'long', year: 'numeric' })}</div>
    <span class="dv-sub num">${calendarEvents.length} event${calendarEvents.length === 1 ? '' : 's'} · ${tasks.length} task${tasks.length === 1 ? '' : 's'}</span>
    <select class="s-select" onchange="selectCalendarSource(this.value)" aria-label="Select Google Calendar">${calOptions}</select>
    ${!window.HubServices?.getAccessToken()
      ? `<button class="dv-btn primary" onclick="connectGoogleFromLocalMode()" title="Connect your Google account to sync Google Calendar events &amp; Google Meets">Connect Google Calendar</button>`
      : `<button class="dv-btn" onclick="syncCalendarEvents(true)" ${isSyncingCalendar ? 'disabled' : ''}>${isSyncingCalendar ? 'Syncing…' : 'Sync Calendar'}</button>`}
    <button class="dv-btn primary" onclick="openNewCalendarEventModal()">+ New Event</button>
    <button class="dv-btn" onclick="openAutoStartModal()" title="Set up PC auto-start &amp; desktop app install">Auto-Start</button>
    <button class="dv-btn" onclick="calShift(-1)">‹</button>
    <button class="dv-btn" onclick="calToday()">Today</button>
    <button class="dv-btn" onclick="calShift(1)">›</button>
  </div>
  ${!window.HubServices?.getAccessToken() ? `<div class="inline-alert info is-local" style="margin-bottom:10px"><span class="ia-badge local">Calendar Offline</span><span class="ia-msg">Connect Google Calendar to fetch live meetings, Google Meets, and booked slots alongside your tasks—so double-booking alerts work automatically.</span><button type="button" class="ia-action-btn primary" onclick="connectGoogleFromLocalMode()">Connect Google</button></div>` : ''}
  ${calendarError ? `<div class="inline-alert is-error" style="margin-bottom:10px"><span class="ia-badge error">Calendar Error</span><span class="ia-msg">${esc(calendarError)}</span><button type="button" class="ia-action-btn danger" onclick="loadCalendarsAndEvents(true)">Retry</button></div>` : ''}
  ${upcomingStripHtml}
  <div class="cal-legend">
    <span><i class="cal-legend-dot" style="background:#1a73e8"></i>Google Calendar events</span>
    <span><i class="cal-legend-dot" style="background:#10b981"></i>Google Meet video calls</span>
    <span><i class="cal-legend-dot" style="background:var(--brand)"></i>Workspace tasks (with scheduled time)</span>
    <span><i class="cal-legend-dot" style="background:#e11d48"></i>Overlapping slot warning</span>
    ${isSyncingCalendar ? '<span>Loading live events…</span>' : ''}
  </div>
  <div class="cal-grid">${cells}</div>
  ${unsched.length ? `<div class="dv-section">No due date (${unsched.length})</div><div class="dv-unsched">${unsched.map((t) => `<button class="cal-chip" onclick="openDetail('${esc(t.id)}')">${esc(t.title)}</button>`).join('')}</div>` : ''}`;
}

function toLocalDateTimeInput(dateObj) {
  const pad = (n) => String(n).padStart(2, '0');
  return `${dateObj.getFullYear()}-${pad(dateObj.getMonth() + 1)}-${pad(dateObj.getDate())}T${pad(dateObj.getHours())}:${pad(dateObj.getMinutes())}`;
}

function populateEventCalendarSelect(activeId) {
  const sel = document.getElementById('evCalendarSelect');
  if (!sel) return;
  const opts = calendarsList.length
    ? calendarsList.filter((c) => c.accessRole === 'owner' || c.accessRole === 'writer' || c.id === activeId)
    : [{ id: 'primary', summary: 'Primary Calendar', primary: true }];
  const list = opts.length ? opts : [{ id: selectedCalendarId || 'primary', summary: 'Selected Calendar' }];
  sel.innerHTML = list.map((c) => `<option value="${esc(c.id)}" ${c.id === (activeId || selectedCalendarId) ? 'selected' : ''}>${esc(c.summary)}${c.primary ? ' (Primary)' : ''}</option>`).join('');
}

function toggleEventAllDay() {
  const allDay = document.getElementById('evAllDay').checked;
  document.getElementById('evDateTimeRow').hidden = allDay;
  document.getElementById('evDateOnlyRow').hidden = !allDay;
}

function openNewCalendarEventModal(prefill = {}) {
  editingCalendarEvent = null;
  document.getElementById('evModalTitle').textContent = 'New Calendar Event';
  document.getElementById('evSaveBtn').textContent = 'Create Event';
  document.getElementById('evDeleteBtn').hidden = true;
  document.getElementById('evLinksRow').hidden = true;
  document.getElementById('evSummary').value = prefill.summary || '';
  document.getElementById('evLocation').value = prefill.location || '';
  document.getElementById('evAttendees').value = prefill.attendees || '';
  document.getElementById('evDescription').value = prefill.description || '';
  populateEventCalendarSelect(selectedCalendarId);
  document.getElementById('evCalendarSelect').disabled = false;

  const isAllDay = Boolean(prefill.allDay);
  document.getElementById('evAllDay').checked = isAllDay;
  toggleEventAllDay();

  const startBase = prefill.startDate ? new Date(`${prefill.startDate}T09:00:00`) : new Date();
  if (!prefill.startDate) {
    startBase.setMinutes(0, 0, 0);
    startBase.setHours(startBase.getHours() + 1);
  }
  const endBase = new Date(startBase.getTime() + 60 * 60 * 1000);

  document.getElementById('evStartDT').value = toLocalDateTimeInput(startBase);
  document.getElementById('evEndDT').value = toLocalDateTimeInput(endBase);
  document.getElementById('evStartDate').value = toISO(startBase);
  document.getElementById('evEndDate').value = toISO(startBase);
  refreshEventSlotConflict();
  showModal('eventOverlay', 'evSummary');
}

function openCalendarEventModal(eventId) {
  const ev = calendarEvents.find((e) => e.id === eventId);
  if (!ev) return;
  editingCalendarEvent = ev;
  document.getElementById('evModalTitle').textContent = 'Edit Calendar Event';
  document.getElementById('evSaveBtn').textContent = 'Save Changes';
  document.getElementById('evDeleteBtn').hidden = false;

  const linksRow = document.getElementById('evLinksRow');
  const openLink = document.getElementById('evOpenLink');
  const meetLink = document.getElementById('evMeetLink');
  if (ev.htmlLink || ev.hangoutLink) {
    linksRow.hidden = false;
    if (ev.htmlLink) { openLink.href = safeHref(ev.htmlLink); openLink.hidden = false; } else openLink.hidden = true;
    if (ev.hangoutLink) { meetLink.href = safeHref(ev.hangoutLink); meetLink.hidden = false; } else meetLink.hidden = true;
  } else {
    linksRow.hidden = true;
  }

  document.getElementById('evSummary').value = ev.summary === '(Untitled event)' ? '' : (ev.summary || '');
  document.getElementById('evLocation').value = ev.location || '';
  document.getElementById('evAttendees').value = (ev.attendees || []).map((a) => a.email).join(', ');
  document.getElementById('evDescription').value = ev.description || '';
  populateEventCalendarSelect(ev.calendarId || selectedCalendarId);
  document.getElementById('evCalendarSelect').disabled = true;

  document.getElementById('evAllDay').checked = Boolean(ev.allDay);
  toggleEventAllDay();

  if (ev.allDay) {
    const startStr = String(ev.start).slice(0, 10);
    const endExcl = String(ev.end || startStr).slice(0, 10);
    const endIncl = new Date(`${endExcl}T00:00:00`);
    endIncl.setDate(endIncl.getDate() - 1);
    document.getElementById('evStartDate').value = startStr;
    document.getElementById('evEndDate').value = endIncl >= new Date(`${startStr}T00:00:00`) ? toISO(endIncl) : startStr;
    const fb = new Date(`${startStr}T09:00:00`);
    document.getElementById('evStartDT').value = toLocalDateTimeInput(fb);
    document.getElementById('evEndDT').value = toLocalDateTimeInput(new Date(fb.getTime() + 3600000));
  } else {
    const s = new Date(ev.start);
    const e = ev.end ? new Date(ev.end) : new Date(s.getTime() + 3600000);
    document.getElementById('evStartDT').value = Number.isNaN(s.getTime()) ? toLocalDateTimeInput(new Date()) : toLocalDateTimeInput(s);
    document.getElementById('evEndDT').value = Number.isNaN(e.getTime()) ? toLocalDateTimeInput(new Date(Date.now() + 3600000)) : toLocalDateTimeInput(e);
    document.getElementById('evStartDate').value = Number.isNaN(s.getTime()) ? todayStr() : toISO(s);
    document.getElementById('evEndDate').value = Number.isNaN(s.getTime()) ? todayStr() : toISO(s);
  }
  refreshEventSlotConflict();
  showModal('eventOverlay', 'evSummary');
}

async function saveCalendarEventForm() {
  if (!window.HubServices?.getAccessToken()) {
    await connectGoogleFromLocalMode();
    if (!window.HubServices?.getAccessToken()) return;
  }
  const summary = document.getElementById('evSummary').value.trim();
  if (!summary) { showNotice('Enter a title for the calendar event.'); return; }
  const allDay = document.getElementById('evAllDay').checked;
  const calendarId = document.getElementById('evCalendarSelect').value || selectedCalendarId || 'primary';
  const location = document.getElementById('evLocation').value.trim();
  const description = document.getElementById('evDescription').value.trim();
  const attendees = document.getElementById('evAttendees').value
    .split(',')
    .map((x) => x.trim())
    .filter(Boolean);

  let start = '';
  let end = '';
  if (allDay) {
    start = document.getElementById('evStartDate').value;
    const endRaw = document.getElementById('evEndDate').value || start;
    if (!start) { showNotice('Choose a start date.'); return; }
    // Convert inclusive end date from UI to exclusive end.date for Google Calendar API
    const endDt = new Date(`${endRaw < start ? start : endRaw}T00:00:00Z`);
    endDt.setUTCDate(endDt.getUTCDate() + 1);
    end = endDt.toISOString().slice(0, 10);
  } else {
    const sVal = document.getElementById('evStartDT').value;
    const eVal = document.getElementById('evEndDT').value;
    if (!sVal) { showNotice('Choose a start date and time.'); return; }
    const sDate = new Date(sVal);
    const eDate = eVal ? new Date(eVal) : new Date(sDate.getTime() + 60 * 60 * 1000);
    if (Number.isNaN(sDate.getTime())) { showNotice('Invalid start time.'); return; }
    start = sDate.toISOString();
    end = (Number.isNaN(eDate.getTime()) || eDate <= sDate ? new Date(sDate.getTime() + 30 * 60 * 1000) : eDate).toISOString();
  }

  const isEdit = Boolean(editingCalendarEvent?.id);
  const evConflicts = !allDay ? (() => {
    const sDate = new Date(start);
    if (Number.isNaN(sDate.getTime())) return [];
    const eDate = new Date(end);
    const pad = (n) => String(n).padStart(2, '0');
    const dStr = `${sDate.getFullYear()}-${pad(sDate.getMonth() + 1)}-${pad(sDate.getDate())}`;
    const tStr = `${pad(sDate.getHours())}:${pad(sDate.getMinutes())}`;
    const durMin = Math.max(15, Math.round((eDate - sDate) / 60000) || 60);
    return findSlotConflicts({ date: dStr, startTime: tStr, durationMin: durMin, excludeEventId: editingCalendarEvent?.id || null }).timedConflicts;
  })() : [];
  const conflictNotice = evConflicts.length
    ? `\n\n⚠ Time-slot conflict detected with:\n${evConflicts.map((c) => `• ${c.label} (${c.timeText})`).join('\n')}`
    : '';
  const confirmed = await showConfirm(
    evConflicts.length ? 'Slot already booked — save anyway?' : (isEdit ? 'Update Google Calendar event?' : 'Create Google Calendar event?'),
    (isEdit
      ? `Save changes to "${summary}" on your Google Calendar?`
      : `Add "${summary}" to your Google Calendar${attendees.length ? ` and invite ${attendees.length} attendee(s)` : ''}?`) + conflictNotice,
    evConflicts.length ? 'Book Anyway' : (isEdit ? 'Update Event' : 'Create Event')
  );
  if (!confirmed) return;

  const saveBtn = document.getElementById('evSaveBtn');
  if (saveBtn) saveBtn.disabled = true;
  try {
    const payload = {
      calendarId,
      summary,
      description,
      location,
      allDay,
      start,
      end,
      attendees,
      timeZone: Intl.DateTimeFormat().resolvedOptions().timeZone || '',
    };
    if (isEdit) {
      await window.HubServices.updateCalendarEvent({ ...payload, eventId: editingCalendarEvent.id });
      toast('Calendar event updated');
    } else {
      await window.HubServices.createCalendarEvent(payload);
      toast('Calendar event created');
    }
    closeModal('eventOverlay');
    await syncCalendarEvents(false);
  } catch (err) {
    if (err.status === 401) {
      closeModal('eventOverlay');
      handleUnauthorized('Google Calendar access expired. Please sign in again.');
      return;
    }
    showNotice(err.message || 'Could not save calendar event.', 'Google Calendar Error');
  } finally {
    if (saveBtn) saveBtn.disabled = false;
  }
}

function confirmDeleteCalendarEvent() {
  if (!editingCalendarEvent?.id) return;
  const targetEvent = { ...editingCalendarEvent };
  const title = targetEvent.summary || 'this event';
  openDeleteModal(
    'Delete Google Calendar event?',
    `Permanently remove "${title}" from your Google Calendar? This action cannot be undone.`,
    async () => {
      const delBtn = document.getElementById('evDeleteBtn');
      if (delBtn) delBtn.disabled = true;
      try {
        await window.HubServices.deleteCalendarEvent({
          calendarId: targetEvent.calendarId || selectedCalendarId || 'primary',
          eventId: targetEvent.id,
        });
        closeModal('eventOverlay');
        toast('Calendar event deleted');
        await syncCalendarEvents(false);
      } catch (err) {
        if (err.status === 401) {
          closeModal('eventOverlay');
          handleUnauthorized('Google Calendar access expired. Please sign in again.');
          return;
        }
        showNotice(err.message || 'Could not delete calendar event.', 'Google Calendar Error');
      } finally {
        if (delBtn) delBtn.disabled = false;
      }
    }
  );
}

function scheduleCurrentTaskOnCalendar() {
  const t = findTask(currentDetailId);
  if (!t) return;
  closeModal('detailOverlay');
  openNewCalendarEventModal({
    summary: `[${t.client}] ${t.title}`,
    description: t.notes || '',
    startDate: t.due || todayStr(),
    allDay: false,
  });
}

function ganttSetZoom(w) { ganttZoom = w; renderGantt(); }
function renderGantt() {
  const tasks = filteredTasks();
  const wrap = document.getElementById('ganttWrap');
  if (!tasks.length) {
    wrap.innerHTML = '<div class="dv-empty"><h3>No timeline tasks</h3><p>Add tasks with due dates to plot them across the timeline.</p></div>';
    return;
  }
  const DAY = 86400000;
  const rows = tasks.map((t) => {
    const due = parseISO(t.due);
    const start = parseISO(t.started) || parseISO(t.created);
    let a = start || due || new Date();
    let b = due || start || a;
    if (a > b) { const tmp = a; a = b; b = tmp; }
    return { t, a, b };
  });
  const min = new Date(Math.min(...rows.map((r) => r.a.getTime())) - 2 * DAY);
  const max = new Date(Math.max(...rows.map((r) => r.b.getTime())) + 3 * DAY);
  min.setHours(0, 0, 0, 0);
  max.setHours(0, 0, 0, 0);
  const total = Math.min(180, Math.max(14, Math.round((max - min) / DAY)));
  const monthSpans = {};
  for (let i = 0; i < total; i++) {
    const d = new Date(min.getTime() + i * DAY);
    const k = `${d.getFullYear()}-${d.getMonth()}`;
    monthSpans[k] = (monthSpans[k] || 0) + 1;
  }
  const months = Object.entries(monthSpans).map(([k, count]) => {
    const [y, m] = k.split('-').map(Number);
    return `<div class="gantt-month" style="min-width:${count * ganttZoom}px">${new Date(y, m, 1).toLocaleDateString('en-US', { month: 'short', year: 'numeric' })}</div>`;
  }).join('');
  const dayCells = Array.from({ length: total }, (_, i) => {
    const d = new Date(min.getTime() + i * DAY);
    const wk = d.getDay() === 0 || d.getDay() === 6;
    const isToday = toISO(d) === toISO(new Date());
    return `<div class="gantt-day ${wk ? 'weekend' : ''} ${isToday ? 'today' : ''}" style="width:${ganttZoom}px;min-width:${ganttZoom}px">${d.getDate()}</div>`;
  }).join('');
  const body = rows.map(({ t, a, b }) => {
    const left = Math.max(0, Math.round((a - min) / DAY));
    const span = Math.max(1, Math.round((b - a) / DAY) + 1);
    const cells = Array.from({ length: total }, (_, i) => {
      const d = new Date(min.getTime() + i * DAY);
      return `<div class="gantt-cell ${d.getDay() === 0 || d.getDay() === 6 ? 'weekend' : ''}" style="width:${ganttZoom}px;min-width:${ganttZoom}px"></div>`;
    }).join('');
    return `<div class="gantt-row"><div class="gantt-task" onclick="openDetail('${esc(t.id)}')"><b>${esc(t.title)}</b><small>${esc(t.client)} · ${esc(t.due || 'no due')}</small></div><div class="gantt-track" style="width:${total * ganttZoom}px">${cells}<div class="gantt-bar" style="left:${left * ganttZoom}px;width:${Math.max(ganttZoom, span * ganttZoom - 2)}px;background:${statusColor(t.status)}" onclick="openDetail('${esc(t.id)}')">${esc(shortDate(toISO(a)))}</div></div></div>`;
  }).join('');
  wrap.innerHTML = `<div class="dv-head"><div class="dv-title">Gantt Timeline</div><button class="dv-btn ${ganttZoom === 28 ? 'active' : ''}" onclick="ganttSetZoom(28)">Day</button><button class="dv-btn ${ganttZoom === 14 ? 'active' : ''}" onclick="ganttSetZoom(14)">Compact</button></div><div class="gantt-scroll"><div class="gantt-head"><div class="gantt-label-col">Task / Client</div><div><div class="gantt-months" style="width:${total * ganttZoom}px">${months}</div><div class="gantt-days" style="width:${total * ganttZoom}px">${dayCells}</div></div></div>${body}</div>`;
}

function tableSortBy(key) {
  tableSort = { key, dir: tableSort.key === key && tableSort.dir === 'asc' ? 'desc' : 'asc' };
  renderTable();
}
function renderTable() {
  const tasks = filteredTasks().slice();
  const wrap = document.getElementById('tableWrap');
  const { key, dir } = tableSort;
  if (key !== 'manual') {
    const rank = { urgent: 0, high: 1, normal: 2, low: 3 };
    tasks.sort((a, b) => {
      let va = a[key]; let vb = b[key];
      if (key === 'priority') { va = rank[(va || 'normal').toLowerCase()] ?? 9; vb = rank[(vb || 'normal').toLowerCase()] ?? 9; }
      else if (key === 'status') { va = statusLabel(va); vb = statusLabel(vb); }
      else if (key === 'due' || key === 'created') { va = parseISO(va)?.getTime() ?? 8640000000000000; vb = parseISO(vb)?.getTime() ?? 8640000000000000; }
      else { va = String(va || '').toLowerCase(); vb = String(vb || '').toLowerCase(); }
      return (va < vb ? -1 : va > vb ? 1 : 0) * (dir === 'asc' ? 1 : -1);
    });
  }
  const cols = [['id', 'ID'], ['client', 'Client'], ['title', 'Title'], ['status', 'Status'], ['priority', 'Priority'], ['due', 'Due'], ['created', 'Created'], ['notes', 'Notes']];
  if (!tasks.length) { wrap.innerHTML = '<div class="dv-empty">No tasks match the current filter.</div>'; return; }
  const allChecked = tasks.length > 0 && tasks.every((t) => selectedTaskIds.has(t.id));
  wrap.innerHTML = `<div class="dv-head"><div class="dv-title">Table</div><span class="dv-sub num">${tasks.length} tasks${key === 'manual' ? ' · manual order' : ''}</span></div>
  <table><thead><tr><th style="width:26px" aria-label="Reorder"></th><th style="width:36px"><input type="checkbox" class="card-check" ${allChecked ? 'checked' : ''} onchange="toggleSelectAllVisible(this.checked)" aria-label="Select all visible tasks"></th>${cols.map(([k, lbl]) => `<th class="sortable ${key === k ? 'sorted' : ''}" onclick="tableSortBy('${k}')">${lbl}<span class="arrow">${key === k ? (dir === 'asc' ? '▲' : '▼') : '↕'}</span></th>`).join('')}<th>Time / Subtasks</th></tr></thead>
  <tbody>${tasks.map((t) => {
    const pri = (t.priority || 'normal').toLowerCase();
    const sel = selectedTaskIds.has(t.id);
    const foc = focusedTaskId === t.id;
    const sub = getTaskSubtaskStats(t);
    const mins = getTaskLoggedMinutes(t);
    const isTiming = STORE?.activeTimer?.taskId === t.id;
    return `<tr class="${sel ? 'row-selected' : ''}${foc ? ' kb-focused' : ''}${t.aiTouched ? ' ai-touched' : ''}" data-task-id="${esc(t.id)}" draggable="true" ondragstart="onTaskRowDragStart(event,'${esc(t.id)}')" ondragover="onTaskRowDragOver(event,'${esc(t.id)}')" ondragleave="onTaskRowDragLeave(event)" ondrop="onTaskRowDrop(event,'${esc(t.id)}',true)" ondragend="onTaskRowDragEnd()" onclick="focusedTaskId='${esc(t.id)}';openDetail('${esc(t.id)}')">
      <td class="row-grip-cell" onclick="event.stopPropagation()"><span class="row-drag-grip" title="Drag to reorder task">⋮⋮</span></td>
      <td onclick="event.stopPropagation()"><input type="checkbox" class="card-check" ${sel ? 'checked' : ''} onchange="toggleTaskSelect('${esc(t.id)}', event)" aria-label="Select task ${esc(t.id)}"></td>
      <td class="mono" style="color:var(--muted)">${esc(t.id)}</td>
      <td>${esc(t.client)}</td>
      <td class="title-cell"><b>${esc(t.title)}</b> ${taskAiChipHtml(t)}${t.blocker ? `<small>Blocked: ${esc(t.blocker)}</small>` : ''}</td>
      <td onclick="event.stopPropagation()"><select class="inline-status-sel" style="border-left:3px solid ${statusColor(t.status)}" onchange="moveTask('${esc(t.id)}',this.value)" aria-label="Change status for ${esc(t.title)}">${buildStatusOptionsHtml(t.status)}</select></td>
      <td class="pri-text-${esc(pri)}">${esc(pri)}</td>
      <td class="mono">${esc(shortDate(t.due))}</td>
      <td class="mono" style="color:var(--muted)">${esc((t.created || '—').slice(0, 10))}</td>
      <td style="color:var(--muted);max-width:220px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap">${t.notes ? linkifySafeHtml(String(t.notes).slice(0, 120)) : '—'}</td>
      <td class="mono" style="white-space:nowrap" onclick="event.stopPropagation()"><button type="button" class="cb-chip cb-sub${sub.total > 0 && sub.done === sub.total ? ' done' : ''}" onclick="focusedTaskId='${esc(t.id)}';openSubtaskTreeModal('${esc(t.id)}')" title="Open Waterfall Subtask Tree (W)">${sub.total > 0 ? `⑃ ${sub.done}/${sub.total}` : '⑃ Tree'}</button> ${isTiming ? `<span class="cb-chip cb-time live" data-live-task="${esc(t.id)}">● ${formatElapsedMs(Date.now() - Date.parse(STORE.activeTimer.startedAt))}</span>` : (mins > 0 ? `<span class="cb-chip cb-time">${esc(formatMinutes(mins))}</span>` : '')}</td>
    </tr>`;
  }).join('')}</tbody></table>`;
}

// ---------------------------------------------------------------- Email Activity View

function setEmailFilter(f) { emailFilter = f; renderActivity(); }
function setEmailGroupMode(m) { emailGroupMode = m; renderActivity(); }
function toggleEmailExpand(id) {
  if (expandedEmailIds.has(id)) expandedEmailIds.delete(id);
  else expandedEmailIds.add(id);
  renderActivity();
}

function renderEmailRowHtml(m) {
  const expanded = expandedEmailIds.has(m.messageId);
  const urgClass = `urg-${esc(m.urgency || 'normal')}`;
  const urgLabel = m.urgency === 'high' ? 'Urgent' : m.urgency === 'low' ? 'Low' : 'Normal';
  const actions = Array.isArray(m.actionItems) ? m.actionItems : [];
  const dStr = m.date ? new Date(m.date).toLocaleString('en-US', { month: 'short', day: 'numeric', hour: '2-digit', minute: '2-digit' }) : '';

  return `<article class="email-row ${m.unread ? 'unread' : ''}">
    <div class="email-row-head" onclick="toggleEmailExpand('${esc(m.messageId)}')">
      <div style="min-width:0;flex:1">
        <div class="email-meta">
          ${newEmailIds.has(m.messageId) ? '<span class="new-tag">NEW</span>' : ''}
          <span>${esc(m.clientSlug === 'unassigned' ? 'Unassigned' : m.clientSlug)}</span>
          <span>·</span>
          <span>${esc(m.fromName || m.fromEmail)}</span>
          <span>·</span>
          <span class="${urgClass}">${urgLabel}</span>
          ${m.unread ? `<span>·</span><span class="unread-label">Unread</span>` : ''}
          ${m.needsReply ? `<span>·</span><span class="urg-high">Needs reply</span>` : ''}
        </div>
        <div class="email-subject">${esc(m.subject)}</div>
      </div>
      <span class="email-date">${esc(dStr)}</span>
    </div>
    <div class="email-summary">${esc(m.summary || m.snippet || 'No summary yet.')}</div>
    ${(expanded || actions.length <= 2) && actions.length ? `<ul class="email-actions-list">${actions.map((a) => `<li>${esc(a)}</li>`).join('')}</ul>` : ''}
    <div class="email-row-foot">
      ${(() => {
        const linked = (STORE.tasks || []).find((tk) => tk.sourceEmailId === m.messageId);
        return linked
          ? `<button class="dv-btn" type="button" onclick="openDetail('${esc(linked.id)}')" title="Open task created from this email">Task Linked ✓</button>`
          : `<button class="dv-btn primary" type="button" onclick="quickCreateTaskFromEmail('${esc(m.messageId)}')" title="Instantly create a task with subtasks from this email (Undo available)">1-Click → Task</button>`;
      })()}
      <button class="dv-btn" onclick="createTaskFromEmail('${esc(m.messageId)}')">Edit &amp; Add Task</button>
      <button class="dv-btn" onclick="openRuleModalForEmail('${esc(m.fromEmail)}')">${m.clientSlug === 'unassigned' ? 'Assign Client Rule' : 'Change Client'}</button>
      <a class="dv-btn" href="${esc(safeHref(m.gmailUrl))}" target="_blank" rel="noopener noreferrer">Open in Gmail</a>
      <button class="dv-btn danger" type="button" onclick="removeEmailFromDashboard('${esc(m.messageId)}')" title="Hold 3s to remove from dashboard (your Gmail inbox stays untouched)">Remove Email</button>
      ${expanded ? `<span style="font-size:11.5px;color:var(--muted)" class="mono">${esc(m.fromEmail)}</span>` : ''}
    </div>
  </article>`;
}

function renderActivity() {
  const wrap = document.getElementById('activityWrap');
  const stats = getEmailStats();
  let items = (STORE.emailSummaries || []).slice();
  if (activeClient !== 'all') items = items.filter((m) => m.clientSlug === activeClient);
  if (emailFilter === 'unread') items = items.filter((m) => m.unread);
  else if (emailFilter === 'urgent') items = items.filter((m) => m.urgency === 'high');
  else if (emailFilter === 'reply') items = items.filter((m) => m.needsReply);
  else if (emailFilter === 'unassigned') items = items.filter((m) => m.clientSlug === 'unassigned');

  let bodyHtml = '';
  if (isSyncingGmail && items.length === 0) {
    bodyHtml = `<div class="panel-box"><div class="skeleton-line" style="width:65%;margin-bottom:10px"></div><div class="skeleton-line" style="width:45%;margin-bottom:10px"></div><div class="skeleton-line" style="width:80%"></div></div>`;
  } else if (items.length === 0) {
    bodyHtml = `<div class="dv-empty">
      <h3>No matching emails</h3>
      <p>${STORE.emailRules.length === 0 ? 'Add exact client email addresses or @domain rules in Settings so startup sync knows which emails to track and summarize.' : 'Try changing the filter or click Sync Email to check Gmail for newer messages.'}</p>
      <div style="display:flex;gap:8px;justify-content:center">
        <button class="dv-btn primary" onclick="runStartupGmailSync(true)">Sync Email</button>
        <button class="dv-btn" onclick="setView('settings')">Manage Email Rules</button>
      </div>
    </div>`;
  } else if (emailGroupMode === 'client') {
    const groups = new Map();
    items.forEach((m) => {
      const k = m.clientSlug || 'unassigned';
      if (!groups.has(k)) groups.set(k, []);
      groups.get(k).push(m);
    });
    bodyHtml = Array.from(groups.entries()).sort((a, b) => a[0].localeCompare(b[0])).map(([slug, list]) => {
      const unreadN = list.filter((x) => x.unread).length;
      return `<section class="client-group">
        <div class="client-group-head">
          <h3>${esc(slug === 'unassigned' ? 'Unassigned Senders' : slug)}</h3>
          <span>${unreadN} unread · ${list.length} total</span>
        </div>
        <div class="email-list">${list.map(renderEmailRowHtml).join('')}</div>
      </section>`;
    }).join('');
  } else {
    bodyHtml = `<div class="email-list">${items.map(renderEmailRowHtml).join('')}</div>`;
  }

  const dismissedCount = (STORE.settings.dismissedEmailIds || []).length;

  wrap.innerHTML = `<div class="dv-head">
    <div class="dv-title">Email Activity${activeClient !== 'all' ? ` · ${esc(activeClient)}` : ''}</div>
    <div class="seg-bar">
      <button class="seg-btn ${emailFilter === 'all' ? 'active' : ''}" onclick="setEmailFilter('all')">All (${stats.total})</button>
      <button class="seg-btn ${emailFilter === 'unread' ? 'active' : ''}" onclick="setEmailFilter('unread')">Unread (${stats.unread})</button>
      <button class="seg-btn ${emailFilter === 'urgent' ? 'active' : ''}" onclick="setEmailFilter('urgent')">Urgent (${stats.urgent})</button>
      <button class="seg-btn ${emailFilter === 'reply' ? 'active' : ''}" onclick="setEmailFilter('reply')">Needs Reply (${stats.needsReply})</button>
      <button class="seg-btn ${emailFilter === 'unassigned' ? 'active' : ''}" onclick="setEmailFilter('unassigned')">Unassigned (${stats.unassigned})</button>
    </div>
    <div class="seg-bar">
      <button class="seg-btn ${emailGroupMode === 'client' ? 'active' : ''}" onclick="setEmailGroupMode('client')">By Client</button>
      <button class="seg-btn ${emailGroupMode === 'time' ? 'active' : ''}" onclick="setEmailGroupMode('time')">Timeline</button>
    </div>
    ${dismissedCount > 0 ? `<button class="dv-btn" type="button" onclick="restoreDismissedEmails()" title="Allow previously removed emails to appear again on next sync">Restore Removed (${dismissedCount})</button>` : ''}
    ${items.length > 0 ? `<button class="dv-btn danger" type="button" onclick="clearDisplayedEmails()" title="Hold 3s to remove all currently shown emails from the dashboard">Remove Shown</button>` : ''}
    <button class="dv-btn primary" onclick="runStartupGmailSync(true)" ${isSyncingGmail ? 'disabled' : ''}>${isSyncingGmail ? 'Syncing…' : 'Sync Email'}</button>
  </div>
  ${gmailError ? `<div class="inline-alert" style="margin-bottom:14px"><span>Gmail: ${esc(gmailError)}</span><button onclick="runStartupGmailSync(true)">Retry</button></div>` : ''}
  ${aiError ? `<div class="inline-alert ${aiConfigured === false ? 'info' : ''}" style="margin-bottom:14px"><span>AI Summary: ${esc(aiError)}</span><button onclick="retryAiSummaries()">${aiConfigured === false ? 'Check Again' : 'Retry Summary'}</button></div>` : ''}
  ${bodyHtml}`;
}

function removeEmailFromDashboard(messageId) {
  const m = (STORE?.emailSummaries || []).find((x) => x.messageId === messageId);
  if (!m) return;
  const snap = JSON.parse(JSON.stringify(m));
  const exec = (bucket) => {
    const dismissed = new Set(STORE.settings.dismissedEmailIds || []);
    dismissed.add(messageId);
    STORE.settings.dismissedEmailIds = Array.from(dismissed).slice(-500);
    STORE.emailSummaries = (STORE.emailSummaries || []).filter((x) => x.messageId !== messageId);
    newEmailIds.delete(messageId);
    expandedEmailIds.delete(messageId);
    const vId = moveToVault(bucket, { itemType: 'email', label: snap.subject || '(No subject)', clientSlug: snap.clientSlug || 'unassigned', payload: snap });
    logActivity('email', `${bucket === 'archive' ? 'Archived' : 'Trashed'} email "${snap.subject || messageId}"`, snap.clientSlug || '');
    persistLocal({ triggerAutoSync: true });
    pushUndo(`${bucket === 'archive' ? 'Archive' : 'Trash'} email "${snap.subject || 'email'}"`, () => {
      removeVaultEntrySilent(bucket, vId);
      const d = new Set(STORE.settings.dismissedEmailIds || []);
      d.delete(messageId);
      STORE.settings.dismissedEmailIds = Array.from(d);
      if (!(STORE.emailSummaries || []).some((x) => x.messageId === snap.messageId)) STORE.emailSummaries.unshift(JSON.parse(JSON.stringify(snap)));
      persistLocal({ triggerAutoSync: true });
      renderAllUI();
    });
    renderAllUI();
    toast(bucket === 'archive' ? 'Email archived (Gmail untouched)' : 'Email moved to Trash for 30 days', { undo: true });
  };
  openDeleteModal(
    'Archive or trash email?',
    `Save "${m.subject || '(No subject)'}" to Archive, or hold to move it to Trash for 30 days. Your Gmail inbox is read-only and stays untouched.`,
    () => exec('trash'),
    { onArchive: () => exec('archive'), archiveLabel: 'Archive Email', holdLabel: 'Hold to Trash' }
  );
}

function clearDisplayedEmails() {
  let items = (STORE?.emailSummaries || []).slice();
  if (activeClient !== 'all') items = items.filter((m) => m.clientSlug === activeClient);
  if (emailFilter === 'unread') items = items.filter((m) => m.unread);
  else if (emailFilter === 'urgent') items = items.filter((m) => m.urgency === 'high');
  else if (emailFilter === 'reply') items = items.filter((m) => m.needsReply);
  else if (emailFilter === 'unassigned') items = items.filter((m) => m.clientSlug === 'unassigned');
  if (!items.length) return;
  const snaps = JSON.parse(JSON.stringify(items));
  const ids = new Set(items.map((x) => x.messageId));
  const exec = (bucket) => {
    const dismissed = new Set(STORE.settings.dismissedEmailIds || []);
    const vIds = [];
    snaps.forEach((snap) => {
      dismissed.add(snap.messageId);
      newEmailIds.delete(snap.messageId);
      expandedEmailIds.delete(snap.messageId);
      vIds.push(moveToVault(bucket, { itemType: 'email', label: snap.subject || '(No subject)', clientSlug: snap.clientSlug || 'unassigned', payload: snap }));
    });
    STORE.settings.dismissedEmailIds = Array.from(dismissed).slice(-500);
    STORE.emailSummaries = (STORE.emailSummaries || []).filter((x) => !ids.has(x.messageId));
    logActivity('email', `${bucket === 'archive' ? 'Archived' : 'Trashed'} ${snaps.length} emails`);
    persistLocal({ triggerAutoSync: true });
    pushUndo(`${bucket === 'archive' ? 'Archive' : 'Trash'} ${snaps.length} emails`, () => {
      vIds.forEach((vid) => removeVaultEntrySilent(bucket, vid));
      const d = new Set(STORE.settings.dismissedEmailIds || []);
      snaps.forEach((snap) => {
        d.delete(snap.messageId);
        if (!(STORE.emailSummaries || []).some((x) => x.messageId === snap.messageId)) STORE.emailSummaries.unshift(JSON.parse(JSON.stringify(snap)));
      });
      STORE.settings.dismissedEmailIds = Array.from(d);
      persistLocal({ triggerAutoSync: true });
      renderAllUI();
    });
    renderAllUI();
    toast(bucket === 'archive' ? `Archived ${snaps.length} emails` : `Moved ${snaps.length} emails to Trash (30 days)`, { undo: true });
  };
  openDeleteModal(
    `Archive or trash ${items.length} email${items.length === 1 ? '' : 's'}?`,
    `Archive ${items.length} displayed email${items.length === 1 ? '' : 's'}, or hold to move them to Trash for 30 days. Your Gmail inbox stays read-only and untouched.`,
    () => exec('trash'),
    { onArchive: () => exec('archive'), archiveLabel: `Archive ${items.length}`, holdLabel: 'Hold to Trash' }
  );
}

function restoreDismissedEmails() {
  const n = (STORE?.settings?.dismissedEmailIds || []).length;
  STORE.settings.dismissedEmailIds = [];
  persistLocal({ triggerAutoSync: true });
  renderAllUI();
  toast(n ? `Restored ${n} removed email ID${n === 1 ? '' : 's'} — click Sync Email to reload` : 'No removed emails to restore');
}

function createTaskFromEmail(messageId) {
  const m = STORE.emailSummaries.find((x) => x.messageId === messageId);
  if (!m) return;
  openAddTask(m.clientSlug !== 'unassigned' ? m.clientSlug : null, todayStr());
  document.getElementById('aTitle').value = m.subject || '';
  document.getElementById('aPriority').value = m.urgency === 'high' ? 'high' : m.urgency === 'low' ? 'low' : 'normal';
  const notesLines = [
    `From: ${m.fromName || m.fromEmail} <${m.fromEmail}>`,
    m.summary ? `\nSummary: ${m.summary}` : '',
    (m.actionItems || []).length ? `\nAction Items:\n- ${m.actionItems.join('\n- ')}` : '',
    m.gmailUrl ? `\nGmail: ${m.gmailUrl}` : '',
  ].filter(Boolean).join('\n');
  document.getElementById('aNotes').value = notesLines;
  document.getElementById('aSourceEmailId').value = m.messageId;
}

function openRuleModalForEmail(fromEmail) {
  document.getElementById('rlType').value = 'email';
  document.getElementById('rlPattern').value = fromEmail || '';
  document.getElementById('rlClient').value = activeClient !== 'all' ? activeClient : '';
  document.getElementById('rlLabel').value = '';
  showModal('ruleOverlay', 'rlClient');
}

function upsertEmailRule({ type, pattern, clientSlug, label }) {
  const normType = type === 'domain' ? 'domain' : 'email';
  const normPat = String(pattern || '').trim().toLowerCase();
  const existing = STORE.emailRules.find((r) => r.type === normType && String(r.pattern || '').trim().toLowerCase() === normPat);
  if (existing) {
    existing.clientSlug = clientSlug;
    if (label) existing.label = label;
    existing.enabled = true;
    return existing;
  }
  const created = {
    id: `r-${Date.now().toString(36)}`,
    type: normType,
    pattern: normPat,
    clientSlug,
    label,
    enabled: true,
    createdAt: new Date().toISOString(),
  };
  STORE.emailRules.unshift(created);
  return created;
}

function submitQuickRule() {
  const type = document.getElementById('rlType').value === 'domain' ? 'domain' : 'email';
  let pattern = document.getElementById('rlPattern').value.trim().toLowerCase();
  const clientSlug = sanitizeSlug(document.getElementById('rlClient').value);
  const label = document.getElementById('rlLabel').value.trim();
  if (!pattern) { showNotice('Enter an email address or domain.'); return; }
  if (!clientSlug) { showNotice('Enter a client name (slug).'); return; }
  if (type === 'domain' && !pattern.startsWith('@')) pattern = `@${pattern.replace(/^@+/, '')}`;
  upsertEmailRule({ type, pattern, clientSlug, label });
  ensureClientExists(clientSlug);
  reclassifyEmailsByRules();
  logActivity('rule', `Mapped ${type} rule ${pattern} → ${clientSlug}`, clientSlug);
  persistLocal({ triggerAutoSync: true });
  closeModal('ruleOverlay');
  renderAllUI();
  toast(`Mapped ${pattern} to ${clientSlug}`);
}

// ---------------------------------------------------------------- Updates & Reports View

function setReportClient(val) { reportClient = String(val || 'all'); renderUpdates(); }
function setReportRange(val) { reportRange = String(val || '7d'); renderUpdates(); }
function setReportFormat(val) { reportFormat = val === 'md' ? 'md' : 'email'; renderUpdates(); }
function toggleReportOpt(k, checked) { reportOpts[k] = Boolean(checked); renderUpdates(); }

function getReportCutoffMs(rangeKey) {
  const now = Date.now();
  if (rangeKey === 'today') {
    const d = new Date();
    d.setHours(0, 0, 0, 0);
    return d.getTime();
  }
  if (rangeKey === '7d') return now - 7 * 86400000;
  if (rangeKey === '30d') return now - 30 * 86400000;
  return 0;
}

function buildClientStatusReport() {
  const clients = clientNames();
  if (reportClient !== 'all' && !clients.includes(reportClient)) reportClient = 'all';
  const cutoff = getReportCutoffMs(reportRange);
  const rangeLabel = reportRange === 'today' ? 'Today' : reportRange === '7d' ? 'Last 7 days' : reportRange === '30d' ? 'Last 30 days' : 'All time';
  const targetLabel = reportClient === 'all' ? 'All Clients' : reportClient;
  const scopedTasks = (STORE?.tasks || []).filter((t) => reportClient === 'all' || t.client === reportClient);

  const inRange = (iso) => {
    if (!cutoff) return true;
    const ts = Date.parse(iso || '');
    return Number.isNaN(ts) ? false : ts >= cutoff;
  };

  const doneTasks = scopedTasks.filter((t) => t.status === 'done' && (!cutoff || inRange(t.done || t.created)));
  const activeTasks = scopedTasks.filter((t) => t.status !== 'done' && !t.blocker);
  const blockedTasks = scopedTasks.filter((t) => Boolean((t.blocker || '').trim()) || t.status === 'blocked');

  let totalMinutes = 0;
  let totalSubDone = 0;
  let totalSubAll = 0;
  const perClientMins = {};
  scopedTasks.forEach((t) => {
    ensureTaskExtras(t);
    const sub = getTaskSubtaskStats(t);
    totalSubDone += sub.done;
    totalSubAll += sub.total;
    t.timeLogs.forEach((l) => {
      if (!cutoff || inRange(l.at)) {
        const m = Number(l.minutes) || 0;
        totalMinutes += m;
        perClientMins[t.client] = (perClientMins[t.client] || 0) + m;
      }
    });
  });

  const upcomingMeetings = (calendarEvents || []).filter((ev) => {
    const startTs = Date.parse(ev.start?.dateTime || ev.start?.date || '');
    if (Number.isNaN(startTs) || startTs < Date.now() - 3600000) return false;
    if (startTs > Date.now() + 7 * 86400000) return false;
    if (reportClient === 'all') return true;
    return `${ev.summary || ''} ${ev.description || ''}`.toLowerCase().includes(reportClient.toLowerCase());
  }).slice(0, 6);

  const fmtTaskLineEmail = (t) => {
    const sub = getTaskSubtaskStats(t);
    const mins = (t.timeLogs || []).filter((l) => !cutoff || inRange(l.at)).reduce((a, l) => a + (Number(l.minutes) || 0), 0);
    const parts = [];
    if (reportClient === 'all') parts.push(`[${t.client}]`);
    parts.push(t.title);
    const extras = [];
    if (reportOpts.subtasks && sub.total > 0) extras.push(`subtasks ${sub.done}/${sub.total}`);
    if (reportOpts.time && mins > 0) extras.push(formatMinutes(mins));
    if (t.blocker) extras.push(`blocker: ${t.blocker}`);
    if (t.due) extras.push(`due ${shortDate(t.due)}`);
    return `- ${parts.join(' ')}${extras.length ? ` (${extras.join(', ')})` : ''}`;
  };

  const todayStr = new Date().toLocaleDateString('en-US', { month: 'short', day: 'numeric', year: 'numeric' });
  const subject = `Status Update — ${targetLabel} (${rangeLabel}, ${todayStr})`;

  const emailLines = [
    `Hi team,`,
    ``,
    `Here is the latest HubSpot status update for ${targetLabel} (${rangeLabel}):`,
    ``,
  ];
  const mdLines = [
    `# ${subject}`,
    ``,
    `**Summary:** ${doneTasks.length} completed · ${activeTasks.length} active · ${blockedTasks.length} blocked` +
      (reportOpts.time ? ` · ${formatMinutes(totalMinutes)} logged` : '') +
      (reportOpts.subtasks && totalSubAll > 0 ? ` · ${totalSubDone}/${totalSubAll} subtasks done` : ''),
    ``,
  ];

  if (reportOpts.done) {
    emailLines.push(`Completed (${doneTasks.length}):`);
    mdLines.push(`## Completed (${doneTasks.length})`);
    if (doneTasks.length) {
      doneTasks.forEach((t) => { const l = fmtTaskLineEmail(t); emailLines.push(l); mdLines.push(l); });
    } else {
      emailLines.push(`- No completed tasks in this window.`);
      mdLines.push(`- No completed tasks in this window.`);
    }
    emailLines.push('');
    mdLines.push('');
  }

  if (reportOpts.active) {
    emailLines.push(`In Progress / Upcoming (${activeTasks.length}):`);
    mdLines.push(`## In Progress / Upcoming (${activeTasks.length})`);
    if (activeTasks.length) {
      activeTasks.forEach((t) => { const l = fmtTaskLineEmail(t); emailLines.push(l); mdLines.push(l); });
    } else {
      emailLines.push(`- No open active tasks.`);
      mdLines.push(`- No open active tasks.`);
    }
    emailLines.push('');
    mdLines.push('');

    if (blockedTasks.length) {
      emailLines.push(`Needs Attention / Blocked (${blockedTasks.length}):`);
      mdLines.push(`## Needs Attention / Blocked (${blockedTasks.length})`);
      blockedTasks.forEach((t) => { const l = fmtTaskLineEmail(t); emailLines.push(l); mdLines.push(l); });
      emailLines.push('');
      mdLines.push('');
    }
  }

  if (reportOpts.time && totalMinutes > 0) {
    emailLines.push(`Time Logged: ${formatMinutes(totalMinutes)} (${(totalMinutes / 60).toFixed(2)} hrs)`);
    mdLines.push(`## Time Logged`, `- **Total:** ${formatMinutes(totalMinutes)} (${(totalMinutes / 60).toFixed(2)} hrs)`);
    if (reportClient === 'all') {
      Object.entries(perClientMins).sort((a, b) => b[1] - a[1]).forEach(([c, m]) => {
        emailLines.push(`  - ${c}: ${formatMinutes(m)}`);
        mdLines.push(`- **${c}:** ${formatMinutes(m)}`);
      });
    }
    emailLines.push('');
    mdLines.push('');
  }

  if (reportOpts.meetings && upcomingMeetings.length) {
    emailLines.push(`Upcoming Meetings:`);
    mdLines.push(`## Upcoming Meetings`);
    upcomingMeetings.forEach((ev) => {
      const when = ev.start?.dateTime ? new Date(ev.start.dateTime).toLocaleString('en-US', { month: 'short', day: 'numeric', hour: 'numeric', minute: '2-digit' }) : (ev.start?.date || '');
      emailLines.push(`- ${ev.summary || '(Meeting)'} — ${when}`);
      mdLines.push(`- **${ev.summary || '(Meeting)'}** — ${when}`);
    });
    emailLines.push('');
    mdLines.push('');
  }

  emailLines.push(`Please let me know if you have any questions or priority adjustments.`);
  emailLines.push(``);
  emailLines.push(`Best regards,`);

  const emailText = emailLines.join('\n');
  const markdown = mdLines.join('\n');
  const mailtoUrl = `mailto:?subject=${encodeURIComponent(subject)}&body=${encodeURIComponent(emailText.slice(0, 1800))}`;

  // Per-client total time table (always across all clients for the selected range)
  const clientTimeRows = clientNames().map((c) => {
    const cTasks = (STORE?.tasks || []).filter((t) => t.client === c);
    let mins = 0;
    let done = 0;
    let open = 0;
    cTasks.forEach((t) => {
      if (t.status === 'done') done += 1; else open += 1;
      (t.timeLogs || []).forEach((l) => {
        if (!cutoff || inRange(l.at)) mins += Number(l.minutes) || 0;
      });
    });
    return { client: c, mins, done, open };
  }).sort((a, b) => b.mins - a.mins || b.open - a.open);

  return {
    subject,
    emailText,
    markdown,
    mailtoUrl,
    clientTimeRows,
    stats: {
      done: doneTasks.length,
      active: activeTasks.length,
      blocked: blockedTasks.length,
      totalMinutes,
      totalSubDone,
      totalSubAll,
    },
  };
}

function copyStatusReportEmail() {
  const rep = buildClientStatusReport();
  copyTextToClipboard(`Subject: ${rep.subject}\n\n${rep.emailText}`, 'Email draft copied to clipboard');
}

function copyStatusReportMd() {
  const rep = buildClientStatusReport();
  copyTextToClipboard(rep.markdown, 'Markdown report copied');
}

function downloadStatusReportMd() {
  const rep = buildClientStatusReport();
  const slug = sanitizeSlug(reportClient === 'all' ? 'all-clients' : reportClient) || 'client';
  const dateStr = new Date().toISOString().slice(0, 10);
  downloadMarkdownFile(`${slug}-status-report-${dateStr}.md`, rep.markdown);
}

function renderUpdates() {
  const wrap = document.getElementById('updatesWrap');
  const trackerMd = buildTrackerMarkdown();
  const latestLog = STORE.dailyLogs[0] || null;
  const allFeed = STORE.activityFeed || [];
  const filteredFeed = (activityActorFilter === 'all' ? allFeed : allFeed.filter((f) => (f.actor === 'assistant' ? 'assistant' : 'human') === activityActorFilter)).slice(0, 40);
  const aiReports = Array.isArray(STORE.aiStatusReports) ? STORE.aiStatusReports : [];
  const sheetUrl = STORE.settings.spreadsheetUrl;
  const rep = buildClientStatusReport();
  const clients = clientNames();

  const wk = buildWeeklyClientUpdate();

  wrap.innerHTML = `<div class="dv-head">
    <div class="dv-title">Updates &amp; Reports</div>
    <button class="dv-btn" onclick="exportToExcel()">Export Excel (.xlsx)</button>
    <button class="dv-btn" onclick="triggerExcelImport()">Import Excel (.xlsx)</button>
    <button class="dv-btn" onclick="setView('ai-audit')">AI Audit Log</button>
    <button class="dv-btn primary" onclick="generateDailyLog()">Generate Daily Log</button>
  </div>

  <div class="panel-box weekly-update-card">
    <div class="ov-section-head">
      <div>
        <h3>Client-Ready Weekly Status Update</h3>
        <p class="panel-sub" style="margin-bottom:0">Executive 7-day summary ready to review and share — nothing is ever sent automatically.</p>
      </div>
      <div class="seg-bar">
        <button type="button" class="seg-btn ${weeklyFormat === 'email' ? 'active' : ''}" onclick="setWeeklyFormat('email')">Email</button>
        <button type="button" class="seg-btn ${weeklyFormat === 'slack' ? 'active' : ''}" onclick="setWeeklyFormat('slack')">Slack</button>
        <button type="button" class="seg-btn ${weeklyFormat === 'md' ? 'active' : ''}" onclick="setWeeklyFormat('md')">Markdown</button>
      </div>
    </div>
    <div class="report-controls">
      <label class="rc-field"><span>Client</span>
        <select onchange="setWeeklyClient(this.value)">
          <option value="all" ${weeklyClient === 'all' ? 'selected' : ''}>All Clients</option>
          ${clients.map((c) => `<option value="${esc(c)}" ${weeklyClient === c ? 'selected' : ''}>${esc(c)}</option>`).join('')}
        </select>
      </label>
      <div class="report-stats-row" style="margin:0;align-items:center">
        <div class="rs-chip"><strong>${wk.stats.completed}</strong> completed this week</div>
        <div class="rs-chip"><strong>${wk.stats.inProgress}</strong> in progress</div>
        <div class="rs-chip ${wk.stats.blocked > 0 ? 'warn' : ''}"><strong>${wk.stats.blocked}</strong> needs client input</div>
        <div class="rs-chip"><strong>${wk.stats.upcoming}</strong> upcoming due</div>
        <div class="rs-chip"><strong>${esc(formatMinutes(wk.stats.totalMinutes))}</strong> logged</div>
      </div>
    </div>
    <div class="report-subject mono"><b>Subject:</b> ${esc(wk.subject)}</div>
    <pre class="md-pre weekly-preview-box">${esc(weeklyFormat === 'slack' ? wk.slackText : weeklyFormat === 'md' ? wk.markdown : wk.emailText)}</pre>
    <div class="report-actions-row">
      <button type="button" class="dv-btn primary" onclick="copyWeeklyUpdateEmail()">Copy Email Draft</button>
      <button type="button" class="dv-btn" onclick="copyWeeklyUpdateSlack()">Copy Slack Message</button>
      <button type="button" class="dv-btn" onclick="copyWeeklyUpdateMd()">Copy Markdown</button>
      <button type="button" class="dv-btn" onclick="openWeeklyUpdateInDocEditor()">Open in Doc Editor</button>
      <button type="button" class="dv-btn" onclick="downloadWeeklyUpdateMd()">Download .md</button>
    </div>
  </div>

  <div class="panel-box">
    <div class="ov-section-head">
      <div>
        <h3>One-Click Client Status Report &amp; Email Draft</h3>
        <p class="panel-sub" style="margin-bottom:0">Review the draft before sending — nothing is emailed automatically.</p>
      </div>
      <div class="seg-bar">
        <button type="button" class="seg-btn ${reportFormat === 'email' ? 'active' : ''}" onclick="setReportFormat('email')">Email Draft</button>
        <button type="button" class="seg-btn ${reportFormat === 'md' ? 'active' : ''}" onclick="setReportFormat('md')">Markdown</button>
      </div>
    </div>
    <div class="report-controls">
      <label class="rc-field"><span>Client</span>
        <select onchange="setReportClient(this.value)">
          <option value="all" ${reportClient === 'all' ? 'selected' : ''}>All Clients</option>
          ${clients.map((c) => `<option value="${esc(c)}" ${reportClient === c ? 'selected' : ''}>${esc(c)}</option>`).join('')}
        </select>
      </label>
      <label class="rc-field"><span>Window</span>
        <select onchange="setReportRange(this.value)">
          <option value="today" ${reportRange === 'today' ? 'selected' : ''}>Today</option>
          <option value="7d" ${reportRange === '7d' ? 'selected' : ''}>Last 7 days</option>
          <option value="30d" ${reportRange === '30d' ? 'selected' : ''}>Last 30 days</option>
          <option value="all" ${reportRange === 'all' ? 'selected' : ''}>All time</option>
        </select>
      </label>
      <div class="rc-toggles">
        <label><input type="checkbox" ${reportOpts.done ? 'checked' : ''} onchange="toggleReportOpt('done', this.checked)"> Completed</label>
        <label><input type="checkbox" ${reportOpts.active ? 'checked' : ''} onchange="toggleReportOpt('active', this.checked)"> Active / Blocked</label>
        <label><input type="checkbox" ${reportOpts.subtasks ? 'checked' : ''} onchange="toggleReportOpt('subtasks', this.checked)"> Subtasks</label>
        <label><input type="checkbox" ${reportOpts.time ? 'checked' : ''} onchange="toggleReportOpt('time', this.checked)"> Time Logged</label>
        <label><input type="checkbox" ${reportOpts.meetings ? 'checked' : ''} onchange="toggleReportOpt('meetings', this.checked)"> Meetings</label>
      </div>
    </div>
    <div class="report-stats-row">
      <div class="rs-chip"><strong>${rep.stats.done}</strong> completed</div>
      <div class="rs-chip"><strong>${rep.stats.active}</strong> active</div>
      <div class="rs-chip ${rep.stats.blocked > 0 ? 'warn' : ''}"><strong>${rep.stats.blocked}</strong> blocked</div>
      <div class="rs-chip"><strong>${esc(formatMinutes(rep.stats.totalMinutes))}</strong> logged</div>
      <div class="rs-chip"><strong>${rep.stats.totalSubDone}/${rep.stats.totalSubAll}</strong> subtasks</div>
    </div>
    <div class="report-subject mono"><b>Subject:</b> ${esc(rep.subject)}</div>
    <pre class="md-pre report-preview">${esc(reportFormat === 'email' ? rep.emailText : rep.markdown)}</pre>
    <div class="report-actions-row">
      <button type="button" class="dv-btn primary" onclick="copyStatusReportEmail()">Copy Email Draft</button>
      <button type="button" class="dv-btn" onclick="openReportInDocEditor()">Open in Doc Editor</button>
      <button type="button" class="dv-btn" onclick="copyStatusReportMd()">Copy Markdown</button>
      <a class="dv-btn" href="${esc(rep.mailtoUrl)}">Open in Mail App</a>
      <button type="button" class="dv-btn" onclick="downloadStatusReportMd()">Download .md</button>
    </div>
  </div>

  <div class="two-col-grid">
    <div class="panel-box">
      <h3>Client Time &amp; Delivery Summary</h3>
      <p class="panel-sub">Total logged hours and task counts per client for the selected window.</p>
      ${rep.clientTimeRows.length ? `<table class="time-client-table">
        <thead><tr><th>Client</th><th>Open</th><th>Done</th><th>Time Logged</th></tr></thead>
        <tbody>${rep.clientTimeRows.map((r) => `<tr onclick="setReportClient('${esc(r.client)}')">
          <td><b>${esc(r.client)}</b></td>
          <td class="mono">${r.open}</td>
          <td class="mono">${r.done}</td>
          <td class="mono"><b>${esc(formatMinutes(r.mins))}</b></td>
        </tr>`).join('')}</tbody>
      </table>` : '<div class="ov-meta-text">Add clients and log time on tasks to see totals here.</div>'}
    </div>

    <div class="panel-box">
      <h3>Spreadsheet Auto-Sync Status</h3>
      <p class="panel-sub">${STORE.settings.spreadsheetId
        ? `Connected to <b>${esc(STORE.settings.spreadsheetTitle || STORE.settings.spreadsheetId)}</b> · Auto-sync ${STORE.settings.autoSyncSheet ? 'ON' : 'OFF'} · Last sync: ${esc(relTime(STORE.settings.lastSheetSyncAt))}`
        : 'No Google Sheet connected yet. Your data is stored in browser local storage. Connect a sheet in Settings or export an Excel (.xlsx) backup anytime.'}</p>
      <div style="display:flex;gap:8px;flex-wrap:wrap">
        ${STORE.settings.spreadsheetId
          ? `<button class="dv-btn primary" onclick="pushToGoogleSheet({silent:false,confirmOverwrite:true})">Push Now</button>
             <button class="dv-btn" onclick="pullFromGoogleSheet()">Pull from Sheet</button>
             ${sheetUrl ? `<a class="dv-btn" href="${esc(safeHref(sheetUrl))}" target="_blank" rel="noopener noreferrer">Open Google Sheet</a>` : ''}`
          : `<button class="dv-btn primary" onclick="createConnectedSheet()">Create Google Sheet</button>
             <button class="dv-btn" onclick="setView('settings')">Link Existing Sheet</button>`}
      </div>
    </div>
  </div>

  <div class="panel-box" id="aiStatusReportsPanel">
    <div class="ov-section-head">
      <div>
        <h3>AI Assistant Status-Change Reports <span class="actor-badge actor-ai">AI</span></h3>
        <p class="panel-sub" style="margin-bottom:0">Auto-generated transparency report created every time the AI Assistant changes a task status.</p>
      </div>
      ${aiReports.length ? `<button type="button" class="dv-btn" onclick="clearAiStatusReports()">Clear Reports</button>` : ''}
    </div>
    ${renderAiStatusReportsListHtml(aiReports)}
  </div>

  <div class="two-col-grid">
    <div class="panel-box">
      <div class="ov-section-head" style="align-items:flex-start;gap:10px;flex-wrap:wrap">
        <div>
          <h3>Recent Activity</h3>
          <p class="panel-sub" style="margin-bottom:0">Every action is badged as <span class="actor-badge actor-human actor-xs">Human</span> or <span class="actor-badge actor-ai actor-xs">AI</span> for full transparency.</p>
        </div>
        <div class="seg-bar actor-filter-bar" role="group" aria-label="Filter activity by actor">
          <button type="button" class="seg-btn ${activityActorFilter === 'all' ? 'active' : ''}" onclick="setActivityActorFilter('all')">All (${allFeed.length})</button>
          <button type="button" class="seg-btn ${activityActorFilter === 'human' ? 'active' : ''}" onclick="setActivityActorFilter('human')">Human (${allFeed.filter((f) => f.actor !== 'assistant').length})</button>
          <button type="button" class="seg-btn ${activityActorFilter === 'assistant' ? 'active' : ''}" onclick="setActivityActorFilter('assistant')">AI (${allFeed.filter((f) => f.actor === 'assistant').length})</button>
        </div>
      </div>
      <div class="feed-list">${filteredFeed.length
        ? filteredFeed.map((f) => renderActivityFeedItemHtml(f)).join('')
        : '<div style="color:var(--muted);font-size:13px;padding:8px 0">No matching activity recorded yet.</div>'}
      </div>
    </div>

    <div class="panel-box">
      <div style="display:flex;align-items:center;justify-content:space-between;gap:8px">
        <h3>Workspace Tracker Markdown</h3>
        <div style="display:flex;gap:6px">
          <button class="dv-btn" onclick="copyTextToClipboard(buildTrackerMarkdown(),'Tracker copied')">Copy</button>
          <button class="dv-btn" onclick="downloadMarkdownFile('WORKSPACE_TRACKER.md',buildTrackerMarkdown())">Download .md</button>
        </div>
      </div>
      <p class="panel-sub">Live snapshot of all clients, tasks, and urgent emails.</p>
      <pre class="md-pre">${esc(trackerMd)}</pre>
    </div>
  </div>

  ${latestLog ? `<div class="panel-box">
    <div style="display:flex;align-items:center;justify-content:space-between;gap:8px">
      <h3>Latest Daily Log — ${esc(latestLog.date)}</h3>
      <div style="display:flex;gap:6px">
        <button class="dv-btn" onclick="copyTextToClipboard(STORE.dailyLogs[0].markdown,'Daily log copied')">Copy</button>
        <button class="dv-btn" onclick="downloadMarkdownFile('${esc(latestLog.date)}.md',STORE.dailyLogs[0].markdown)">Download .md</button>
      </div>
    </div>
    <p class="panel-sub">Generated ${esc(relTime(latestLog.createdAt))} · ${latestLog.doneCount}/${latestLog.totalCount} checklist items completed.</p>
    <pre class="md-pre">${esc(latestLog.markdown)}</pre>
  </div>` : ''}`;
}

// ---------------------------------------------------------------- Support & Blockers View

function renderSupport() {
  const wrap = document.getElementById('supportWrap');
  const crits = computeCriticalTasks();
  const urgentEmails = STORE.emailSummaries.filter((m) => m.urgency === 'high' || m.needsReply);

  wrap.innerHTML = `<div class="dv-head">
    <div class="dv-title">Critical Tasks &amp; Support</div>
    <span class="dv-sub num">${crits.length} critical task${crits.length === 1 ? '' : 's'} · ${urgentEmails.length} email${urgentEmails.length === 1 ? '' : 's'} needing attention</span>
  </div>
  <div class="two-col-grid">
    <div class="panel-box">
      <h3>Blocked, Overdue &amp; Urgent Tasks</h3>
      <p class="panel-sub">Automatically flagged whenever a task is blocked, past due date, or marked Urgent.</p>
      ${crits.length
        ? `<div class="feed-list">${crits.map((c) => {
          const t = c.task;
          const rLbl = c.reasons.map((r) => r.label).join(' · ');
          return `<div class="feed-item">
            <div style="min-width:0;flex:1">
              <div style="font-size:11.5px;margin-bottom:2px"><span class="crit-label">${esc(rLbl)}</span> · <span>${esc(t.client)}</span>${t.due ? ` · <span class="mono">${esc(shortDate(t.due))}</span>` : ''}</div>
              <div><b>${esc(t.title)}</b></div>
              ${t.blocker ? `<div style="font-size:12px;color:var(--muted)">${esc(t.blocker)}</div>` : ''}
            </div>
            <button class="dv-btn primary" type="button" onclick="openDetail('${esc(t.id)}')">Open</button>
          </div>`;
        }).join('')}</div>`
        : '<div style="color:var(--muted);font-size:13px;padding:10px 0">All clear — no blocked, overdue, or urgent tasks right now.</div>'}
    </div>
    <div class="panel-box">
      <h3>Urgent &amp; Needs-Reply Emails</h3>
      <p class="panel-sub">Client emails flagged for fast follow-up.</p>
      ${urgentEmails.length
        ? `<div class="email-list">${urgentEmails.map(renderEmailRowHtml).join('')}</div>`
        : '<div style="color:var(--muted);font-size:13px;padding:10px 0">All clear — no urgent emails awaiting reply.</div>'}
    </div>
  </div>`;
}

// ---------------------------------------------------------------- Settings & Rules View

function renderSettings() {
  const wrap = document.getElementById('settingsWrap');
  const s = STORE.settings;
  const rules = STORE.emailRules || [];
  const user = window.HubServices.getCurrentUser();

  const curPreset = normalizeThemePreset(STYLE.theme);
  const curMode = normalizeTheme(STYLE.mode);
  const activeModulesCount = WORKSPACE_MODULES.filter((m) => isModuleEnabled(m.id)).length;

  wrap.innerHTML = `<div class="dv-head">
    <div class="dv-title">Settings &amp; Email Rules</div>
    <span class="dv-sub">Local storage + Google Sheets / Excel auto-sync</span>
  </div>

  <div class="panel-box" style="margin-bottom:16px">
    <div style="display:flex;align-items:center;justify-content:space-between;gap:12px;flex-wrap:wrap;margin-bottom:12px">
      <div>
        <h3 style="margin-bottom:4px">UI Theme &amp; Light / Dark Mode</h3>
        <p class="panel-sub" style="margin-bottom:0">Each theme transforms the entire workspace look, card layout, navigation, and status styling—and supports both <b>Light</b> and <b>Dark</b> modes.</p>
      </div>
      <div class="theme-switch" style="min-width:170px">
        <button type="button" class="theme-btn ${curMode === 'light' ? 'active' : ''}" id="settingsModeLight" onclick="setTheme('light')">Light</button>
        <button type="button" class="theme-btn ${curMode === 'dark' ? 'active' : ''}" id="settingsModeDark" onclick="setTheme('dark')">Dark</button>
      </div>
    </div>
    <div class="theme-card-grid" role="radiogroup" aria-label="Workspace UI theme preset">
      <button type="button" class="theme-option-card ${curPreset === 'classic' ? 'active' : ''}" id="settingsPreset_classic" onclick="setThemePreset('classic')" title="HubSpot-inspired dark charcoal rail, warm orange accent, balanced glass cards">
        <div class="theme-swatches"><span style="background:#eef2f7"></span><span style="background:#21252c"></span><span style="background:#f97316"></span><span style="background:#0f172a"></span></div>
        <div class="theme-opt-title">Classic Command</div>
        <div class="theme-opt-sub">HubSpot charcoal rail &amp; warm orange accent (Light + Dark)</div>
      </button>
      <button type="button" class="theme-option-card ${curPreset === 'plum' ? 'active' : ''}" id="settingsPreset_plum" onclick="setThemePreset('plum')" title="Pale lavender or deep midnight-plum canvas with dark plum gradient rail and pink-lavender accents">
        <div class="theme-swatches"><span style="background:#F9F7FF"></span><span style="background:#1E0F35"></span><span style="background:#7C6BAE"></span><span style="background:#D4538A"></span></div>
        <div class="theme-opt-title">Plum Editorial</div>
        <div class="theme-opt-sub">Lavender / deep plum &amp; pink hero console (Light + Dark)</div>
      </button>
      <button type="button" class="theme-option-card ${curPreset === 'monday' ? 'active' : ''}" id="settingsPreset_monday" onclick="setThemePreset('monday')" title="Flat Monday.com Board OS aesthetic with electric blue, bold saturated status bars, and crisp rows">
        <div class="theme-swatches"><span style="background:#F6F7FB"></span><span style="background:#0073EA"></span><span style="background:#00C875"></span><span style="background:#E2445C"></span></div>
        <div class="theme-opt-title">Monday.com Board OS</div>
        <div class="theme-opt-sub">~90% Monday.com layout, blue CTAs &amp; bold status bars (Light + Dark)</div>
      </button>
      <button type="button" class="theme-option-card ${curPreset === 'ocean' ? 'active' : ''}" id="settingsPreset_ocean" onclick="setThemePreset('ocean')" title="Architectural Nordic slate canvas with crisp 8px corners, cerulean and teal accents">
        <div class="theme-swatches"><span style="background:#F2F7FA"></span><span style="background:#0F2940"></span><span style="background:#0284C7"></span><span style="background:#0D9488"></span></div>
        <div class="theme-opt-title">Nordic Ocean</div>
        <div class="theme-opt-sub">Sharp architectural slate &amp; teal precision (Light + Dark)</div>
      </button>
    </div>
  </div>

  <div class="panel-box" style="margin-bottom:16px">
    <div style="display:flex;align-items:center;justify-content:space-between;gap:12px;flex-wrap:wrap">
      <div>
        <h3 style="margin-bottom:4px">Performance / Lite Mode</h3>
        <p class="panel-sub" style="margin-bottom:0">Disable blur orbs, backdrop-filter glass effects, neon glows, pulsing dots, and animated SVG electron connectors for ultra-smooth low CPU/GPU usage.</p>
      </div>
      <label class="lite-mode-switch">
        <input type="checkbox" id="settingsLiteModeToggle" ${isLiteModeEnabled() ? 'checked' : ''} onchange="setLiteMode(this.checked)">
        <span>${isLiteModeEnabled() ? 'Lite Mode ON' : 'Lite Mode OFF'}</span>
      </label>
    </div>
  </div>

  <div class="panel-box" style="margin-bottom:16px">
    <div style="display:flex;align-items:center;justify-content:space-between;gap:12px;flex-wrap:wrap">
      <div>
        <h3 style="margin-bottom:4px">Sticky Quick Commands Bar</h3>
        <p class="panel-sub" style="margin-bottom:0">Show a pinned top bar of custom terminal buttons so one click opens the terminal and runs your command. Safe diagnostic commands run live; shell chains offer 1-click Copy &amp; downloadable launcher scripts.</p>
      </div>
      <div style="display:flex;align-items:center;gap:10px;flex-wrap:wrap">
        <button type="button" class="dv-btn" onclick="openQuickCmdModal()">+ Add Command</button>
        <label class="lite-mode-switch">
          <input type="checkbox" id="settingsQuickCmdBarToggle" ${isQuickCmdBarOpen() ? 'checked' : ''} onchange="setQuickCmdBarOpen(this.checked)">
          <span>${isQuickCmdBarOpen() ? 'Quick Bar ON' : 'Quick Bar OFF'}</span>
        </label>
      </div>
    </div>
  </div>

  <div class="panel-box" style="margin-bottom:16px">
    <div style="display:flex;align-items:center;justify-content:space-between;gap:12px;flex-wrap:wrap;margin-bottom:12px">
      <div>
        <h3 style="margin-bottom:4px">Workspace Modules (${activeModulesCount}/${WORKSPACE_MODULES.length} active)</h3>
        <p class="panel-sub" style="margin-bottom:0">Turn off any feature you don't need—disabled modules are hidden from navigation and completely skipped from rendering to keep the app extra fast.</p>
      </div>
      <button type="button" class="dv-btn" onclick="enableAllWorkspaceModules()" title="Re-enable every dashboard module">Enable All</button>
    </div>
    <div class="modules-toggle-grid">
      ${WORKSPACE_MODULES.map((m) => {
        const on = isModuleEnabled(m.id);
        return `<label class="module-toggle-card ${on ? 'is-on' : 'is-off'}" title="${esc(m.desc)}">
          <div class="mt-text">
            <div class="mt-title">${esc(m.label)}</div>
            <div class="mt-desc">${esc(m.desc)}</div>
          </div>
          <input type="checkbox" ${on ? 'checked' : ''} onchange="toggleWorkspaceModule('${esc(m.id)}', this.checked)" aria-label="Toggle ${esc(m.label)} module">
        </label>`;
      }).join('')}
    </div>
  </div>

  <div class="panel-box">
    <h3>Tracked Email Addresses &amp; Domains</h3>
    <p class="panel-sub">Map exact sender addresses (<code>jane@acme.com</code>) or whole domains (<code>@acme.com</code>) to each client. Exact addresses take priority over domain rules.</p>
    <div class="settings-row">
      <select class="s-select" id="newRuleType">
        <option value="email">Exact Email</option>
        <option value="domain">Whole Domain (@)</option>
      </select>
      <input class="s-input s-grow" id="newRulePattern" placeholder="jane@acme.com or @acme.com">
      <input class="s-input" id="newRuleClient" list="clientSlugList" placeholder="Client slug (e.g. acme)" style="width:170px">
      <input class="s-input" id="newRuleLabel" placeholder="Label (optional)" style="width:150px">
      <button class="dv-btn primary" onclick="addEmailRuleFromSettings()">Add Rule</button>
    </div>
    ${rules.length ? `<table><thead><tr><th>Active</th><th>Type</th><th>Address / Domain</th><th>Client</th><th>Label</th><th></th></tr></thead><tbody>
      ${rules.map((r) => `<tr>
        <td><input type="checkbox" ${r.enabled !== false ? 'checked' : ''} onchange="toggleRuleEnabled('${esc(r.id)}',this.checked)" style="accent-color:var(--brand)"></td>
        <td>${r.type === 'domain' ? 'Domain' : 'Exact Email'}</td>
        <td class="mono">${esc(r.pattern)}</td>
        <td>${esc(r.clientSlug)}</td>
        <td style="color:var(--muted)">${esc(r.label || '—')}</td>
        <td style="text-align:right"><button class="dv-btn danger" onclick="deleteEmailRule('${esc(r.id)}')">Delete</button></td>
      </tr>`).join('')}
    </tbody></table>` : '<div style="color:var(--muted);font-size:13px;padding:8px 0">No sender rules added yet. Add a client email or domain above to organize your startup inbox briefing.</div>'}
  </div>

  <div class="panel-box" style="margin-bottom:14px">
    <div style="display:flex;align-items:center;justify-content:space-between;gap:12px;flex-wrap:wrap">
      <div>
        <h3 style="margin-bottom:4px">PC Auto-Start &amp; Google Calendar Integration</h3>
        <p class="panel-sub" style="margin-bottom:0">Install this dashboard as a desktop app so it launches on PC boot, automatically displays today's Google Calendar meetings (including Google Meets) &amp; upcoming tasks, and alerts you on double-booked hours.</p>
      </div>
      <div style="display:flex;gap:8px;flex-wrap:wrap">
        ${!window.HubServices?.getAccessToken()
          ? `<button type="button" class="dv-btn primary" onclick="connectGoogleFromLocalMode()">Connect Google Calendar</button>`
          : `<button type="button" class="dv-btn" onclick="syncCalendarEvents(true)">Sync Calendar Now</button>`}
        <button type="button" class="dv-btn primary" onclick="openAutoStartModal()">Auto-Start Setup</button>
      </div>
    </div>
    <div class="toggle-row" style="margin-top:10px">
      <div>Show upcoming calendar &amp; task summary on startup<small>Displays today's meetings, Google Meets, tasks, and slot conflicts as soon as the app opens</small></div>
      <input type="checkbox" ${s.showStartupAgenda !== false ? 'checked' : ''} onchange="updateSetting('showStartupAgenda',this.checked)">
    </div>
  </div>

  <div class="two-col-grid">
    <div class="panel-box">
      <h3>Google Sheet Auto-Sync &amp; Excel (.xlsx)</h3>
      <p class="panel-sub">Your data persists locally in this browser. Connect your own Google Sheet for automatic cloud backup or import/export Excel (.xlsx) files anytime.</p>
      ${s.spreadsheetId ? `
        <div style="font-size:13px;margin-bottom:10px">
          <b>Connected:</b> ${esc(s.spreadsheetTitle || s.spreadsheetId)}
          ${s.spreadsheetUrl ? ` · <a href="${esc(safeHref(s.spreadsheetUrl))}" target="_blank" rel="noopener noreferrer">Open Sheet</a>` : ''}
          <div style="font-size:12px;color:var(--muted);margin-top:3px" class="mono">Last sync: ${esc(relTime(s.lastSheetSyncAt))} ${sheetSyncError ? `· Error: ${esc(sheetSyncError)}` : ''}</div>
        </div>
        <div class="toggle-row">
          <div>Auto-sync on every change<small>Debounced 2s upload to your connected Google Sheet</small></div>
          <input type="checkbox" ${s.autoSyncSheet ? 'checked' : ''} onchange="updateSetting('autoSyncSheet',this.checked)">
        </div>
        <div class="settings-row" style="margin-top:10px">
          <button class="dv-btn primary" onclick="pushToGoogleSheet({silent:false,confirmOverwrite:true})">Push Now</button>
          <button class="dv-btn" onclick="pullFromGoogleSheet()">Pull from Sheet</button>
          <button class="dv-btn danger" onclick="unlinkGoogleSheet()">Unlink Sheet</button>
        </div>
      ` : `
        <div class="settings-row">
          <button class="dv-btn primary" onclick="createConnectedSheet()">Create New Google Sheet</button>
        </div>
        <div class="settings-row">
          <input class="s-input s-grow" id="sheetLinkInput" placeholder="Or paste existing Google Sheets URL / ID">
          <button class="dv-btn" onclick="linkExistingSheet()">Link Sheet</button>
        </div>
      `}
      <hr class="panel-divider">
      <div class="settings-row" style="margin-bottom:0;flex-wrap:wrap">
        <button class="dv-btn" onclick="exportToExcel()" title="Download unencrypted Excel (.xlsx) workbook">Export Excel (.xlsx)</button>
        <button class="dv-btn" onclick="triggerExcelImport()" title="Import tasks and clients from Excel (.xlsx)">Import Excel (.xlsx)</button>
        <button class="dv-btn primary" onclick="openEncryptedBackupExport()" title="Encrypts all workspace data with AES-256-GCM before downloading">Export Encrypted Backup</button>
        <button class="dv-btn" onclick="triggerEncryptedBackupImport()" title="Decrypt and restore a password-protected .hubbackup file">Restore Encrypted Backup</button>
      </div>
    </div>

    <div class="panel-box">
      <h3>Gmail Sync Preferences</h3>
      <p class="panel-sub">Controls what Gmail messages are fetched and summarized on every startup.</p>
      <div class="settings-row">
        <label style="font-size:13px;color:var(--sub)">Lookback window</label>
        <select class="s-select" onchange="updateSetting('syncWindowDays',Number(this.value))">
          ${[1, 3, 7, 14, 30].map((d) => `<option value="${d}" ${Number(s.syncWindowDays) === d ? 'selected' : ''}>Last ${d} day${d === 1 ? '' : 's'}</option>`).join('')}
        </select>
        <label style="font-size:13px;color:var(--sub);margin-left:8px">Max emails</label>
        <select class="s-select" onchange="updateSetting('maxEmailsPerSync',Number(this.value))">
          ${[20, 35, 50, 75, 100].map((n) => `<option value="${n}" ${Number(s.maxEmailsPerSync) === n ? 'selected' : ''}>${n}</option>`).join('')}
        </select>
      </div>
      <div class="toggle-row">
        <div>AI summaries on startup<small>Summarize new emails with urgency &amp; action items</small></div>
        <input type="checkbox" ${s.autoSummarize ? 'checked' : ''} onchange="updateSetting('autoSummarize',this.checked)">
      </div>
      <div class="toggle-row">
        <div>Scan all recent inbox senders<small>Catch unassigned emails even before adding a rule</small></div>
        <input type="checkbox" ${s.scanAllRecent ? 'checked' : ''} onchange="updateSetting('scanAllRecent',this.checked)">
      </div>
      <div class="settings-row" style="margin-top:8px">
        <label style="font-size:13px;color:var(--sub)">Email sync schedule</label>
        <select class="s-select" onchange="changeEmailSyncInterval(this.value)">
          ${[['manual', 'Manual only (recommended)'], ['startup', 'Once on startup'], ['15', 'Every 15 minutes'], ['30', 'Every 30 minutes'], ['60', 'Every 1 hour'], ['240', 'Every 4 hours']].map(([v, lbl]) => `<option value="${v}" ${String(s.emailSyncInterval || 'manual') === v ? 'selected' : ''}>${lbl}</option>`).join('')}
        </select>
      </div>
      <div class="toggle-row">
        <div>Critical task alerts<small>Highlight blocked, overdue, and urgent tasks in the alert bell</small></div>
        <input type="checkbox" ${s.taskAlertsEnabled !== false ? 'checked' : ''} onchange="updateSetting('taskAlertsEnabled',this.checked)">
      </div>
      <div class="toggle-row">
        <div>Sound chime on new email<small>Play a soft tone when new Gmail messages arrive on sync</small></div>
        <input type="checkbox" ${s.emailSoundEnabled ? 'checked' : ''} onchange="updateSetting('emailSoundEnabled',this.checked)">
      </div>
      <div class="toggle-row">
        <div>Browser desktop alerts<small>${'Notification' in window ? (Notification.permission === 'granted' && s.desktopAlerts ? 'Enabled for this browser' : Notification.permission === 'denied' ? 'Blocked in browser settings' : 'Show OS popup when new email arrives') : 'Not supported in this browser'}</small></div>
        ${'Notification' in window && Notification.permission === 'granted'
          ? `<input type="checkbox" ${s.desktopAlerts ? 'checked' : ''} onchange="updateSetting('desktopAlerts',this.checked)">`
          : `<button class="dv-btn" type="button" onclick="enableDesktopNotifications()">Enable Alerts</button>`}
      </div>
      <hr class="panel-divider">
      <div class="settings-row" style="justify-content:space-between;margin-bottom:0">
        <div style="font-size:12.5px;color:var(--sub)">${window.HubServices?.getAccessToken() ? `Signed in as <b>${esc(user?.email || 'Google user')}</b>` : 'Running in <b>Local storage mode</b> (changes sync automatically when connected)'}</div>
        <div style="display:flex;gap:8px">
          <button class="dv-btn" onclick="openStyleModal()">Custom Styling</button>
          ${window.HubServices?.getAccessToken()
            ? '<button class="dv-btn danger" onclick="handleSignOut()">Sign out</button>'
            : '<button class="dv-btn primary" onclick="connectGoogleFromLocalMode()">Connect Google</button>'}
        </div>
      </div>
    </div>
  </div>

  <div class="panel-box">
    <div class="ov-section-head">
      <h3>Security, Session Lock &amp; Confidentiality Policies</h3>
      ${isLockActive() ? '<button class="dv-btn" type="button" onclick="lockWorkspace(\'manual\')" title="Hide all client data immediately while keeping critical task alerts active">Lock Now</button>' : ''}
    </div>
    <p class="panel-sub">Protect client tasks when stepping away or leaving a tab inactive. <b>Critical notifications stay prioritized even while locked or signed out</b> (using privacy-safe counts by default). Lock credentials stay local and are never uploaded to Google Sheets or Excel.</p>

    <div class="two-col-grid" style="margin-bottom:12px">
      <div class="policy-card">
        <b>App Password &amp; Inactive Tab Timeout</b>
        ${serverLockManaged
          ? `<div style="margin:6px 0;color:var(--ok);font-weight:600">Server-managed lock password is active (overrides local lock).</div>
             <div style="font-size:12px;color:var(--muted);margin-top:4px">${serverRecoveryConfigured ? 'Server recovery key is configured — use <b>Forgot password?</b> on the lock screen to recover access.' : 'Tip: Add <code>APP_LOCK_RECOVERY_KEY</code> in <b>Settings → Secrets</b> to enable self-service recovery on the lock screen.'}</div>`
          : `<div style="margin:6px 0;color:${appLockConfig.enabled ? 'var(--ok)' : 'var(--warn)'};font-weight:600">${appLockConfig.enabled ? 'Local password lock enabled (salted PBKDF2 hash)' : 'Not enabled yet — set a password below'}</div>
             ${appLockConfig.enabled ? `<div style="font-size:11.5px;color:${appLockConfig.recoveryHashHex ? 'var(--muted)' : 'var(--warn)'};margin-bottom:6px">${appLockConfig.recoveryHashHex ? 'Recovery key active (salted hash stored locally).' : 'No recovery key created yet — click <b>Regenerate Recovery Key</b> to enable password recovery.'}</div>` : ''}
             <div class="form-two" style="margin-top:8px">
               <div class="form-row"><label>New password (min 6 chars)</label><input type="password" id="secLockPw1" autocomplete="new-password" placeholder="Enter password"></div>
               <div class="form-row"><label>Confirm password</label><input type="password" id="secLockPw2" autocomplete="new-password" placeholder="Re-enter password"></div>
             </div>
             <div style="display:flex;gap:8px;flex-wrap:wrap">
               <button class="dv-btn primary" type="button" onclick="saveAppLockPasswordFromSettings()" title="Saves only a salted PBKDF2-SHA256 hash in this browser — never plaintext">${appLockConfig.enabled ? 'Update Password' : 'Enable Lock Password'}</button>
               ${appLockConfig.enabled ? '<button class="dv-btn" type="button" onclick="regenerateAppLockRecoveryKey()" title="Generate a fresh one-time recovery key and invalidate any old key">Regenerate Recovery Key</button>' : ''}
               ${appLockConfig.enabled ? '<button class="dv-btn danger" type="button" onclick="removeAppLockPassword()" title="Disables local lock screen on this browser">Remove Lock</button>' : ''}
             </div>`}
      </div>

      <div class="policy-card">
        <b>Session Timeout &amp; Alert Privacy</b>
        <div class="form-two" style="margin-top:6px">
          <div class="form-row">
            <label>Lock after inactivity</label>
            <select class="s-select" style="width:100%" onchange="updateAppLockOption('idleMinutes',Number(this.value))" title="Automatically hides all client data if mouse/keyboard is idle">
              ${[[0, 'Off'], [2, '2 minutes'], [5, '5 minutes'], [15, '15 minutes'], [30, '30 minutes'], [60, '60 minutes']].map(([v, l]) => `<option value="${v}" ${Number(appLockConfig.idleMinutes) === v ? 'selected' : ''}>${l}</option>`).join('')}
            </select>
          </div>
          <div class="form-row">
            <label>Lock if tab unvisited / hidden</label>
            <select class="s-select" style="width:100%" onchange="updateAppLockOption('hiddenMinutes',Number(this.value))" title="Locks immediately when returning to a tab left in the background">
              ${[[0, 'Off'], [1, '1 minute'], [5, '5 minutes'], [15, '15 minutes'], [30, '30 minutes']].map(([v, l]) => `<option value="${v}" ${Number(appLockConfig.hiddenMinutes) === v ? 'selected' : ''}>${l}</option>`).join('')}
            </select>
          </div>
        </div>
        <label class="ev-check-label" style="font-size:12px;margin-top:4px">
          <input type="checkbox" ${appLockConfig.lockNotifyPrivacy !== false ? 'checked' : ''} onchange="updateAppLockOption('lockNotifyPrivacy',this.checked)">
          Hide client names &amp; email subjects in lock-screen / OS alerts
        </label>
        <label class="ev-check-label" style="font-size:12px;margin-top:6px">
          <input type="checkbox" ${appLockConfig.clearTokenOnLock ? 'checked' : ''} onchange="updateAppLockOption('clearTokenOnLock',this.checked)">
          Clear in-memory Google access token when workspace locks
        </label>
        <div class="action-help-bar">Browser notifications run while this tab stays open or hidden in the background. If the browser is closed completely, critical alerts appear immediately when reopened.</div>
      </div>
    </div>

    <div class="policy-grid">
      <div class="policy-card">
        <b>HubSpot Client Confidentiality Policy</b>
        <ul>
          <li>One isolated folder per client (<code>clients/&lt;slug&gt;/</code>) — never cross-copy data or portal IDs.</li>
          <li>Keep HubSpot Personal Access Keys strictly in <code>~/.hscli/config.yml</code>.</li>
          <li>Require approval + <code># Purpose:</code> comment before <code>fetch --overwrite</code>, <code>upload</code>, <code>watch</code>, <code>--clean</code>, or <code>--remove</code>.</li>
          <li>Test on Sandbox before modifying Production portals; never paste client PII into external tools.</li>
        </ul>
      </div>
      <div class="policy-card">
        <b>Google Secret Leak Policy &amp; AI Agent Limits</b>
        <ul>
          <li>Never store API keys, OAuth tokens, or passwords in code, commits, AI prompts, <code>localStorage</code>, or Google Sheets.</li>
          <li>Store offline client secrets only in git-ignored <code>.env/&lt;slug&gt;.env</code> (<code>chmod 600</code>).</li>
          <li><code>AGENTS.md</code> guides AI behavior only — also enforce its deny-list inside your AI tool permissions and <code>.gitignore</code>.</li>
          <li>If a key leaks: stop immediately and rotate/revoke it in Google Cloud or HubSpot before resuming.</li>
        </ul>
      </div>
    </div>

    <div style="display:flex;gap:8px;flex-wrap:wrap;margin-top:12px">
      <button class="dv-btn primary" type="button" onclick="openAgentTemplateReview('AGENTS.md')" title="Inspect the complete AGENTS.md policy template">Review AGENTS.md</button>
      <button class="dv-btn" type="button" onclick="openAgentTemplateReview('.gitignore')" title="Inspect git-ignore rules blocking .env/, .hscli/, and key files">Review .gitignore</button>
      <button class="dv-btn" type="button" onclick="openAgentTemplateReview('.env/.env.template')" title="Inspect blank offline .env placeholder template">Review .env.template</button>
      <button class="dv-btn" type="button" onclick="openAgentTemplateReview('agent_default')" title="Inspect sub-agent YAML permissions with explicit deny rules">Review Sub-Agent Rules</button>
      <button class="dv-btn" type="button" onclick="downloadClientSecurityBundle()" title="Download hardened starter files locally (zero secrets)">Download Security Pack</button>
    </div>

    <h4 style="font-size:12.5px;font-weight:700;margin:14px 0 4px">Transparent Data Storage Map</h4>
    <table class="data-map-table">
      <thead><tr><th>Data Type</th><th>Where Stored</th><th>Notes</th></tr></thead>
      <tbody>
        <tr><td>Tasks, clients, CLI buttons, email rules</td><td>Browser <code>localStorage</code> + your Google Sheet / <code>.xlsx</code></td><td>No third-party database is used.</td></tr>
        <tr><td>Google OAuth access token</td><td>Browser memory only</td><td>Cleared on sign-out, tab close, or optional lock option.</td></tr>
        <tr><td>Lock password hash</td><td>Local browser <code>hubAppLockV1</code> (or server <code>APP_LOCK_PASSWORD</code>)</td><td>Never plaintext; never synced to Sheets or Excel.</td></tr>
        <tr><td>HubSpot Personal Access Keys</td><td>Your machine's <code>~/.hscli/config.yml</code> only</td><td>Never read, uploaded, or displayed by this app.</td></tr>
        <tr><td>Client secret variables</td><td>Local git-ignored <code>.env/&lt;client&gt;.env</code> only</td><td>Blocked from git commits by hardened <code>.gitignore</code>.</td></tr>
      </tbody>
    </table>
  </div>

  <div class="panel-box">
    <h3>Daily Routine Checklist</h3>
    <p class="panel-sub">One item per line. Updates appear immediately in the Daily Routine bar.</p>
    <textarea class="s-input" id="routineEditor" rows="5" style="width:100%;font-family:var(--mono);font-size:12px">${esc((STORE.routine || []).join('\n'))}</textarea>
    <div style="margin-top:10px;display:flex;justify-content:flex-end">
      <button class="dv-btn primary" onclick="saveRoutineEditor()">Save Routine</button>
    </div>
  </div>`;
}

function addEmailRuleFromSettings() {
  const type = document.getElementById('newRuleType').value === 'domain' ? 'domain' : 'email';
  let pattern = document.getElementById('newRulePattern').value.trim().toLowerCase();
  const clientSlug = sanitizeSlug(document.getElementById('newRuleClient').value);
  const label = document.getElementById('newRuleLabel').value.trim();
  if (!pattern) { showNotice('Enter an email address or domain.'); return; }
  if (!clientSlug) { showNotice('Enter a client name (slug).'); return; }
  if (type === 'domain' && !pattern.startsWith('@')) pattern = `@${pattern.replace(/^@+/, '')}`;
  if (type === 'email' && !pattern.includes('@')) { showNotice('Enter a valid email address (e.g. name@client.com).'); return; }
  upsertEmailRule({ type, pattern, clientSlug, label });
  ensureClientExists(clientSlug);
  reclassifyEmailsByRules();
  logActivity('rule', `Mapped ${type} rule ${pattern} → ${clientSlug}`, clientSlug);
  persistLocal({ triggerAutoSync: true });
  renderAllUI();
  toast(`Rule saved for ${clientSlug}`);
}

function toggleRuleEnabled(id, enabled) {
  const r = STORE.emailRules.find((x) => x.id === id);
  if (!r) return;
  r.enabled = Boolean(enabled);
  reclassifyEmailsByRules();
  persistLocal({ triggerAutoSync: true });
  renderAllUI();
}

function deleteEmailRule(id) {
  const r = STORE.emailRules.find((x) => x.id === id);
  if (!r) return;
  const snap = JSON.parse(JSON.stringify(r));
  const exec = (bucket) => {
    STORE.emailRules = STORE.emailRules.filter((x) => x.id !== id);
    const vId = moveToVault(bucket, { itemType: 'emailRule', label: `${snap.pattern} → ${snap.clientSlug}`, clientSlug: snap.clientSlug || 'all', payload: snap });
    reclassifyEmailsByRules();
    persistLocal({ triggerAutoSync: true });
    pushUndo(`${bucket === 'archive' ? 'Archive' : 'Trash'} rule "${snap.pattern}"`, () => {
      removeVaultEntrySilent(bucket, vId);
      if (!STORE.emailRules.some((x) => x.id === snap.id)) STORE.emailRules.unshift(JSON.parse(JSON.stringify(snap)));
      reclassifyEmailsByRules();
      persistLocal({ triggerAutoSync: true });
      renderAllUI();
    });
    renderAllUI();
    toast(bucket === 'archive' ? 'Email rule archived' : 'Email rule moved to Trash (30 days)', { undo: true });
  };
  openDeleteModal(
    'Archive or trash email rule?',
    `Archive rule "${r.pattern}" → ${r.clientSlug}, or hold to move it to Trash for 30 days.`,
    () => exec('trash'),
    { onArchive: () => exec('archive'), archiveLabel: 'Archive Rule', holdLabel: 'Hold to Trash' }
  );
}

function updateSetting(key, val) {
  STORE.settings[key] = val;
  persistLocal({ triggerAutoSync: false });
  if (key === 'autoSyncSheet' && val && STORE.settings.spreadsheetId) {
    scheduleAutoSheetSync();
  }
  if (key === 'taskAlertsEnabled') {
    renderNotifUI();
    renderBadges();
  }
  toast('Preference saved');
}

function saveRoutineEditor() {
  const raw = document.getElementById('routineEditor')?.value || '';
  const items = raw.split(/\r?\n/).map((l) => l.trim()).filter(Boolean);
  if (items.length === 0) { showNotice('Keep at least one checklist item.'); return; }
  STORE.routine = items;
  persistLocal({ triggerAutoSync: false });
  renderChecklist();
  toast('Daily routine updated');
}

// ---------------------------------------------------------------- Task Drag & Drop + CRUD

// Real-time HubSpot Design Manager-style floating ghost card + live empty drop slot + FLIP displacement
let dndGhostEl = null;
let dndPlaceholderEl = null;
let dndLastDropSig = '';

function ensureCardPlaceholder(cardEl) {
  if (!dndPlaceholderEl) {
    dndPlaceholderEl = document.createElement('div');
    dndPlaceholderEl.className = 'dnd-drop-placeholder';
    dndPlaceholderEl.setAttribute('aria-hidden', 'true');
  }
  if (cardEl) {
    const r = cardEl.getBoundingClientRect();
    dndPlaceholderEl.style.height = `${Math.max(64, Math.round(r.height))}px`;
  }
  return dndPlaceholderEl;
}

function createFloatingGhost(cardEl, clientX, clientY) {
  removeFloatingGhost();
  const r = cardEl.getBoundingClientRect();
  const ghost = cardEl.cloneNode(true);
  ghost.removeAttribute('id');
  ghost.removeAttribute('onmousedown');
  ghost.removeAttribute('onkeydown');
  ghost.classList.remove('dragging', 'kb-focused', 'drop-before', 'drop-after', 'is-drag-source');
  ghost.classList.add('dnd-floating-ghost');
  ghost.style.width = `${Math.round(r.width)}px`;
  ghost.style.height = `${Math.round(r.height)}px`;
  const offsetX = Math.max(12, Math.min(r.width - 12, clientX - r.left));
  const offsetY = Math.max(12, Math.min(r.height - 12, clientY - r.top));
  ghost.dataset.offX = String(offsetX);
  ghost.dataset.offY = String(offsetY);
  ghost.style.transform = `translate3d(${Math.round(clientX - offsetX)}px, ${Math.round(clientY - offsetY)}px, 0) rotate(-1.2deg) scale(1.02)`;
  document.body.appendChild(ghost);
  dndGhostEl = ghost;
  return { offsetX, offsetY };
}

function moveFloatingGhost(clientX, clientY) {
  if (!dndGhostEl) return;
  const offX = Number(dndGhostEl.dataset.offX) || 24;
  const offY = Number(dndGhostEl.dataset.offY) || 20;
  dndGhostEl.style.transform = `translate3d(${Math.round(clientX - offX)}px, ${Math.round(clientY - offY)}px, 0) rotate(-1.2deg) scale(1.02)`;
}

function removeFloatingGhost() {
  if (dndGhostEl?.parentNode) dndGhostEl.parentNode.removeChild(dndGhostEl);
  dndGhostEl = null;
}

function clearDropHints() {
  document.querySelectorAll('.col-body.drag-over,.column.drag-over').forEach((el) => el.classList.remove('drag-over'));
  document.querySelectorAll('.card.drop-before,.card.drop-after').forEach((el) => el.classList.remove('drop-before', 'drop-after'));
}

function dropSlotAtPoint(clientX, clientY, draggedId) {
  const el = document.elementFromPoint(clientX, clientY);
  if (!el || !el.closest) return null;
  let body = el.closest('.col-body');
  if (!body) {
    const colEl = el.closest('.column');
    body = colEl ? colEl.querySelector('.col-body') : null;
  }
  if (!body) return null;
  const cards = [...body.querySelectorAll('.card')].filter((c) => c.id !== `card-${draggedId}` && !c.classList.contains('is-drag-source'));
  let insertBeforeEl = null;
  for (let i = 0; i < cards.length; i += 1) {
    const r = cards[i].getBoundingClientRect();
    if (clientY < r.top + r.height / 2) {
      insertBeforeEl = cards[i];
      break;
    }
  }
  const col = allVisibleCols().find((c) => c.key === body.dataset.col);
  return {
    body,
    insertBeforeEl,
    beforeId: insertBeforeEl ? insertBeforeEl.id.replace('card-', '') : null,
    status: col ? col.statuses[0] : null,
    colStatuses: col ? col.statuses : null,
  };
}

function movePlaceholderWithFlip(targetBody, insertBeforeEl) {
  const ph = dndPlaceholderEl;
  if (!ph || !targetBody) return;
  const sig = `${targetBody.dataset.col || ''}::${insertBeforeEl ? insertBeforeEl.id : '__end__'}`;
  if (sig === dndLastDropSig && ph.parentNode === targetBody) return;
  dndLastDropSig = sig;
  const prevBody = ph.parentNode && ph.parentNode.classList?.contains('col-body') ? ph.parentNode : null;
  const bodies = new Set([targetBody]);
  if (prevBody) bodies.add(prevBody);

  const animate = !document.documentElement.classList.contains('lite-mode');
  const firstRects = new Map();
  if (animate) {
    bodies.forEach((b) => {
      b.querySelectorAll('.card:not(.is-drag-source)').forEach((c) => firstRects.set(c, c.getBoundingClientRect()));
    });
  }
  if (prevBody && prevBody !== targetBody) prevBody.classList.remove('has-dnd-ph');
  targetBody.insertBefore(ph, insertBeforeEl || null);
  targetBody.classList.add('has-dnd-ph');

  if (animate) {
    const moved = [];
    firstRects.forEach((f, c) => {
      if (!c.isConnected) return;
      const l = c.getBoundingClientRect();
      const dy = f.top - l.top;
      if (Math.abs(dy) < 1) return;
      c.style.transition = 'none';
      c.style.transform = `translate3d(0, ${dy}px, 0)`;
      moved.push(c);
    });
    if (moved.length) {
      void moved[0].offsetHeight;
      requestAnimationFrame(() => {
        moved.forEach((c) => {
          c.style.transition = 'transform 0.18s cubic-bezier(0.22, 1, 0.36, 1)';
          c.style.transform = 'translate3d(0, 0, 0)';
          clearTimeout(c._flipClearT);
          c._flipClearT = setTimeout(() => {
            c.style.transition = '';
            c.style.transform = '';
          }, 200);
        });
      });
    }
  }
}

function cardMouseDown(e, id) {
  if (e.button !== 0 || e.target.closest('select,button,input,textarea,a,label')) return;
  pointerDrag = { id, card: e.currentTarget, x: e.clientX, y: e.clientY, active: false };
}

function finishPointerCardDrag(clientX, clientY, cancelled = false) {
  if (!pointerDrag) return;
  const p = pointerDrag;
  pointerDrag = null;
  document.body.style.userSelect = '';
  document.body.classList.remove('is-card-dragging');
  removeFloatingGhost();

  let dropBody = null;
  let dropBeforeId = null;
  let dropStatus = null;
  let dropColStatuses = null;
  if (dndPlaceholderEl && dndPlaceholderEl.parentNode) {
    dropBody = dndPlaceholderEl.closest('.col-body');
    if (dropBody) {
      const col = allVisibleCols().find((c) => c.key === dropBody.dataset.col);
      dropStatus = col ? col.statuses[0] : null;
      dropColStatuses = col ? col.statuses : null;
      let next = dndPlaceholderEl.nextElementSibling;
      while (next && (!next.classList.contains('card') || next.classList.contains('is-drag-source'))) {
        next = next.nextElementSibling;
      }
      dropBeforeId = next ? next.id.replace('card-', '') : null;
    }
    dndPlaceholderEl.parentNode.classList.remove('has-dnd-ph');
    dndPlaceholderEl.parentNode.removeChild(dndPlaceholderEl);
  }
  dndLastDropSig = '';
  p.card?.classList.remove('dragging', 'is-drag-source');
  document.querySelectorAll('.col-body.has-dnd-ph').forEach((b) => b.classList.remove('has-dnd-ph'));
  document.querySelectorAll('.card').forEach((c) => { c.style.transition = ''; c.style.transform = ''; });
  clearDropHints();

  if (!p.active || cancelled) return;
  justDragged = true;
  setTimeout(() => { justDragged = false; }, 280);
  if (dropStatus) {
    applyCardMove(p.id, dropBeforeId, dropStatus, p.id, dropColStatuses).then(() => {
      const landed = document.getElementById(`card-${p.id}`);
      if (landed && !document.documentElement.classList.contains('lite-mode')) {
        landed.classList.add('dnd-land-pop');
        setTimeout(() => landed.classList.remove('dnd-land-pop'), 260);
      }
    });
  }
}

document.addEventListener('mousemove', (e) => {
  if (!pointerDrag) return;
  const p = pointerDrag;
  if (!p.active) {
    if (Math.abs(e.clientX - p.x) + Math.abs(e.clientY - p.y) < 5) return;
    p.active = true;
    const ph = ensureCardPlaceholder(p.card);
    createFloatingGhost(p.card, e.clientX, e.clientY);
    const startBody = p.card.closest('.col-body');
    if (startBody) {
      startBody.insertBefore(ph, p.card);
      startBody.classList.add('has-dnd-ph', 'drag-over');
      dndLastDropSig = '';
    }
    p.card.classList.add('dragging', 'is-drag-source');
    document.body.style.userSelect = 'none';
    document.body.classList.add('is-card-dragging');
  }
  e.preventDefault();
  moveFloatingGhost(e.clientX, e.clientY);
  const slot = dropSlotAtPoint(e.clientX, e.clientY, p.id);
  if (!slot) return;
  clearDropHints();
  slot.body.classList.add('drag-over');
  movePlaceholderWithFlip(slot.body, slot.insertBeforeEl);
  // Gently auto-scroll the board horizontally when near left/right edge
  const boardWrap = document.getElementById('boardWrap');
  if (boardWrap) {
    const wr = boardWrap.getBoundingClientRect();
    if (e.clientX < wr.left + 48) boardWrap.scrollLeft -= 10;
    else if (e.clientX > wr.right - 48) boardWrap.scrollLeft += 10;
  }
});
document.addEventListener('mouseup', (e) => {
  finishPointerCardDrag(e.clientX, e.clientY, false);
});
window.addEventListener('blur', () => {
  finishPointerCardDrag(0, 0, true);
});
document.addEventListener('keydown', (e) => {
  if (e.key === 'Escape' && pointerDrag) finishPointerCardDrag(0, 0, true);
});
document.addEventListener('click', (e) => {
  if (justDragged) { e.preventDefault(); e.stopPropagation(); justDragged = false; }
}, true);

// Shared HTML5 drag & reorder for task rows (List, Table, Overview) with live placeholder/displacement
let dragTaskRowId = null;
let dragRowEl = null;
let dragRowContainer = null;

function onTaskRowDragStart(e, id) {
  if (e.target.closest('input, select, button, textarea, a, label')) { e.preventDefault(); return; }
  dragTaskRowId = id;
  dragRowEl = e.currentTarget;
  dragRowContainer = dragRowEl?.parentElement || null;
  e.dataTransfer.effectAllowed = 'move';
  try { e.dataTransfer.setData('text/plain', `task:${id}`); } catch {}
  requestAnimationFrame(() => {
    dragRowEl?.classList.add('row-dragging', 'row-is-slot');
  });
}
function onTaskRowDragOver(e, targetId) {
  if (!dragTaskRowId || dragTaskRowId === targetId) return;
  const row = e.currentTarget;
  if (!row || !dragRowEl || row === dragRowEl) return;
  const parent = row.parentElement;
  if (!parent || parent !== dragRowContainer) return;
  e.preventDefault();
  e.dataTransfer.dropEffect = 'move';
  const r = row.getBoundingClientRect();
  const after = e.clientY > r.top + r.height / 2;
  const refNode = after ? row.nextSibling : row;
  if (dragRowEl.nextSibling === refNode) return;
  flipMoveElements(parent, '[data-task-id]', () => {
    parent.insertBefore(dragRowEl, refNode);
  }, 'y');
}
function onTaskRowDragLeave(e) {
  e.currentTarget?.classList.remove('row-drop-before', 'row-drop-after');
}
function onTaskRowDrop(e, targetId, isTable = false) {
  let srcId = dragTaskRowId;
  if (!srcId) {
    try {
      const raw = e.dataTransfer?.getData('text/plain') || '';
      if (raw.startsWith('task:')) srcId = raw.slice(5);
    } catch {}
  }
  // Read live visual drop slot directly from DOM order
  let beforeId = null;
  if (dragRowEl && dragRowEl.parentElement) {
    let next = dragRowEl.nextElementSibling;
    while (next && !next.dataset?.taskId) next = next.nextElementSibling;
    beforeId = next?.dataset?.taskId || null;
  } else if (targetId && targetId !== srcId) {
    const r = e.currentTarget?.getBoundingClientRect();
    const after = r ? e.clientY > r.top + r.height / 2 : false;
    const idx = STORE.tasks.findIndex((t) => t.id === targetId);
    if (idx >= 0) beforeId = after ? (STORE.tasks[idx + 1]?.id || null) : targetId;
  }
  onTaskRowDragEnd();
  if (!srcId) return;
  e.preventDefault();
  e.stopPropagation();
  const prevOrder = STORE.tasks.map((t) => t.id);
  const srcIdx = STORE.tasks.findIndex((t) => t.id === srcId);
  if (srcIdx < 0) return;
  const [moved] = STORE.tasks.splice(srcIdx, 1);
  if (beforeId) {
    const toIdx = STORE.tasks.findIndex((t) => t.id === beforeId);
    if (toIdx >= 0) STORE.tasks.splice(toIdx, 0, moved);
    else STORE.tasks.push(moved);
  } else {
    STORE.tasks.push(moved);
  }
  const nextOrder = STORE.tasks.map((t) => t.id);
  if (nextOrder.join('|') === prevOrder.join('|')) return;
  if (currentSort !== 'default') {
    currentSort = 'default';
    try { localStorage.setItem('hubSort', 'default'); } catch {}
    const sel = document.getElementById('sortSelect');
    if (sel) sel.value = 'default';
  }
  if (isTable) tableSort = { key: 'manual', dir: 'asc' };
  persistLocal({ triggerAutoSync: true });
  pushUndo('Reorder tasks', () => {
    const byId = new Map(STORE.tasks.map((t) => [t.id, t]));
    STORE.tasks = prevOrder.map((tid) => byId.get(tid)).filter(Boolean);
    persistLocal({ triggerAutoSync: true });
    renderAllUI();
  });
  renderAllUI();
  toast('Task order updated', { undo: true });
}
function onTaskRowDragEnd() {
  dragTaskRowId = null;
  dragRowEl = null;
  dragRowContainer = null;
  document.querySelectorAll('.row-dragging, .row-is-slot, .row-drop-before, .row-drop-after').forEach((el) => {
    el.classList.remove('row-dragging', 'row-is-slot', 'row-drop-before', 'row-drop-after');
    el.style.transition = '';
    el.style.transform = '';
  });
}

function cardClick(id) { if (!justDragged) openDetail(id); }
function cardKey(e, id) {
  if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); openDetail(id); return; }
  if (!e.ctrlKey || !e.key.startsWith('Arrow')) return;
  e.preventDefault();
  const card = document.getElementById(`card-${id}`);
  const body = card ? card.closest('.col-body') : null;
  if (!body) return;
  const cols = allVisibleCols();
  if (e.key === 'ArrowLeft' || e.key === 'ArrowRight') {
    const i = cols.findIndex((c) => c.key === body.dataset.col);
    const j = e.key === 'ArrowLeft' ? i - 1 : i + 1;
    if (j >= 0 && j < cols.length) applyCardMove(id, null, cols[j].statuses[0], id);
    return;
  }
  const sibs = [...body.querySelectorAll('.card')];
  const i = sibs.indexOf(card);
  const col = cols.find((c) => c.key === body.dataset.col);
  if (e.key === 'ArrowUp' && i > 0) applyCardMove(id, sibs[i - 1].id.replace('card-', ''), col?.statuses[0], id);
  else if (e.key === 'ArrowDown' && i < sibs.length - 1) {
    const before = i + 2 < sibs.length ? sibs[i + 2].id.replace('card-', '') : null;
    applyCardMove(id, before, col?.statuses[0], id);
  }
}
function moveCardUp(id) {
  const card = document.getElementById(`card-${id}`);
  const body = card?.closest('.col-body');
  if (!body) return;
  const sibs = [...body.querySelectorAll('.card')];
  const i = sibs.indexOf(card);
  if (i <= 0) { toast('Already first'); return; }
  const col = allVisibleCols().find((c) => c.key === body.dataset.col);
  applyCardMove(id, sibs[i - 1].id.replace('card-', ''), col?.statuses[0], id);
}
function moveCardDown(id) {
  const card = document.getElementById(`card-${id}`);
  const body = card?.closest('.col-body');
  if (!body) return;
  const sibs = [...body.querySelectorAll('.card')];
  const i = sibs.indexOf(card);
  if (i < 0 || i >= sibs.length - 1) { toast('Already last'); return; }
  const before = i + 2 < sibs.length ? sibs[i + 2].id.replace('card-', '') : null;
  const col = allVisibleCols().find((c) => c.key === body.dataset.col);
  applyCardMove(id, before, col?.statuses[0], id);
}

async function applyCardMove(id, beforeId, status, focusId, colStatuses = null) {
  const item = findTask(id);
  if (!item) return;
  const prevOrder = STORE.tasks.map((t) => t.id);
  const prevStatus = item.status;
  const prevBlocker = item.blocker;
  let blocker = item.blocker;
  if (status === 'blocked' && item.status !== 'blocked') {
    const reason = await hubPrompt('Blocker reason:', 'Waiting on client approval', 'Mark as Blocked');
    if (reason === null) return;
    blocker = reason;
  } else if (status !== 'blocked') {
    blocker = null;
  }
  const now = new Date().toISOString();
  const statusChanged = item.status !== status;
  item.status = status;
  item.blocker = blocker;
  if (status === 'progress' && !item.started) item.started = now;
  if (status === 'done' && !item.done) item.done = now;

  STORE.tasks = STORE.tasks.filter((t) => t.id !== id);
  let idx = beforeId ? STORE.tasks.findIndex((t) => t.id === beforeId) : -1;
  if (idx === -1) {
    let last = -1;
    const matchStatuses = Array.isArray(colStatuses) && colStatuses.length ? colStatuses : [status];
    STORE.tasks.forEach((t, i) => { if (matchStatuses.includes(t.status)) last = i; });
    idx = last >= 0 ? last + 1 : STORE.tasks.length;
  }
  STORE.tasks.splice(idx, 0, item);
  let switchedToDefault = false;
  if (currentSort !== 'default') {
    currentSort = 'default';
    switchedToDefault = true;
    try { localStorage.setItem('hubSort', 'default'); } catch {}
    const sel = document.getElementById('sortSelect');
    if (sel) sel.value = 'default';
  }
  if (statusChanged) {
    recordTaskActorEvent(item, { actor: 'human', action: 'Status changed', detail: `${statusLabel(prevStatus)} → ${statusLabel(status)}`, fromStatus: prevStatus, toStatus: status });
    logActivity('task', `Moved "${item.title}" to ${statusLabel(status)}`, item.client, { actor: 'human', taskId: item.id, fromStatus: prevStatus, toStatus: status, actionKind: 'move_task' });
  }
  pushUndo(statusChanged ? 'Move task' : 'Reorder task', () => {
    item.status = prevStatus;
    item.blocker = prevBlocker;
    const byId = new Map(STORE.tasks.map((t) => [t.id, t]));
    STORE.tasks = prevOrder.map((tid) => byId.get(tid)).filter(Boolean);
    persistLocal({ triggerAutoSync: true });
    renderAllUI();
  });
  persistLocal({ triggerAutoSync: true });
  renderAllUI();
  if (focusId) document.getElementById(`card-${focusId}`)?.focus();
  toast(statusChanged ? 'Card moved' : (switchedToDefault ? 'Reordered (Sort set to Default)' : 'Card reordered'), { undo: true });
}

async function moveTask(id, status) {
  const item = findTask(id);
  if (!item) return;
  let blocker = null;
  if (status === 'blocked') {
    blocker = await hubPrompt('Blocker reason:', 'Waiting on client approval', 'Mark as Blocked');
    if (blocker === null) { renderAll(); return; }
  }
  const prevSnap = JSON.parse(JSON.stringify(item));
  const prevStatus = item.status;
  const now = new Date().toISOString();
  item.status = status;
  item.updatedAt = now;
  if ((status === 'progress' || status === 'review' || status === 'blocked') && !item.started) item.started = now;
  if (status === 'done') { if (!item.done) item.done = now; }
  else item.done = '';
  item.blocker = status === 'blocked' ? blocker : null;
  recordTaskActorEvent(item, { actor: 'human', action: 'Status changed', detail: `${statusLabel(prevStatus)} → ${statusLabel(status)}${blocker ? ` (${blocker})` : ''}`, fromStatus: prevStatus, toStatus: status });
  logActivity('task', `Moved "${item.title}" → ${statusLabel(status)}`, item.client, { actor: 'human', taskId: item.id, fromStatus: prevStatus, toStatus: status, actionKind: 'move_task' });
  persistLocal({ triggerAutoSync: true });
  pushUndo(`Move "${item.title}"`, () => {
    const idx = STORE.tasks.findIndex((x) => x.id === id);
    if (idx >= 0) STORE.tasks[idx] = prevSnap;
    persistLocal({ triggerAutoSync: true });
    renderAllUI();
    if (subtaskTreeTaskId === id) renderSubtaskTree();
  });
  renderAllUI();
  if (subtaskTreeTaskId === id) renderSubtaskTree();
  toast(`Task moved → ${statusLabel(status)}`, { undo: true });
}

function archiveOrDeleteCurrentDetail() {
  if (!currentDetailId) return;
  const id = currentDetailId;
  closeModal('detailOverlay');
  deleteTask(id);
}

function deleteTask(id) {
  const t = findTask(id);
  if (!t) return;
  const snap = JSON.parse(JSON.stringify(t));
  const exec = (bucket) => {
    const card = document.getElementById(`card-${id}`);
    const finish = () => {
      if (STORE.activeTimer?.taskId === id) STORE.activeTimer = null;
      selectedTaskIds.delete(id);
      STORE.tasks = STORE.tasks.filter((x) => x.id !== id);
      const vId = moveToVault(bucket, { itemType: 'task', label: snap.title, clientSlug: snap.client || 'all', payload: snap });
      logActivity('task', `${bucket === 'archive' ? 'Archived' : 'Trashed'} "${snap.title}"`, snap.client || '');
      persistLocal({ triggerAutoSync: true });
      pushUndo(`${bucket === 'archive' ? 'Archive' : 'Trash'} "${snap.title}"`, () => {
        removeVaultEntrySilent(bucket, vId);
        if (!STORE.tasks.some((x) => x.id === snap.id)) STORE.tasks.unshift(JSON.parse(JSON.stringify(snap)));
        persistLocal({ triggerAutoSync: true });
        renderAllUI();
      });
      renderAllUI();
      toast(bucket === 'archive' ? `Archived "${snap.title}"` : `Moved "${snap.title}" to Trash (30 days)`, { undo: true });
    };
    if (card) { card.classList.add('removing'); setTimeout(finish, 200); }
    else finish();
  };
  openDeleteModal(
    'Archive or trash task?',
    `Archive "${t.title}" to keep it in the Archive tab, or hold to move it to Trash for 30 days.`,
    () => exec('trash'),
    { onArchive: () => exec('archive'), archiveLabel: 'Archive Task', holdLabel: 'Hold to Trash' }
  );
}

function openDetail(id) {
  const t = findTask(id);
  if (!t) return;
  currentDetailId = id;
  document.getElementById('dId').textContent = t.id;
  document.getElementById('dTitle').innerHTML = linkifySafeHtml(t.title);
  document.getElementById('dClient').textContent = t.client;
  const _dSt = document.getElementById('dStatus');
  const _dPr = document.getElementById('dPriority');
  const _dDu = document.getElementById('dDue');
  if (_dSt) _dSt.textContent = statusLabel(t.status);
  if (_dPr) _dPr.textContent = t.priority || 'normal';
  if (_dDu) _dDu.textContent = t.due || '—';
  document.getElementById('dCreated').textContent = (t.created || '—').replace('T', ' ').slice(0, 19);
  document.getElementById('dBlocker').innerHTML = t.blocker ? linkifySafeHtml(t.blocker) : 'None — click to add';
  document.getElementById('dBlocker').classList.toggle('is-empty', !t.blocker);
  document.getElementById('dNotes').innerHTML = t.notes ? linkifySafeHtml(t.notes) : 'Click to write task details, scope, or links…';
  document.getElementById('dNotes').classList.toggle('is-empty', !t.notes);
  document.getElementById('dTitleEdit').value = t.title || '';
  document.getElementById('dNotesEdit').value = t.notes || '';
  ['title', 'notes', 'blocker'].forEach((f) => resetInlineTaskFieldDisplay(f));
  const pill = document.getElementById('dAutoSaveBadge');
  if (pill) { pill.textContent = 'Auto-saves on edit'; pill.classList.remove('saved'); }
  populateStatusSelect('dStatusSel', t.status);
  document.getElementById('dPrioritySel').value = t.priority || 'normal';
  document.getElementById('dDueEdit').value = t.due || '';
  if (document.getElementById('dDueTimeEdit')) document.getElementById('dDueTimeEdit').value = t.dueTime || '';
  if (document.getElementById('dDurationEdit')) document.getElementById('dDurationEdit').value = String(t.durationMin || 60);
  document.getElementById('dBlockerEdit').value = t.blocker || '';
  refreshDetailSlotConflict();
  renderDetailSubtasks(t);
  renderDetailTimer(t);
  renderDetailAssets(t);
  renderDetailActorBadgesAndTrail(t);
  applyDetailSectionOrder();
  wireDetailSectionDrag();
  showModal('detailOverlay');
  requestAnimationFrame(() => wireCollapsibleBoxes(document.getElementById('detailOverlay')));
}

function applyDetailSectionOrder() {
  const host = document.getElementById('dReorderSections');
  if (!host) return;
  const available = ['timer', 'assets', 'activity'];
  let order = [...available];
  try {
    const saved = JSON.parse(localStorage.getItem(DETAIL_SEC_ORDER_KEY) || '[]');
    if (Array.isArray(saved) && saved.length) {
      const filtered = saved.filter((k) => available.includes(k));
      order = [...filtered, ...available.filter((k) => !filtered.includes(k))];
    }
  } catch {}
  order.forEach((key) => {
    const el = host.querySelector(`.d-reorder-sec[data-sec="${key}"]`);
    if (el) host.appendChild(el);
  });
}

function wireDetailSectionDrag() {
  const host = document.getElementById('dReorderSections');
  if (!host || host.dataset.dragWired) return;
  host.dataset.dragWired = '1';
  host.addEventListener('dragstart', (e) => {
    const sec = e.target.closest('.d-reorder-sec');
    if (!sec) return;
    if (e.target.closest('input, textarea, select, button, a, .subtask-row')) {
      if (!e.target.closest('.drag-grip')) { e.preventDefault(); return; }
    }
    dragDetailSec = sec.dataset.sec;
    sec.classList.add('sec-dragging');
    e.dataTransfer.effectAllowed = 'move';
    try { e.dataTransfer.setData('text/plain', `sec:${dragDetailSec}`); } catch {}
  });
  host.addEventListener('dragover', (e) => {
    if (!dragDetailSec) return;
    e.preventDefault();
    const target = e.target.closest('.d-reorder-sec');
    if (!target || target.dataset.sec === dragDetailSec) return;
    const r = target.getBoundingClientRect();
    const draggedEl = host.querySelector(`.d-reorder-sec[data-sec="${dragDetailSec}"]`);
    if (!draggedEl) return;
    if (e.clientY < r.top + r.height / 2) host.insertBefore(draggedEl, target);
    else host.insertBefore(draggedEl, target.nextSibling);
  });
  host.addEventListener('drop', (e) => {
    if (!dragDetailSec) return;
    e.preventDefault();
  });
  host.addEventListener('dragend', () => {
    host.querySelectorAll('.d-reorder-sec').forEach((el) => el.classList.remove('sec-dragging'));
    if (dragDetailSec) {
      const ord = [...host.querySelectorAll('.d-reorder-sec')].map((el) => el.dataset.sec);
      try { localStorage.setItem(DETAIL_SEC_ORDER_KEY, JSON.stringify(ord)); } catch {}
    }
    dragDetailSec = null;
  });
}

// ---------------------------------------------------------------- Subtasks & Live Task Timer

function ensureTaskExtras(t) {
  if (!t) return;
  if (!Array.isArray(t.subtasks)) t.subtasks = [];
  if (!Array.isArray(t.timeLogs)) t.timeLogs = [];
}

function getTaskSubtaskStats(t) {
  const list = Array.isArray(t?.subtasks) ? t.subtasks : [];
  const total = list.length;
  const done = list.filter((s) => Boolean(s.done)).length;
  return { done, total, pct: total ? Math.round((done / total) * 100) : 0 };
}

function getTaskLoggedMinutes(t) {
  const list = Array.isArray(t?.timeLogs) ? t.timeLogs : [];
  return list.reduce((sum, l) => sum + (Number(l.minutes) || 0), 0);
}

function formatMinutes(m) {
  const mins = Math.max(0, Math.round(Number(m) || 0));
  if (mins < 60) return `${mins}m`;
  const h = Math.floor(mins / 60);
  const rem = mins % 60;
  return rem ? `${h}h ${rem}m` : `${h}h`;
}

function formatElapsedMs(ms) {
  const totalSec = Math.max(0, Math.floor((Number(ms) || 0) / 1000));
  const h = Math.floor(totalSec / 3600);
  const m = Math.floor((totalSec % 3600) / 60);
  const s = totalSec % 60;
  const pad = (n) => String(n).padStart(2, '0');
  return h > 0 ? `${pad(h)}:${pad(m)}:${pad(s)}` : `${pad(m)}:${pad(s)}`;
}

function normalizeSubtask(s) {
  const status = s?.status ? String(s.status) : (s?.done ? 'done' : 'queue');
  return {
    id: s?.id || `sub-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 5)}`,
    text: String(s?.text || 'Untitled subtask'),
    notes: String(s?.notes || ''),
    priority: ['urgent', 'high', 'normal', 'low'].includes(String(s?.priority || '').toLowerCase()) ? String(s.priority).toLowerCase() : 'normal',
    due: String(s?.due || ''),
    status,
    done: status === 'done',
    parentId: s?.parentId || null,
    neonColor: s?.neonColor || '',
    updatedAt: s?.updatedAt || new Date().toISOString(),
  };
}

function getSubtaskNeonColor(status) {
  switch (status) {
    case 'done': return '#39ff14';
    case 'progress': return '#ffbe0b';
    case 'review': return '#a855f7';
    case 'blocked': return '#ff3b6b';
    case 'next': return '#00f0ff';
    case 'queue': return '#ff7b00';
    default: return '#00ffa3';
  }
}

function getSubtaskWireHue(sub, idx = 0) {
  if (sub?.neonColor && /^#[0-9a-f]{6}$/i.test(sub.neonColor)) return sub.neonColor;
  let hash = idx;
  const s = String(sub?.id || '');
  for (let i = 0; i < s.length; i += 1) hash = ((hash * 31) + s.charCodeAt(i)) >>> 0;
  return NEON_SPECTRUM[hash % NEON_SPECTRUM.length];
}

function isSubtaskDescendant(subs, candidateParentId, movingId) {
  if (!candidateParentId || candidateParentId === movingId) return candidateParentId === movingId;
  const byId = new Map(subs.map((x) => [x.id, x]));
  let cur = byId.get(candidateParentId);
  const seen = new Set();
  while (cur && !seen.has(cur.id)) {
    if (cur.id === movingId) return true;
    seen.add(cur.id);
    cur = cur.parentId ? byId.get(cur.parentId) : null;
  }
  return false;
}

function renderDetailSubtasks(t) {
  const countEl = document.getElementById('dSubtaskCount');
  const fillEl = document.getElementById('dSubtaskBarFill');
  const listEl = document.getElementById('dSubtaskList');
  if (!t || !listEl) return;
  ensureTaskExtras(t);
  t.subtasks = t.subtasks.map(normalizeSubtask);
  const stats = getTaskSubtaskStats(t);
  if (countEl) countEl.textContent = `${stats.done}/${stats.total} done`;
  if (fillEl) fillEl.style.width = `${stats.pct}%`;
  if (!t.subtasks.length) {
    listEl.innerHTML = '<div class="d-extras-empty">No subtasks yet. Add one below or click <b>Waterfall Tree</b> to map nested branches.</div>';
    return;
  }
  const byId = new Map(t.subtasks.map((x) => [x.id, x]));
  const depthOf = (s) => {
    let d = 0; let cur = s; const seen = new Set();
    while (cur?.parentId && byId.has(cur.parentId) && !seen.has(cur.id)) {
      seen.add(cur.id); cur = byId.get(cur.parentId); d += 1;
    }
    return Math.min(d, 4);
  };
  listEl.innerHTML = t.subtasks.map((s, idx) => `<div class="subtask-row ${s.status === 'done' ? 'done' : ''}" draggable="true" ondragstart="onDetailSubDragStart(event,'${esc(s.id)}')" ondragover="onDetailSubDragOver(event,'${esc(s.id)}')" ondragleave="onDetailSubDragLeave(event)" ondrop="onDetailSubDrop(event,'${esc(s.id)}')" ondragend="onDetailSubDragEnd()" style="padding-left:${depthOf(s) * 16}px">
    <span class="sub-drag-grip" title="Drag to reorder">⋮⋮</span>
    <input type="checkbox" ${s.status === 'done' ? 'checked' : ''} onchange="toggleSubtask('${esc(s.id)}')" aria-label="Toggle ${esc(s.text)}">
    <span role="button" tabindex="0" class="subtask-title-btn inline-editable" data-sub-id="${esc(s.id)}" onclick="startSubtaskInlineEdit('${esc(s.id)}', this, event)" onkeydown="if(event.key==='Enter'||event.key===' '){event.preventDefault();startSubtaskInlineEdit('${esc(s.id)}', this, event);}" title="Click to edit">${linkifySafeHtml(s.text)}</span>
    <select class="sub-status-sel" style="border-left:2.5px solid ${getSubtaskWireHue(s, idx)}" onchange="setSubtaskStatus('${esc(s.id)}',this.value,'${esc(t.id)}')" aria-label="Status for ${esc(s.text)}">${buildStatusOptionsHtml(s.status)}</select>
    <button type="button" class="subtask-del" onclick="openSubtaskTreeModal('${esc(t.id)}','${esc(s.id)}')" title="Waterfall Tree" aria-label="Open in Waterfall Tree">⑃</button>
    <button type="button" class="subtask-del" onclick="deleteSubtask('${esc(s.id)}')" title="Remove" aria-label="Remove subtask">×</button>
  </div>`).join('');
}

let subPlaceholderEl = null;
let subDragRowEl = null;

function ensureSubPlaceholder(refRow) {
  if (!subPlaceholderEl) {
    subPlaceholderEl = document.createElement('div');
    subPlaceholderEl.className = 'dnd-sub-placeholder';
    subPlaceholderEl.setAttribute('aria-hidden', 'true');
  }
  if (refRow) {
    subPlaceholderEl.style.height = `${Math.max(34, Math.round(refRow.getBoundingClientRect().height))}px`;
  }
  return subPlaceholderEl;
}

function onDetailSubDragStart(e, subId) {
  if (e.target.closest('input, select, button, textarea, a')) { e.preventDefault(); return; }
  e.stopPropagation();
  dragSubtaskId = subId;
  const row = e.currentTarget;
  subDragRowEl = row;
  e.dataTransfer.effectAllowed = 'move';
  try { e.dataTransfer.setData('text/plain', `sub:${subId}`); } catch {}
  const list = document.getElementById('dSubtaskList');
  if (row && list) {
    // Crisp detached drag image matching HubSpot Design Manager feel
    const ph = ensureSubPlaceholder(row);
    requestAnimationFrame(() => {
      if (!dragSubtaskId || !row.isConnected) return;
      row.classList.add('sub-dragging', 'sub-is-source');
      list.insertBefore(ph, row);
    });
  }
}
function onDetailSubDragOver(e, targetId) {
  if (!dragSubtaskId) return;
  const row = e.currentTarget;
  const list = document.getElementById('dSubtaskList');
  if (!row || !list || row.classList.contains('sub-is-source')) return;
  e.preventDefault();
  e.stopPropagation();
  e.dataTransfer.dropEffect = 'move';
  const r = row.getBoundingClientRect();
  const after = e.clientY > r.top + r.height / 2;
  const ph = ensureSubPlaceholder();
  const refNode = after ? row.nextSibling : row;
  if (ph.nextSibling === refNode && ph.parentNode === list) return;
  flipMoveElements(list, '.subtask-row:not(.sub-is-source)', () => {
    list.insertBefore(ph, refNode);
  }, 'y');
}
function onDetailSubDragLeave(e) {
  e.currentTarget?.classList.remove('sub-drop-before', 'sub-drop-after');
}
function onDetailSubDrop(e, targetId) {
  let srcId = dragSubtaskId;
  if (!srcId) {
    try {
      const raw = e.dataTransfer?.getData('text/plain') || '';
      if (raw.startsWith('sub:')) srcId = raw.slice(4);
    } catch {}
  }
  const list = document.getElementById('dSubtaskList');
  let nextBeforeId = null;
  let usedPh = false;
  if (subPlaceholderEl && list && subPlaceholderEl.parentNode === list) {
    usedPh = true;
    let cur = subPlaceholderEl.nextElementSibling;
    while (cur && (!cur.classList.contains('subtask-row') || cur.classList.contains('sub-is-source'))) {
      cur = cur.nextElementSibling;
    }
    const titleEl = cur?.querySelector?.('[data-sub-id]');
    nextBeforeId = titleEl?.dataset?.subId || null;
  }
  const row = e.currentTarget;
  const after = row ? (e.clientY > row.getBoundingClientRect().top + row.getBoundingClientRect().height / 2) : false;
  onDetailSubDragEnd();
  if (!srcId) return;
  e.preventDefault();
  e.stopPropagation();
  const t = findTask(currentDetailId);
  if (!t) return;
  ensureTaskExtras(t);
  const prev = JSON.parse(JSON.stringify(t.subtasks));
  const fromIdx = t.subtasks.findIndex((s) => s.id === srcId);
  if (fromIdx < 0) return;
  const [moved] = t.subtasks.splice(fromIdx, 1);
  if (usedPh) {
    if (nextBeforeId) {
      const toIdx = t.subtasks.findIndex((s) => s.id === nextBeforeId);
      if (toIdx >= 0) t.subtasks.splice(toIdx, 0, moved);
      else t.subtasks.push(moved);
    } else {
      t.subtasks.push(moved);
    }
  } else {
    let toIdx = t.subtasks.findIndex((s) => s.id === targetId);
    if (toIdx < 0) { t.subtasks.splice(fromIdx, 0, moved); return; }
    if (after) toIdx += 1;
    t.subtasks.splice(toIdx, 0, moved);
  }
  if (t.subtasks.map((s) => s.id).join('|') === prev.map((s) => s.id).join('|')) return;
  persistLocal({ triggerAutoSync: true });
  pushUndo('Reorder subtasks', () => {
    const target = findTask(t.id);
    if (target) target.subtasks = prev;
    persistLocal({ triggerAutoSync: true });
    if (currentDetailId === t.id) renderDetailSubtasks(target);
    if (subtaskTreeTaskId === t.id) renderSubtaskTree();
  });
  renderDetailSubtasks(t);
  if (subtaskTreeTaskId === t.id) renderSubtaskTree();
  toast('Subtasks reordered', { undo: true });
}
function onDetailSubDragEnd() {
  dragSubtaskId = null;
  subDragRowEl = null;
  if (subPlaceholderEl?.parentNode) subPlaceholderEl.parentNode.removeChild(subPlaceholderEl);
  document.querySelectorAll('#dSubtaskList .subtask-row').forEach((el) => {
    el.classList.remove('sub-dragging', 'sub-is-source', 'sub-drop-before', 'sub-drop-after');
    el.style.transition = '';
    el.style.transform = '';
  });
}

function addSubtask(parentId = null, customText = null, taskId = null) {
  const t = findTask(taskId || currentDetailId);
  const inp = customText === null ? document.getElementById('dSubtaskInput') : null;
  if (!t) return null;
  const text = (customText !== null ? String(customText) : String(inp?.value || '')).trim();
  if (!text) return null;
  if (!assertNoSecrets({ Subtask: text }, 'subtask')) return null;
  ensureTaskExtras(t);
  t.subtasks = t.subtasks.map(normalizeSubtask);
  const prev = JSON.parse(JSON.stringify(t.subtasks));
  const neonColor = NEON_SPECTRUM[t.subtasks.length % NEON_SPECTRUM.length];
  const sub = {
    id: `sub-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 5)}`,
    text,
    notes: '',
    priority: 'normal',
    due: '',
    status: 'queue',
    done: false,
    parentId: parentId || null,
    neonColor,
    updatedAt: new Date().toISOString(),
  };
  t.subtasks.push(sub);
  if (inp) inp.value = '';
  wtInlineChildParentId = null;
  persistLocal({ triggerAutoSync: true });
  pushUndo(`Add subtask "${text}"`, () => {
    const target = findTask(t.id);
    if (target) target.subtasks = prev;
    persistLocal({ triggerAutoSync: true });
    if (currentDetailId === t.id) renderDetailSubtasks(target);
    if (subtaskTreeTaskId === t.id) renderSubtaskTree();
    renderAllUI();
  });
  if (currentDetailId === t.id) renderDetailSubtasks(t);
  if (subtaskTreeTaskId === t.id) { focusedSubtaskId = sub.id; renderSubtaskTree(); }
  renderAll();
  toast(parentId ? `Child subtask added` : 'Subtask added', { undo: true });
  return sub;
}

function setSubtaskStatus(subId, newStatus, taskId = null) {
  const t = findTask(taskId || subtaskTreeTaskId || currentDetailId);
  if (!t) return;
  ensureTaskExtras(t);
  t.subtasks = t.subtasks.map(normalizeSubtask);
  const sub = t.subtasks.find((s) => s.id === subId);
  if (!sub) return;
  const prev = JSON.parse(JSON.stringify(sub));
  sub.status = String(newStatus || 'queue');
  sub.done = sub.status === 'done';
  sub.updatedAt = new Date().toISOString();
  persistLocal({ triggerAutoSync: true });
  pushUndo(`Subtask "${sub.text}" → ${statusLabel(sub.status)}`, () => {
    const target = findTask(t.id);
    const idx = target?.subtasks?.findIndex((x) => x.id === subId);
    if (idx >= 0) target.subtasks[idx] = prev;
    persistLocal({ triggerAutoSync: true });
    if (currentDetailId === t.id) renderDetailSubtasks(target);
    if (subtaskTreeTaskId === t.id) renderSubtaskTree();
    renderAllUI();
  });
  if (currentDetailId === t.id) renderDetailSubtasks(t);
  if (subtaskTreeTaskId === t.id) renderSubtaskTree();
  renderAll();
  toast(`Subtask → ${statusLabel(sub.status)}`, { undo: true });
}

function cycleSubtaskStatus(subId, delta, taskId = null) {
  const t = findTask(taskId || subtaskTreeTaskId || currentDetailId);
  if (!t) return;
  ensureTaskExtras(t);
  t.subtasks = t.subtasks.map(normalizeSubtask);
  const sub = t.subtasks.find((s) => s.id === subId);
  if (!sub) return;
  const opts = getAllStatusOptions();
  const idx = Math.max(0, opts.findIndex((o) => o.value === sub.status));
  const next = opts[(idx + delta + opts.length) % opts.length];
  if (next) setSubtaskStatus(sub.id, next.value, t.id);
}

function toggleSubtask(subId, taskId = null) {
  const t = findTask(taskId || subtaskTreeTaskId || currentDetailId);
  if (!t) return;
  ensureTaskExtras(t);
  t.subtasks = t.subtasks.map(normalizeSubtask);
  const sub = t.subtasks.find((s) => s.id === subId);
  if (!sub) return;
  setSubtaskStatus(subId, sub.status === 'done' ? 'progress' : 'done', t.id);
}

function deleteSubtask(subId, taskId = null) {
  const t = findTask(taskId || subtaskTreeTaskId || currentDetailId);
  if (!t) return;
  ensureTaskExtras(t);
  t.subtasks = t.subtasks.map(normalizeSubtask);
  const prev = JSON.parse(JSON.stringify(t.subtasks));
  const targetSub = t.subtasks.find((s) => s.id === subId);
  if (!targetSub) return;
  const toRemove = new Set([subId]);
  let changed = true;
  while (changed) {
    changed = false;
    t.subtasks.forEach((s) => {
      if (s.parentId && toRemove.has(s.parentId) && !toRemove.has(s.id)) {
        toRemove.add(s.id);
        changed = true;
      }
    });
  }
  t.subtasks = t.subtasks.filter((s) => !toRemove.has(s.id));
  if (focusedSubtaskId && toRemove.has(focusedSubtaskId)) {
    focusedSubtaskId = targetSub.parentId || t.subtasks[0]?.id || null;
  }
  persistLocal({ triggerAutoSync: true });
  pushUndo(`Remove subtask "${targetSub.text}"`, () => {
    const target = findTask(t.id);
    if (target) target.subtasks = prev;
    persistLocal({ triggerAutoSync: true });
    if (currentDetailId === t.id) renderDetailSubtasks(target);
    if (subtaskTreeTaskId === t.id) renderSubtaskTree();
    renderAllUI();
  });
  if (currentDetailId === t.id) renderDetailSubtasks(t);
  if (subtaskTreeTaskId === t.id) renderSubtaskTree();
  renderAll();
  toast(toRemove.size > 1 ? `Removed subtask branch (${toRemove.size} items)` : 'Subtask removed', { undo: true });
}

// ---------------------------------------------------------------- Animated Neon Waterfall Subtask Tree Popup

function openSubtaskTreeModal(taskId, focusSubId = null) {
  const t = findTask(taskId || focusedTaskId || currentDetailId);
  if (!t) { toast('Focus or open a task first'); return; }
  ensureTaskExtras(t);
  t.subtasks = t.subtasks.map(normalizeSubtask);
  subtaskTreeTaskId = t.id;
  // Collapsed by default so 100% of the waterfall canvas is visible; opens on node click or explicit focusSubId
  focusedSubtaskId = focusSubId || null;
  wtInlineChildParentId = null;
  showModal('subtaskTreeOverlay');
  renderSubtaskTree();
  const canvas = document.getElementById('wtCanvas');
  if (window.ResizeObserver && canvas) {
    if (wtResizeObserver) wtResizeObserver.disconnect();
    wtResizeObserver = new ResizeObserver(() => {
      if (subtaskTreeTaskId) drawSubtaskTreeWires();
    });
    wtResizeObserver.observe(canvas);
  }
  setTimeout(() => {
    const inp = document.getElementById('wtRootSubInput');
    if (t.subtasks.length === 0 && inp) inp.focus();
    else canvas?.focus();
  }, 80);
}

function closeSubtaskTreeModal() {
  if (wtResizeObserver) { wtResizeObserver.disconnect(); wtResizeObserver = null; }
  subtaskTreeTaskId = null;
  wtInlineChildParentId = null;
  closeModal('subtaskTreeOverlay');
}

function handleWtRootStatusChange(newStatus) {
  if (!subtaskTreeTaskId) return;
  moveTask(subtaskTreeTaskId, newStatus);
}

function addSubtaskFromTree(parentId) {
  if (!subtaskTreeTaskId) return;
  const inp = document.getElementById('wtRootSubInput');
  const txt = inp?.value || '';
  if (!txt.trim()) { inp?.focus(); return; }
  addSubtask(parentId, txt, subtaskTreeTaskId);
  if (inp) inp.value = '';
}

function openInlineChildInput(parentId) {
  wtInlineChildParentId = parentId || '__root__';
  if (parentId) focusedSubtaskId = parentId;
  renderSubtaskTree();
  setTimeout(() => {
    const inp = document.getElementById('wtInlineChildInput');
    inp?.focus();
  }, 30);
}

function submitInlineChildInput(parentId) {
  const inp = document.getElementById('wtInlineChildInput');
  const val = inp?.value?.trim() || '';
  if (!val) { inp?.focus(); return; }
  addSubtask(parentId === '__root__' ? null : parentId, val, subtaskTreeTaskId);
}

function cancelInlineChildInput() {
  wtInlineChildParentId = null;
  renderSubtaskTree();
}

function selectWtSubtask(subId) {
  focusedSubtaskId = subId;
  highlightFocusedWtNode();
  renderWtInspector();
}

function closeWtInspector() {
  if (!focusedSubtaskId) {
    const host = document.getElementById('wtInspector');
    if (host) { host.classList.remove('is-open'); host.setAttribute('aria-hidden', 'true'); }
    return;
  }
  focusedSubtaskId = null;
  highlightFocusedWtNode();
  renderWtInspector();
}

function saveWtInspectorDetails(subId) {
  const t = findTask(subtaskTreeTaskId);
  if (!t) return;
  ensureTaskExtras(t);
  t.subtasks = t.subtasks.map(normalizeSubtask);
  const sub = t.subtasks.find((s) => s.id === subId);
  if (!sub) return;
  const prev = JSON.parse(JSON.stringify(t.subtasks));
  const titleEl = document.getElementById('wtiTitle');
  const notesEl = document.getElementById('wtiNotes');
  const statusEl = document.getElementById('wtiStatus');
  const priEl = document.getElementById('wtiPriority');
  const dueEl = document.getElementById('wtiDue');
  const parentEl = document.getElementById('wtiParent');
  sub.text = (titleEl?.value || '').trim() || sub.text;
  sub.notes = notesEl?.value || '';
  sub.status = statusEl?.value || sub.status;
  sub.done = sub.status === 'done';
  sub.priority = priEl?.value || 'normal';
  sub.due = dueEl?.value || '';
  const newPid = parentEl?.value === '__root__' ? null : (parentEl?.value || null);
  if (!isSubtaskDescendant(t.subtasks, newPid, sub.id)) {
    sub.parentId = newPid;
  }
  sub.updatedAt = new Date().toISOString();
  persistLocal({ triggerAutoSync: true });
  pushUndo(`Update subtask "${sub.text}"`, () => {
    const target = findTask(t.id);
    if (target) target.subtasks = prev;
    persistLocal({ triggerAutoSync: true });
    if (currentDetailId === t.id) renderDetailSubtasks(target);
    if (subtaskTreeTaskId === t.id) renderSubtaskTree();
    renderAllUI();
  });
  if (currentDetailId === t.id) renderDetailSubtasks(t);
  renderSubtaskTree();
  renderAll();
  toast('Subtask details saved', { undo: true });
}

function addChildFromInspector(parentId) {
  const inp = document.getElementById('wtiChildInput');
  const txt = inp?.value?.trim() || '';
  if (!txt) { inp?.focus(); return; }
  addSubtask(parentId, txt, subtaskTreeTaskId);
}

function reparentSubtask(subId, newParentId) {
  const t = findTask(subtaskTreeTaskId);
  if (!t || !subId) return;
  ensureTaskExtras(t);
  t.subtasks = t.subtasks.map(normalizeSubtask);
  const sub = t.subtasks.find((s) => s.id === subId);
  if (!sub) return;
  const targetPid = newParentId === '__root__' ? null : (newParentId || null);
  if (sub.parentId === targetPid) return;
  if (isSubtaskDescendant(t.subtasks, targetPid, subId)) {
    toast('Cannot move a parent subtask inside its own child');
    return;
  }
  const prev = JSON.parse(JSON.stringify(t.subtasks));
  sub.parentId = targetPid;
  sub.updatedAt = new Date().toISOString();
  persistLocal({ triggerAutoSync: true });
  pushUndo(`Move subtask "${sub.text}"`, () => {
    const target = findTask(t.id);
    if (target) target.subtasks = prev;
    persistLocal({ triggerAutoSync: true });
    if (currentDetailId === t.id) renderDetailSubtasks(target);
    if (subtaskTreeTaskId === t.id) renderSubtaskTree();
  });
  if (currentDetailId === t.id) renderDetailSubtasks(t);
  renderSubtaskTree();
  toast(targetPid ? 'Nested subtask under new parent' : 'Moved subtask to root', { undo: true });
}

function onWtDragStart(e, subId) {
  if (e.target.closest('input, select, button, textarea, a')) { e.preventDefault(); return; }
  e.stopPropagation();
  dragSubtaskId = subId;
  e.dataTransfer.effectAllowed = 'move';
  try { e.dataTransfer.setData('text/plain', `wt:${subId}`); } catch {}
  e.currentTarget?.classList.add('wt-dragging');
}
function getWtDropZone(el, clientX, targetId) {
  if (targetId === '__root__') return 'nest';
  const r = el.getBoundingClientRect();
  const ratio = (clientX - r.left) / Math.max(1, r.width);
  if (ratio <= 0.25) return 'before';
  if (ratio >= 0.75) return 'after';
  return 'nest';
}
function onWtDragOver(e, targetId) {
  if (!dragSubtaskId || dragSubtaskId === targetId) return;
  const el = e.currentTarget;
  if (!el) return;
  e.preventDefault();
  e.stopPropagation();
  e.dataTransfer.dropEffect = 'move';
  const zone = getWtDropZone(el, e.clientX, targetId);
  document.querySelectorAll('#wtTreeRoot .wt-node').forEach((n) => n.classList.remove('wt-drop-target', 'wt-drop-before', 'wt-drop-after'));
  if (zone === 'before') el.classList.add('wt-drop-before');
  else if (zone === 'after') el.classList.add('wt-drop-after');
  else el.classList.add('wt-drop-target');
}
function onWtDragLeave(e) {
  const el = e.currentTarget;
  if (el && (!e.relatedTarget || !el.contains(e.relatedTarget))) {
    el.classList.remove('wt-drop-target', 'wt-drop-before', 'wt-drop-after');
  }
}
function onWtDrop(e, targetId) {
  e.preventDefault();
  e.stopPropagation();
  const el = e.currentTarget;
  let moving = dragSubtaskId;
  if (!moving) {
    try {
      const raw = e.dataTransfer?.getData('text/plain') || '';
      if (raw.startsWith('wt:')) moving = raw.slice(3);
      else if (raw) moving = raw;
    } catch {}
  }
  const zone = el ? getWtDropZone(el, e.clientX, targetId) : 'nest';
  onWtDragEnd();
  if (!moving || moving === targetId) return;
  if (zone === 'nest') {
    reparentSubtask(moving, targetId);
    return;
  }
  // Reorder sibling (adopting target's parent)
  const t = findTask(subtaskTreeTaskId);
  if (!t) return;
  ensureTaskExtras(t);
  t.subtasks = t.subtasks.map(normalizeSubtask);
  const movingSub = t.subtasks.find((s) => s.id === moving);
  const targetSub = t.subtasks.find((s) => s.id === targetId);
  if (!movingSub || !targetSub) return;
  if (isSubtaskDescendant(t.subtasks, targetSub.parentId, moving)) {
    toast('Cannot move a parent subtask inside its own child');
    return;
  }
  const prev = JSON.parse(JSON.stringify(t.subtasks));
  movingSub.parentId = targetSub.parentId || null;
  movingSub.updatedAt = new Date().toISOString();
  const fromIdx = t.subtasks.findIndex((s) => s.id === moving);
  const [spliced] = t.subtasks.splice(fromIdx, 1);
  let toIdx = t.subtasks.findIndex((s) => s.id === targetId);
  if (zone === 'after') toIdx += 1;
  t.subtasks.splice(toIdx, 0, spliced);
  persistLocal({ triggerAutoSync: true });
  pushUndo(`Reorder subtask "${spliced.text}"`, () => {
    const target = findTask(t.id);
    if (target) target.subtasks = prev;
    persistLocal({ triggerAutoSync: true });
    if (currentDetailId === t.id) renderDetailSubtasks(target);
    if (subtaskTreeTaskId === t.id) renderSubtaskTree();
  });
  if (currentDetailId === t.id) renderDetailSubtasks(t);
  renderSubtaskTree();
  toast('Subtask reordered', { undo: true });
}
function onWtDragEnd() {
  dragSubtaskId = null;
  document.querySelectorAll('#wtTreeRoot .wt-node').forEach((el) => el.classList.remove('wt-dragging', 'wt-drop-target', 'wt-drop-before', 'wt-drop-after'));
}

function renderWtInspector() {
  const host = document.getElementById('wtInspector');
  if (!host) return;
  const t = findTask(subtaskTreeTaskId);
  if (!t || !focusedSubtaskId) {
    host.classList.remove('is-open');
    host.setAttribute('aria-hidden', 'true');
    return;
  }
  ensureTaskExtras(t);
  t.subtasks = t.subtasks.map(normalizeSubtask);
  const sub = t.subtasks.find((s) => s.id === focusedSubtaskId);
  if (!sub) {
    host.classList.remove('is-open');
    host.setAttribute('aria-hidden', 'true');
    return;
  }
  const idx = t.subtasks.indexOf(sub);
  const wireCol = getSubtaskWireHue(sub, idx);
  const parentOpts = [
    `<option value="__root__" ${!sub.parentId ? 'selected' : ''}>Root Task (${esc(t.title.slice(0, 24))})</option>`,
    ...t.subtasks
      .filter((x) => x.id !== sub.id && !isSubtaskDescendant(t.subtasks, x.id, sub.id))
      .map((x) => `<option value="${esc(x.id)}" ${sub.parentId === x.id ? 'selected' : ''}>${esc(x.text.slice(0, 34))}</option>`),
  ].join('');
  const children = t.subtasks.filter((x) => x.parentId === sub.id);

  host.hidden = false;
  host.setAttribute('aria-hidden', 'false');
  host.classList.add('is-open');
  host.style.setProperty('--insp-neon', wireCol);
  host.innerHTML = `<div class="wti-head">
      <div>
        <div class="wti-eyebrow" style="color:${wireCol}">SUBTASK DETAILS</div>
        <div class="wti-id mono">${esc(sub.id)}</div>
      </div>
      <button type="button" class="close-btn" onclick="closeWtInspector()" aria-label="Close subtask details">×</button>
    </div>
    <div class="wti-body">
      <label class="field-label">Title</label>
      <input type="text" id="wtiTitle" value="${esc(sub.text)}">
      <label class="field-label">Details / Notes</label>
      <textarea id="wtiNotes" rows="3" placeholder="Acceptance criteria, HubSpot links, steps…" onpaste="handleSmartUrlPaste(event)">${esc(sub.notes || '')}</textarea>
      ${sub.notes ? `<div class="wti-links-preview">${linkifySafeHtml(sub.notes)}</div>` : ''}
      <div class="form-two">
        <div class="form-row"><label>Status</label><select id="wtiStatus">${buildStatusOptionsHtml(sub.status)}</select></div>
        <div class="form-row"><label>Priority</label><select id="wtiPriority">
          <option value="urgent" ${sub.priority === 'urgent' ? 'selected' : ''}>Urgent</option>
          <option value="high" ${sub.priority === 'high' ? 'selected' : ''}>High</option>
          <option value="normal" ${sub.priority === 'normal' ? 'selected' : ''}>Normal</option>
          <option value="low" ${sub.priority === 'low' ? 'selected' : ''}>Low</option>
        </select></div>
      </div>
      <div class="form-two">
        <div class="form-row"><label>Due date</label><input type="date" id="wtiDue" value="${esc(sub.due || '')}"></div>
        <div class="form-row"><label>Parent branch</label><select id="wtiParent">${parentOpts}</select></div>
      </div>
      <div class="wti-actions">
        <button type="button" class="btn-save" onclick="saveWtInspectorDetails('${esc(sub.id)}')">Save Details</button>
        <button type="button" class="dv-btn danger" onclick="deleteSubtask('${esc(sub.id)}','${esc(t.id)}')">Delete Branch</button>
      </div>
      <div class="wti-children-box">
        <div class="wti-sub-head">Child Subtasks (${children.length})</div>
        ${children.length ? `<div class="wti-child-list">${children.map((c) => `<button type="button" class="wti-child-item" onclick="selectWtSubtask('${esc(c.id)}')"><span>${esc(c.text)}</span><span class="mono" style="color:${getSubtaskNeonColor(c.status)}">${esc(statusLabel(c.status))}</span></button>`).join('')}</div>` : '<div class="d-extras-empty">No child subtasks yet. Add one below.</div>'}
        <div class="subtask-add-row" style="margin-top:8px">
          <input type="text" id="wtiChildInput" placeholder="New child subtask…" onkeydown="if(event.key==='Enter'){event.preventDefault();addChildFromInspector('${esc(sub.id)}');}">
          <button type="button" class="dv-btn primary" onclick="addChildFromInspector('${esc(sub.id)}')">+ Add Child</button>
        </div>
      </div>
    </div>`;
}

function renderSubtaskTree() {
  const t = findTask(subtaskTreeTaskId);
  const rootEl = document.getElementById('wtTreeRoot');
  const metaEl = document.getElementById('wtTaskMeta');
  const titleEl = document.getElementById('wtTaskTitle');
  const sumEl = document.getElementById('wtSummaryBar');
  const selEl = document.getElementById('wtRootStatusSel');
  if (!t || !rootEl) return;
  ensureTaskExtras(t);
  t.subtasks = t.subtasks.map(normalizeSubtask);
  if (metaEl) metaEl.textContent = `${t.client.toUpperCase()} · ${t.id} · WATERFALL SUBTASK TREE`;
  if (titleEl) titleEl.textContent = t.title;
  if (selEl) selEl.innerHTML = buildStatusOptionsHtml(t.status);

  const opts = getAllStatusOptions();
  const counts = {};
  opts.forEach((o) => { counts[o.value] = 0; });
  t.subtasks.forEach((s) => { counts[s.status] = (counts[s.status] || 0) + 1; });
  const stats = getTaskSubtaskStats(t);
  if (sumEl) {
    sumEl.innerHTML = `<div class="wt-progress-wrap">
      <div class="wt-progress-track"><div class="wt-progress-fill" style="width:${stats.pct}%"></div></div>
      <span class="mono wt-pct">${stats.done}/${stats.total} (${stats.pct}%)</span>
    </div>
    <div class="wt-status-chips">
      ${opts.map((o) => `<span class="wt-stat-chip" style="--st-col:${esc(getSubtaskNeonColor(o.value))}"><span class="wt-stat-dot"></span>${esc(o.label)} <b>${counts[o.value] || 0}</b></span>`).join('')}
    </div>`;
  }

  const childrenMap = new Map();
  const idSet = new Set(t.subtasks.map((s) => s.id));
  t.subtasks.forEach((s) => {
    const pid = (s.parentId && idSet.has(s.parentId) && s.parentId !== s.id) ? s.parentId : '__root__';
    if (!childrenMap.has(pid)) childrenMap.set(pid, []);
    childrenMap.get(pid).push(s);
  });

  let idxCounter = 0;
  const renderInlineChildForm = (parentId) => wtInlineChildParentId === parentId
    ? `<div class="wt-inline-child-form" onclick="event.stopPropagation()">
        <input type="text" id="wtInlineChildInput" placeholder="Child subtask title…" onkeydown="if(event.key==='Enter'){event.preventDefault();submitInlineChildInput('${esc(parentId)}');}else if(event.key==='Escape'){event.stopPropagation();cancelInlineChildInput();}">
        <button type="button" class="wt-mini-btn add-go" onclick="submitInlineChildInput('${esc(parentId)}')">Add</button>
        <button type="button" class="wt-mini-btn" onclick="cancelInlineChildInput()">×</button>
      </div>`
    : '';

  const renderBranch = (sub, depth) => {
    const myIdx = idxCounter++;
    const kids = childrenMap.get(sub.id) || [];
    const wireCol = getSubtaskWireHue(sub, myIdx);
    const stCol = getSubtaskNeonColor(sub.status);
    const isFoc = focusedSubtaskId === sub.id;
    return `<div class="wt-branch" data-depth="${depth}">
      <div class="wt-node wt-node-sub${sub.status === 'done' ? ' done' : ''}${isFoc ? ' focused' : ''}" id="wt-node-${esc(sub.id)}" data-sub-id="${esc(sub.id)}" data-parent-id="${esc(sub.parentId || '__root__')}" data-wire-col="${esc(wireCol)}" style="--node-neon:${wireCol};--st-col:${stCol}" tabindex="0" draggable="true" ondragstart="onWtDragStart(event,'${esc(sub.id)}')" ondragover="onWtDragOver(event,'${esc(sub.id)}')" ondragleave="onWtDragLeave(event)" ondrop="onWtDrop(event,'${esc(sub.id)}')" ondragend="onWtDragEnd()" onclick="selectWtSubtask('${esc(sub.id)}')">
        <div class="wt-node-top">
          <input type="checkbox" class="card-check" ${sub.status === 'done' ? 'checked' : ''} onchange="event.stopPropagation();toggleSubtask('${esc(sub.id)}','${esc(t.id)}')" aria-label="Toggle ${esc(sub.text)} done">
          <span class="wt-node-title">${esc(sub.text)}</span>
        </div>
        ${(sub.notes || sub.due || sub.priority !== 'normal') ? `<div class="wt-node-badges">
          <span class="wt-st-pill" style="--st-col:${stCol}"><span class="wt-stat-dot"></span>${esc(statusLabel(sub.status))}</span>
          ${sub.priority && sub.priority !== 'normal' ? `<span class="wt-pri-tag pri-text-${esc(sub.priority)}">${esc(sub.priority)}</span>` : ''}
          ${sub.due ? `<span class="mono wt-due-tag">${esc(shortDate(sub.due))}</span>` : ''}
          ${sub.notes ? `<span class="wt-note-dot" title="Has details — click to view">📝</span>` : ''}
        </div>` : `<div class="wt-node-badges"><span class="wt-st-pill" style="--st-col:${stCol}"><span class="wt-stat-dot"></span>${esc(statusLabel(sub.status))}</span></div>`}
        <div class="wt-node-controls" onclick="event.stopPropagation()">
          <select class="wt-node-status" style="border-left:3px solid ${stCol}" onchange="setSubtaskStatus('${esc(sub.id)}',this.value,'${esc(t.id)}')" aria-label="Status for ${esc(sub.text)}">${buildStatusOptionsHtml(sub.status)}</select>
          <button type="button" class="wt-mini-btn" onclick="openInlineChildInput('${esc(sub.id)}')" title="Add child subtask (C)">+ Child</button>
          <button type="button" class="wt-mini-btn danger" onclick="deleteSubtask('${esc(sub.id)}','${esc(t.id)}')" title="Delete branch (Del)">×</button>
        </div>
        ${renderInlineChildForm(sub.id)}
      </div>
      ${kids.length ? `<div class="wt-children">${kids.map((k) => renderBranch(k, depth + 1)).join('')}</div>` : ''}
    </div>`;
  };

  const rootKids = childrenMap.get('__root__') || [];
  const rootCol = '#00f0ff';
  rootEl.innerHTML = `<div class="wt-root-col">
    <div class="wt-node wt-node-root" id="wt-node-__root__" data-wire-col="${rootCol}" style="--node-neon:${rootCol}" ondragover="onWtDragOver(event,'__root__')" ondragleave="onWtDragLeave(event)" ondrop="onWtDrop(event,'__root__')">
      <div class="wt-root-eyebrow">ROOT TASK · ${esc(t.client)}</div>
      <div class="wt-root-title">${esc(t.title)}</div>
      <div class="wt-root-meta">
        <span class="wt-root-badge" style="color:${getSubtaskNeonColor(t.status)}">${esc(statusLabel(t.status))}</span>
        <span>·</span>
        <span>${stats.done}/${stats.total} completed</span>
        <button type="button" class="wt-mini-btn" onclick="openInlineChildInput('__root__')">+ Branch</button>
      </div>
      ${renderInlineChildForm('__root__')}
    </div>
    ${rootKids.length
      ? `<div class="wt-children wt-children-root">${rootKids.map((k) => renderBranch(k, 1)).join('')}</div>`
      : `<div class="wt-empty-hint">Add your first subtask above — blazing star-pulse neon wires will branch down and shift color for every child task.</div>`}
  </div>`;

  renderWtInspector();
  requestAnimationFrame(() => drawSubtaskTreeWires());
}

function highlightFocusedWtNode() {
  document.querySelectorAll('#wtTreeRoot .wt-node-sub').forEach((el) => {
    el.classList.toggle('focused', el.dataset.subId === focusedSubtaskId);
  });
}

function drawSubtaskTreeWires() {
  const svg = document.getElementById('wtWiresSvg');
  const canvas = document.getElementById('wtCanvas');
  const rootNode = document.getElementById('wt-node-__root__');
  if (!svg || !canvas || !rootNode) return;
  const cRect = canvas.getBoundingClientRect();
  const scrollL = canvas.scrollLeft;
  const scrollT = canvas.scrollTop;
  const fullW = Math.max(canvas.scrollWidth, canvas.clientWidth);
  const fullH = Math.max(canvas.scrollHeight, canvas.clientHeight);
  svg.setAttribute('width', String(fullW));
  svg.setAttribute('height', String(fullH));
  svg.setAttribute('viewBox', `0 0 ${fullW} ${fullH}`);

  const pt = (el, side) => {
    const r = el.getBoundingClientRect();
    return {
      x: (r.left - cRect.left) + scrollL + r.width / 2,
      y: side === 'bottom' ? (r.bottom - cRect.top) + scrollT : (r.top - cRect.top) + scrollT,
    };
  };

  const lite = isLiteModeEnabled();
  let defs = lite ? '<defs>' : `<defs>
    <filter id="wtStarGlow" x="-80%" y="-80%" width="260%" height="260%">
      <feGaussianBlur stdDeviation="4.5" result="b1"/>
      <feGaussianBlur stdDeviation="2.0" result="b2"/>
      <feMerge><feMergeNode in="b1"/><feMergeNode in="b2"/><feMergeNode in="SourceGraphic"/></feMerge>
    </filter>
    <filter id="wtWireBloom" x="-60%" y="-60%" width="220%" height="220%">
      <feGaussianBlur stdDeviation="5.5" result="blur"/>
      <feMerge><feMergeNode in="blur"/><feMergeNode in="SourceGraphic"/></feMerge>
    </filter>
  `;

  let paths = '';
  let delayIdx = 0;
  document.querySelectorAll('#wtTreeRoot .wt-node-sub').forEach((childEl) => {
    const pid = childEl.dataset.parentId || '__root__';
    const parentEl = pid === '__root__' ? rootNode : document.getElementById(`wt-node-${pid}`);
    if (!parentEl) return;
    const p1 = pt(parentEl, 'bottom');
    const p2 = pt(childEl, 'top');
    const midY = p1.y + Math.max(22, (p2.y - p1.y) * 0.52);
    const d = `M ${p1.x.toFixed(1)} ${p1.y.toFixed(1)} C ${p1.x.toFixed(1)} ${midY.toFixed(1)}, ${p2.x.toFixed(1)} ${midY.toFixed(1)}, ${p2.x.toFixed(1)} ${p2.y.toFixed(1)}`;
    const cStart = parentEl.dataset.wireCol || '#00f0ff';
    const cEnd = childEl.dataset.wireCol || NEON_SPECTRUM[delayIdx % NEON_SPECTRUM.length];
    const gradId = `wtGrad-${delayIdx}`;
    defs += `<linearGradient id="${gradId}" x1="0%" y1="0%" x2="0%" y2="100%">
      <stop offset="0%" stop-color="${cStart}"/>
      <stop offset="50%" stop-color="${NEON_SPECTRUM[(delayIdx + 2) % NEON_SPECTRUM.length]}"/>
      <stop offset="100%" stop-color="${cEnd}"/>
    </linearGradient>`;
    const durFast = (1.1 + (delayIdx % 3) * 0.18).toFixed(2);
    const beginA = `-${(delayIdx * 0.23).toFixed(2)}s`;
    const beginB = `-${(delayIdx * 0.23 + 0.42).toFixed(2)}s`;
    const beginC = `-${(delayIdx * 0.23 + 0.84).toFixed(2)}s`;
    delayIdx += 1;
    if (lite) {
      paths += `<path class="wt-wire-core" d="${d}" stroke="url(#${gradId})"/>`;
      return;
    }
    paths += `<path class="wt-wire-bloom" d="${d}" stroke="url(#${gradId})" filter="url(#wtWireBloom)"/>
      <path class="wt-wire-core" d="${d}" stroke="url(#${gradId})"/>
      <path class="wt-wire-pulse" d="${d}" stroke="url(#${gradId})" style="animation-duration:${durFast}s;animation-delay:${beginA}"/>
      <path class="wt-wire-hot" d="${d}" stroke="#ffffff" style="animation-duration:${durFast}s;animation-delay:${beginA}"/>
      <g class="wt-electron-orb" filter="url(#wtStarGlow)">
        <circle r="5.4" fill="${cEnd}" opacity="0.68"/>
        <circle r="2.3" fill="#ffffff"/>
        <animateMotion dur="${durFast}s" begin="${beginA}" repeatCount="indefinite" path="${d}"/>
      </g>
      <g class="wt-electron-orb" filter="url(#wtStarGlow)">
        <circle r="4.4" fill="${cStart}" opacity="0.65"/>
        <circle r="1.9" fill="#ffffff"/>
        <animateMotion dur="${durFast}s" begin="${beginB}" repeatCount="indefinite" path="${d}"/>
      </g>
      <g class="wt-electron-orb" filter="url(#wtStarGlow)">
        <circle r="3.6" fill="#38bdf8" opacity="0.62"/>
        <circle r="1.6" fill="#ffffff"/>
        <animateMotion dur="${durFast}s" begin="${beginC}" repeatCount="indefinite" path="${d}"/>
      </g>`;
  });

  svg.innerHTML = defs + '</defs>' + paths;
}

function handleSubtaskTreeKey(e) {
  const t = findTask(subtaskTreeTaskId);
  if (!t) return;
  const tag = String(document.activeElement?.tagName || '').toLowerCase();
  if (['input', 'textarea', 'select'].includes(tag)) return;
  const subs = (t.subtasks || []).map(normalizeSubtask);
  const k = e.key;
  const kl = k.toLowerCase();
  if (kl === 'a') { e.preventDefault(); document.getElementById('wtRootSubInput')?.focus(); return; }
  if (!subs.length) return;
  const idx = focusedSubtaskId ? subs.findIndex((s) => s.id === focusedSubtaskId) : -1;
  const cur = idx >= 0 ? subs[idx] : subs[0];

  if (k === 'ArrowDown' || kl === 'j') {
    e.preventDefault();
    selectWtSubtask(subs[(Math.max(0, idx) + 1) % subs.length].id);
    document.getElementById(`wt-node-${focusedSubtaskId}`)?.scrollIntoView({ block: 'nearest', inline: 'nearest', behavior: 'smooth' });
  } else if (k === 'ArrowUp' || kl === 'k') {
    e.preventDefault();
    selectWtSubtask(subs[(Math.max(0, idx) - 1 + subs.length) % subs.length].id);
    document.getElementById(`wt-node-${focusedSubtaskId}`)?.scrollIntoView({ block: 'nearest', inline: 'nearest', behavior: 'smooth' });
  } else if (k === 'ArrowRight') {
    const child = subs.find((s) => s.parentId === cur.id);
    if (child) { e.preventDefault(); selectWtSubtask(child.id); }
  } else if (k === 'ArrowLeft') {
    if (cur.parentId) { e.preventDefault(); selectWtSubtask(cur.parentId); }
  } else if (k === ' ') {
    e.preventDefault();
    toggleSubtask(cur.id, t.id);
  } else if (k === ']') {
    e.preventDefault();
    cycleSubtaskStatus(cur.id, 1, t.id);
  } else if (k === '[') {
    e.preventDefault();
    cycleSubtaskStatus(cur.id, -1, t.id);
  } else if (kl === 's') {
    e.preventDefault();
    document.querySelector(`#wt-node-${cur.id} .wt-node-status`)?.focus();
  } else if (kl === 'c') {
    e.preventDefault();
    openInlineChildInput(cur.id);
  } else if (k === 'Enter') {
    e.preventDefault();
    selectWtSubtask(cur.id);
    setTimeout(() => document.getElementById('wtiTitle')?.focus(), 30);
  } else if (k === 'Delete' || k === 'Backspace') {
    e.preventDefault();
    deleteSubtask(cur.id, t.id);
  }
}

function renderDetailTimer(t) {
  const totalEl = document.getElementById('dTimeTotal');
  const ctrlEl = document.getElementById('dTimerControls');
  const listEl = document.getElementById('dTimeLogList');
  if (!t || !ctrlEl || !listEl) return;
  ensureTaskExtras(t);
  const totalMins = getTaskLoggedMinutes(t);
  if (totalEl) totalEl.textContent = `${formatMinutes(totalMins)} logged`;
  const active = STORE?.activeTimer;
  const isThisRunning = active && active.taskId === t.id;
  if (isThisRunning) {
    ctrlEl.innerHTML = `<span class="timer-readout mono" id="dLiveTimerReadout">${formatElapsedMs(Date.now() - Date.parse(active.startedAt))}</span>
      <button type="button" class="dv-btn primary" onclick="stopAndSaveTaskTimer()">Stop &amp; Save</button>
      <button type="button" class="dv-btn" onclick="discardTaskTimer()">Discard</button>`;
  } else {
    const otherTask = active ? findTask(active.taskId) : null;
    ctrlEl.innerHTML = `<button type="button" class="dv-btn primary" onclick="startTaskTimer('${esc(t.id)}')">Start Timer</button>
      ${otherTask ? `<span class="d-extras-meta">Running on "${esc(otherTask.title.slice(0, 26))}"</span>` : '<span class="d-extras-meta">Live timer survives page reloads</span>'}`;
  }
  if (!t.timeLogs.length) {
    listEl.innerHTML = '<div class="d-extras-empty">No time logged yet. Start the timer or enter minutes above.</div>';
    return;
  }
  listEl.innerHTML = t.timeLogs.slice(0, 12).map((l) => `<div class="timelog-row">
    <span class="mono timelog-min">${esc(formatMinutes(l.minutes))}</span>
    <span class="timelog-note">${esc(l.note || 'Work session')}</span>
    <span class="timelog-at mono">${esc(relTime(l.at))}</span>
    <button type="button" class="subtask-del" onclick="deleteTimeLog('${esc(l.id)}')" title="Delete log entry" aria-label="Delete time log">×</button>
  </div>`).join('');
}

function startTaskTimer(taskId) {
  const t = findTask(taskId);
  if (!t) return;
  if (STORE.activeTimer && STORE.activeTimer.taskId !== taskId) {
    stopAndSaveTaskTimer({ silent: true });
  }
  STORE.activeTimer = { taskId: t.id, startedAt: new Date().toISOString() };
  persistLocal({ triggerAutoSync: false });
  if (currentDetailId === t.id) renderDetailTimer(t);
  renderActiveTimerChip();
  syncLiveTimerTicker();
  renderAll();
  toast(`Timer started on "${t.title.slice(0, 32)}"`);
}

function stopAndSaveTaskTimer(opts = {}) {
  const active = STORE?.activeTimer;
  if (!active) return;
  const t = findTask(active.taskId);
  STORE.activeTimer = null;
  if (!t) {
    persistLocal({ triggerAutoSync: false });
    renderActiveTimerChip();
    syncLiveTimerTicker();
    return;
  }
  ensureTaskExtras(t);
  const elapsedMs = Math.max(0, Date.now() - (Date.parse(active.startedAt) || Date.now()));
  const mins = Math.max(1, Math.round(elapsedMs / 60000));
  const entry = {
    id: `tl-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 5)}`,
    minutes: mins,
    note: 'Live timer session',
    at: new Date().toISOString(),
  };
  t.timeLogs.unshift(entry);
  logActivity('task', `Logged ${formatMinutes(mins)} on "${t.title}"`, t.client);
  persistLocal({ triggerAutoSync: true });
  pushUndo(`Log ${formatMinutes(mins)} on "${t.title}"`, () => {
    const target = findTask(t.id);
    if (target?.timeLogs) target.timeLogs = target.timeLogs.filter((x) => x.id !== entry.id);
    persistLocal({ triggerAutoSync: true });
    if (currentDetailId === t.id) renderDetailTimer(target);
    renderAllUI();
  });
  if (currentDetailId === t.id) renderDetailTimer(t);
  renderActiveTimerChip();
  syncLiveTimerTicker();
  renderAll();
  if (!opts.silent) toast(`Saved ${formatMinutes(mins)} to "${t.title.slice(0, 28)}"`, { undo: true });
}

function discardTaskTimer() {
  if (!STORE?.activeTimer) return;
  const prevTimer = { ...STORE.activeTimer };
  STORE.activeTimer = null;
  persistLocal({ triggerAutoSync: false });
  pushUndo('Discard running timer', () => {
    STORE.activeTimer = prevTimer;
    persistLocal({ triggerAutoSync: false });
    renderActiveTimerChip();
    syncLiveTimerTicker();
    const t = findTask(currentDetailId);
    if (t) renderDetailTimer(t);
    renderAll();
  });
  const t = findTask(currentDetailId);
  if (t) renderDetailTimer(t);
  renderActiveTimerChip();
  syncLiveTimerTicker();
  renderAll();
  toast('Running timer discarded', { undo: true });
}

function addManualTimeLog() {
  const t = findTask(currentDetailId);
  const minEl = document.getElementById('dTimeMinInput');
  const noteEl = document.getElementById('dTimeNoteInput');
  if (!t || !minEl) return;
  const mins = Number.parseInt(minEl.value, 10);
  if (!Number.isFinite(mins) || mins < 1 || mins > 1440) {
    toast('Enter between 1 and 1440 minutes');
    return;
  }
  ensureTaskExtras(t);
  const entry = {
    id: `tl-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 5)}`,
    minutes: mins,
    note: String(noteEl?.value || '').trim() || 'Manual entry',
    at: new Date().toISOString(),
  };
  t.timeLogs.unshift(entry);
  minEl.value = '';
  if (noteEl) noteEl.value = '';
  logActivity('task', `Logged ${formatMinutes(mins)} on "${t.title}"`, t.client);
  persistLocal({ triggerAutoSync: true });
  pushUndo(`Log ${formatMinutes(mins)} on "${t.title}"`, () => {
    const target = findTask(t.id);
    if (target?.timeLogs) target.timeLogs = target.timeLogs.filter((x) => x.id !== entry.id);
    persistLocal({ triggerAutoSync: true });
    if (currentDetailId === t.id) renderDetailTimer(target);
    renderAllUI();
  });
  renderDetailTimer(t);
  renderAll();
  toast(`Logged ${formatMinutes(mins)}`, { undo: true });
}

function deleteTimeLog(logId) {
  const t = findTask(currentDetailId);
  if (!t) return;
  ensureTaskExtras(t);
  const prev = JSON.parse(JSON.stringify(t.timeLogs));
  const entry = t.timeLogs.find((x) => x.id === logId);
  if (!entry) return;
  t.timeLogs = t.timeLogs.filter((x) => x.id !== logId);
  persistLocal({ triggerAutoSync: true });
  pushUndo(`Remove ${formatMinutes(entry.minutes)} time log`, () => {
    const target = findTask(t.id);
    if (target) target.timeLogs = prev;
    persistLocal({ triggerAutoSync: true });
    if (currentDetailId === t.id) renderDetailTimer(target);
    renderAllUI();
  });
  renderDetailTimer(t);
  renderAll();
  toast('Time log removed', { undo: true });
}

function renderActiveTimerChip() {
  const chip = document.getElementById('activeTimerChip');
  if (!chip) return;
  const active = STORE?.activeTimer;
  if (!active || !active.taskId) {
    chip.hidden = true;
    return;
  }
  const t = findTask(active.taskId);
  if (!t) {
    STORE.activeTimer = null;
    chip.hidden = true;
    return;
  }
  chip.hidden = false;
  const timeEl = document.getElementById('atcTime');
  const lblEl = document.getElementById('atcLabel');
  const elapsed = formatElapsedMs(Date.now() - Date.parse(active.startedAt));
  if (timeEl) timeEl.textContent = elapsed;
  if (lblEl) lblEl.textContent = t.client || t.id;
}

function syncLiveTimerTicker() {
  if (STORE?.activeTimer?.taskId) {
    if (liveTimerTick) return;
    liveTimerTick = setInterval(() => {
      const active = STORE?.activeTimer;
      if (!active) { clearInterval(liveTimerTick); liveTimerTick = null; return; }
      const txt = formatElapsedMs(Date.now() - Date.parse(active.startedAt));
      const chipTime = document.getElementById('atcTime');
      if (chipTime) chipTime.textContent = txt;
      const modalReadout = document.getElementById('dLiveTimerReadout');
      if (modalReadout && currentDetailId === active.taskId) modalReadout.textContent = txt;
      document.querySelectorAll(`[data-live-task="${active.taskId}"]`).forEach((el) => {
        el.textContent = `● ${txt}`;
      });
    }, 1000);
  } else if (liveTimerTick) {
    clearInterval(liveTimerTick);
    liveTimerTick = null;
  }
}

// ---------------------------------------------------------------- Multi-Select Bulk Actions

function toggleTaskSelect(id, ev) {
  if (ev) ev.stopPropagation();
  if (!id) return;
  if (selectedTaskIds.has(id)) selectedTaskIds.delete(id);
  else selectedTaskIds.add(id);
  renderBulkActionBar();
  renderAll();
}

function toggleSelectAllVisible(checked) {
  const tasks = filteredTasks();
  if (checked) tasks.forEach((t) => selectedTaskIds.add(t.id));
  else tasks.forEach((t) => selectedTaskIds.delete(t.id));
  renderBulkActionBar();
  renderAll();
}

function selectAllVisibleTasks() {
  filteredTasks().forEach((t) => selectedTaskIds.add(t.id));
  renderBulkActionBar();
  renderAll();
}

function clearTaskSelection() {
  if (selectedTaskIds.size === 0) return;
  selectedTaskIds.clear();
  renderBulkActionBar();
  renderAll();
}

function renderBulkActionBar() {
  const bar = document.getElementById('bulkActionBar');
  if (!bar) return;
  // Prune any IDs that no longer exist
  if (STORE?.tasks) {
    const valid = new Set(STORE.tasks.map((t) => t.id));
    for (const id of [...selectedTaskIds]) {
      if (!valid.has(id)) selectedTaskIds.delete(id);
    }
  }
  const n = selectedTaskIds.size;
  bar.hidden = n === 0;
  const numEl = document.getElementById('bulkCountNum');
  if (numEl) numEl.textContent = String(n);
  if (n > 0) {
    const sel = document.getElementById('bulkStatusSel');
    if (sel) {
      const cur = sel.value || 'progress';
      populateStatusSelect('bulkStatusSel', cur);
    }
  }
}

function bulkMoveSelected() {
  const newStatus = document.getElementById('bulkStatusSel')?.value;
  if (!newStatus || !selectedTaskIds.size) return;
  const ids = [...selectedTaskIds];
  const prevSnaps = ids.map((id) => findTask(id)).filter(Boolean).map((t) => JSON.parse(JSON.stringify(t)));
  if (!prevSnaps.length) return;
  const now = new Date().toISOString();
  prevSnaps.forEach((snap) => {
    const t = findTask(snap.id);
    if (!t) return;
    t.status = newStatus;
    if (newStatus === 'progress' && !t.started) t.started = now;
    if (newStatus === 'done' && !t.done) t.done = now;
  });
  selectedTaskIds.clear();
  logActivity('task', `Moved ${prevSnaps.length} tasks to ${statusLabel(newStatus)}`, 'all');
  persistLocal({ triggerAutoSync: true });
  pushUndo(`Move ${prevSnaps.length} tasks`, () => {
    prevSnaps.forEach((snap) => {
      const idx = STORE.tasks.findIndex((x) => x.id === snap.id);
      if (idx >= 0) STORE.tasks[idx] = snap;
    });
    persistLocal({ triggerAutoSync: true });
    renderAllUI();
  });
  renderAllUI();
  toast(`Moved ${prevSnaps.length} tasks to ${statusLabel(newStatus)}`, { undo: true });
}

function bulkPrioritySelected() {
  const pri = document.getElementById('bulkPriSel')?.value;
  if (!pri || !selectedTaskIds.size) { toast('Choose a priority first'); return; }
  const ids = [...selectedTaskIds];
  const prevSnaps = ids.map((id) => findTask(id)).filter(Boolean).map((t) => JSON.parse(JSON.stringify(t)));
  if (!prevSnaps.length) return;
  prevSnaps.forEach((snap) => {
    const t = findTask(snap.id);
    if (t) t.priority = pri;
  });
  document.getElementById('bulkPriSel').value = '';
  persistLocal({ triggerAutoSync: true });
  pushUndo(`Set priority (${pri}) on ${prevSnaps.length} tasks`, () => {
    prevSnaps.forEach((snap) => {
      const idx = STORE.tasks.findIndex((x) => x.id === snap.id);
      if (idx >= 0) STORE.tasks[idx] = snap;
    });
    persistLocal({ triggerAutoSync: true });
    renderAllUI();
  });
  renderAllUI();
  toast(`Updated priority on ${prevSnaps.length} tasks`, { undo: true });
}

function moveTasksBatchToVault(bucket, ids) {
  const tasks = ids.map((id) => findTask(id)).filter(Boolean).map((t) => JSON.parse(JSON.stringify(t)));
  if (!tasks.length) return;
  const idSet = new Set(tasks.map((t) => t.id));
  if (STORE.activeTimer && idSet.has(STORE.activeTimer.taskId)) STORE.activeTimer = null;
  STORE.tasks = STORE.tasks.filter((t) => !idSet.has(t.id));
  const entryIds = tasks.map((t) => moveToVault(bucket, {
    itemType: 'task',
    label: t.title,
    clientSlug: t.client,
    payload: t,
  }));
  selectedTaskIds.clear();
  logActivity('task', `${bucket === 'archive' ? 'Archived' : 'Moved to Trash'} ${tasks.length} tasks`, 'all');
  persistLocal({ triggerAutoSync: true });
  pushUndo(`${bucket === 'archive' ? 'Archive' : 'Trash'} ${tasks.length} tasks`, () => {
    entryIds.forEach((eid) => removeVaultEntrySilent(bucket, eid));
    tasks.forEach((t) => {
      if (!STORE.tasks.some((x) => x.id === t.id)) STORE.tasks.unshift(t);
    });
    persistLocal({ triggerAutoSync: true });
    renderAllUI();
  });
  renderAllUI();
  toast(
    bucket === 'archive'
      ? `Archived ${tasks.length} tasks`
      : `Moved ${tasks.length} tasks to Trash (kept 30 days)`,
    { undo: true }
  );
}

function bulkArchiveSelected() {
  if (!selectedTaskIds.size) return;
  moveTasksBatchToVault('archive', [...selectedTaskIds]);
}

function bulkTrashSelected() {
  if (!selectedTaskIds.size) return;
  const ids = [...selectedTaskIds];
  openDeleteModal(
    `Remove ${ids.length} Selected Tasks`,
    `Choose Archive to store these ${ids.length} tasks safely in the Archive tab, or hold to move them to Trash (kept for 30 days).`,
    () => moveTasksBatchToVault('trash', ids),
    {
      eyebrow: 'BULK REMOVE OR ARCHIVE',
      holdLabel: `Hold to Trash (${ids.length})`,
      hint: 'Hold for 3 seconds to move to Trash (30-day safety window), or click Archive above.',
      onArchive: () => moveTasksBatchToVault('archive', ids),
    }
  );
}

async function saveDetail() {
  const t = findTask(currentDetailId);
  if (!t) return;
  const prevSnap = JSON.parse(JSON.stringify(t));
  const newStatus = document.getElementById('dStatusSel').value;
  const nextTitle = document.getElementById('dTitleEdit').value.trim() || t.title;
  const nextNotes = document.getElementById('dNotesEdit').value;
  const nextDue = document.getElementById('dDueEdit').value || '';
  const nextDueTime = document.getElementById('dDueTimeEdit')?.value || '';
  const nextDuration = Number(document.getElementById('dDurationEdit')?.value || 60) || 60;
  const nextBlocker = newStatus === 'blocked' ? (document.getElementById('dBlockerEdit').value.trim() || null) : null;
  if (!assertNoSecrets({ Title: nextTitle, Notes: nextNotes, Blocker: nextBlocker || '' }, 'task')) return;
  if (nextDue && nextDueTime && newStatus !== 'done') {
    const { timedConflicts } = findSlotConflicts({ date: nextDue, startTime: nextDueTime, durationMin: nextDuration, excludeTaskId: t.id });
    if (timedConflicts.length) {
      const msg = `You already have ${timedConflicts.length} booking${timedConflicts.length === 1 ? '' : 's'} at this date & hour:\n` +
        timedConflicts.map((c) => `• ${c.label} (${c.timeText})`).join('\n') +
        `\n\nSave this task at ${nextDue} ${nextDueTime} anyway?`;
      const proceed = await showConfirm('Time slot already booked!', msg, 'Save Anyway');
      if (!proceed) return;
    }
  }
  const now = new Date().toISOString();
  t.title = nextTitle;
  t.notes = nextNotes;
  t.status = newStatus;
  t.priority = document.getElementById('dPrioritySel').value;
  t.due = nextDue;
  t.dueTime = nextDueTime;
  t.durationMin = nextDueTime ? nextDuration : (t.durationMin || 60);
  t.blocker = nextBlocker;
  t.updatedAt = now;
  if ((newStatus === 'progress' || newStatus === 'review' || newStatus === 'blocked') && !t.started) t.started = now;
  if (newStatus === 'done') { if (!t.done) t.done = now; }
  else t.done = '';
  recordTaskActorEvent(t, {
    actor: 'human',
    action: prevSnap.status !== newStatus ? 'Status changed' : 'Task updated',
    detail: prevSnap.status !== newStatus ? `${statusLabel(prevSnap.status)} → ${statusLabel(newStatus)}` : 'Updated task fields',
    fromStatus: prevSnap.status !== newStatus ? prevSnap.status : null,
    toStatus: prevSnap.status !== newStatus ? newStatus : null,
  });
  logActivity('task', `Updated "${t.title}"`, t.client, { actor: 'human', taskId: t.id, fromStatus: prevSnap.status !== newStatus ? prevSnap.status : null, toStatus: prevSnap.status !== newStatus ? newStatus : null });
  persistLocal({ triggerAutoSync: true });
  pushUndo(`Edit "${prevSnap.title}"`, () => {
    const idx = STORE.tasks.findIndex((x) => x.id === prevSnap.id);
    if (idx >= 0) STORE.tasks[idx] = prevSnap;
    persistLocal({ triggerAutoSync: true });
    renderAllUI();
  });
  closeModal('detailOverlay');
  renderAllUI();
  if (subtaskTreeTaskId === t.id) renderSubtaskTree();
  toast('Task updated', { undo: true });
}

function toggleCustomClientInput() {
  const sel = document.getElementById('aClient');
  const row = document.getElementById('aCustomClientRow');
  if (row) row.hidden = sel?.value !== '__new__';
}

function openAddTask(prefer, due) {
  const sel = document.getElementById('aClient');
  const names = clientNames();
  const baseList = names.length ? names : ['hubbase'];
  sel.innerHTML = `${baseList.map((n) => `<option value="${esc(n)}">${esc(n)}</option>`).join('')}<option value="__new__">+ New client…</option>`;
  const chosen = prefer && baseList.includes(prefer) ? prefer : activeClient !== 'all' && baseList.includes(activeClient) ? activeClient : baseList[0];
  sel.value = chosen;
  document.getElementById('aCustomClient').value = '';
  toggleCustomClientInput();
  document.getElementById('aTitle').value = '';
  document.getElementById('aDue').value = due || todayStr();
  if (document.getElementById('aDueTime')) document.getElementById('aDueTime').value = '';
  if (document.getElementById('aDuration')) document.getElementById('aDuration').value = '60';
  document.getElementById('aPriority').value = 'normal';
  document.getElementById('aNotes').value = '';
  document.getElementById('aSourceEmailId').value = '';
  populateStatusSelect('aStatus', 'queue');
  document.getElementById('aClientNote').textContent = `Adding to: ${chosen}`;
  refreshAddSlotConflict();
  showModal('addOverlay', 'aTitle');
}

function quickAdd(status, prefer, due) {
  openAddTask(prefer, due);
  document.getElementById('aStatus').value = status;
}

async function submitAdd() {
  const title = document.getElementById('aTitle').value.trim();
  if (!title) { showNotice('Enter a task title.'); return; }
  let client = document.getElementById('aClient').value;
  if (client === '__new__') {
    client = sanitizeSlug(document.getElementById('aCustomClient').value);
    if (!client) { showNotice('Enter a valid client slug.'); return; }
  }
  const status = document.getElementById('aStatus').value;
  let blocker = null;
  if (status === 'blocked') {
    blocker = await hubPrompt('Blocker reason:', 'Waiting on client approval', 'Mark as Blocked');
    if (blocker === null) return;
  }
  const notes = document.getElementById('aNotes').value || '';
  if (!assertNoSecrets({ Title: title, Notes: notes, Blocker: blocker || '' }, 'new task')) return;
  const due = document.getElementById('aDue').value || todayStr();
  const dueTime = document.getElementById('aDueTime')?.value || '';
  const durationMin = Number(document.getElementById('aDuration')?.value || 60) || 60;
  if (due && dueTime && status !== 'done') {
    const { timedConflicts } = findSlotConflicts({ date: due, startTime: dueTime, durationMin });
    if (timedConflicts.length) {
      const msg = `You already have ${timedConflicts.length} booking${timedConflicts.length === 1 ? '' : 's'} at this date & hour:\n` +
        timedConflicts.map((c) => `• ${c.label} (${c.timeText})`).join('\n') +
        `\n\nAdd "${title}" at ${due} ${dueTime} anyway?`;
      const proceed = await showConfirm('Time slot already booked!', msg, 'Add Anyway');
      if (!proceed) return;
    }
  }
  const newId = nextTaskId();
  const now = new Date().toISOString();
  STORE.tasks.push({
    id: newId,
    title,
    client,
    status,
    priority: document.getElementById('aPriority').value,
    due,
    dueTime,
    durationMin: dueTime ? durationMin : 60,
    blocker,
    notes: document.getElementById('aNotes').value || '',
    sourceEmailId: document.getElementById('aSourceEmailId').value || null,
    created: now,
    started: status === 'progress' ? now : null,
    done: status === 'done' ? now : null,
  });
  const _newTaskObj = STORE.tasks[STORE.tasks.length - 1];
  if (_newTaskObj) recordTaskActorEvent(_newTaskObj, { actor: 'human', action: 'Task created', detail: `Created in ${statusLabel(status)}`, toStatus: status });
  logActivity('task', `Added "${title}" (${client})`, client, { actor: 'human', taskId: newId, toStatus: status, actionKind: 'create_task' });
  persistLocal({ triggerAutoSync: true });
  pushUndo(`Add "${title}"`, () => {
    STORE.tasks = STORE.tasks.filter((x) => x.id !== newId);
    persistLocal({ triggerAutoSync: true });
    renderAllUI();
  });
  closeModal('addOverlay');
  renderAllUI();
  toast(`Task added to ${client}`, { undo: true });
}

// ---------------------------------------------------------------- New Client Wizard

async function openNewClientWizard() {
  const err = document.getElementById('ncError');
  err.hidden = true;
  document.getElementById('ncName').value = '';
  document.getElementById('ncDomain').value = '';
  if (document.getElementById('ncHsAccount')) document.getElementById('ncHsAccount').value = '';
  if (document.getElementById('ncTheme')) document.getElementById('ncTheme').value = '';
  if (document.getElementById('ncFolder')) document.getElementById('ncFolder').value = '';
  if (document.getElementById('ncGitEnabled')) document.getElementById('ncGitEnabled').checked = true;
  if (document.getElementById('ncGitRepoUrl')) document.getElementById('ncGitRepoUrl').value = '';
  if (document.getElementById('ncGitBranch')) document.getElementById('ncGitBranch').value = 'main';
  toggleNewClientGitFields(true);
  document.getElementById('ncFiles').innerHTML = '<div class="nc-hint">Loading starter files…</div>';
  try {
    ncTemplate = await window.HubServices.fetchClientTemplate();
  } catch {
    ncTemplate = { files: [] };
  }
  document.getElementById('ncFiles').innerHTML = (ncTemplate.files || []).map((f, i) => `
    <div><label class="nc-item"><input type="checkbox" data-nc-file="${esc(f.name)}" checked><span>${esc(f.name)}</span><button type="button" class="nc-edit-btn" onclick="event.preventDefault();document.getElementById('ncEdit_${i}').hidden=!document.getElementById('ncEdit_${i}').hidden">Edit</button></label>
    <div class="nc-editor" id="ncEdit_${i}" hidden><textarea rows="4" data-nc-content="${esc(f.name)}">${esc(f.content || '')}</textarea></div></div>
  `).join('') || '<div class="nc-hint">No starter files.</div>';
  showModal('newClientOverlay', 'ncName');
}

function submitNewClient() {
  const err = document.getElementById('ncError');
  const slug = sanitizeSlug(document.getElementById('ncName').value);
  if (!slug) { err.hidden = false; err.textContent = 'Enter a valid client slug (letters, numbers, hyphens).'; return; }
  if (STORE.clients.some((c) => c.slug === slug)) { err.hidden = false; err.textContent = `Client "${slug}" already exists.`; return; }

  const portal = document.getElementById('ncPortal').value;
  let domain = document.getElementById('ncDomain').value.trim().toLowerCase();
  const hsAccount = document.getElementById('ncHsAccount')?.value.trim() || '';
  const themeName = document.getElementById('ncTheme')?.value.trim() || '';
  const localFolder = document.getElementById('ncFolder')?.value.trim() || '';
  const gitEnabled = Boolean(document.getElementById('ncGitEnabled')?.checked);
  const rawGitUrl = (document.getElementById('ncGitRepoUrl')?.value || '').trim();
  const gitRepoUrl = gitEnabled && rawGitUrl ? safeExternalUrl(rawGitUrl) : '';
  if (gitEnabled && rawGitUrl && !gitRepoUrl) {
    err.hidden = false;
    err.textContent = 'GitHub repo URL must start with https:// or http:// (or leave blank for Local Git only).';
    return;
  }
  const gitBranch = (document.getElementById('ncGitBranch')?.value || '').trim().replace(/[^a-zA-Z0-9._\/-]/g, '') || 'main';
  const statusTa = document.querySelector('[data-nc-content="CLIENT_STATUS.md"]');

  STORE.clients.push({
    slug,
    phase: 'initial-setup',
    status: 'todo',
    portal,
    blockers: 0,
    updated: todayStr(),
    notes: statusTa ? statusTa.value.slice(0, 600) : '',
    hsAccount,
    hsPortalId: '',
    localFolder,
    themeName,
    defaultFile: '',
    hsAuthStatus: 'unchecked',
    hsFolderLinked: false,
    hsLastChecked: '',
    hsCheckNote: '',
    gitEnabled,
    gitRepoUrl,
    gitBranch,
    gitSyncStatus: gitEnabled ? (gitRepoUrl ? 'unlinked' : 'local_only') : 'unlinked',
    gitLastChecked: '',
    gitNote: gitEnabled && !gitRepoUrl ? 'Local Git tracking enabled (no remote repo linked)' : '',
    gitCustomCommands: [],
  });

  if (domain) {
    if (!domain.startsWith('@') && !domain.includes('@')) domain = `@${domain}`;
    STORE.emailRules.push({
      id: `r-${Date.now().toString(36)}`,
      type: domain.startsWith('@') ? 'domain' : 'email',
      pattern: domain,
      clientSlug: slug,
      label: 'Client primary',
      enabled: true,
      createdAt: new Date().toISOString(),
    });
    reclassifyEmailsByRules();
  }

  logActivity('client', `Created client "${slug}"${domain ? ` with rule ${domain}` : ''}`, slug);
  persistLocal({ triggerAutoSync: true });
  closeModal('newClientOverlay');
  renderAllUI();
  toast(`Client "${slug}" created`);
}

function downloadTextFile(filename, content) {
  const blob = new Blob([content], { type: 'text/plain;charset=utf-8' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
}

async function openAgentTemplateReview(targetName = 'AGENTS.md') {
  try {
    ncTemplate = await window.HubServices.fetchClientTemplate();
  } catch {
    showNotice('Could not load policy template from server.');
    return;
  }
  let text = '';
  let title = targetName;
  if (targetName === 'agent_default') {
    text = ncTemplate.agent_default || '';
    title = 'Sub-Agent YAML Permissions (deny-list)';
    lastReviewedFileName = 'hubspot-client-subagent.md';
  } else {
    const f = (ncTemplate.files || []).find((x) => x.name === targetName);
    if (!f) { showNotice(`Template "${targetName}" not found.`); return; }
    text = f.content || '';
    title = `${f.name} — Hardened Template`;
    lastReviewedFileName = f.name.split('/').pop() || 'policy.txt';
  }
  document.getElementById('arModalTitle').textContent = title;
  document.getElementById('arContent').value = text;
  showModal('agentReviewOverlay', 'arContent');
}

function downloadReviewedTemplateFile() {
  const content = document.getElementById('arContent')?.value || '';
  if (!content) return;
  downloadTextFile(lastReviewedFileName || 'AGENTS.md', content);
  toast(`Downloaded ${lastReviewedFileName || 'AGENTS.md'}`);
}

async function downloadClientSecurityBundle() {
  try {
    if (!ncTemplate || !ncTemplate.files?.length) {
      ncTemplate = await window.HubServices.fetchClientTemplate();
    }
  } catch {
    showNotice('Could not load starter security templates.');
    return;
  }
  const slug = sanitizeSlug(document.getElementById('ncName')?.value || '') || 'client-slug';
  const files = (ncTemplate.files || []).map((f) => ({
    name: f.name.split('/').pop() || f.name,
    content: String(f.content || '').replaceAll('[slug]', slug),
  }));
  files.push({
    name: `${slug}.subagent.md`,
    content: String(ncTemplate.agent_default || '').replaceAll('client-slug', slug),
  });
  const combined = files
    .map((f) => `===== FILE: ${f.name} =====\n${f.content.trim()}\n`)
    .join('\n\n');
  downloadTextFile(`${slug}-security-starter-pack.txt`, `${combined}\n# Place .env values strictly in .env/${slug}.env (git-ignored) and run: chmod 600 .env/${slug}.env\n`);
  toast(`Downloaded ${slug}-security-starter-pack.txt (zero secrets included)`);
}

// ---------------------------------------------------------------- Global Modals

function showModal(id, focusId) {
  const ov = document.getElementById(id);
  if (!ov) return;
  lastFocus = document.activeElement;
  ov.classList.add('show');
  document.body.style.overflow = 'hidden';
  setTimeout(() => {
    const first = focusId ? document.getElementById(focusId) : ov.querySelector('input:not([type=hidden]):not([type=color]),textarea,select,button');
    first?.focus?.();
  }, 10);
}
function closeModal(id) {
  document.getElementById(id)?.classList.remove('show');
  if (!document.querySelector('.overlay.show')) document.body.style.overflow = '';
  if (lastFocus && document.body.contains(lastFocus)) { try { lastFocus.focus(); } catch {} }
  lastFocus = null;
}
function showNotice(msg, title) {
  document.getElementById('ntTitle').textContent = title || 'Notice';
  document.getElementById('ntMessage').textContent = msg;
  showModal('noticeOverlay');
}
function hubPrompt(message, defaultVal, title) {
  document.getElementById('pmTitle').textContent = title || 'Enter value';
  document.getElementById('pmMessage').textContent = message;
  document.getElementById('pmInput').value = defaultVal || '';
  showModal('promptOverlay', 'pmInput');
  return new Promise((resolve) => { promptResolve = resolve; });
}
function closePromptModal(val) {
  if (!document.getElementById('promptOverlay').classList.contains('show')) return;
  closeModal('promptOverlay');
  const r = promptResolve; promptResolve = null;
  if (r) r(val);
}
function showConfirm(title, message, btnLabel = 'Confirm') {
  document.getElementById('cfTitle').textContent = title;
  document.getElementById('cfMessage').textContent = message;
  document.getElementById('cfConfirmBtn').textContent = btnLabel;
  showModal('confirmOverlay', 'cfConfirmBtn');
  return new Promise((resolve) => { confirmResolve = resolve; });
}
function closeConfirmModal(result) {
  if (!document.getElementById('confirmOverlay').classList.contains('show')) return;
  closeModal('confirmOverlay');
  const r = confirmResolve; confirmResolve = null;
  if (r) r(Boolean(result));
}
function openDeleteModal(title, message, onConfirm, opts = {}) {
  delAction = onConfirm;
  delArchiveAction = typeof opts.onArchive === 'function' ? opts.onArchive : null;
  delHoldLabel = opts.holdLabel || (opts.permanent ? 'Hold to Delete Forever' : 'Hold to Trash');
  const eyebrow = document.getElementById('delEyebrow');
  if (eyebrow) eyebrow.textContent = opts.eyebrow || (delArchiveAction ? 'ARCHIVE OR MOVE TO TRASH' : opts.permanent ? 'PERMANENT ACTION' : 'CONFIRM REMOVAL');
  document.getElementById('delTitle').textContent = title || 'Remove item?';
  document.getElementById('delMessage').textContent = message || 'Choose Archive to save safely, or hold to move to Trash for 30 days.';
  const hint = document.getElementById('delHint');
  if (hint) {
    hint.innerHTML = delArchiveAction
      ? `Click <b>${esc(opts.archiveLabel || 'Archive')}</b> to store indefinitely, or hold <b>${esc(delHoldLabel)}</b> for 3 seconds to move to Trash (kept 30 days).`
      : `Click and hold <b>${esc(delHoldLabel)}</b> for 3 seconds to confirm. Releasing early cancels immediately.`;
  }
  const archBtn = document.getElementById('delArchiveBtn');
  if (archBtn) {
    archBtn.hidden = !delArchiveAction;
    archBtn.textContent = opts.archiveLabel || 'Archive';
    archBtn.disabled = false;
  }
  resetDeleteHold();
  showModal('deleteOverlay', 'delKeepBtn');
}
function triggerDeleteArchive() {
  if (delHolding || !delArchiveAction) return;
  const fn = delArchiveAction;
  delAction = null;
  delArchiveAction = null;
  resetDeleteHold(false);
  closeModal('deleteOverlay');
  fn();
}
function cancelDeleteModal() {
  if (delHolding) return;
  closeModal('deleteOverlay');
  delAction = null;
  delArchiveAction = null;
}
function resetDeleteHold(wasEarlyRelease = false) {
  clearTimeout(delTimer); delTimer = null;
  clearInterval(delTickTimer); delTickTimer = null;
  delHolding = false;
  delStartedAt = 0;
  const btn = document.getElementById('delHoldBtn');
  const bar = document.getElementById('delProgressBar');
  btn?.classList.remove('holding');
  bar?.classList.remove('holding');
  if (wasEarlyRelease && btn) {
    btn.classList.remove('released-early');
    void btn.offsetWidth;
    btn.classList.add('released-early');
    setTimeout(() => btn.classList.remove('released-early'), 350);
  }
  const lbl = document.getElementById('delLabel');
  if (lbl) lbl.textContent = delHoldLabel;
  document.getElementById('delKeepBtn').disabled = false;
  document.getElementById('delCloseBtn').disabled = false;
  const archBtn = document.getElementById('delArchiveBtn');
  if (archBtn) archBtn.disabled = false;
}
function startDeleteHold(e) {
  if (e?.pointerType && e.button !== 0) return;
  if (e?.type === 'keydown' && e.repeat) return;
  if (delHolding || !delAction) return;
  if (e?.preventDefault) e.preventDefault();
  delHolding = true;
  delStartedAt = Date.now();
  const HOLD_MS = 3000;
  document.getElementById('delKeepBtn').disabled = true;
  document.getElementById('delCloseBtn').disabled = true;
  const archBtn = document.getElementById('delArchiveBtn');
  if (archBtn) archBtn.disabled = true;
  const lbl = document.getElementById('delLabel');
  if (lbl) lbl.textContent = 'Confirming… 3.0s';
  const btn = document.getElementById('delHoldBtn');
  const bar = document.getElementById('delProgressBar');
  btn?.classList.remove('released-early');
  if (btn) { void btn.offsetWidth; btn.classList.add('holding'); }
  if (bar) { void bar.offsetWidth; bar.classList.add('holding'); }
  delTickTimer = setInterval(() => {
    const left = Math.max(0, (HOLD_MS - (Date.now() - delStartedAt)) / 1000);
    const l = document.getElementById('delLabel');
    if (l) l.textContent = left > 0 ? `Confirming… ${left.toFixed(1)}s` : 'Confirming…';
  }, 80);
  delTimer = setTimeout(() => {
    const fn = delAction;
    delAction = null;
    delArchiveAction = null;
    resetDeleteHold(false);
    closeModal('deleteOverlay');
    if (fn) fn();
  }, HOLD_MS);
}
function stopDeleteHold() { if (delHolding) resetDeleteHold(true); }
function deleteHoldKey(e) { if (e.key === ' ' || e.key === 'Enter') startDeleteHold(e); }

// ---------------------------------------------------------------- Trash (30-Day Retention) & Archive Vault

function ensureVaultArrays() {
  if (!STORE) return;
  if (!Array.isArray(STORE.trash)) STORE.trash = [];
  if (!Array.isArray(STORE.archive)) STORE.archive = [];
}

function purgeExpiredTrash() {
  if (!STORE) return 0;
  ensureVaultArrays();
  const now = Date.now();
  const minKeepMs = TRASH_RETENTION_DAYS * 24 * 60 * 60 * 1000;
  const before = STORE.trash.length;
  STORE.trash = STORE.trash.filter((item) => {
    const createdTs = Date.parse(item.createdAt || '') || now;
    const expTs = Date.parse(item.expiresAt || '') || (createdTs + minKeepMs);
    return Math.max(expTs, createdTs + minKeepMs) > now;
  });
  return before - STORE.trash.length;
}

function moveToVault(bucket, { itemType, label, clientSlug, payload }) {
  ensureVaultArrays();
  const now = new Date();
  const id = `${bucket === 'archive' ? 'arc' : 'trs'}-${now.getTime().toString(36)}-${Math.random().toString(36).slice(2, 6)}`;
  const entry = {
    id,
    itemType: String(itemType || 'item'),
    label: String(label || '(Untitled item)'),
    clientSlug: String(clientSlug || 'all'),
    payload: JSON.parse(JSON.stringify(payload)),
    createdAt: now.toISOString(),
  };
  if (bucket === 'trash') {
    entry.expiresAt = new Date(now.getTime() + TRASH_RETENTION_DAYS * 24 * 60 * 60 * 1000).toISOString();
    STORE.trash.unshift(entry);
  } else {
    STORE.archive.unshift(entry);
  }
  return id;
}

function removeVaultEntrySilent(bucket, entryId) {
  ensureVaultArrays();
  if (bucket === 'trash') STORE.trash = STORE.trash.filter((x) => x.id !== entryId);
  else STORE.archive = STORE.archive.filter((x) => x.id !== entryId);
}

function trashDaysLeft(entry) {
  const createdTs = Date.parse(entry?.createdAt || '') || Date.now();
  const minKeepMs = TRASH_RETENTION_DAYS * 24 * 60 * 60 * 1000;
  const expTs = Math.max(Date.parse(entry?.expiresAt || '') || 0, createdTs + minKeepMs);
  return Math.max(0, Math.ceil((expTs - Date.now()) / (24 * 60 * 60 * 1000)));
}

function vaultTypeLabel(t) {
  switch (t) {
    case 'task': return 'Task';
    case 'email': return 'Email';
    case 'cliCommand': return 'CLI Button';
    case 'emailRule': return 'Email Rule';
    case 'customColumn': return 'Column';
    case 'cliCopyLog': return 'Copy Log';
    case 'clientDoc': return 'Document';
    case 'clientAsset': return 'Asset';
    default: return 'Item';
  }
}

function applyRestorePayload(entry) {
  const p = JSON.parse(JSON.stringify(entry.payload));
  if (entry.itemType === 'task' && p?.id) {
    if (!STORE.tasks.some((x) => x.id === p.id)) STORE.tasks.unshift(p);
  } else if (entry.itemType === 'email' && p?.messageId) {
    const d = new Set(STORE.settings.dismissedEmailIds || []);
    d.delete(p.messageId);
    STORE.settings.dismissedEmailIds = Array.from(d);
    if (!STORE.emailSummaries.some((x) => x.messageId === p.messageId)) STORE.emailSummaries.unshift(p);
  } else if (entry.itemType === 'cliCommand' && p?.id) {
    STORE.cliCommands = STORE.cliCommands || [];
    if (!STORE.cliCommands.some((x) => x.id === p.id)) STORE.cliCommands.push(p);
  } else if (entry.itemType === 'emailRule' && p?.id) {
    if (!STORE.emailRules.some((x) => x.id === p.id)) STORE.emailRules.unshift(p);
    reclassifyEmailsByRules();
  } else if (entry.itemType === 'customColumn' && p?.key) {
    if (!CUSTOM_COLS.some((c) => c.key === p.key)) CUSTOM_COLS.push(p);
    persistCustomCols();
  } else if (entry.itemType === 'cliCopyLog' && Array.isArray(p)) {
    const existing = new Set(cliCopyLog.map((x) => x.id));
    cliCopyLog = [...p.filter((x) => !existing.has(x.id)), ...cliCopyLog].slice(0, 30);
    try { localStorage.setItem(CLI_COPY_LOG_KEY, JSON.stringify(cliCopyLog)); } catch {}
  } else if (entry.itemType === 'clientDoc' && p?.id) {
    ensureDocsAssetArrays();
    if (!STORE.clientDocs.some((x) => x.id === p.id)) STORE.clientDocs.unshift(p);
  } else if (entry.itemType === 'clientAsset' && p?.id) {
    ensureDocsAssetArrays();
    if (!STORE.clientAssets.some((x) => x.id === p.id)) STORE.clientAssets.unshift(p);
  }
}

function removeRestoredPayload(entry) {
  const p = entry.payload;
  if (entry.itemType === 'task' && p?.id) STORE.tasks = STORE.tasks.filter((x) => x.id !== p.id);
  else if (entry.itemType === 'email' && p?.messageId) {
    const d = new Set(STORE.settings.dismissedEmailIds || []);
    d.add(p.messageId);
    STORE.settings.dismissedEmailIds = Array.from(d).slice(-500);
    STORE.emailSummaries = STORE.emailSummaries.filter((x) => x.messageId !== p.messageId);
  } else if (entry.itemType === 'cliCommand' && p?.id) STORE.cliCommands = (STORE.cliCommands || []).filter((x) => x.id !== p.id);
  else if (entry.itemType === 'emailRule' && p?.id) {
    STORE.emailRules = STORE.emailRules.filter((x) => x.id !== p.id);
    reclassifyEmailsByRules();
  } else if (entry.itemType === 'customColumn' && p?.key) {
    CUSTOM_COLS = CUSTOM_COLS.filter((c) => c.key !== p.key);
    persistCustomCols();
  } else if (entry.itemType === 'cliCopyLog') {
    cliCopyLog = [];
    try { localStorage.removeItem(CLI_COPY_LOG_KEY); } catch {}
  } else if (entry.itemType === 'clientDoc' && p?.id) {
    ensureDocsAssetArrays();
    STORE.clientDocs = STORE.clientDocs.filter((x) => x.id !== p.id);
  } else if (entry.itemType === 'clientAsset' && p?.id) {
    ensureDocsAssetArrays();
    STORE.clientAssets = STORE.clientAssets.filter((x) => x.id !== p.id);
  }
}

function restoreVaultItem(bucket, entryId) {
  ensureVaultArrays();
  const list = bucket === 'trash' ? STORE.trash : STORE.archive;
  const entry = list.find((x) => x.id === entryId);
  if (!entry) return;
  const snap = JSON.parse(JSON.stringify(entry));
  removeVaultEntrySilent(bucket, entryId);
  applyRestorePayload(snap);
  logActivity('restore', `Restored ${vaultTypeLabel(snap.itemType).toLowerCase()} "${snap.label}" from ${bucket}`, snap.clientSlug || '');
  persistLocal({ triggerAutoSync: true });
  pushUndo(`Restore "${snap.label}"`, () => {
    removeRestoredPayload(snap);
    if (bucket === 'trash') STORE.trash.unshift(snap);
    else STORE.archive.unshift(snap);
    persistLocal({ triggerAutoSync: true });
    renderAllUI();
  });
  renderAllUI();
  toast(`Restored "${snap.label}"`, { undo: true });
}

function switchVaultBucket(fromBucket, entryId) {
  ensureVaultArrays();
  const toBucket = fromBucket === 'trash' ? 'archive' : 'trash';
  const fromList = fromBucket === 'trash' ? STORE.trash : STORE.archive;
  const entry = fromList.find((x) => x.id === entryId);
  if (!entry) return;
  const snap = JSON.parse(JSON.stringify(entry));
  removeVaultEntrySilent(fromBucket, entryId);
  const newId = moveToVault(toBucket, snap);
  persistLocal({ triggerAutoSync: true });
  pushUndo(`Move "${snap.label}" to ${toBucket === 'trash' ? 'Trash' : 'Archive'}`, () => {
    removeVaultEntrySilent(toBucket, newId);
    if (fromBucket === 'trash') STORE.trash.unshift(snap);
    else STORE.archive.unshift(snap);
    persistLocal({ triggerAutoSync: true });
    renderAllUI();
  });
  renderAllUI();
  toast(`Moved "${snap.label}" to ${toBucket === 'trash' ? 'Trash (30 days)' : 'Archive'}`, { undo: true });
}

function deleteTrashPermanently(entryId) {
  ensureVaultArrays();
  const entry = STORE.trash.find((x) => x.id === entryId);
  if (!entry) return;
  const snap = JSON.parse(JSON.stringify(entry));
  openDeleteModal(
    'Delete permanently from Trash?',
    `Permanently remove "${snap.label}" before the 30-day retention ends? You can still press Undo during this session.`,
    () => {
      removeVaultEntrySilent('trash', entryId);
      persistLocal({ triggerAutoSync: true });
      pushUndo(`Delete "${snap.label}" forever`, () => {
        if (!STORE.trash.some((x) => x.id === snap.id)) STORE.trash.unshift(snap);
        persistLocal({ triggerAutoSync: true });
        renderAllUI();
      });
      renderAllUI();
      toast(`Deleted "${snap.label}" permanently`, { undo: true });
    },
    { permanent: true, holdLabel: 'Hold to Delete Forever', eyebrow: 'PERMANENT DELETE' }
  );
}

function emptyTrashForever() {
  ensureVaultArrays();
  if (!STORE.trash.length) return;
  const snap = JSON.parse(JSON.stringify(STORE.trash));
  openDeleteModal(
    `Empty all ${snap.length} Trash items?`,
    `This bypasses the 30-day retention window and removes all ${snap.length} items from Trash. You can still Undo during this session.`,
    () => {
      STORE.trash = [];
      persistLocal({ triggerAutoSync: true });
      pushUndo(`Empty Trash (${snap.length} items)`, () => {
        STORE.trash = snap;
        persistLocal({ triggerAutoSync: true });
        renderAllUI();
      });
      renderAllUI();
      toast(`Emptied ${snap.length} items from Trash`, { undo: true });
    },
    { permanent: true, holdLabel: 'Hold to Empty Trash', eyebrow: 'EMPTY TRASH' }
  );
}

function setVaultTab(t) { vaultTab = t; renderVault(); }
function setVaultTypeFilter(f) { vaultTypeFilter = f; renderVault(); }
function setVaultSearch(q) { vaultSearch = String(q || ''); renderVault(); }

function renderVault() {
  const wrap = document.getElementById('vaultWrap');
  if (!wrap || !STORE) return;
  ensureVaultArrays();
  purgeExpiredTrash();

  const trash = STORE.trash || [];
  const archive = STORE.archive || [];
  const expiringSoon = trash.filter((x) => trashDaysLeft(x) <= 3).length;
  const source = vaultTab === 'trash' ? trash : archive;
  const q = vaultSearch.trim().toLowerCase();

  const filtered = source.filter((item) => {
    if (vaultTypeFilter !== 'all' && item.itemType !== vaultTypeFilter) return false;
    if (q && !`${item.label} ${item.clientSlug} ${item.itemType}`.toLowerCase().includes(q)) return false;
    return true;
  });

  const types = [
    ['all', 'All'],
    ['task', 'Tasks'],
    ['email', 'Emails'],
    ['cliCommand', 'CLI Buttons'],
    ['emailRule', 'Email Rules'],
    ['customColumn', 'Columns'],
    ['cliCopyLog', 'Copy Log'],
  ];

  const rowsHtml = filtered.length ? filtered.map((item) => {
    const daysLeft = vaultTab === 'trash' ? trashDaysLeft(item) : null;
    const retTxt = vaultTab === 'trash'
      ? `<span class="${daysLeft <= 3 ? 'crit-label' : 'ov-meta-text'}">${daysLeft}d left</span>`
      : `<span class="ov-meta-text">Stored indefinitely</span>`;
    return `<div class="vault-row">
      <div class="vault-main">
        <div class="vault-title">${esc(item.label)}</div>
        <div class="vault-meta">
          <span>${esc(vaultTypeLabel(item.itemType))}</span>
          <span>·</span>
          <span>${esc(item.clientSlug || 'all')}</span>
          <span>·</span>
          <span class="mono">${esc(relTime(item.createdAt))}</span>
          <span>·</span>
          ${retTxt}
        </div>
      </div>
      <div class="vault-actions">
        <button class="dv-btn primary" type="button" onclick="restoreVaultItem('${vaultTab}','${esc(item.id)}')">Restore</button>
        <button class="dv-btn" type="button" onclick="switchVaultBucket('${vaultTab}','${esc(item.id)}')">${vaultTab === 'trash' ? 'Move to Archive' : 'Move to Trash'}</button>
        ${vaultTab === 'trash' ? `<button class="dv-btn danger" type="button" onclick="deleteTrashPermanently('${esc(item.id)}')">Delete Forever</button>` : ''}
      </div>
    </div>`;
  }).join('') : `<div class="dv-empty" style="margin-top:10px">
    <h3>${vaultTab === 'trash' ? 'Trash is empty' : 'Archive is empty'}</h3>
    <p>${vaultTab === 'trash'
      ? 'Anything you remove goes here for at least 30 days so you never lose important client data by mistake.'
      : 'Choose Archive inside any delete popup to keep completed or inactive tasks, emails, CLI buttons, and rules neatly stored here.'}</p>
  </div>`;

  wrap.innerHTML = `<div class="dv-head">
    <div class="dv-title">Trash &amp; Archive</div>
    <div class="seg-bar">
      <button class="seg-btn ${vaultTab === 'trash' ? 'active' : ''}" type="button" onclick="setVaultTab('trash')">Trash (${trash.length})</button>
      <button class="seg-btn ${vaultTab === 'archive' ? 'active' : ''}" type="button" onclick="setVaultTab('archive')">Archive (${archive.length})</button>
    </div>
    ${undoStack.length > 0 ? `<button class="dv-btn" type="button" onclick="undoLastAction()">Undo: ${esc(undoStack[undoStack.length - 1].label.slice(0, 26))}</button>` : ''}
    ${vaultTab === 'trash' && trash.length > 0 ? `<button class="dv-btn danger" type="button" onclick="emptyTrashForever()">Empty Trash</button>` : ''}
  </div>

  <div class="vault-kpi-row">
    <div class="ov-kpi kpi-danger">
      <span class="ov-kpi-label">In Trash</span>
      <span class="ov-kpi-val">${trash.length}</span>
      <span class="ov-kpi-meta">30-day safety window</span>
    </div>
    <div class="ov-kpi kpi-cyan">
      <span class="ov-kpi-label">Archived Items</span>
      <span class="ov-kpi-val">${archive.length}</span>
      <span class="ov-kpi-meta">Kept until restored</span>
    </div>
    <div class="ov-kpi kpi-warn">
      <span class="ov-kpi-label">Expiring Within 3d</span>
      <span class="ov-kpi-val ${expiringSoon > 0 ? 'warn' : ''}">${expiringSoon}</span>
      <span class="ov-kpi-meta">Auto-purge after 30 days</span>
    </div>
    <div class="ov-kpi kpi-ok">
      <span class="ov-kpi-label">Undo History</span>
      <span class="ov-kpi-val">${undoStack.length}</span>
      <span class="ov-kpi-meta">Press Ctrl+Z anytime</span>
    </div>
  </div>

  <div class="panel-box">
    <div class="vault-toolbar">
      <input class="s-input s-grow" type="search" value="${esc(vaultSearch)}" placeholder="Search ${vaultTab} items by title, client, or type…" oninput="setVaultSearch(this.value)">
      <div class="ov-filter-row" style="margin:0;padding:0;border:none">
        ${types.map(([k, lbl]) => `<button class="ov-filter-btn ${vaultTypeFilter === k ? 'active' : ''}" type="button" onclick="setVaultTypeFilter('${k}')">${lbl}</button>`).join('')}
      </div>
    </div>
    <div class="vault-list">${rowsHtml}</div>
  </div>`;
}

document.addEventListener('keydown', (e) => {
  const open = [...document.querySelectorAll('.overlay.show')];
  if (!open.length) return;
  if (e.key === 'Escape') {
    e.preventDefault();
    if (delHolding) { stopDeleteHold(); return; }
    const top = open[open.length - 1];
    if (top.id === 'confirmOverlay') closeConfirmModal(false);
    else if (top.id === 'promptOverlay') closePromptModal(null);
    else if (top.id === 'subtaskTreeOverlay') closeSubtaskTreeModal();
    else closeModal(top.id);
  }
});

// ---------------------------------------------------------------- View Switching & Init

function updateTitle() {
  const el = document.getElementById('viewTitle');
  if (!el) return;
  const viewLbl = VIEW_TITLES[currentView] || currentView;
  const showClient = activeClient !== 'all' && ['overview', 'board', 'list', 'calendar', 'gantt', 'table', 'activity', 'cli', 'docs', 'tools'].includes(currentView);
  if (showClient) {
    el.innerHTML = `<span class="top-view-name">${esc(viewLbl)}</span><span class="top-title-sep" aria-hidden="true">/</span><span class="top-client-pill" title="Active client: ${esc(activeClient)} — click Client Projects or filter chips to switch">${esc(activeClient)}</span>`;
  } else {
    el.textContent = viewLbl;
  }
}

function setView(v) {
  const guardedViews = ['cli', 'cms-bulk', 'activity', 'updates', 'ai-audit', 'docs', 'tools', 'flowchart', 'support', 'vault'];
  if (guardedViews.includes(v) && !isModuleEnabled(v)) {
    toast('That module is disabled in Settings → Workspace Modules.');
    v = 'overview';
  }
  if (v === 'daily' && !isModuleEnabled('daily')) {
    toast('Daily Checklist is disabled in Settings → Workspace Modules.');
    v = 'board';
  }
  currentView = v;
  document.querySelectorAll('.view-tab,.mv-tab,.nav-item[data-view]').forEach((b) => b.classList.toggle('active', b.dataset.view === v));
  const isBoardMode = ['board', 'list', 'calendar', 'gantt', 'table'].includes(v);
  const showTopViewTabs = ['overview', 'board', 'list', 'calendar', 'gantt', 'table'].includes(v);
  document.getElementById('overviewWrap').style.display = v === 'overview' ? 'block' : 'none';
  document.getElementById('boardWrap').style.display = v === 'board' ? 'block' : 'none';
  document.getElementById('listWrap').style.display = v === 'list' ? 'block' : 'none';
  document.getElementById('calWrap').style.display = v === 'calendar' ? 'block' : 'none';
  document.getElementById('ganttWrap').style.display = v === 'gantt' ? 'block' : 'none';
  document.getElementById('tableWrap').style.display = v === 'table' ? 'block' : 'none';
  document.getElementById('cliWrap').style.display = v === 'cli' ? 'block' : 'none';
  const cmsBulkEl = document.getElementById('cmsBulkWrap');
  if (cmsBulkEl) cmsBulkEl.style.display = v === 'cms-bulk' ? 'block' : 'none';
  document.getElementById('activityWrap').style.display = v === 'activity' ? 'block' : 'none';
  document.getElementById('updatesWrap').style.display = v === 'updates' ? 'block' : 'none';
  const aiAuditEl = document.getElementById('aiAuditWrap');
  if (aiAuditEl) aiAuditEl.style.display = v === 'ai-audit' ? 'block' : 'none';
  document.getElementById('docsWrap').style.display = v === 'docs' ? 'block' : 'none';
  document.getElementById('toolsWrap').style.display = v === 'tools' ? 'block' : 'none';
  document.getElementById('flowchartWrap').style.display = v === 'flowchart' ? 'block' : 'none';
  document.getElementById('supportWrap').style.display = v === 'support' ? 'block' : 'none';
  document.getElementById('vaultWrap').style.display = v === 'vault' ? 'block' : 'none';
  document.getElementById('settingsWrap').style.display = v === 'settings' ? 'block' : 'none';
  const helpWrapEl = document.getElementById('helpWrap');
  if (helpWrapEl) helpWrapEl.style.display = v === 'help' ? 'block' : 'none';
  const cockpitWrapEl = document.getElementById('cockpitWrap');
  if (cockpitWrapEl) cockpitWrapEl.style.display = v === 'cockpit' ? 'block' : 'none';
  document.getElementById('taskToolbar').style.display = isBoardMode ? 'flex' : 'none';
  document.getElementById('boardViewTabs').style.display = showTopViewTabs ? 'flex' : 'none';
  document.getElementById('checkPanel').style.display = isBoardMode || v === 'daily' ? 'block' : 'none';
  if (typeof autoExpandSideGroupForView === 'function') autoExpandSideGroupForView(v);
  renderBriefingStrip();
  updateTitle();
  applyTopAreaCollapseUI();
  if (v === 'daily') {
    document.getElementById('boardWrap').style.display = 'block';
    document.getElementById('checkPanel').scrollIntoView({ behavior: 'smooth', block: 'center' });
  }
  document.getElementById('sidebar')?.classList.remove('open');
  if (v === 'calendar' && calendarLoadedKey !== calMonthKey() && window.HubServices?.getAccessToken()) {
    syncCalendarEvents(false);
  }
  const wrapMap = {
    overview: 'overviewWrap', cockpit: 'cockpitWrap', board: 'boardWrap', list: 'listWrap', calendar: 'calWrap',
    gantt: 'ganttWrap', table: 'tableWrap', cli: 'cliWrap', 'cms-bulk': 'cmsBulkWrap', activity: 'activityWrap',
    updates: 'updatesWrap', 'ai-audit': 'aiAuditWrap', docs: 'docsWrap', tools: 'toolsWrap', flowchart: 'flowchartWrap', support: 'supportWrap', vault: 'vaultWrap', settings: 'settingsWrap', help: 'helpWrap',
  };
  const activeEl = document.getElementById(wrapMap[v]);
  if (activeEl) {
    activeEl.classList.remove('view-enter');
    void activeEl.offsetWidth;
    activeEl.classList.add('view-enter');
  }
  renderAll();
}

function wireNavigation() {
  document.querySelectorAll('.view-tab,.nav-item[data-view]').forEach((b) => {
    b.onclick = () => setView(b.dataset.view);
  });
  document.getElementById('clientsToggle').onclick = () => {
    const sub = document.getElementById('clientsSubnav');
    const ch = document.getElementById('clientsChevron');
    sub.style.display = sub.style.display === 'none' ? 'block' : 'none';
    ch.classList.toggle('open');
  };
  document.getElementById('current-date').textContent = new Date().toLocaleDateString('en-US', { weekday: 'short', month: 'short', day: 'numeric' });
}

// ---------------------------------------------------------------- Encrypted Backup (AES-256-GCM)

function openEncryptedBackupExport() {
  document.getElementById('bkMode').value = 'export';
  document.getElementById('bkModalTitle').textContent = 'Export Encrypted Backup';
  document.getElementById('bkDesc').textContent = 'Encrypts all tasks, clients, email rules, and HubSpot CLI buttons locally with AES-256-GCM + PBKDF2 (200k iterations). Lock passwords are excluded.';
  document.getElementById('bkConfirmRow').hidden = false;
  document.getElementById('bkSubmitBtn').textContent = 'Download Encrypted Backup';
  document.getElementById('bkPassword').value = '';
  document.getElementById('bkPasswordConfirm').value = '';
  document.getElementById('bkError').hidden = true;
  showModal('backupOverlay', 'bkPassword');
}

function triggerEncryptedBackupImport() {
  const inp = document.getElementById('encBackupFileInput');
  if (!inp) return;
  inp.value = '';
  inp.click();
}

function handleEncryptedBackupFileSelected(ev) {
  const file = ev.target?.files?.[0];
  if (!file) return;
  const reader = new FileReader();
  reader.onload = () => {
    pendingBackupFileText = String(reader.result || '');
    document.getElementById('bkMode').value = 'import';
    document.getElementById('bkModalTitle').textContent = 'Restore Encrypted Backup';
    document.getElementById('bkDesc').textContent = `Enter the password used to encrypt "${file.name}". You will see a diff summary before replacing local data.`;
    document.getElementById('bkConfirmRow').hidden = true;
    document.getElementById('bkSubmitBtn').textContent = 'Decrypt & Preview';
    document.getElementById('bkPassword').value = '';
    document.getElementById('bkPasswordConfirm').value = '';
    document.getElementById('bkError').hidden = true;
    showModal('backupOverlay', 'bkPassword');
  };
  reader.readAsText(file);
}

async function deriveAesKey(password, saltBytes, iterations = 200000) {
  const enc = new TextEncoder();
  const baseKey = await window.crypto.subtle.importKey('raw', enc.encode(password), 'PBKDF2', false, ['deriveKey']);
  return window.crypto.subtle.deriveKey(
    { name: 'PBKDF2', salt: saltBytes, iterations, hash: 'SHA-256' },
    baseKey,
    { name: 'AES-GCM', length: 256 },
    false,
    ['encrypt', 'decrypt']
  );
}

async function submitEncryptedBackupAction() {
  const mode = document.getElementById('bkMode')?.value || 'export';
  const pw = document.getElementById('bkPassword')?.value || '';
  const pw2 = document.getElementById('bkPasswordConfirm')?.value || '';
  const errEl = document.getElementById('bkError');
  const btn = document.getElementById('bkSubmitBtn');
  if (errEl) { errEl.hidden = true; errEl.textContent = ''; }

  if (!window.crypto?.subtle) {
    if (errEl) { errEl.hidden = false; errEl.textContent = 'Encryption requires HTTPS or localhost.'; }
    return;
  }
  if (mode === 'export') {
    if (pw.length < 8) {
      if (errEl) { errEl.hidden = false; errEl.textContent = 'Use at least 8 characters for the backup password.'; }
      return;
    }
    if (pw !== pw2) {
      if (errEl) { errEl.hidden = false; errEl.textContent = 'Passwords do not match.'; }
      return;
    }
    if (btn) btn.disabled = true;
    try {
      const salt = window.crypto.getRandomValues(new Uint8Array(16));
      const iv = window.crypto.getRandomValues(new Uint8Array(12));
      const key = await deriveAesKey(pw, salt, 200000);
      const payload = JSON.stringify({
        exportedAt: new Date().toISOString(),
        store: STORE,
      });
      const encBytes = await window.crypto.subtle.encrypt(
        { name: 'AES-GCM', iv },
        key,
        new TextEncoder().encode(payload)
      );
      const envelope = {
        format: 'hubcmd-encrypted-v1',
        kdf: 'PBKDF2-SHA256',
        iterations: 200000,
        salt: bytesToHex(salt),
        iv: bytesToHex(iv),
        ciphertext: bytesToHex(new Uint8Array(encBytes)),
      };
      downloadTextFile(`hubspot-backup-${todayStr()}.hubbackup.json`, JSON.stringify(envelope, null, 2));
      logActivity('backup', 'Exported AES-256 encrypted backup');
      closeModal('backupOverlay');
      toast('Encrypted backup downloaded');
    } catch (err) {
      if (errEl) { errEl.hidden = false; errEl.textContent = err?.message || 'Encryption failed.'; }
    } finally {
      if (btn) btn.disabled = false;
    }
    return;
  }

  // Import mode
  if (!pw) {
    if (errEl) { errEl.hidden = false; errEl.textContent = 'Enter the backup password.'; }
    return;
  }
  if (btn) btn.disabled = true;
  try {
    const env = JSON.parse(pendingBackupFileText || '{}');
    if (env.format !== 'hubcmd-encrypted-v1' || !env.salt || !env.iv || !env.ciphertext) {
      throw new Error('This file is not a valid encrypted HubSpot backup.');
    }
    const key = await deriveAesKey(pw, hexToBytes(env.salt), Number(env.iterations) || 200000);
    const plainBuf = await window.crypto.subtle.decrypt(
      { name: 'AES-GCM', iv: hexToBytes(env.iv) },
      key,
      hexToBytes(env.ciphertext)
    );
    const decoded = JSON.parse(new TextDecoder().decode(plainBuf));
    const incoming = decoded?.store;
    if (!incoming || !Array.isArray(incoming.tasks)) {
      throw new Error('Decrypted backup payload is incomplete.');
    }
    closeModal('backupOverlay');
    const ok = await showConfirm(
      'Review diff & restore encrypted backup?',
      `Backup (${shortDate(decoded.exportedAt || todayStr())}) vs. Local:\n` +
        `• Tasks: ${incoming.tasks.length} backup vs ${STORE.tasks.length} local\n` +
        `• Clients: ${(incoming.clients || []).length} backup vs ${STORE.clients.length} local\n` +
        `• Email rules: ${(incoming.emailRules || []).length} backup vs ${STORE.emailRules.length} local\n` +
        `• CLI buttons: ${(incoming.cliCommands || []).length} backup vs ${(STORE.cliCommands || []).length} local`,
      'Restore Backup'
    );
    if (!ok) return;
    STORE = {
      ...window.HubServices.createEmptyStore(),
      ...incoming,
      settings: { ...window.HubServices.createEmptyStore().settings, ...(incoming.settings || {}) },
    };
    persistLocal({ triggerAutoSync: false });
    renderAllUI();
    toast('Encrypted backup restored locally');
  } catch {
    if (errEl) { errEl.hidden = false; errEl.textContent = 'Incorrect password or corrupted backup file.'; }
  } finally {
    if (btn) btn.disabled = false;
    pendingBackupFileText = '';
  }
}

// ---------------------------------------------------------------- Ctrl+K Full-App Context Search Palette

const CP_SUGGESTIONS = [
  'clients with urgent tasks',
  'blocked tasks',
  'due today',
  'overdue',
  'unread emails',
  'ai changes',
  'docs',
  'attached files',
];

const CP_STOPWORDS = new Set([
  'a', 'an', 'the', 'any', 'all', 'show', 'find', 'get', 'list', 'give', 'me', 'my', 'for', 'of',
  'in', 'on', 'at', 'to', 'with', 'that', 'have', 'has', 'are', 'is', 'was', 'were', 'which',
  'what', 'where', 'who', 'by', 'from', 'or', 'and', 'about', 'task', 'tasks', 'item', 'items',
  'client', 'clients', 'customer', 'customers', 'please', 'can', 'i', 'see', 'tell', 'says', 'say',
]);

function safeExternalUrl(raw) {
  const s = String(raw || '').trim();
  if (!s) return '';
  try {
    const u = new URL(s);
    if (u.protocol === 'http:' || u.protocol === 'https:') return u.href;
  } catch {}
  return '';
}

function escapeRegExp(str) {
  return String(str || '').replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function highlightMatchesHtml(rawText, terms) {
  const text = String(rawText || '');
  const cleanTerms = [...new Set((terms || []).map((t) => String(t || '').trim()).filter((t) => t.length >= 2))];
  if (!cleanTerms.length) return esc(text);
  cleanTerms.sort((a, b) => b.length - a.length);
  const re = new RegExp(`(${cleanTerms.map(escapeRegExp).join('|')})`, 'gi');
  let out = '';
  let last = 0;
  let m;
  while ((m = re.exec(text)) !== null) {
    out += esc(text.slice(last, m.index));
    out += `<mark class="cp-mark">${esc(m[0])}</mark>`;
    last = m.index + m[0].length;
    if (m.index === re.lastIndex) re.lastIndex++;
  }
  out += esc(text.slice(last));
  return out;
}

function extractContextSnippet(rawText, terms, maxLen = 128) {
  const clean = String(rawText || '').replace(/\s+/g, ' ').trim();
  if (!clean) return '';
  const lower = clean.toLowerCase();
  const list = (terms || []).filter((t) => t && t.length >= 2);
  let hitIdx = -1;
  for (const t of list) {
    const idx = lower.indexOf(t.toLowerCase());
    if (idx !== -1 && (hitIdx === -1 || idx < hitIdx)) hitIdx = idx;
  }
  if (hitIdx === -1) return clean.length > maxLen ? `${clean.slice(0, maxLen).trim()}…` : clean;
  const start = Math.max(0, hitIdx - Math.floor(maxLen * 0.36));
  const end = Math.min(clean.length, start + maxLen);
  let snip = clean.slice(start, end).trim();
  if (start > 0) snip = `…${snip}`;
  if (end < clean.length) snip = `${snip}…`;
  return snip;
}

function extractFirstSafeUrl(rawText) {
  const m = String(rawText || '').match(/https?:\/\/[^\s<>"')\]]+/i);
  return m ? safeExternalUrl(m[0].replace(/[.,;:!?]+$/, '')) : '';
}

function textMatchesTerms(haystack, terms) {
  if (!terms.length) return true;
  const low = String(haystack || '').toLowerCase();
  return terms.every((t) => low.includes(t));
}

function taskCommentsText(t) {
  if (!Array.isArray(t?.comments)) return '';
  return t.comments.map((c) => (typeof c === 'string' ? c : `${c?.author || ''} ${c?.text || c?.body || ''}`)).join(' · ');
}

function taskSubtasksTextList(t) {
  if (!Array.isArray(t?.subtasks)) return [];
  return t.subtasks.map((s) => (typeof s === 'string' ? s : String(s?.title || s?.text || ''))).filter(Boolean);
}

function isTaskOverdue(t) {
  if (!t?.due || t.status === 'done') return false;
  const today = new Date().toISOString().slice(0, 10);
  return String(t.due).slice(0, 10) < today;
}

function isTaskDueToday(t) {
  if (!t?.due || t.status === 'done') return false;
  const today = new Date().toISOString().slice(0, 10);
  return String(t.due).slice(0, 10) === today;
}

function isTaskDueWithinDays(t, days = 7) {
  if (!t?.due || t.status === 'done') return false;
  const d = String(t.due).slice(0, 10);
  const now = new Date();
  const today = now.toISOString().slice(0, 10);
  const end = new Date(now.getTime() + days * 86400000).toISOString().slice(0, 10);
  return d >= today && d <= end;
}

function parseSearchIntent(qRaw) {
  const raw = String(qRaw || '').trim();
  const low = raw.toLowerCase();
  const intent = {
    raw,
    low,
    hasFilter: false,
    chips: [],
    groupByClient: /\b(?:any|which|every|all)?\s*clients?\s+(?:with|having|that have|who have)\b|\b(?:clients? with)\b/i.test(low),
    urgent: /\b(?:urgent|critical|asap|emergency|p0)\b/i.test(low),
    high: /\b(?:high[\s-]?priority|important|\bhigh\b)\b/i.test(low),
    blocked: /\b(?:blocked|blocker|blockers|stuck|on hold)\b/i.test(low),
    overdue: /\b(?:overdue|past due|late)\b/i.test(low),
    dueToday: /\b(?:due today|today)\b/i.test(low),
    dueWeek: /\b(?:this week|due soon|upcoming)\b/i.test(low),
    inProgress: /\b(?:in progress|in-progress|working on|active tasks?)\b/i.test(low),
    review: /\b(?:in review|revision|revisions|needs review)\b/i.test(low),
    done: /\b(?:completed|finished|\bdone\b)\b/i.test(low),
    backlog: /\b(?:backlog|queue|todo|to-do|to do)\b/i.test(low),
    unread: /\bunread\b/i.test(low),
    needsReply: /\b(?:needs? reply|unanswered|follow[\s-]?up|awaiting reply)\b/i.test(low),
    aiTouched: /\b(?:ai[\s-]?(?:touched|changed|changes|actions?|updates?|audit|report|edited)|assistant)\b/i.test(low),
    hasAttachments: /\b(?:attached|attachment|attachments|with files?|with docs?|has docs?|has files?)\b/i.test(low),
    scopeType: null,
    clientFilter: null,
    keywords: [],
  };

  if (/\b(?:docs?|documents?|notes?|reports?|write[\s-]?ups?)\b/i.test(low) && !intent.hasAttachments) intent.scopeType = 'docs';
  else if (/\b(?:assets?|uploads?|screenshots?|logos?|files?)\b/i.test(low) && !intent.hasAttachments) intent.scopeType = 'assets';
  else if (/\b(?:emails?|gmail|inbox|messages?)\b/i.test(low)) intent.scopeType = 'emails';
  else if (/\b(?:tools?|shortcuts?|bookmarks?)\b/i.test(low)) intent.scopeType = 'tools';
  else if (/\b(?:commands?|terminal|cli)\b/i.test(low)) intent.scopeType = 'commands';

  if (intent.urgent) intent.chips.push('Urgent');
  if (intent.high) intent.chips.push('High priority');
  if (intent.blocked) intent.chips.push('Blocked');
  if (intent.overdue) intent.chips.push('Overdue');
  if (intent.dueToday) intent.chips.push('Due today');
  if (intent.dueWeek) intent.chips.push('Due this week');
  if (intent.inProgress) intent.chips.push('In progress');
  if (intent.review) intent.chips.push('Revision / Review');
  if (intent.done) intent.chips.push('Done');
  if (intent.backlog) intent.chips.push('Backlog');
  if (intent.unread) intent.chips.push('Unread');
  if (intent.needsReply) intent.chips.push('Needs reply');
  if (intent.aiTouched) intent.chips.push('AI touched');
  if (intent.hasAttachments) intent.chips.push('With attachments');
  if (intent.groupByClient) intent.chips.push('By client');

  // Detect explicit client match (exact slug or hyphen-segment match)
  const knownClients = clientNames();
  let matchedClientTokens = new Set();
  for (const c of knownClients) {
    const cLow = c.toLowerCase();
    const parts = cLow.split(/[-_\s]+/).filter((p) => p.length >= 3);
    if (low.includes(cLow) || (parts.length > 0 && parts.some((p) => new RegExp(`\\b${escapeRegExp(p)}\\b`, 'i').test(low)))) {
      intent.clientFilter = c;
      matchedClientTokens = new Set([cLow, ...parts]);
      intent.chips.push(`Client: ${c}`);
      break;
    }
  }

  intent.hasTaskIntent = Boolean(
    intent.urgent || intent.high || intent.blocked || intent.overdue || intent.dueToday ||
    intent.dueWeek || intent.inProgress || intent.review || intent.done || intent.backlog ||
    intent.aiTouched || intent.hasAttachments || intent.groupByClient
  );
  intent.hasFilter = intent.hasTaskIntent || intent.unread || intent.needsReply || Boolean(intent.clientFilter) || Boolean(intent.scopeType);

  // Extract remaining content keywords after stripping intent words
  const intentWordRe = /^(?:urgent|critical|asap|emergency|p0|high|priority|important|blocked|blocker|blockers|stuck|overdue|late|today|week|soon|upcoming|progress|working|active|review|revision|revisions|completed|finished|done|backlog|queue|todo|unread|reply|unanswered|followup|ai|assistant|touched|changed|changes|audit|attached|attachment|attachments|files?|docs?|documents?|assets?|emails?|gmail|inbox|tools?|commands?|cli|terminal)$/;
  const rawTokens = low.split(/[^a-z0-9@._-]+/).filter((tok) => tok.length >= 2);
  intent.keywords = rawTokens.filter((tok) => {
    if (CP_STOPWORDS.has(tok)) return false;
    if (intent.hasFilter && intentWordRe.test(tok)) return false;
    if (matchedClientTokens.has(tok)) return false;
    return true;
  });

  // Fallback: if nothing matched as filter or keyword, search raw tokens directly
  if (!intent.hasFilter && intent.keywords.length === 0 && raw) {
    intent.keywords = [low];
  }

  return intent;
}

function openCmdPalette() {
  if (isAppLocked) return;
  const inp = document.getElementById('cmdPaletteInput');
  if (inp) inp.value = '';
  cmdPaletteIdx = 0;
  renderCmdPaletteResults();
  showModal('cmdPaletteOverlay', 'cmdPaletteInput');
}

function clearCmdPaletteQuery() {
  const inp = document.getElementById('cmdPaletteInput');
  if (inp) {
    inp.value = '';
    inp.focus();
  }
  cmdPaletteIdx = 0;
  renderCmdPaletteResults();
}

function applyCmdPaletteSuggestion(text) {
  const inp = document.getElementById('cmdPaletteInput');
  if (!inp) return;
  inp.value = text;
  cmdPaletteIdx = 0;
  renderCmdPaletteResults();
  inp.focus();
}

function openClientDocById(docId, clientSlug) {
  if (!STORE) return;
  ensureDocsAssetArrays();
  if (clientSlug && clientSlug !== 'all' && clientSlug !== 'general') {
    setActiveClient(clientSlug);
  }
  activeDocId = docId;
  docDirty = false;
  docsTab = 'editor';
  setView('docs');
}

function buildCmdPaletteItems(qRaw) {
  const intent = parseSearchIntent(qRaw);
  const q = intent.low;
  const kw = intent.keywords;
  const hasQuery = Boolean(intent.raw);
  const allTasks = Array.isArray(STORE?.tasks) ? STORE.tasks : [];
  const allDocs = Array.isArray(STORE?.clientDocs) ? STORE.clientDocs : [];
  const allAssets = Array.isArray(STORE?.clientAssets) ? STORE.clientAssets : [];
  const allEmails = Array.isArray(STORE?.emailSummaries) ? STORE.emailSummaries : [];
  const allTools = Array.isArray(STORE?.tools) ? STORE.tools : [];
  const allQuickCmds = typeof ensureQuickCommands === 'function' ? ensureQuickCommands() : [];
  const allCliCmds = typeof getSortedCliCommands === 'function' ? getSortedCliCommands() : [];
  const allLogs = Array.isArray(STORE?.dailyLogs) ? STORE.dailyLogs : [];
  const allAiReports = Array.isArray(STORE?.aiStatusReports) ? STORE.aiStatusReports : [];
  const allAiRuns = Array.isArray(STORE?.aiRuns) ? STORE.aiRuns : [];

  const assetCountByTask = new Map();
  allAssets.forEach((a) => {
    (a.attachedTaskIds || []).forEach((tid) => {
      assetCountByTask.set(tid, (assetCountByTask.get(tid) || 0) + 1);
    });
  });

  const taskById = new Map(allTasks.map((t) => [t.id, t]));
  const items = [];
  const matchesClient = (slug) => !intent.clientFilter || String(slug || '').toLowerCase() === intent.clientFilter.toLowerCase();

  const matchesTaskIntent = (t) => {
    if (!matchesClient(t.client)) return false;
    if (intent.urgent && String(t.priority || '').toLowerCase() !== 'urgent') return false;
    if (intent.high && !['high', 'urgent'].includes(String(t.priority || '').toLowerCase())) return false;
    if (intent.blocked && t.status !== 'blocked') return false;
    if (intent.overdue && !isTaskOverdue(t)) return false;
    if (intent.dueToday && !isTaskDueToday(t)) return false;
    if (intent.dueWeek && !isTaskDueWithinDays(t, 7)) return false;
    if (intent.inProgress && t.status !== 'progress') return false;
    if (intent.review && t.status !== 'review') return false;
    if (intent.done && t.status !== 'done') return false;
    if (intent.backlog && t.status !== 'queue') return false;
    if (intent.aiTouched && !t.aiTouched) return false;
    if (intent.hasAttachments) {
      const hasAssets = (assetCountByTask.get(t.id) || 0) > 0;
      const hasDocLink = allDocs.some((d) => (d.attachedTaskIds || []).includes(t.id) || (d.taskId && d.taskId === t.id));
      if (!hasAssets && !hasDocLink) return false;
    }
    return true;
  };

  // --- Empty query: quick jump overview + smart search hints ---
  if (!hasQuery) {
    [
      ['overview', 'Daily Overview'], ['cockpit', 'Client Cockpit'], ['board', 'Task Board'], ['list', 'Task List'],
      ['calendar', 'Calendar'], ['gantt', 'Gantt'], ['table', 'Table'],
      ['docs', 'Docs & Assets'], ['activity', 'Email Activity'], ['ai-audit', 'AI Audit Log'],
      ['tools', 'Tools & Commands'], ['flowchart', 'System Waterfall'], ['cli', 'HubSpot CLI'],
      ['updates', 'Updates & Reports'], ['support', 'Critical & Support'], ['vault', 'Trash & Archive'], ['settings', 'Settings & Rules'], ['help', 'Help Guide & Manual'],
    ].forEach(([v, lbl]) => {
      items.push({ group: 'Views', label: lbl, meta: 'View', run: () => setView(v) });
    });
    [
      ['New Task', 'N', () => openAddTask()],
      ['New Client', 'Action', () => openNewClientWizard()],
      ['New Client Document', 'Docs', () => { docsTab = 'editor'; setView('docs'); createNewClientDoc('update'); }],
      ['Toggle Sticky Quick Commands Bar', 'Terminal', () => toggleQuickCmdBar()],
      ['Toggle Lite / Performance Mode', 'Speed', () => toggleLiteMode()],
      ['Keyboard Shortcuts Guide', '?', () => openShortcutsModal()],
    ].forEach(([lbl, meta, run]) => {
      items.push({ group: 'Actions', label: lbl, meta, run });
    });
    clientNames().slice(0, 8).forEach((c) => {
      const cTasks = allTasks.filter((t) => t.client === c && t.status !== 'done');
      const urg = cTasks.filter((t) => t.priority === 'urgent').length;
      const meta = urg ? `${urg} urgent · ${cTasks.length} open` : `${cTasks.length} open`;
      items.push({ group: 'Clients', label: c, meta, run: () => { setActiveClient(c); setView('overview'); } });
    });
    return { items, intent };
  }

  // --- 1. Tasks (deep scan: title, notes, blocker, subtasks, comments) ---
  const matchedTasks = [];
  allTasks.forEach((t) => {
    if (!matchesTaskIntent(t)) return;
    if (intent.scopeType && !intent.hasTaskIntent && intent.scopeType !== 'tasks') return;
    const subList = taskSubtasksTextList(t);
    const subJoined = subList.join(' · ');
    const commentsTxt = taskCommentsText(t);
    const hay = `${t.id} ${t.title} ${t.client} ${t.status} ${t.priority} ${t.due || ''} ${t.blocker || ''} ${t.notes || ''} ${subJoined} ${commentsTxt}`;
    if (!textMatchesTerms(hay, kw)) return;

    let snippet = '';
    let where = '';
    if (kw.length > 0) {
      if (textMatchesTerms(t.title, kw)) {
        where = '';
      } else if (t.blocker && textMatchesTerms(t.blocker, kw)) {
        where = 'in blocker';
        snippet = extractContextSnippet(t.blocker, kw);
      } else if (subList.some((s) => textMatchesTerms(s, kw))) {
        const hitSub = subList.find((s) => textMatchesTerms(s, kw));
        where = 'in subtask';
        snippet = extractContextSnippet(hitSub, kw);
      } else if (t.notes && textMatchesTerms(t.notes, kw)) {
        where = 'in notes';
        snippet = extractContextSnippet(t.notes, kw);
      } else if (commentsTxt && textMatchesTerms(commentsTxt, kw)) {
        where = 'in comment';
        snippet = extractContextSnippet(commentsTxt, kw);
      }
    } else if (intent.blocked && t.blocker) {
      where = 'blocker';
      snippet = extractContextSnippet(t.blocker, []);
    } else if (intent.hasAttachments) {
      const aN = assetCountByTask.get(t.id) || 0;
      where = `${aN} file${aN === 1 ? '' : 's'} attached`;
    } else if (intent.aiTouched) {
      where = 'AI activity logged';
    }

    const tags = [];
    if (t.priority === 'urgent') tags.push('URGENT');
    else if (t.priority === 'high') tags.push('HIGH');
    if (t.status === 'blocked') tags.push('BLOCKED');
    if (isTaskOverdue(t)) tags.push('OVERDUE');
    else if (t.due) tags.push(`due ${t.due}`);
    if (t.aiTouched) tags.push('AI');

    const attachedAssets = allAssets.filter((a) => (a.attachedTaskIds || []).includes(t.id));
    const secondaryLinks = attachedAssets.slice(0, 2).map((a) => ({
      label: `File: ${a.name}`,
      run: () => openAssetPreview(a.id),
    }));
    const urlInNotes = extractFirstSafeUrl(`${t.notes || ''} ${t.blocker || ''}`);
    if (urlInNotes) {
      secondaryLinks.push({ label: '↗ Open URL', href: urlInNotes });
    }

    matchedTasks.push({
      group: 'Tasks',
      label: t.title,
      meta: t.client,
      badge: tags.join(' · '),
      where,
      snippet,
      terms: kw,
      secondaryLinks,
      client: t.client,
      score: (kw.length && textMatchesTerms(t.title, kw) ? 10 : 5) + (t.priority === 'urgent' ? 4 : 0) + (t.status === 'blocked' ? 2 : 0),
      run: () => openDetail(t.id),
    });
  });
  matchedTasks.sort((a, b) => b.score - a.score);

  // --- Context Summary: Clients matching the task intent (e.g. "clients with urgent tasks") ---
  if ((intent.hasTaskIntent || intent.groupByClient) && matchedTasks.length > 0) {
    const byClient = new Map();
    matchedTasks.forEach((mt) => {
      if (!byClient.has(mt.client)) byClient.set(mt.client, []);
      byClient.get(mt.client).push(mt);
    });
    const labelSuffix = intent.chips.filter((c) => c !== 'By client' && !c.startsWith('Client:')).join(' · ') || 'matching';
    [...byClient.entries()]
      .sort((a, b) => b[1].length - a[1].length)
      .forEach(([slug, cTasks]) => {
        items.push({
          group: 'Clients Matching Context',
          label: slug,
          meta: `${cTasks.length} ${labelSuffix.toLowerCase()} task${cTasks.length === 1 ? '' : 's'}`,
          snippet: cTasks.slice(0, 3).map((x) => x.label).join(' · '),
          terms: kw,
          where: 'View client tasks',
          run: () => { setActiveClient(slug); setView('list'); },
        });
      });
  }

  // Push matching tasks right after client summary
  items.push(...matchedTasks.slice(0, 20));

  // --- 2. Client Documents (full body content scan!) ---
  if (!intent.scopeType || intent.scopeType === 'docs' || kw.length > 0) {
    const docMatches = [];
    allDocs.forEach((d) => {
      const slug = d.clientSlug || d.client || 'general';
      if (!matchesClient(slug)) return;
      const bodyPlain = stripHtmlPlain(d.contentHtml || d.content || '');
      const hay = `${d.title || ''} ${slug} ${d.category || ''} ${d.status || ''} ${bodyPlain}`;
      if (intent.scopeType === 'docs' && kw.length === 0) {
        docMatches.push({ d, slug, bodyPlain, where: 'document', snippet: extractContextSnippet(bodyPlain, []) });
        return;
      }
      if (!kw.length && !intent.clientFilter) return;
      if (!textMatchesTerms(hay, kw)) return;
      const inTitle = textMatchesTerms(d.title || '', kw);
      const where = inTitle ? 'doc title' : (bodyPlain && textMatchesTerms(bodyPlain, kw) ? 'in doc body' : 'document');
      const snippet = extractContextSnippet(bodyPlain, kw);
      docMatches.push({ d, slug, bodyPlain, where, snippet });
    });
    docMatches.slice(0, 14).forEach(({ d, slug, bodyPlain, where, snippet }) => {
      const urlInDoc = extractFirstSafeUrl(bodyPlain);
      const secondaryLinks = [];
      if (Array.isArray(d.attachedTaskIds)) {
        d.attachedTaskIds.slice(0, 2).forEach((tid) => {
          const tk = taskById.get(tid);
          if (tk) secondaryLinks.push({ label: `Task: ${tk.title}`, run: () => openDetail(tk.id) });
        });
      }
      if (urlInDoc) secondaryLinks.push({ label: '↗ Open link in doc', href: urlInDoc });
      items.push({
        group: 'Documents',
        label: d.title || 'Untitled Document',
        meta: `${slug} · ${DOC_CATEGORIES?.[d.category] || d.category || 'doc'}`,
        where,
        snippet,
        terms: kw,
        secondaryLinks,
        run: () => openClientDocById(d.id, slug),
      });
    });
  }

  // --- 3. Attached Files & Assets (name, folder, notes, url, textPreview!) ---
  if (!intent.scopeType || intent.scopeType === 'assets' || intent.hasAttachments || kw.length > 0) {
    const assetMatches = [];
    allAssets.forEach((a) => {
      const slug = a.clientSlug || 'general';
      if (!matchesClient(slug)) return;
      const hay = `${a.name || ''} ${a.folder || ''} ${a.kind || ''} ${slug} ${a.notes || ''} ${a.url || ''} ${a.textPreview || ''}`;
      if ((intent.scopeType === 'assets' || intent.hasAttachments) && kw.length === 0) {
        assetMatches.push({ a, slug, where: 'attached file', snippet: extractContextSnippet(a.notes || a.textPreview || a.url || '', []) });
        return;
      }
      if (!kw.length && !intent.clientFilter) return;
      if (!textMatchesTerms(hay, kw)) return;
      let where = 'file';
      let snippet = '';
      if (a.textPreview && textMatchesTerms(a.textPreview, kw)) {
        where = 'in file content';
        snippet = extractContextSnippet(a.textPreview, kw);
      } else if (a.notes && textMatchesTerms(a.notes, kw)) {
        where = 'in file notes';
        snippet = extractContextSnippet(a.notes, kw);
      } else if (a.url && textMatchesTerms(a.url, kw)) {
        where = 'in file URL';
        snippet = extractContextSnippet(a.url, kw);
      }
      assetMatches.push({ a, slug, where, snippet });
    });
    assetMatches.slice(0, 12).forEach(({ a, slug, where, snippet }) => {
      const secondaryLinks = [];
      (a.attachedTaskIds || []).slice(0, 2).forEach((tid) => {
        const tk = taskById.get(tid);
        if (tk) secondaryLinks.push({ label: `Task: ${tk.title}`, run: () => openDetail(tk.id) });
      });
      const safeUrl = safeExternalUrl(a.url);
      if (safeUrl) secondaryLinks.push({ label: '↗ Open URL', href: safeUrl });
      items.push({
        group: 'Attached Files & Assets',
        label: a.name || 'Unnamed file',
        meta: `${slug} · ${a.folder || a.kind || 'File'}`,
        where,
        snippet,
        terms: kw,
        secondaryLinks,
        run: () => openAssetPreview(a.id),
      });
    });
  }

  // --- 4. Emails ---
  if (!intent.scopeType || intent.scopeType === 'emails' || intent.unread || intent.needsReply || kw.length > 0) {
    allEmails.forEach((m) => {
      if (!matchesClient(m.clientSlug)) return;
      if (intent.unread && !m.unread) return;
      if (intent.needsReply && !m.needsReply) return;
      if (intent.urgent && m.urgency !== 'high') return;
      const acts = Array.isArray(m.actionItems) ? m.actionItems.join(' · ') : '';
      const hay = `${m.subject || ''} ${m.fromName || ''} ${m.fromEmail || ''} ${m.clientSlug || ''} ${m.snippet || ''} ${m.summary || ''} ${acts}`;
      if (!textMatchesTerms(hay, kw)) return;
      if (!kw.length && !intent.unread && !intent.needsReply && intent.scopeType !== 'emails' && !intent.clientFilter) return;
      const where = textMatchesTerms(m.summary || '', kw) && kw.length ? 'in email summary' : (m.unread ? 'unread' : 'email');
      const snippet = extractContextSnippet(m.summary || m.snippet || acts, kw);
      const secondaryLinks = [];
      const gUrl = safeExternalUrl(m.gmailUrl);
      if (gUrl) secondaryLinks.push({ label: '↗ Open in Gmail', href: gUrl });
      items.push({
        group: 'Emails',
        label: m.subject || '(No subject)',
        meta: `${m.clientSlug || 'unassigned'} · ${m.fromName || m.fromEmail || ''}`,
        badge: m.urgency === 'high' ? 'HIGH' : (m.needsReply ? 'NEEDS REPLY' : ''),
        where,
        snippet,
        terms: kw,
        secondaryLinks,
        run: () => openEmailFromNotif(m.messageId),
      });
    });
  }

  // --- 5. Clients (metadata scan) ---
  if (!intent.hasTaskIntent && (!intent.scopeType || kw.length > 0)) {
    const clientRecords = Array.isArray(STORE?.clients) ? STORE.clients : [];
    const seen = new Set();
    clientRecords.forEach((c) => {
      seen.add(c.slug);
      const hay = `${c.slug} ${c.phase || ''} ${c.status || ''} ${c.portal || ''} ${c.hsAccount || ''} ${c.hsPortalId || ''} ${c.localFolder || ''} ${c.themeName || ''} ${c.notes || ''}`;
      if (!kw.length || !textMatchesTerms(hay, kw)) return;
      const cTasks = allTasks.filter((t) => t.client === c.slug && t.status !== 'done');
      const urg = cTasks.filter((t) => t.priority === 'urgent').length;
      const blk = cTasks.filter((t) => t.status === 'blocked').length;
      items.push({
        group: 'Clients',
        label: c.slug,
        meta: `${cTasks.length} open${urg ? ` · ${urg} urgent` : ''}${blk ? ` · ${blk} blocked` : ''}`,
        snippet: extractContextSnippet(c.notes || c.localFolder || c.themeName || '', kw),
        terms: kw,
        run: () => { setActiveClient(c.slug); setView('overview'); },
      });
    });
    clientNames().forEach((slug) => {
      if (seen.has(slug)) return;
      if (kw.length && !textMatchesTerms(slug, kw)) return;
      if (!kw.length) return;
      items.push({ group: 'Clients', label: slug, meta: 'Client', run: () => { setActiveClient(slug); setView('overview'); } });
    });
  }

  // --- 6. Tools & Shortcuts ---
  if (!intent.scopeType || intent.scopeType === 'tools' || kw.length > 0) {
    allTools.forEach((tool) => {
      if (intent.clientFilter && tool.clientSlug && tool.clientSlug !== '*' && !matchesClient(tool.clientSlug)) return;
      const hay = `${tool.name || ''} ${tool.category || ''} ${tool.description || ''} ${tool.target || ''} ${tool.clientSlug || ''} ${tool.kind || ''}`;
      if (intent.scopeType === 'tools' && kw.length === 0) {
        items.push({ group: 'Tools & Shortcuts', label: tool.name, meta: tool.category || 'Tool', snippet: extractContextSnippet(tool.description || tool.target, []), terms: kw, run: () => setView('tools') });
        return;
      }
      if (!kw.length || !textMatchesTerms(hay, kw)) return;
      const safeUrl = safeExternalUrl(tool.target);
      items.push({
        group: 'Tools & Shortcuts',
        label: tool.name,
        meta: `${tool.category || 'Tool'}`,
        snippet: extractContextSnippet(tool.description || tool.target, kw),
        terms: kw,
        secondaryLinks: safeUrl ? [{ label: '↗ Open URL', href: safeUrl }] : [],
        run: () => setView('tools'),
      });
    });
  }

  // --- 7. Quick Terminal Commands ---
  if (!intent.scopeType || intent.scopeType === 'commands' || kw.length > 0) {
    allQuickCmds.forEach((cmd) => {
      const hay = `${cmd.label || ''} ${cmd.command || ''} ${cmd.cwd || ''} ${cmd.desc || ''} quick command terminal`;
      if (intent.scopeType === 'commands' && kw.length === 0) {
        items.push({ group: 'Quick Commands', label: cmd.label, meta: 'Run in Terminal', snippet: cmd.command, terms: kw, run: () => runQuickCommand(cmd.id) });
        return;
      }
      if (!kw.length || !textMatchesTerms(hay, kw)) return;
      items.push({ group: 'Quick Commands', label: cmd.label, meta: 'Run in Terminal', snippet: cmd.command, terms: kw, run: () => runQuickCommand(cmd.id) });
    });
  }

  // --- 8. HubSpot CLI Commands ---
  if (!intent.scopeType || intent.scopeType === 'commands' || kw.length > 0) {
    allCliCmds.forEach((cmd) => {
      const hay = `${cmd.label || ''} ${cmd.commandTemplate || ''} ${cmd.description || ''} ${cmd.category || ''} cli hubspot`;
      if (intent.scopeType === 'commands' && kw.length === 0) {
        items.push({ group: 'HubSpot CLI', label: cmd.label, meta: 'Copy popup', snippet: cmd.commandTemplate, terms: kw, run: () => copyCliCommand(cmd.id) });
        return;
      }
      if (!kw.length || !textMatchesTerms(hay, kw)) return;
      items.push({ group: 'HubSpot CLI', label: cmd.label, meta: 'Copy popup', snippet: cmd.commandTemplate, terms: kw, run: () => copyCliCommand(cmd.id) });
    });
  }

  // --- 9. Daily Logs & AI Audit Reports ---
  if (!intent.scopeType || intent.aiTouched || kw.length > 0) {
    allLogs.slice(0, 30).forEach((l) => {
      const hay = `${l.date || ''} ${l.markdown || ''}`;
      if (!kw.length || !textMatchesTerms(hay, kw)) return;
      items.push({
        group: 'Daily Logs',
        label: `Daily Log — ${l.date}`,
        meta: `${l.doneCount || 0}/${l.totalCount || 0} done`,
        where: 'in daily log',
        snippet: extractContextSnippet(l.markdown || '', kw),
        terms: kw,
        run: () => setView('updates'),
      });
    });

    allAiReports.slice(0, 30).forEach((r) => {
      const hay = `${r.taskTitle || ''} ${r.client || ''} ${r.summary || ''} ${r.reason || ''} ${r.fromStatus || ''} ${r.toStatus || ''}`;
      if (intent.aiTouched && kw.length === 0 && matchesClient(r.client)) {
        items.push({ group: 'AI Audit & Reports', label: r.taskTitle || r.summary || 'AI Status Report', meta: r.client || 'AI', snippet: extractContextSnippet(r.summary || r.reason || '', []), terms: kw, run: () => (r.taskId && taskById.has(r.taskId) ? openDetail(r.taskId) : setView('ai-audit')) });
        return;
      }
      if (!kw.length || !textMatchesTerms(hay, kw)) return;
      items.push({ group: 'AI Audit & Reports', label: r.taskTitle || r.summary || 'AI Status Report', meta: r.client || 'AI', where: 'AI report', snippet: extractContextSnippet(r.summary || r.reason || '', kw), terms: kw, run: () => (r.taskId && taskById.has(r.taskId) ? openDetail(r.taskId) : setView('ai-audit')) });
    });

    allAiRuns.slice(0, 20).forEach((run) => {
      const hay = `${run.prompt || ''} ${run.reply || ''}`;
      if (!kw.length || !textMatchesTerms(hay, kw)) return;
      items.push({ group: 'AI Audit & Reports', label: run.prompt || 'AI Run', meta: 'AI Run', where: 'AI prompt/reply', snippet: extractContextSnippet(run.reply || run.prompt || '', kw), terms: kw, run: () => setView('ai-audit') });
    });
  }

  // --- 10. Views & Actions ---
  [
    ['overview', 'Daily Overview'], ['cockpit', 'Client Cockpit'], ['board', 'Task Board'], ['list', 'Task List'],
    ['calendar', 'Calendar'], ['gantt', 'Gantt'], ['table', 'Table'],
    ['cli', 'HubSpot CLI'], ['activity', 'Email Activity'], ['ai-audit', 'AI Audit Log'],
    ['updates', 'Updates & Reports'], ['docs', 'Docs & Assets'], ['tools', 'Tools & Commands'],
    ['flowchart', 'System Waterfall'], ['support', 'Critical & Support'], ['vault', 'Trash & Archive'], ['settings', 'Settings & Rules'], ['help', 'Help Guide & Manual'],
  ].forEach(([v, lbl]) => {
    if (textMatchesTerms(`${lbl} ${v}`, kw) && kw.length > 0) {
      items.push({ group: 'Views', label: lbl, meta: 'View', terms: kw, run: () => setView(v) });
    }
  });

  // --- 11. Help Guide & User Manual ---
  if (kw.length > 0 && window.HELP_MANUAL_DATA && typeof window.HELP_MANUAL_DATA.search === 'function') {
    window.HELP_MANUAL_DATA.search(qRaw, { category: 'all' }).slice(0, 6).forEach(({ entry }) => {
      items.push({
        group: 'Help Guide & Manual',
        label: entry.title,
        meta: entry.shortcut || 'Guide',
        where: entry.where.split(';')[0],
        snippet: entry.summary,
        terms: kw,
        run: () => openHelpGuideWithQuery(entry.title),
      });
    });
  }

  [
    ['New Task', 'N', () => openAddTask()],
    ['New Client', 'Action', () => openNewClientWizard()],
    ['New Client Update / Document', 'Docs', () => { docsTab = 'editor'; setView('docs'); createNewClientDoc('update'); }],
    ['Client Assets File Manager', 'Assets', () => { docsTab = 'assets'; setView('docs'); }],
    ['Open Quick Terminal', 'Terminal', () => openQuickTerminal()],
    ['Toggle Sticky Quick Commands Bar', 'Terminal', () => toggleQuickCmdBar()],
    ['Toggle Lite / Performance Mode', 'Speed', () => toggleLiteMode()],
    ['Open Waterfall Subtask Tree', 'W', () => openSubtaskTreeModal(focusedTaskId || currentDetailId)],
    ['Keyboard Shortcuts Guide', '?', () => openShortcutsModal()],
    ['Open User Manual & Help Guide', 'Guide', () => setView('help')],
    ['Client Status Report / Email Draft', '6', () => setView('updates')],
    ['Sync Email', 'Action', () => runStartupGmailSync(true)],
    ['Undo Last Action', 'Ctrl+Z', () => undoLastAction()],
    ['Export Encrypted Backup', 'Security', () => openEncryptedBackupExport()],
    ['Review AGENTS.md Policy', 'Security', () => openAgentTemplateReview('AGENTS.md')],
  ].forEach(([lbl, meta, run]) => {
    if (kw.length > 0 && textMatchesTerms(`${lbl} ${meta}`, kw)) {
      items.push({ group: 'Actions', label: lbl, meta, terms: kw, run });
    }
  });

  return { items: items.slice(0, 56), intent };
}

function renderCmdPaletteResults() {
  const host = document.getElementById('cmdPaletteResults');
  const ctxBar = document.getElementById('cmdPaletteContextBar');
  const clearBtn = document.getElementById('cmdPaletteClearBtn');
  const countEl = document.getElementById('cmdPaletteCount');
  if (!host) return;
  const q = document.getElementById('cmdPaletteInput')?.value || '';
  if (clearBtn) clearBtn.hidden = !q.trim();

  const { items, intent } = buildCmdPaletteItems(q);
  cmdPaletteItems = items;
  if (cmdPaletteIdx >= cmdPaletteItems.length) cmdPaletteIdx = 0;

  if (ctxBar) {
    if (!q.trim()) {
      ctxBar.hidden = false;
      ctxBar.innerHTML = `<span class="cp-ctx-label">Try:</span>${CP_SUGGESTIONS.map((s) => `<button type="button" class="cp-suggest-chip" onclick="applyCmdPaletteSuggestion('${esc(s)}')">${esc(s)}</button>`).join('')}`;
    } else if (intent.chips.length > 0 || intent.keywords.length > 0) {
      ctxBar.hidden = false;
      const chipHtml = intent.chips.map((c) => `<span class="cp-ctx-chip">${esc(c)}</span>`).join('');
      const kwHtml = intent.keywords.length ? `<span class="cp-ctx-chip is-kw">Text: ${esc(intent.keywords.join(' '))}</span>` : '';
      ctxBar.innerHTML = `<span class="cp-ctx-label">Context:</span>${chipHtml}${kwHtml}`;
    } else {
      ctxBar.hidden = true;
    }
  }

  if (countEl) {
    countEl.textContent = q.trim() ? `${cmdPaletteItems.length} result${cmdPaletteItems.length === 1 ? '' : 's'}` : '';
  }

  if (!cmdPaletteItems.length) {
    host.innerHTML = `<div class="cp-empty">No matches found across tasks, docs, files, emails, or commands for "<b>${esc(q.trim())}</b>".<br><span style="opacity:.75">Try broader words or click a quick context chip above.</span></div>`;
    return;
  }

  let lastGroup = '';
  host.innerHTML = cmdPaletteItems.map((item, i) => {
    const hdr = item.group !== lastGroup ? `<div class="cp-group-label">${esc(item.group)}</div>` : '';
    lastGroup = item.group;
    const titleHtml = highlightMatchesHtml(item.label, item.terms);
    const badgeHtml = item.badge ? `<span class="cp-item-badge">${esc(item.badge)}</span>` : '';
    const whereHtml = item.where ? `<span class="cp-item-where">${esc(item.where)}</span>` : '';
    const snipHtml = item.snippet ? `<div class="cp-item-snip">${highlightMatchesHtml(item.snippet, item.terms)}</div>` : '';
    const secHtml = Array.isArray(item.secondaryLinks) && item.secondaryLinks.length
      ? `<div class="cp-sec-links">${item.secondaryLinks.map((lk, li) => (
          lk.href
            ? `<a class="cp-sec-link" href="${esc(lk.href)}" target="_blank" rel="noopener noreferrer" onclick="event.stopPropagation()">${esc(lk.label)}</a>`
            : `<button type="button" class="cp-sec-link" onclick="event.stopPropagation();runCmdPaletteSecondary(${i},${li})">${esc(lk.label)}</button>`
        )).join('')}</div>`
      : '';
    return `${hdr}<div class="cp-item ${i === cmdPaletteIdx ? 'active' : ''}" role="option" aria-selected="${i === cmdPaletteIdx ? 'true' : 'false'}" tabindex="-1" onclick="runCmdPaletteItem(${i})" onmouseenter="cmdPaletteIdx=${i}">
      <div class="cp-item-main">
        <div class="cp-item-head">
          <span class="cp-item-title">${titleHtml}</span>
          ${badgeHtml}
          ${whereHtml}
        </div>
        ${snipHtml}
        ${secHtml}
      </div>
      <span class="cp-item-meta">${esc(item.meta || '')}</span>
    </div>`;
  }).join('');
  host.querySelector('.cp-item.active')?.scrollIntoView({ block: 'nearest' });
}

function runCmdPaletteItem(i) {
  const item = cmdPaletteItems[i];
  if (!item) return;
  closeModal('cmdPaletteOverlay');
  item.run();
}

function runCmdPaletteSecondary(i, li) {
  const item = cmdPaletteItems[i];
  const lk = item?.secondaryLinks?.[li];
  if (!lk || !lk.run) return;
  closeModal('cmdPaletteOverlay');
  lk.run();
}

function handleCmdPaletteKey(e) {
  if (!cmdPaletteItems.length) return;
  if (e.key === 'ArrowDown') {
    e.preventDefault();
    cmdPaletteIdx = (cmdPaletteIdx + 1) % cmdPaletteItems.length;
    renderCmdPaletteResults();
  } else if (e.key === 'ArrowUp') {
    e.preventDefault();
    cmdPaletteIdx = (cmdPaletteIdx - 1 + cmdPaletteItems.length) % cmdPaletteItems.length;
    renderCmdPaletteResults();
  } else if (e.key === 'Enter') {
    e.preventDefault();
    runCmdPaletteItem(cmdPaletteIdx);
  }
}

function openShortcutsModal() {
  if (isAppLocked) return;
  showModal('shortcutsOverlay');
}

function getVisibleTaskIdsInOrder() {
  if (currentView === 'board') {
    return [...document.querySelectorAll('#board .card')].map((el) => el.id.replace('card-', '')).filter(Boolean);
  }
  if (currentView === 'list') {
    return [...document.querySelectorAll('#listWrap tr[data-task-id]')].map((el) => el.dataset.taskId).filter(Boolean);
  }
  if (currentView === 'table') {
    return [...document.querySelectorAll('#tableWrap tr[data-task-id]')].map((el) => el.dataset.taskId).filter(Boolean);
  }
  return filteredTasks().map((t) => t.id);
}

function moveTaskFocus(delta) {
  const ids = getVisibleTaskIdsInOrder();
  if (!ids.length) return;
  const idx = focusedTaskId ? ids.indexOf(focusedTaskId) : -1;
  const next = idx < 0 ? (delta > 0 ? 0 : ids.length - 1) : (idx + delta + ids.length) % ids.length;
  focusedTaskId = ids[next];
  renderAll();
  const el = document.getElementById(`card-${focusedTaskId}`) || document.querySelector(`tr[data-task-id="${focusedTaskId}"]`);
  el?.scrollIntoView?.({ block: 'nearest', behavior: 'smooth' });
}

function toggleFocusedTaskDone() {
  const t = focusedTaskId ? findTask(focusedTaskId) : null;
  if (!t) { toast('Focus a task first with J / K'); return; }
  const next = t.status === 'done' ? 'progress' : 'done';
  moveTask(t.id, next);
}

function toggleFocusedTaskTimer() {
  const activeId = STORE?.activeTimer?.taskId;
  if (focusedTaskId && activeId === focusedTaskId) {
    stopAndSaveTaskTimer();
    return;
  }
  if (focusedTaskId && findTask(focusedTaskId)) {
    startTaskTimer(focusedTaskId);
    return;
  }
  if (activeId) {
    stopAndSaveTaskTimer();
    return;
  }
  toast('Focus a task with J / K (or open one) to start its timer');
}

function cycleFocusedTaskStatus(delta) {
  const t = focusedTaskId ? findTask(focusedTaskId) : null;
  if (!t) { toast('Focus a task first with J / K'); return; }
  const opts = getAllStatusOptions();
  const idx = Math.max(0, opts.findIndex((o) => o.value === t.status));
  const next = opts[(idx + delta + opts.length) % opts.length];
  if (next) moveTask(t.id, next.value);
}

document.addEventListener('keydown', (e) => {
  if (e.altKey && !e.ctrlKey && !e.metaKey && e.key.toLowerCase() === 'a') {
    if (isAppLocked) return;
    e.preventDefault();
    toggleAiDrawer();
    return;
  }
  if (e.key === 'Escape' && aiDrawerOpen && !document.querySelector('.overlay.show')) {
    e.preventDefault();
    closeAiDrawer();
    return;
  }
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'k') {
    if (isAppLocked) return;
    e.preventDefault();
    openCmdPalette();
    return;
  }
  if ((e.ctrlKey || e.metaKey) && !e.shiftKey && e.key.toLowerCase() === 'z') {
    if (isAppLocked) return;
    const tag = String(document.activeElement?.tagName || '').toLowerCase();
    if (['input', 'textarea', 'select'].includes(tag) || document.activeElement?.isContentEditable) return;
    if (document.querySelector('.overlay.show') && !document.getElementById('subtaskTreeOverlay')?.classList.contains('show')) return;
    if (undoStack.length > 0) {
      e.preventDefault();
      undoLastAction();
    }
    return;
  }
  if (document.getElementById('subtaskTreeOverlay')?.classList.contains('show')) {
    if (e.key === 'Escape') {
      e.preventDefault();
      if (focusedSubtaskId) closeWtInspector();
      else closeSubtaskTreeModal();
      return;
    }
    handleSubtaskTreeKey(e);
    return;
  }
  if (e.key === 'Escape' && currentView === 'flowchart' && typeof fcInspectorOpen !== 'undefined' && fcInspectorOpen) {
    e.preventDefault();
    closeFlowInspector();
    return;
  }
  if (isAppLocked || e.ctrlKey || e.metaKey || e.altKey) return;
  const tag = String(document.activeElement?.tagName || '').toLowerCase();
  if (['input', 'textarea', 'select'].includes(tag) || document.activeElement?.isContentEditable) return;
  if (document.querySelector('.overlay.show')) return;

  const k = e.key;
  const kl = k.toLowerCase();
  if (k === '?') { e.preventDefault(); openShortcutsModal(); return; }
  if (k === '/') {
    e.preventDefault();
    const s = document.getElementById('searchInput');
    if (s) {
      if (!['board', 'list', 'table', 'gantt', 'calendar'].includes(currentView)) setView('board');
      setTimeout(() => s.focus(), 40);
    }
    return;
  }
  if (k === 'Escape' && selectedTaskIds.size > 0) { e.preventDefault(); clearTaskSelection(); return; }
  if (kl === 'n') { e.preventDefault(); openAddTask(); return; }
  if (kl === 'j') { e.preventDefault(); moveTaskFocus(1); return; }
  if (kl === 'k') { e.preventDefault(); moveTaskFocus(-1); return; }
  if (kl === 'w') {
    e.preventDefault();
    if (focusedTaskId && findTask(focusedTaskId)) openSubtaskTreeModal(focusedTaskId);
    else toast('Focus a task first with J / K to open its Waterfall Tree');
    return;
  }
  if (k === ']') { e.preventDefault(); cycleFocusedTaskStatus(1); return; }
  if (k === '[') { e.preventDefault(); cycleFocusedTaskStatus(-1); return; }
  if (kl === 'd') { e.preventDefault(); toggleFocusedTaskDone(); return; }
  if (kl === 't') { e.preventDefault(); toggleFocusedTaskTimer(); return; }
  if (kl === 'o' || (k === 'Enter' && focusedTaskId && !document.activeElement?.closest('button,a'))) {
    if (focusedTaskId && findTask(focusedTaskId)) { e.preventDefault(); openDetail(focusedTaskId); }
    return;
  }
  if (k === ' ' && focusedTaskId && ['board', 'list', 'table'].includes(currentView)) {
    if (!document.activeElement?.closest('button,a,input,select')) {
      e.preventDefault();
      toggleTaskSelect(focusedTaskId);
    }
    return;
  }
  if (kl === 'a') {
    e.preventDefault();
    if (selectedTaskIds.size > 0) bulkArchiveSelected();
    else { setVaultTab('archive'); setView('vault'); }
    return;
  }
  const viewKeys = {
    '1': 'overview',
    '2': 'board',
    '3': 'list',
    '4': 'calendar',
    '5': 'activity',
    '6': 'updates',
    '7': 'cli',
    '8': 'vault',
  };
  if (viewKeys[k]) {
    e.preventDefault();
    setView(viewKeys[k]);
  }
});

// ---------------------------------------------------------------- Demo Data Toggle (Safe Fake Data Only)

function hasDemoData() {
  if (!STORE) return false;
  return (STORE.tasks || []).some((t) => t.isDemo)
    || (STORE.clients || []).some((c) => c.isDemo)
    || (STORE.emailSummaries || []).some((m) => m.isDemo)
    || (STORE.clientDocs || []).some((d) => d.isDemo)
    || (STORE.clientAssets || []).some((a) => a.isDemo)
    || (STORE.tools || []).some((tl) => tl.isDemo);
}

function syncDemoButtonUI() {
  const btn = document.getElementById('btnDemoData');
  const lbl = document.getElementById('btnDemoDataLabel');
  if (!btn || !lbl) return;
  const loaded = hasDemoData();
  lbl.textContent = loaded ? 'Remove Demo Data' : 'Add Demo Data';
  btn.classList.toggle('demo-active', loaded);
}

function buildDemoRecords() {
  const now = Date.now();
  const iso = (daysAgo) => new Date(now - daysAgo * 86400000).toISOString();
  const dateOnly = (daysOffset) => new Date(now + daysOffset * 86400000).toISOString().slice(0, 10);

  const clients = [
    {
      slug: 'acme-solar', phase: 'theme-build', status: 'progress', portal: 'DEMO-1001', blockers: 0, updated: dateOnly(0), notes: 'Demo HubSpot CMS website redesign client.',
      hsAccount: 'acme-demo', hsPortalId: '00001001', localFolder: 'clients/acme-solar', themeName: 'solar-peak-theme', defaultFile: 'templates/home.html', hsAuthStatus: 'connected', hsFolderLinked: true, isDemo: true,
      gitEnabled: true, gitRepoUrl: 'https://github.com/example/acme-solar-theme', gitBranch: 'main', gitSyncStatus: 'synced', gitNote: 'Up to date with origin/main', gitCustomCommands: [],
      quickActions: [
        { id: 'dql-1', label: 'HubSpot Dashboard', url: 'https://app.hubspot.com/', kind: 'hubspot', note: 'Main portal overview', isDemo: true },
        { id: 'dql-2', label: 'Edit Website Pages', url: 'https://app.hubspot.com/content/pages', kind: 'edit', note: 'CMS Design Manager & Pages', isDemo: true },
        { id: 'dql-3', label: 'Staging Preview', url: 'https://developers.hubspot.com/docs/cms', kind: 'staging', note: 'Latest hero & calculator build', isDemo: true },
        { id: 'dql-4', label: 'Figma Design File', url: 'https://www.figma.com/', kind: 'figma', note: 'Homepage v2.4 mockups', isDemo: true },
      ],
    },
    {
      slug: 'northstar-med', phase: 'qa-review', status: 'review', portal: 'DEMO-2002', blockers: 1, updated: dateOnly(0), notes: 'Demo healthcare portal & CRM workflow client.',
      hsAccount: 'northstar-demo', hsPortalId: '00002002', localFolder: 'clients/northstar-med', themeName: 'northstar-theme', defaultFile: 'templates/services.html', hsAuthStatus: 'connected', hsFolderLinked: true, isDemo: true,
      gitEnabled: true, gitRepoUrl: 'https://github.com/example/northstar-med-cms', gitBranch: 'staging', gitSyncStatus: 'dirty', gitNote: '2 uncommitted template edits', gitCustomCommands: [],
      quickActions: [
        { id: 'dql-5', label: 'HubSpot Portal', url: 'https://app.hubspot.com/', kind: 'hubspot', note: 'Forms & Workflows', isDemo: true },
        { id: 'dql-6', label: 'Edit Intake Form', url: 'https://app.hubspot.com/forms', kind: 'edit', note: 'Accessibility review form', isDemo: true },
        { id: 'dql-7', label: 'WCAG AA Reference', url: 'https://www.w3.org/WAI/standards-guidelines/wcag/', kind: 'ref', note: 'Contrast & aria guidelines', isDemo: true },
      ],
    },
    {
      slug: 'verve-retail', phase: 'launch', status: 'done', portal: 'DEMO-3003', blockers: 0, updated: dateOnly(-1), notes: 'Demo eCommerce landing page & email automation.',
      hsAccount: 'verve-demo', hsPortalId: '00003003', localFolder: 'clients/verve-retail', themeName: 'verve-shop', defaultFile: 'modules/promo-hero.module/module.html', hsAuthStatus: 'needs_auth', hsFolderLinked: false, isDemo: true,
      gitEnabled: true, gitRepoUrl: '', gitBranch: 'main', gitSyncStatus: 'local_only', gitNote: 'Local Git only — no GitHub repo linked (quick revert enabled)', gitCustomCommands: [],
      quickActions: [
        { id: 'dql-8', label: 'Marketing Emails', url: 'https://app.hubspot.com/email', kind: 'hubspot', note: 'Spring Flash Sale sequence', isDemo: true },
        { id: 'dql-9', label: 'Live Storefront', url: 'https://example.com/', kind: 'live', note: 'Production landing page', isDemo: true },
      ],
    },
  ];

  const tasks = [
    {
      id: 'DEMO-101', client: 'acme-solar', title: 'Redesign Hero Section & Solar Savings Calculator', status: 'progress', priority: 'urgent',
      due: dateOnly(2), created: iso(4), started: iso(3), notes: 'Interactive calculator module in HubSpot CMS with responsive mobile layout.', blocker: null, isDemo: true,
      timeLogs: [{ id: 'dtl-1', minutes: 95, note: 'Wireframed layout & built HubL module', at: iso(2) }, { id: 'dtl-2', minutes: 45, note: 'Mobile responsive polish', at: iso(1) }],
      subtasks: [
        { id: 'dsub-1', text: 'Create calculator HubL module', notes: 'Include monthly kWh slider and ZIP incentive lookup placeholder.', status: 'done', done: true, parentId: null, priority: 'high', due: dateOnly(-1), neonColor: '#00f0ff', updatedAt: iso(2) },
        { id: 'dsub-2', text: 'Add slider UI & animation', notes: 'Smooth glassmorphic range control with keyboard arrow support.', status: 'progress', done: false, parentId: 'dsub-1', priority: 'high', due: dateOnly(1), neonColor: '#ff2cf7', updatedAt: iso(1) },
        { id: 'dsub-3', text: 'Connect form submission trigger', notes: 'Pass calculated estimate into hidden HubSpot form fields.', status: 'next', done: false, parentId: 'dsub-2', priority: 'normal', due: dateOnly(2), neonColor: '#39ff14', updatedAt: iso(0) },
        { id: 'dsub-4', text: 'QA mobile breakpoints', notes: 'Verify 375px, 768px, and 1440px viewports.', status: 'review', done: false, parentId: null, priority: 'normal', due: dateOnly(2), neonColor: '#ffbe0b', updatedAt: iso(0) },
        { id: 'dsub-5', text: 'Check Safari input contrast', notes: 'Ensure dark & light mode labels are readable.', status: 'queue', done: false, parentId: 'dsub-4', priority: 'low', due: dateOnly(3), neonColor: '#a855f7', updatedAt: iso(0) },
      ],
    },
    {
      id: 'DEMO-102', client: 'acme-solar', title: 'Audit HubSpot Contact Lifecycle Workflow', status: 'queue', priority: 'normal',
      due: dateOnly(5), created: iso(2), notes: 'Check MQL -> SQL routing rules and notification emails.', blocker: null, isDemo: true,
      timeLogs: [{ id: 'dtl-3', minutes: 30, note: 'Initial workflow export review', at: iso(1) }],
      subtasks: [
        { id: 'dsub-6', text: 'Map lead source triggers', notes: 'List paid ads vs organic forms.', status: 'queue', done: false, parentId: null, priority: 'normal', due: dateOnly(4), neonColor: '#00ffa3', updatedAt: iso(1) },
        { id: 'dsub-7', text: 'Flag duplicate email actions', notes: 'Consolidate double Slack/email alerts.', status: 'next', done: false, parentId: 'dsub-6', priority: 'high', due: dateOnly(5), neonColor: '#ff3b6b', updatedAt: iso(1) },
      ],
    },
    {
      id: 'DEMO-103', client: 'northstar-med', title: 'Patient Intake Form Accessibility Fixes', status: 'blocked', priority: 'high',
      due: dateOnly(1), created: iso(6), started: iso(5), notes: 'Waiting on legal review for consent copy update.', blocker: 'Awaiting client legal approval on consent text', isDemo: true,
      timeLogs: [{ id: 'dtl-4', minutes: 60, note: 'WCAG AA contrast & aria-label audit', at: iso(3) }],
      subtasks: [
        { id: 'dsub-8', text: 'Add aria-labels to date fields', notes: 'Screen reader announces expected format.', status: 'done', done: true, parentId: null, priority: 'high', due: dateOnly(-2), neonColor: '#39ff14', updatedAt: iso(2) },
        { id: 'dsub-9', text: 'Update HIPAA notice paragraph', notes: 'Blocked until legal approves final wording.', status: 'blocked', done: false, parentId: null, priority: 'urgent', due: dateOnly(0), neonColor: '#ff3b6b', updatedAt: iso(0) },
      ],
    },
    {
      id: 'DEMO-104', client: 'northstar-med', title: 'Clinic Locator Filtering Module Review', status: 'review', priority: 'normal',
      due: dateOnly(3), created: iso(3), started: iso(2), notes: 'Staging link ready for client QA feedback.', blocker: null, isDemo: true,
      timeLogs: [{ id: 'dtl-5', minutes: 75, note: 'Built HubDB filter table', at: iso(2) }],
      subtasks: [
        { id: 'dsub-10', text: 'Test specialty dropdown filter', notes: 'Ensure empty state shows contact number.', status: 'review', done: false, parentId: null, priority: 'normal', due: dateOnly(2), neonColor: '#a855f7', updatedAt: iso(1) },
      ],
    },
    {
      id: 'DEMO-105', client: 'verve-retail', title: 'Launch Spring Flash Sale Email Sequence', status: 'done', priority: 'high',
      due: dateOnly(-1), created: iso(7), started: iso(6), done: iso(1), notes: '3-part email sequence scheduled and verified in HubSpot.', blocker: null, isDemo: true,
      timeLogs: [{ id: 'dtl-6', minutes: 120, note: 'Templates, UTM links & litmus QA', at: iso(1) }],
      subtasks: [
        { id: 'dsub-11', text: 'Email 1 teaser banner', notes: 'Approved by marketing director.', status: 'done', done: true, parentId: null, priority: 'normal', due: dateOnly(-3), neonColor: '#00f0ff', updatedAt: iso(2) },
        { id: 'dsub-12', text: 'Email 2 final-hours countdown', notes: 'Verified countdown timer fallback.', status: 'done', done: true, parentId: 'dsub-11', priority: 'normal', due: dateOnly(-1), neonColor: '#39ff14', updatedAt: iso(1) },
      ],
    },
    {
      id: 'DEMO-106', client: 'verve-retail', title: 'Clean Up Unused Global CSS Rules', status: 'next', priority: 'low',
      due: dateOnly(6), created: iso(1), notes: 'Trim legacy carousel styles before Q2 campaign.', blocker: null, isDemo: true,
      timeLogs: [],
      subtasks: [],
    },
  ];

  const emailRules = [
    { id: 'drule-1', type: 'domain', pattern: '@acmesolar.example', clientSlug: 'acme-solar', label: 'Demo Acme Solar', isDemo: true },
    { id: 'drule-2', type: 'domain', pattern: '@northstarmed.example', clientSlug: 'northstar-med', label: 'Demo Northstar', isDemo: true },
    { id: 'drule-3', type: 'domain', pattern: '@ververetail.example', clientSlug: 'verve-retail', label: 'Demo Verve', isDemo: true },
  ];

  const emailSummaries = [
    { messageId: 'demo-msg-1', subject: '[DEMO] Calculator mobile layout looks great — one small tweak', fromName: 'Maya Chen', fromEmail: 'maya@acmesolar.example', clientSlug: 'acme-solar', date: iso(0), unread: true, needsReply: true, urgency: 'high', snippet: 'Can we bump the estimated savings font size slightly on mobile?', summary: 'Client approved hero layout and requested larger savings number on mobile.', gmailUrl: '#demo', isDemo: true },
    { messageId: 'demo-msg-2', subject: '[DEMO] Legal still reviewing patient intake consent text', fromName: 'Dr. Sam Patel', fromEmail: 'spatel@northstarmed.example', clientSlug: 'northstar-med', date: iso(1), unread: true, needsReply: false, urgency: 'high', snippet: 'Will send final approved copy by tomorrow afternoon.', summary: 'Intake form consent paragraph blocked pending legal team sign-off.', gmailUrl: '#demo', isDemo: true },
    { messageId: 'demo-msg-3', subject: '[DEMO] Spring Flash Sale metrics look awesome!', fromName: 'Jordan Lee', fromEmail: 'jlee@ververetail.example', clientSlug: 'verve-retail', date: iso(1), unread: false, needsReply: false, urgency: 'low', snippet: 'Open rate hit 41% across Email 1 and Email 2.', summary: 'Client thanked team for strong Spring Flash Sale email performance.', gmailUrl: '#demo', isDemo: true },
  ];

  const clientDocs = [
    {
      id: 'ddoc-1', clientSlug: 'acme-solar', title: 'Weekly Redesign Update — Solar Calculator', category: 'update', status: 'published', pinned: true,
      contentHtml: '<h2>Progress Summary</h2><p>Hero layout and interactive <b>Solar Savings Calculator</b> HubL module are live in staging.</p><ul><li>Completed ZIP incentive lookup structure</li><li>Responsive breakpoints checked on mobile &amp; tablet</li><li>Pending final font size tweak from Maya</li></ul><blockquote>Next milestone: Connect calculator estimate into HubSpot hidden form fields.</blockquote>',
      createdAt: iso(1), updatedAt: iso(0), isDemo: true,
    },
    {
      id: 'ddoc-2', clientSlug: 'northstar-med', title: 'HIPAA Intake Form Review Checklist', category: 'spec', status: 'draft', pinned: false,
      contentHtml: '<h2>Accessibility &amp; Compliance Notes</h2><p>Tracking legal copy sign-off before pushing patient intake updates to production.</p><ul><li>ARIA labels verified for date fields</li><li>Awaiting final consent paragraph from legal team</li><li>Verify high-contrast focus ring in Safari &amp; Chrome</li></ul>',
      createdAt: iso(3), updatedAt: iso(1), isDemo: true,
    },
    {
      id: 'ddoc-3', clientSlug: 'verve-retail', title: 'Spring Flash Sale Campaign Brief', category: 'doc', status: 'published', pinned: false,
      contentHtml: '<h2>Campaign Overview</h2><p>3-part HubSpot email sequence achieving <b>41% open rate</b> across Email 1 &amp; 2.</p><pre>Subject A: Spring Flash Sale Starts Now\nSubject B: Final Hours — Save Up to 30%</pre>',
      createdAt: iso(5), updatedAt: iso(1), isDemo: true,
    },
  ];

  const solarSvg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 420 200"><defs><linearGradient id="g" x1="0" y1="0" x2="1" y2="1"><stop offset="0%" stop-color="#0ea5e9"/><stop offset="100%" stop-color="#f97316"/></linearGradient></defs><rect width="420" height="200" rx="16" fill="#0b1120"/><rect x="20" y="20" width="380" height="160" rx="12" fill="url(#g)" opacity="0.22"/><text x="40" y="88" fill="#ffffff" font-family="sans-serif" font-size="28" font-weight="700">ACME SOLAR</text><text x="40" y="122" fill="#7dd3fc" font-family="monospace" font-size="14">Hero Wireframe · v2.4 · 1440px</text><rect x="40" y="142" width="130" height="22" rx="6" fill="#f97316"/><text x="58" y="157" fill="#0b0f19" font-family="sans-serif" font-size="11" font-weight="700">CALCULATE</text></svg>`;
  const verveSvg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 420 200"><rect width="420" height="200" rx="16" fill="#1e1b4b"/><circle cx="340" cy="60" r="90" fill="#ec4899" opacity="0.28"/><circle cx="80" cy="170" r="80" fill="#8b5cf6" opacity="0.32"/><text x="36" y="90" fill="#f8fafc" font-family="sans-serif" font-size="26" font-weight="800">SPRING FLASH SALE</text><text x="36" y="124" fill="#fbcfe8" font-family="monospace" font-size="14">Email Banner Artifact · 600x300</text></svg>`;
  const tokensCss = `:root {\n  --acme-primary: #f97316;\n  --acme-accent: #0ea5e9;\n  --acme-bg: #0b1120;\n  --acme-radius: 12px;\n}\n/* Demo design tokens artifact */`;

  const clientAssets = [
    {
      id: 'dast-1', clientSlug: 'acme-solar', name: 'acme-hero-wireframe-v2.svg', kind: 'image', mimeType: 'image/svg+xml',
      sizeBytes: solarSvg.length, folder: 'Designs', url: '', dataUrl: `data:image/svg+xml;charset=utf-8,${encodeURIComponent(solarSvg)}`,
      textPreview: '', notes: 'Updated hero wireframe with savings calculator CTA.', attachedTaskIds: ['DEMO-101'], createdAt: iso(2), updatedAt: iso(1), isDemo: true,
    },
    {
      id: 'dast-2', clientSlug: 'acme-solar', name: 'solar-tokens.css', kind: 'code', mimeType: 'text/css',
      sizeBytes: tokensCss.length, folder: 'Code', url: '', dataUrl: '',
      textPreview: tokensCss, notes: 'Core HubSpot theme CSS custom properties.', attachedTaskIds: ['DEMO-101'], createdAt: iso(3), updatedAt: iso(1), isDemo: true,
    },
    {
      id: 'dast-3', clientSlug: 'acme-solar', name: 'HubSpot Staging Theme Spec', kind: 'link', mimeType: 'text/uri-list',
      sizeBytes: 0, folder: 'Specs', url: 'https://developers.hubspot.com/docs/cms', dataUrl: '',
      textPreview: '', notes: 'Reference documentation for HubL modules & theme fields.', attachedTaskIds: ['DEMO-102'], createdAt: iso(2), updatedAt: iso(2), isDemo: true,
    },
    {
      id: 'dast-4', clientSlug: 'northstar-med', name: 'Patient Intake A11y Audit Notes.md', kind: 'pdf', mimeType: 'text/markdown',
      sizeBytes: 420, folder: 'Specs', url: '', dataUrl: '',
      textPreview: '# Accessibility Audit — Northstar Med\n\n- [x] Aria labels on date inputs\n- [x] Keyboard focus rings >= 3:1 contrast\n- [ ] Final HIPAA consent copy pending legal sign-off',
      notes: 'Checklist artifact attached to accessibility fixes task.', attachedTaskIds: ['DEMO-103'], createdAt: iso(3), updatedAt: iso(0), isDemo: true,
    },
    {
      id: 'dast-5', clientSlug: 'verve-retail', name: 'spring-sale-banner.svg', kind: 'image', mimeType: 'image/svg+xml',
      sizeBytes: verveSvg.length, folder: 'Deliverables', url: '', dataUrl: `data:image/svg+xml;charset=utf-8,${encodeURIComponent(verveSvg)}`,
      textPreview: '', notes: 'Final header banner graphic used in Spring Flash Sale Email 1.', attachedTaskIds: ['DEMO-105'], createdAt: iso(4), updatedAt: iso(1), isDemo: true,
    },
  ];

  const demoTools = [
    {
      id: 'dtool-1', name: 'HubSpot Design Manager', kind: 'web', category: 'HubSpot', clientSlug: '',
      pinned: true, order: 0, description: 'Open HubSpot CMS themes, modules, and templates.',
      target: 'https://app.hubspot.com/design-manager', isDemo: true, createdAt: iso(2),
    },
    {
      id: 'dtool-2', name: 'Watch Client Theme (HubSpot CLI)', kind: 'command', category: 'Dev & CLI', clientSlug: 'acme-solar',
      pinned: true, order: 1, description: 'Live-sync local theme files to sandbox (copy-only snippet, no secrets).',
      target: 'hs cms watch {{local_folder}} {{theme_name}}', isDemo: true, createdAt: iso(2),
    },
    {
      id: 'dtool-3', name: 'Open Project in VS Code', kind: 'local', category: 'Local App', clientSlug: '',
      pinned: false, order: 2, description: 'Desktop shortcut to jump straight into your workspace editor.',
      target: 'vscode://file/Users/agency/hubspot-clients', isDemo: true, createdAt: iso(1),
    },
    {
      id: 'dtool-4', name: 'Acme Staging Preview', kind: 'web', category: 'QA & Launch', clientSlug: 'acme-solar',
      pinned: false, order: 3, description: 'Pre-launch staging environment for QA sign-off.',
      target: 'https://staging.acme-solar.example', isDemo: true, createdAt: iso(1),
    },
  ];
  return { clients, tasks, emailRules, emailSummaries, clientDocs, clientAssets, demoTools };
}

function toggleDemoData() {
  if (!STORE) return;
  ensureDocsAssetArrays();
  ensureToolsAiArrays();
  if (hasDemoData()) {
    const prevTasks = (STORE.tasks || []).filter((t) => t.isDemo).map((t) => JSON.parse(JSON.stringify(t)));
    const prevClients = (STORE.clients || []).filter((c) => c.isDemo).map((c) => JSON.parse(JSON.stringify(c)));
    const prevEmails = (STORE.emailSummaries || []).filter((m) => m.isDemo).map((m) => JSON.parse(JSON.stringify(m)));
    const prevRules = (STORE.emailRules || []).filter((r) => r.isDemo).map((r) => JSON.parse(JSON.stringify(r)));
    const prevDocs = (STORE.clientDocs || []).filter((d) => d.isDemo).map((d) => JSON.parse(JSON.stringify(d)));
    const prevAssets = (STORE.clientAssets || []).filter((a) => a.isDemo).map((a) => JSON.parse(JSON.stringify(a)));
    const prevTools = (STORE.tools || []).filter((tl) => tl.isDemo).map((tl) => JSON.parse(JSON.stringify(tl)));
    if (STORE.activeTimer && prevTasks.some((t) => t.id === STORE.activeTimer.taskId)) {
      STORE.activeTimer = null;
    }
    STORE.tasks = (STORE.tasks || []).filter((t) => !t.isDemo);
    STORE.clients = (STORE.clients || []).filter((c) => !c.isDemo);
    STORE.emailSummaries = (STORE.emailSummaries || []).filter((m) => !m.isDemo);
    STORE.emailRules = (STORE.emailRules || []).filter((r) => !r.isDemo);
    STORE.clientDocs = (STORE.clientDocs || []).filter((d) => !d.isDemo);
    STORE.clientAssets = (STORE.clientAssets || []).filter((a) => !a.isDemo);
    STORE.tools = (STORE.tools || []).filter((tl) => !tl.isDemo);
    STORE.activityFeed = (STORE.activityFeed || []).filter((f) => !f.isDemo);
    if (prevDocs.some((d) => d.id === activeDocId)) activeDocId = null;
    if (prevClients.some((c) => c.slug === activeClient)) activeClient = 'all';
    persistLocal({ triggerAutoSync: false });
    pushUndo('Remove Demo Data', () => {
      STORE.clients = [...prevClients, ...(STORE.clients || [])];
      STORE.tasks = [...prevTasks, ...(STORE.tasks || [])];
      STORE.emailRules = [...prevRules, ...(STORE.emailRules || [])];
      STORE.emailSummaries = [...prevEmails, ...(STORE.emailSummaries || [])];
      STORE.clientDocs = [...prevDocs, ...(STORE.clientDocs || [])];
      STORE.clientAssets = [...prevAssets, ...(STORE.clientAssets || [])];
      STORE.tools = [...prevTools, ...(STORE.tools || [])];
      persistLocal({ triggerAutoSync: false });
      renderAllUI();
    });
    renderAllUI();
    toast('Demo data removed', { undo: true });
    return;
  }

  const demo = buildDemoRecords();
  STORE.clients = [...demo.clients, ...(STORE.clients || []).filter((c) => !demo.clients.some((d) => d.slug === c.slug))];
  STORE.tasks = [...demo.tasks, ...(STORE.tasks || []).filter((t) => !t.isDemo)];
  STORE.emailRules = [...demo.emailRules, ...(STORE.emailRules || []).filter((r) => !r.isDemo)];
  STORE.emailSummaries = [...demo.emailSummaries, ...(STORE.emailSummaries || []).filter((m) => !m.isDemo)];
  STORE.clientDocs = [...demo.clientDocs, ...(STORE.clientDocs || []).filter((d) => !d.isDemo)];
  STORE.clientAssets = [...demo.clientAssets, ...(STORE.clientAssets || []).filter((a) => !a.isDemo)];
  STORE.tools = [...demo.demoTools, ...(STORE.tools || []).filter((tl) => !tl.isDemo)];
  STORE.activityFeed = [
    { id: 'dact-1', type: 'task', message: '[DEMO] Loaded 3 demo clients, 6 tasks, 3 docs, 5 assets, 4 tools, nested subtasks & 3 emails', client: 'all', timestamp: new Date().toISOString(), isDemo: true },
    ...(STORE.activityFeed || []),
  ];
  persistLocal({ triggerAutoSync: false });
  pushUndo('Add Demo Data', () => {
    STORE.tasks = (STORE.tasks || []).filter((t) => !t.isDemo);
    STORE.clients = (STORE.clients || []).filter((c) => !c.isDemo);
    STORE.emailSummaries = (STORE.emailSummaries || []).filter((m) => !m.isDemo);
    STORE.emailRules = (STORE.emailRules || []).filter((r) => !r.isDemo);
    STORE.clientDocs = (STORE.clientDocs || []).filter((d) => !d.isDemo);
    STORE.clientAssets = (STORE.clientAssets || []).filter((a) => !a.isDemo);
    STORE.tools = (STORE.tools || []).filter((tl) => !tl.isDemo);
    STORE.activityFeed = (STORE.activityFeed || []).filter((f) => !f.isDemo);
    persistLocal({ triggerAutoSync: false });
    renderAllUI();
  });
  renderAllUI();
  toast('Demo data added — click "Remove Demo Data" anytime', { undo: true });
}

// ---------------------------------------------------------------- Anti-Double-Press CTA Processing Guard

function initCtaActionGuard() {
  if (document.body.dataset.ctaGuardWired) return;
  document.body.dataset.ctaGuardWired = '1';
  const CTA_SEL = 'button.btn-save, button.add-task, button.dv-btn.primary, button.share-btn, button.btn-archive-opt';
  document.addEventListener('click', (e) => {
    if (e.__ctaReplayed) return;
    const btn = e.target.closest?.(CTA_SEL);
    if (!btn) return;
    if (btn.disabled || btn.dataset.ctaBusy === '1' || btn.dataset.noCtaDelay === '1' || btn.classList.contains('btn-del-hold')) return;
    // Allow inline modal backdrop or form submits only via button action
    e.preventDefault();
    e.stopPropagation();
    e.stopImmediatePropagation();

    const origW = btn.getBoundingClientRect().width;
    const origHtml = btn.innerHTML;
    btn.dataset.ctaBusy = '1';
    btn.disabled = true;
    btn.setAttribute('aria-busy', 'true');
    btn.style.minWidth = `${Math.ceil(origW)}px`;
    btn.classList.add('cta-processing');
    btn.innerHTML = `<span class="cta-fill-sweep" aria-hidden="true"></span><span class="cta-proc-text">Processing…</span>`;

    setTimeout(() => {
      try {
        btn.classList.remove('cta-processing');
        btn.classList.add('cta-done-pop');
        btn.innerHTML = origHtml;
        btn.disabled = false;
        btn.removeAttribute('aria-busy');
        btn.style.minWidth = '';
        btn.dataset.ctaBusy = '';
        const replay = new MouseEvent('click', { bubbles: true, cancelable: true, view: window });
        replay.__ctaReplayed = true;
        btn.dispatchEvent(replay);
        setTimeout(() => btn.classList.remove('cta-done-pop'), 260);
      } catch {
        btn.disabled = false;
        btn.dataset.ctaBusy = '';
        btn.innerHTML = origHtml;
        btn.classList.remove('cta-processing');
      }
    }, 320);
  }, true);
}

// ---------------------------------------------------------------- Document Editor & Client Assets File Manager

const DOC_CATEGORIES = {
  update: 'Client Update',
  doc: 'Document',
  meeting: 'Meeting Notes',
  spec: 'Technical Spec',
  sop: 'SOP / Checklist',
};
const ASSET_FOLDERS = ['Brand', 'Designs', 'Code', 'Specs', 'Deliverables', 'Links'];
const TOP_AREA_COLLAPSE_KEY = 'hubTopAreaCollapsedV1';
const QUICK_RAIL_COLLAPSED_KEY = 'hubQuickRailCollapsedV1';
let topAreaCollapsedPref = null; // null = auto (collapse when viewing single client board), true/false = explicit
let quickRailCollapsed = true; // Collapsed by default for maximum board viewport clarity

function ensureDocsAssetArrays() {
  if (!STORE) return;
  if (!Array.isArray(STORE.clientDocs)) STORE.clientDocs = [];
  if (!Array.isArray(STORE.clientAssets)) STORE.clientAssets = [];
}

function safeHttpUrl(raw) {
  const s = String(raw || '').trim();
  if (!s) return '';
  try {
    const u = new URL(s);
    if (u.protocol === 'https:' || u.protocol === 'http:') return u.href;
  } catch {}
  return '';
}

function safeImageDataUrl(raw) {
  const s = String(raw || '').trim();
  if (/^data:image\/(png|jpeg|jpg|webp|gif|svg\+xml);/i.test(s)) return s;
  return '';
}

function sanitizeDocHtml(html) {
  const tmpl = document.createElement('template');
  tmpl.innerHTML = String(html || '');
  const ALLOWED = new Set(['H1', 'H2', 'H3', 'P', 'BR', 'DIV', 'SPAN', 'B', 'STRONG', 'I', 'EM', 'U', 'S', 'UL', 'OL', 'LI', 'BLOCKQUOTE', 'PRE', 'CODE', 'HR', 'A', 'INPUT']);
  const walk = (node) => {
    const children = [...node.childNodes];
    for (const child of children) {
      if (child.nodeType === Node.COMMENT_NODE) {
        child.remove();
        continue;
      }
      if (child.nodeType !== Node.ELEMENT_NODE) continue;
      const tag = child.tagName.toUpperCase();
      if (!ALLOWED.has(tag)) {
        if (['SCRIPT', 'STYLE', 'IFRAME', 'OBJECT', 'EMBED', 'SVG', 'MATH'].includes(tag)) {
          child.remove();
        } else {
          const frag = document.createDocumentFragment();
          while (child.firstChild) frag.appendChild(child.firstChild);
          child.replaceWith(frag);
          walk(node);
        }
        continue;
      }
      // Strip all unsafe attributes
      [...child.attributes].forEach((attr) => {
        const name = attr.name.toLowerCase();
        if (tag === 'A' && name === 'href') {
          const safe = safeHttpUrl(attr.value);
          if (safe) {
            child.setAttribute('href', safe);
            child.setAttribute('target', '_blank');
            child.setAttribute('rel', 'noopener noreferrer');
          } else {
            child.removeAttribute('href');
          }
        } else if (tag === 'INPUT' && (name === 'type' || name === 'checked')) {
          if (name === 'type') child.setAttribute('type', 'checkbox');
        } else {
          child.removeAttribute(attr.name);
        }
      });
      walk(child);
    }
  };
  walk(tmpl.content);
  return tmpl.innerHTML;
}

function stripHtmlPlain(html) {
  const el = document.createElement('div');
  el.innerHTML = sanitizeDocHtml(html);
  return (el.textContent || '').replace(/\s+/g, ' ').trim();
}

function formatBytes(bytes) {
  const b = Number(bytes) || 0;
  if (b <= 0) return 'Link';
  if (b < 1024) return `${b} B`;
  if (b < 1024 * 1024) return `${(b / 1024).toFixed(1)} KB`;
  return `${(b / (1024 * 1024)).toFixed(2)} MB`;
}

function assetKindBadge(kind) {
  switch (kind) {
    case 'image': return { icon: 'IMG', cls: 'img' };
    case 'pdf': return { icon: 'DOC', cls: 'pdf' };
    case 'code': return { icon: '</>', cls: 'code' };
    case 'design': return { icon: 'FIG', cls: 'design' };
    case 'artifact': return { icon: 'ART', cls: 'artifact' };
    case 'link': return { icon: 'URL', cls: 'link' };
    default: return { icon: 'FILE', cls: 'file' };
  }
}

function getTaskAttachedAssets(taskId) {
  if (!STORE || !taskId) return [];
  ensureDocsAssetArrays();
  return STORE.clientAssets.filter((a) => Array.isArray(a.attachedTaskIds) && a.attachedTaskIds.includes(taskId));
}

function getCurrentTaskClient() {
  const t = findTask(currentDetailId);
  return t?.client || (activeClient !== 'all' ? activeClient : (clientNames()[0] || 'general'));
}

function openClientDocsManager(clientSlug, tab = 'editor') {
  if (clientSlug && clientSlug !== 'all') setActiveClient(clientSlug);
  docsTab = tab === 'assets' ? 'assets' : 'editor';
  setView('docs');
}

function setDocsTab(tab) {
  docsTab = tab === 'assets' ? 'assets' : 'editor';
  renderDocsView();
}

function filteredClientDocs() {
  ensureDocsAssetArrays();
  const q = docSearch.trim().toLowerCase();
  return STORE.clientDocs
    .filter((d) => {
      if (activeClient !== 'all' && d.clientSlug !== activeClient) return false;
      if (docCatFilter !== 'all' && d.category !== docCatFilter) return false;
      if (q) {
        const hay = `${d.title} ${d.clientSlug} ${d.category} ${stripHtmlPlain(d.contentHtml)}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    })
    .sort((a, b) => (b.pinned ? 1 : 0) - (a.pinned ? 1 : 0) || Date.parse(b.updatedAt || '') - Date.parse(a.updatedAt || ''));
}

function filteredClientAssets() {
  ensureDocsAssetArrays();
  const q = assetSearch.trim().toLowerCase();
  return STORE.clientAssets
    .filter((a) => {
      if (activeClient !== 'all' && a.clientSlug !== activeClient) return false;
      if (assetFolderFilter !== 'all' && a.folder !== assetFolderFilter) return false;
      if (q) {
        const hay = `${a.name} ${a.clientSlug} ${a.folder} ${a.kind} ${a.notes || ''} ${a.url || ''}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    })
    .sort((a, b) => Date.parse(b.updatedAt || b.createdAt || '') - Date.parse(a.updatedAt || a.createdAt || ''));
}

function renderDocsView() {
  const wrap = document.getElementById('docsWrap');
  if (!wrap || !STORE) return;
  ensureDocsAssetArrays();
  const clients = clientNames();
  const docCount = STORE.clientDocs.filter((d) => activeClient === 'all' || d.clientSlug === activeClient).length;
  const assetCount = STORE.clientAssets.filter((a) => activeClient === 'all' || a.clientSlug === activeClient).length;

  const dbBadgeCls = docsDbState.status === 'ok' ? 'is-ok' : (docsDbState.status === 'error' ? 'is-error' : 'is-warn');
  const dbBadgeLbl = docsDbState.status === 'ok'
    ? (docsDbState.encryptedAtRest ? 'SQLite Encrypted' : 'SQLite Protected')
    : (docsDbState.status === 'error' ? 'SQLite Alert' : 'SQLite Syncing…');

  wrap.innerHTML = `<div class="docs-top-bar">
    <div class="docs-head-left">
      <div class="dv-title">Documents &amp; Client Assets</div>
      <div class="seg-bar">
        <button type="button" class="seg-btn ${docsTab === 'editor' ? 'active' : ''}" onclick="setDocsTab('editor')">Document Editor (${docCount})</button>
        <button type="button" class="seg-btn ${docsTab === 'assets' ? 'active' : ''}" onclick="setDocsTab('assets')">Client Assets (${assetCount})</button>
      </div>
      ${docsTab === 'editor' ? `<button type="button" class="doc-db-pill ${dbBadgeCls}" onclick="verifyDocsSqliteIntegrity()" title="SQLite WAL storage with SHA-256 tamper protection, server sanitization & revisions. Click to verify integrity.">${esc(dbBadgeLbl)}</button>` : ''}
    </div>
    <div class="docs-head-right">
      <select class="tool-btn" onchange="setActiveClient(this.value)" aria-label="Filter by client">
        <option value="all" ${activeClient === 'all' ? 'selected' : ''}>All Clients</option>
        ${clients.map((c) => `<option value="${esc(c)}" ${activeClient === c ? 'selected' : ''}>${esc(c)}</option>`).join('')}
      </select>
      ${docsTab === 'editor'
        ? `<button type="button" class="dv-btn" onclick="createNewClientDoc('update')">+ Client Update</button>
           <button type="button" class="dv-btn primary" onclick="createNewClientDoc('doc')">+ New Document</button>`
        : `<button type="button" class="dv-btn" onclick="openAddAssetModal(activeClient !== 'all' ? activeClient : '', null)">+ Add Link / Artifact</button>
           <button type="button" class="dv-btn primary" onclick="triggerGlobalAssetUpload()">+ Upload File</button>`}
    </div>
  </div>
  ${docsTab === 'editor' ? buildDocEditorHtml(clients) : buildAssetsManagerHtml(clients)}`;

  if (docsTab === 'editor') {
    if (!docsDbState.initialSynced && !docsDbState.syncing) {
      setTimeout(() => syncClientDocsWithSqlite(), 20);
    }
    const ed = document.getElementById('docRichEditor');
    if (ed) updateDocWordCount();
  }
}

function buildDocEditorHtml(clients) {
  const docs = filteredClientDocs();
  let cur = docs.find((d) => d.id === activeDocId) || STORE.clientDocs.find((d) => d.id === activeDocId) || docs[0] || null;
  if (cur && activeDocId !== cur.id) activeDocId = cur.id;

  const listHtml = docs.length
    ? docs.map((d) => {
      const snip = stripHtmlPlain(d.contentHtml).slice(0, 88);
      return `<button type="button" class="doc-list-item ${cur && cur.id === d.id ? 'active' : ''}" onclick="selectClientDoc('${esc(d.id)}')">
        <div class="dli-top">
          <span class="dli-cat">${esc(DOC_CATEGORIES[d.category] || d.category)}</span>
          <span class="dli-client">${esc(d.clientSlug)}</span>
          ${d.pinned ? '<span class="dli-pin" title="Pinned">★</span>' : ''}
        </div>
        <div class="dli-title">${esc(d.title || 'Untitled document')}</div>
        <div class="dli-snip">${esc(snip || 'Empty document…')}</div>
        <div class="dli-meta"><span>${esc(d.status || 'draft')}</span><span>${esc(relTime(d.updatedAt))}</span></div>
      </button>`;
    }).join('')
    : `<div class="doc-empty-list">No documents match your filter.<br><button type="button" class="dv-btn primary" style="margin-top:10px" onclick="createNewClientDoc('update')">+ Write Client Update</button></div>`;

  const editorPane = cur
    ? `<div class="doc-editor-card">
        <div class="doc-meta-row">
          <input type="text" id="docTitleInput" class="doc-title-input" value="${esc(cur.title || '')}" placeholder="Document or update title…" oninput="markDocDirty()">
          <button type="button" class="dv-btn ${cur.pinned ? 'primary' : ''}" onclick="togglePinDoc('${esc(cur.id)}')" title="Pin document">${cur.pinned ? '★ Pinned' : '☆ Pin'}</button>
        </div>
        <div class="doc-select-row">
          <label>Client
            <select id="docClientSel" onchange="markDocDirty()">
              <option value="general" ${cur.clientSlug === 'general' ? 'selected' : ''}>general</option>
              ${clients.map((c) => `<option value="${esc(c)}" ${cur.clientSlug === c ? 'selected' : ''}>${esc(c)}</option>`).join('')}
            </select>
          </label>
          <label>Type
            <select id="docCatSel" onchange="markDocDirty()">
              ${Object.entries(DOC_CATEGORIES).map(([k, lbl]) => `<option value="${k}" ${cur.category === k ? 'selected' : ''}>${esc(lbl)}</option>`).join('')}
            </select>
          </label>
          <label>Status
            <select id="docStatusSel" onchange="markDocDirty()">
              <option value="draft" ${cur.status === 'draft' ? 'selected' : ''}>Draft</option>
              <option value="published" ${cur.status === 'published' ? 'selected' : ''}>Published</option>
              <option value="archived" ${cur.status === 'archived' ? 'selected' : ''}>Archived</option>
            </select>
          </label>
          <span class="doc-dirty-pill" id="docDirtyBadge" ${docDirty ? '' : 'hidden'}>Unsaved changes</span>
        </div>
        <div class="doc-toolbar" role="toolbar" aria-label="Document formatting toolbar">
          <button type="button" onclick="execDocCmd('formatBlock','<h1>')" title="Heading 1">H1</button>
          <button type="button" onclick="execDocCmd('formatBlock','<h2>')" title="Heading 2">H2</button>
          <button type="button" onclick="execDocCmd('formatBlock','<p>')" title="Body text">P</button>
          <span class="dt-sep"></span>
          <button type="button" onclick="execDocCmd('bold')" title="Bold"><b>B</b></button>
          <button type="button" onclick="execDocCmd('italic')" title="Italic"><i>I</i></button>
          <button type="button" onclick="execDocCmd('underline')" title="Underline"><u>U</u></button>
          <button type="button" onclick="execDocCmd('strikeThrough')" title="Strikethrough"><s>S</s></button>
          <span class="dt-sep"></span>
          <button type="button" onclick="execDocCmd('insertUnorderedList')" title="Bullet list">• List</button>
          <button type="button" onclick="execDocCmd('insertOrderedList')" title="Numbered list">1. List</button>
          <button type="button" onclick="insertDocSnippet('checklist')" title="Insert checklist item">☑ Check</button>
          <button type="button" onclick="execDocCmd('formatBlock','<blockquote>')" title="Quote">❝</button>
          <button type="button" onclick="insertDocSnippet('code')" title="Insert code block">&lt;/&gt;</button>
          <button type="button" onclick="execDocCmd('insertHorizontalRule')" title="Divider">—</button>
          <button type="button" onclick="insertDocLink()" title="Insert link">🔗</button>
          <span class="dt-sep"></span>
          <button type="button" onclick="insertDocSnippet('date')" title="Insert today's date stamp">📅 Date</button>
          <button type="button" onclick="insertClientTasksIntoDoc()" title="Insert current client task summary into document">⚡ Insert Tasks</button>
        </div>
        <div id="docRichEditor" class="doc-editor-surface" contenteditable="true" spellcheck="true" oninput="markDocDirty();updateDocWordCount()" data-placeholder="Start writing a client update, meeting recap, spec, or SOP…">${sanitizeDocHtml(cur.contentHtml)}</div>
        <div class="doc-footer">
          <span class="mono doc-word-count" id="docWordCount">0 words</span>
          <div class="doc-action-btns">
            <button type="button" class="dv-btn" onclick="openDocRevisionsModal('${esc(cur.id)}')" title="View and restore prior SQLite snapshots">Revisions</button>
            <button type="button" class="dv-btn" onclick="duplicateClientDoc('${esc(cur.id)}')">Duplicate</button>
            <button type="button" class="dv-btn" onclick="exportClientDocMd('${esc(cur.id)}')">Export .md</button>
            <button type="button" class="dv-btn danger" onclick="archiveOrTrashClientDoc('${esc(cur.id)}')">Archive / Trash</button>
            <button type="button" class="btn-save" onclick="saveCurrentClientDoc()">Save Document</button>
          </div>
        </div>
      </div>`
    : `<div class="doc-editor-empty">
        <h3>Select or create a client document</h3>
        <p>Write weekly client updates, meeting recaps, specs, and SOPs with rich formatting and one-click task summaries.</p>
        <div style="display:flex;gap:10px;justify-content:center;flex-wrap:wrap">
          <button type="button" class="btn-save" onclick="createNewClientDoc('update')">+ New Client Update</button>
          <button type="button" class="dv-btn" onclick="createNewClientDoc('doc')">+ New Document</button>
        </div>
      </div>`;

  return `<div class="doc-workspace">
    <aside class="doc-sidebar">
      <div class="doc-filter-stack">
        <input type="text" class="doc-search-input" placeholder="Search documents…" value="${esc(docSearch)}" oninput="docSearch=this.value;renderDocsListOnly()">
        <select class="tool-btn" onchange="docCatFilter=this.value;renderDocsView()" aria-label="Filter by document type">
          <option value="all" ${docCatFilter === 'all' ? 'selected' : ''}>All Types</option>
          ${Object.entries(DOC_CATEGORIES).map(([k, lbl]) => `<option value="${k}" ${docCatFilter === k ? 'selected' : ''}>${esc(lbl)}</option>`).join('')}
        </select>
      </div>
      <div class="doc-list" id="docListRail">${listHtml}</div>
    </aside>
    <div class="doc-editor-pane">${editorPane}</div>
  </div>`;
}

function renderDocsListOnly() {
  const rail = document.getElementById('docListRail');
  if (!rail) return;
  const docs = filteredClientDocs();
  rail.innerHTML = docs.length
    ? docs.map((d) => {
      const snip = stripHtmlPlain(d.contentHtml).slice(0, 88);
      return `<button type="button" class="doc-list-item ${activeDocId === d.id ? 'active' : ''}" onclick="selectClientDoc('${esc(d.id)}')">
        <div class="dli-top">
          <span class="dli-cat">${esc(DOC_CATEGORIES[d.category] || d.category)}</span>
          <span class="dli-client">${esc(d.clientSlug)}</span>
          ${d.pinned ? '<span class="dli-pin" title="Pinned">★</span>' : ''}
        </div>
        <div class="dli-title">${esc(d.title || 'Untitled document')}</div>
        <div class="dli-snip">${esc(snip || 'Empty document…')}</div>
        <div class="dli-meta"><span>${esc(d.status || 'draft')}</span><span>${esc(relTime(d.updatedAt))}</span></div>
      </button>`;
    }).join('')
    : `<div class="doc-empty-list">No documents match your search.</div>`;
}

function markDocDirty() {
  docDirty = true;
  const badge = document.getElementById('docDirtyBadge');
  if (badge) badge.hidden = false;
}

function updateDocWordCount() {
  const ed = document.getElementById('docRichEditor');
  const el = document.getElementById('docWordCount');
  if (!ed || !el) return;
  const txt = (ed.textContent || '').trim();
  const words = txt ? txt.split(/\s+/).length : 0;
  el.textContent = `${words} words · ${txt.length} chars`;
}

function selectClientDoc(id) {
  if (docDirty && activeDocId && activeDocId !== id) {
    saveCurrentClientDoc({ silent: true });
  }
  activeDocId = id;
  docDirty = false;
  renderDocsView();
}

function createNewClientDoc(category = 'doc') {
  ensureDocsAssetArrays();
  const now = new Date().toISOString();
  const clientSlug = activeClient !== 'all' ? activeClient : (clientNames()[0] || 'general');
  const doc = {
    id: `doc-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 6)}`,
    clientSlug,
    title: category === 'update' ? `Client Update — ${todayStr()}` : 'Untitled Document',
    category,
    status: 'draft',
    pinned: false,
    contentHtml: category === 'update'
      ? `<h2>Summary</h2><p>Share highlights, completed items, and next steps for <b>${esc(clientSlug)}</b>.</p><ul><li>Completed: </li><li>In Progress: </li><li>Next Steps / Blockers: </li></ul>`
      : '<p></p>',
    createdAt: now,
    updatedAt: now,
  };
  STORE.clientDocs.unshift(doc);
  activeDocId = doc.id;
  docDirty = false;
  docsTab = 'editor';
  persistLocal({ triggerAutoSync: false });
  pushDocToSqlite(doc);
  pushUndo(`Create "${doc.title}"`, () => {
    STORE.clientDocs = STORE.clientDocs.filter((x) => x.id !== doc.id);
    if (activeDocId === doc.id) activeDocId = null;
    persistLocal({ triggerAutoSync: false });
    softDeleteDocInSqlite(doc.id);
    renderAllUI();
  });
  renderAllUI();
  setTimeout(() => document.getElementById('docTitleInput')?.select(), 40);
}

function saveCurrentClientDoc(opts = {}) {
  ensureDocsAssetArrays();
  const doc = STORE.clientDocs.find((d) => d.id === activeDocId);
  if (!doc) return;
  const prevSnap = JSON.parse(JSON.stringify(doc));
  const titleEl = document.getElementById('docTitleInput');
  const clientEl = document.getElementById('docClientSel');
  const catEl = document.getElementById('docCatSel');
  const stEl = document.getElementById('docStatusSel');
  const edEl = document.getElementById('docRichEditor');
  const candidateTitle = titleEl ? (titleEl.value.trim() || 'Untitled Document') : doc.title;
  const candidateText = edEl ? (edEl.textContent || '') : '';
  if (!assertNoSecrets({ 'Document Title': candidateTitle, 'Document Content': candidateText }, 'document', { silent: opts.silent })) {
    return;
  }
  if (titleEl) doc.title = candidateTitle;
  if (clientEl) doc.clientSlug = clientEl.value || 'general';
  if (catEl) doc.category = catEl.value || 'doc';
  if (stEl) doc.status = stEl.value || 'draft';
  if (edEl) doc.contentHtml = sanitizeDocHtml(edEl.innerHTML);
  doc.updatedAt = new Date().toISOString();
  docDirty = false;
  persistLocal({ triggerAutoSync: false });
  pushDocToSqlite(doc, 'Saved in editor');
  if (!opts.silent) {
    pushUndo(`Save "${doc.title}"`, () => {
      const i = STORE.clientDocs.findIndex((x) => x.id === prevSnap.id);
      if (i >= 0) STORE.clientDocs[i] = prevSnap;
      persistLocal({ triggerAutoSync: false });
      pushDocToSqlite(prevSnap, 'Undo save');
      renderAllUI();
    });
    renderBadges();
    renderDocsListOnly();
    const badge = document.getElementById('docDirtyBadge');
    if (badge) badge.hidden = true;
    toast(`Saved "${doc.title}"`, { undo: true });
  }
}

function togglePinDoc(id) {
  const doc = STORE.clientDocs.find((d) => d.id === id);
  if (!doc) return;
  doc.pinned = !doc.pinned;
  persistLocal({ triggerAutoSync: false });
  pushDocToSqlite(doc, doc.pinned ? 'Pinned' : 'Unpinned');
  renderDocsView();
}

function duplicateClientDoc(id) {
  const doc = STORE.clientDocs.find((d) => d.id === id);
  if (!doc) return;
  const copy = JSON.parse(JSON.stringify(doc));
  copy.id = `doc-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 6)}`;
  copy.title = `${doc.title} (Copy)`;
  copy.pinned = false;
  copy.createdAt = new Date().toISOString();
  copy.updatedAt = copy.createdAt;
  STORE.clientDocs.unshift(copy);
  activeDocId = copy.id;
  persistLocal({ triggerAutoSync: false });
  pushDocToSqlite(copy, 'Duplicated');
  renderAllUI();
  toast('Document duplicated');
}

function execDocCmd(cmd, val = null) {
  const ed = document.getElementById('docRichEditor');
  if (!ed) return;
  ed.focus();
  document.execCommand(cmd, false, val);
  markDocDirty();
  updateDocWordCount();
}

function insertDocSnippet(kind) {
  const ed = document.getElementById('docRichEditor');
  if (!ed) return;
  ed.focus();
  if (kind === 'date') {
    document.execCommand('insertHTML', false, `<b>${esc(new Date().toLocaleDateString('en-US', { year: 'numeric', month: 'short', day: 'numeric' }))}</b> `);
  } else if (kind === 'code') {
    document.execCommand('insertHTML', false, `<pre><code>// code or HubL snippet</code></pre><p></p>`);
  } else if (kind === 'checklist') {
    document.execCommand('insertHTML', false, `<p><input type="checkbox"> Action item…</p>`);
  }
  markDocDirty();
  updateDocWordCount();
}

async function insertDocLink() {
  const raw = await hubPrompt('Insert Link', 'Enter an https:// URL to link:', 'https://');
  if (!raw) return;
  const safe = safeHttpUrl(raw);
  if (!safe) { toast('Please enter a valid http:// or https:// URL'); return; }
  const ed = document.getElementById('docRichEditor');
  if (!ed) return;
  ed.focus();
  document.execCommand('createLink', false, safe);
  markDocDirty();
}

function insertClientTasksIntoDoc() {
  const clientSlug = document.getElementById('docClientSel')?.value || activeClient;
  const tasks = (STORE.tasks || []).filter((t) => clientSlug === 'all' || clientSlug === 'general' || t.client === clientSlug);
  const done = tasks.filter((t) => t.status === 'done');
  const open = tasks.filter((t) => t.status !== 'done');
  const mins = tasks.reduce((acc, t) => acc + getTaskLoggedMinutes(t), 0);
  const html = `<h3>Task Snapshot — ${esc(clientSlug)} (${esc(todayStr())})</h3>`
    + `<p><b>${done.length}</b> completed · <b>${open.length}</b> open · <b>${esc(formatMinutes(mins))}</b> logged</p>`
    + (open.length ? `<ul>${open.slice(0, 12).map((t) => `<li><b>[${esc(statusLabel(t.status))}]</b> ${esc(t.title)}</li>`).join('')}</ul>` : '<p>No open tasks.</p>');
  const ed = document.getElementById('docRichEditor');
  if (!ed) return;
  ed.focus();
  document.execCommand('insertHTML', false, html);
  markDocDirty();
  updateDocWordCount();
  toast('Inserted client task summary');
}

function openReportInDocEditor() {
  ensureDocsAssetArrays();
  const rep = buildClientStatusReport();
  const now = new Date().toISOString();
  const clientSlug = reportClient === 'all' ? (clientNames()[0] || 'general') : reportClient;
  const htmlLines = rep.emailText.split('\n').map((l) => l.trim() ? `<p>${esc(l)}</p>` : '').join('');
  const doc = {
    id: `doc-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 6)}`,
    clientSlug,
    title: rep.subject || `Status Update — ${clientSlug}`,
    category: 'update',
    status: 'draft',
    pinned: false,
    contentHtml: sanitizeDocHtml(htmlLines),
    createdAt: now,
    updatedAt: now,
  };
  STORE.clientDocs.unshift(doc);
  activeDocId = doc.id;
  docsTab = 'editor';
  if (reportClient !== 'all') activeClient = reportClient;
  persistLocal({ triggerAutoSync: false });
  pushDocToSqlite(doc, 'From status report');
  setView('docs');
  toast('Status report opened in Document Editor');
}

function exportClientDocMd(id) {
  const doc = STORE.clientDocs.find((d) => d.id === id);
  if (!doc) return;
  const plain = `# ${doc.title}\n\nClient: ${doc.clientSlug}\nType: ${DOC_CATEGORIES[doc.category] || doc.category}\nStatus: ${doc.status}\nUpdated: ${doc.updatedAt}\n\n${stripHtmlPlain(doc.contentHtml)}\n`;
  downloadMarkdownFile(`${sanitizeSlug(doc.title) || 'client-doc'}.md`, plain);
}

function archiveOrTrashClientDoc(id) {
  const doc = STORE.clientDocs.find((d) => d.id === id);
  if (!doc) return;
  const snap = JSON.parse(JSON.stringify(doc));
  const moveDoc = (bucket) => {
    const entryId = moveToVault(bucket, { itemType: 'clientDoc', label: snap.title, clientSlug: snap.clientSlug, payload: snap });
    STORE.clientDocs = STORE.clientDocs.filter((x) => x.id !== id);
    if (activeDocId === id) activeDocId = null;
    persistLocal({ triggerAutoSync: false });
    softDeleteDocInSqlite(id);
    pushUndo(`${bucket === 'archive' ? 'Archive' : 'Trash'} "${snap.title}"`, () => {
      removeVaultEntrySilent(bucket, entryId);
      STORE.clientDocs.unshift(snap);
      activeDocId = snap.id;
      persistLocal({ triggerAutoSync: false });
      restoreDocInSqlite(snap.id);
      renderAllUI();
    });
    renderAllUI();
    toast(`${bucket === 'archive' ? 'Archived' : 'Moved to Trash'} "${snap.title}"`, { undo: true });
  };
  openDeleteModal(
    `Remove "${snap.title}"?`,
    'Archive keeps it in the Archive tab. Hold Trash to move it to Trash for 30 days.',
    () => moveDoc('trash'),
    { onArchive: () => moveDoc('archive'), archiveLabel: 'Archive Doc', holdLabel: 'Hold to Trash' }
  );
}

// ---------------------------------------------------------------- Client Assets File Manager

function buildAssetsManagerHtml() {
  const assets = filteredClientAssets();
  const folderCounts = { all: STORE.clientAssets.filter((a) => activeClient === 'all' || a.clientSlug === activeClient).length };
  ASSET_FOLDERS.forEach((f) => {
    folderCounts[f] = STORE.clientAssets.filter((a) => (activeClient === 'all' || a.clientSlug === activeClient) && a.folder === f).length;
  });

  const bodyHtml = !assets.length
    ? `<div class="asset-empty">No files or artifacts here yet.<br>Drag &amp; drop files above, click <b>+ Upload File</b>, or add a Figma / staging / Drive link.</div>`
    : assetViewMode === 'grid'
      ? `<div class="asset-grid">${assets.map((a) => assetCardHtml(a)).join('')}</div>`
      : `<div class="asset-table-wrap"><table><thead><tr><th>File / Artifact</th><th>Client</th><th>Folder</th><th>Size</th><th>Tasks</th><th>Actions</th></tr></thead><tbody>${assets.map((a) => {
        const b = assetKindBadge(a.kind);
        const tCount = (a.attachedTaskIds || []).length;
        return `<tr>
          <td><button type="button" class="asset-name-btn" onclick="openAssetPreview('${esc(a.id)}')"><span class="asset-type-pill ${b.cls}">${b.icon}</span><b>${esc(a.name)}</b></button></td>
          <td>${esc(a.clientSlug)}</td>
          <td>${esc(a.folder || 'Files')}</td>
          <td class="mono">${esc(formatBytes(a.sizeBytes))}</td>
          <td class="mono">${tCount}</td>
          <td style="white-space:nowrap">
            <button type="button" class="dv-btn" onclick="openAssetPreview('${esc(a.id)}')">View</button>
            <button type="button" class="dv-btn danger" onclick="removeClientAsset('${esc(a.id)}')">Trash</button>
          </td>
        </tr>`;
      }).join('')}</tbody></table></div>`;

  return `<div class="asset-manager-shell">
    <div class="asset-dropzone" ondragover="event.preventDefault();this.classList.add('drag-over')" ondragleave="this.classList.remove('drag-over')" ondrop="handleAssetDrop(event)">
      <div class="adz-text"><b>Drop files here</b> to upload to ${esc(activeClient !== 'all' ? activeClient : 'client assets')} (images, SVG, PDF, CSS/HTML/JS, JSON, Markdown up to 1.2 MB)</div>
      <div style="display:flex;gap:8px;flex-wrap:wrap">
        <button type="button" class="dv-btn primary" onclick="triggerGlobalAssetUpload()">Browse Files</button>
        <button type="button" class="dv-btn" onclick="openAddAssetModal(activeClient !== 'all' ? activeClient : '', null)">+ Add URL / Artifact</button>
      </div>
    </div>
    <div class="asset-controls-row">
      <div class="asset-folders">
        <button type="button" class="chip ${assetFolderFilter === 'all' ? 'active' : ''}" onclick="assetFolderFilter='all';renderDocsView()">All (${folderCounts.all})</button>
        ${ASSET_FOLDERS.map((f) => `<button type="button" class="chip ${assetFolderFilter === f ? 'active' : ''}" onclick="assetFolderFilter='${f}';renderDocsView()">${f}${folderCounts[f] ? ` (${folderCounts[f]})` : ''}</button>`).join('')}
      </div>
      <div class="asset-right-ctrls">
        <input type="text" class="doc-search-input" style="max-width:210px" placeholder="Search assets…" value="${esc(assetSearch)}" oninput="assetSearch=this.value;renderDocsView()">
        <div class="seg-bar">
          <button type="button" class="seg-btn ${assetViewMode === 'grid' ? 'active' : ''}" onclick="assetViewMode='grid';renderDocsView()">Grid</button>
          <button type="button" class="seg-btn ${assetViewMode === 'list' ? 'active' : ''}" onclick="assetViewMode='list';renderDocsView()">List</button>
        </div>
      </div>
    </div>
    ${bodyHtml}
  </div>`;
}

function assetCardHtml(a) {
  const b = assetKindBadge(a.kind);
  const safeImg = safeImageDataUrl(a.dataUrl);
  const thumb = safeImg
    ? `<img src="${esc(safeImg)}" alt="${esc(a.name)}" loading="lazy">`
    : a.textPreview
      ? `<pre class="asset-code-thumb">${esc(a.textPreview.slice(0, 180))}</pre>`
      : `<div class="asset-icon-thumb ${b.cls}"><span>${b.icon}</span></div>`;
  const tCount = (a.attachedTaskIds || []).length;
  return `<div class="asset-card">
    <div class="asset-thumb" onclick="openAssetPreview('${esc(a.id)}')" role="button" tabindex="0">${thumb}</div>
    <div class="asset-card-body">
      <div class="asset-card-name" title="${esc(a.name)}" onclick="openAssetPreview('${esc(a.id)}')">${esc(a.name)}</div>
      <div class="asset-card-meta"><span>${esc(a.clientSlug)}</span><span>·</span><span>${esc(a.folder || 'Files')}</span><span>·</span><span class="mono">${esc(formatBytes(a.sizeBytes))}</span></div>
      ${a.notes ? `<div class="asset-card-note">${esc(a.notes)}</div>` : ''}
      <div class="asset-card-foot">
        <span class="asset-task-pill">${tCount} task${tCount === 1 ? '' : 's'}</span>
        <div style="display:flex;gap:5px">
          <button type="button" class="dv-btn" onclick="openAssetPreview('${esc(a.id)}')">Open</button>
          <button type="button" class="dv-btn danger" onclick="removeClientAsset('${esc(a.id)}')" title="Archive or Trash asset">×</button>
        </div>
      </div>
    </div>
  </div>`;
}

function triggerGlobalAssetUpload() {
  assetUploadTargetTaskId = null;
  assetUploadTargetClient = activeClient !== 'all' ? activeClient : (clientNames()[0] || 'general');
  document.getElementById('clientAssetFileInput')?.click();
}

function triggerTaskAssetUpload() {
  assetUploadTargetTaskId = currentDetailId;
  assetUploadTargetClient = getCurrentTaskClient();
  document.getElementById('clientAssetFileInput')?.click();
}

function handleAssetDrop(ev) {
  ev.preventDefault();
  ev.currentTarget?.classList.remove('drag-over');
  const files = [...(ev.dataTransfer?.files || [])];
  if (!files.length) return;
  ingestAssetFiles(files, activeClient !== 'all' ? activeClient : (clientNames()[0] || 'general'), null);
}

function handleClientAssetFilesSelected(ev) {
  const files = [...(ev.target?.files || [])];
  ev.target.value = '';
  if (!files.length) return;
  ingestAssetFiles(files, assetUploadTargetClient || 'general', assetUploadTargetTaskId);
}

function detectAssetKind(file) {
  const name = (file.name || '').toLowerCase();
  const type = (file.type || '').toLowerCase();
  if (type.startsWith('image/') || /\.(png|jpg|jpeg|webp|gif|svg)$/.test(name)) return 'image';
  if (type === 'application/pdf' || name.endsWith('.pdf')) return 'pdf';
  if (/\.(css|scss|html|hubl|js|ts|json|xml|yml|yaml|md|txt|csv|sh)$/.test(name) || type.startsWith('text/')) return 'code';
  if (/\.(fig|sketch|xd|psd|ai)$/.test(name)) return 'design';
  return 'file';
}

function ingestAssetFiles(files, clientSlug, attachTaskId) {
  ensureDocsAssetArrays();
  let added = 0;
  let skipped = 0;
  const finish = () => {
    if (added > 0) {
      persistLocal({ triggerAutoSync: false });
      renderAllUI();
      if (attachTaskId && currentDetailId === attachTaskId) {
        const t = findTask(attachTaskId);
        if (t) renderDetailAssets(t);
      }
      toast(`Uploaded ${added} file${added > 1 ? 's' : ''}${skipped ? ` (${skipped} skipped over 1.2 MB)` : ''}`);
    } else if (skipped) {
      toast('File exceeds 1.2 MB browser storage limit — save as an external link instead');
    }
  };
  let pending = files.length;
  files.forEach((file) => {
    if (file.size > MAX_INLINE_ASSET_BYTES) {
      skipped++;
      pending--;
      if (pending === 0) finish();
      return;
    }
    const kind = detectAssetKind(file);
    const reader = new FileReader();
    reader.onload = () => {
      const now = new Date().toISOString();
      const asset = {
        id: `ast-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 6)}`,
        clientSlug: clientSlug || 'general',
        name: file.name || 'uploaded-file',
        kind,
        mimeType: file.type || 'application/octet-stream',
        sizeBytes: file.size || 0,
        folder: kind === 'image' ? 'Brand' : kind === 'code' ? 'Code' : kind === 'design' ? 'Designs' : 'Deliverables',
        url: '',
        dataUrl: kind === 'code' ? '' : String(reader.result || ''),
        textPreview: kind === 'code' ? String(reader.result || '') : '',
        notes: '',
        attachedTaskIds: attachTaskId ? [attachTaskId] : [],
        createdAt: now,
        updatedAt: now,
      };
      STORE.clientAssets.unshift(asset);
      added++;
      pending--;
      if (pending === 0) finish();
    };
    reader.onerror = () => {
      pending--;
      if (pending === 0) finish();
    };
    if (kind === 'code') reader.readAsText(file);
    else reader.readAsDataURL(file);
  });
}

function openAddAssetModal(clientSlug, attachTaskId, editId = null) {
  ensureDocsAssetArrays();
  const sel = document.getElementById('aaClient');
  const names = ['general', ...clientNames()];
  if (sel) sel.innerHTML = names.map((n) => `<option value="${esc(n)}">${esc(n)}</option>`).join('');
  const editing = editId ? STORE.clientAssets.find((a) => a.id === editId) : null;
  document.getElementById('aaModalTitle').textContent = editing ? 'Edit Asset Details' : 'Add File Link or Artifact';
  document.getElementById('aaId').value = editing ? editing.id : '';
  document.getElementById('aaAttachTaskId').value = attachTaskId || '';
  document.getElementById('aaName').value = editing ? editing.name : '';
  if (sel) sel.value = editing ? editing.clientSlug : (clientSlug || (activeClient !== 'all' ? activeClient : names[0]));
  document.getElementById('aaFolder').value = editing ? (editing.folder || 'Links') : 'Links';
  document.getElementById('aaKind').value = editing ? (editing.kind || 'link') : 'link';
  document.getElementById('aaUrl').value = editing ? (editing.url || '') : '';
  document.getElementById('aaNotes').value = editing ? (editing.notes || '') : '';
  showModal('addAssetOverlay', 'aaName');
}

function saveAssetModal() {
  ensureDocsAssetArrays();
  const id = document.getElementById('aaId').value.trim();
  const name = document.getElementById('aaName').value.trim();
  const clientSlug = document.getElementById('aaClient').value || 'general';
  const folder = document.getElementById('aaFolder').value || 'Links';
  const kind = document.getElementById('aaKind').value || 'link';
  const rawUrl = document.getElementById('aaUrl').value.trim();
  const url = rawUrl ? safeHttpUrl(rawUrl) : '';
  const notes = document.getElementById('aaNotes').value.trim();
  const attachTaskId = document.getElementById('aaAttachTaskId').value.trim();
  if (!name) { toast('Please enter a file or artifact name'); return; }
  if (rawUrl && !url) { toast('URL must start with http:// or https://'); return; }
  if (!assertNoSecrets({ Name: name, URL: rawUrl, Notes: notes }, 'client asset')) return;
  const now = new Date().toISOString();
  if (id) {
    const a = STORE.clientAssets.find((x) => x.id === id);
    if (a) {
      a.name = name;
      a.clientSlug = clientSlug;
      a.folder = folder;
      a.kind = kind;
      a.url = url;
      a.notes = notes;
      a.updatedAt = now;
    }
  } else {
    STORE.clientAssets.unshift({
      id: `ast-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 6)}`,
      clientSlug,
      name,
      kind,
      mimeType: url ? 'text/uri-list' : 'application/octet-stream',
      sizeBytes: 0,
      folder,
      url,
      dataUrl: '',
      textPreview: '',
      notes,
      attachedTaskIds: attachTaskId ? [attachTaskId] : [],
      createdAt: now,
      updatedAt: now,
    });
  }
  closeModal('addAssetOverlay');
  persistLocal({ triggerAutoSync: false });
  renderAllUI();
  if (currentDetailId) {
    const t = findTask(currentDetailId);
    if (t) renderDetailAssets(t);
  }
  toast(id ? 'Asset updated' : 'Asset added');
}

function toggleAssetTaskAttachment(assetId, taskId) {
  const a = STORE.clientAssets.find((x) => x.id === assetId);
  if (!a || !taskId) return;
  if (!Array.isArray(a.attachedTaskIds)) a.attachedTaskIds = [];
  const has = a.attachedTaskIds.includes(taskId);
  if (has) a.attachedTaskIds = a.attachedTaskIds.filter((id) => id !== taskId);
  else a.attachedTaskIds.push(taskId);
  a.updatedAt = new Date().toISOString();
  persistLocal({ triggerAutoSync: false });
  const t = findTask(currentDetailId);
  if (t) renderDetailAssets(t);
  renderAllUI();
  toast(has ? `Detached "${a.name}"` : `Attached "${a.name}"`);
}

function openAssetPreview(assetId) {
  const a = STORE.clientAssets.find((x) => x.id === assetId);
  if (!a) return;
  const b = assetKindBadge(a.kind);
  document.getElementById('apMeta').textContent = `${a.clientSlug.toUpperCase()} · ${(a.folder || 'FILES').toUpperCase()} · ${b.icon}`;
  document.getElementById('apTitle').textContent = a.name;

  const safeImg = safeImageDataUrl(a.dataUrl);
  const safeUrl = safeHttpUrl(a.url);
  let body = '';
  if (safeImg) {
    body = `<div class="ap-img-wrap"><img src="${esc(safeImg)}" alt="${esc(a.name)}"></div>`;
  } else if (a.textPreview) {
    body = `<pre class="ap-code-wrap">${esc(a.textPreview)}</pre>`;
  } else if (a.dataUrl && /^data:application\/pdf;/i.test(a.dataUrl)) {
    body = `<div class="ap-meta-card">PDF ready to download (${esc(formatBytes(a.sizeBytes))}).</div>`;
  } else if (safeUrl) {
    body = `<div class="ap-meta-card">External artifact link: <a href="${esc(safeUrl)}" target="_blank" rel="noopener noreferrer">${esc(safeUrl)}</a></div>`;
  } else {
    body = `<div class="ap-meta-card">Stored artifact (${esc(formatBytes(a.sizeBytes))}).</div>`;
  }
  if (a.notes) body += `<div class="ap-notes">${esc(a.notes)}</div>`;
  document.getElementById('apBody').innerHTML = body;

  const attached = a.attachedTaskIds || [];
  const clientTasks = (STORE.tasks || []).filter((t) => t.client === a.clientSlug);
  document.getElementById('apTasksBox').innerHTML = `<div class="ap-tasks-head">Linked Client Tasks (${attached.length})</div>
    ${clientTasks.length ? `<div class="ap-task-chips">${clientTasks.map((t) => {
      const on = attached.includes(t.id);
      return `<button type="button" class="ap-task-chip ${on ? 'active' : ''}" onclick="toggleAssetTaskAttachment('${esc(a.id)}','${esc(t.id)}');openAssetPreview('${esc(a.id)}')">${on ? '✓ ' : '+ '}${esc(t.title)}</button>`;
    }).join('')}</div>` : '<div class="ov-meta-text">No tasks for this client yet.</div>'}`;

  let downloadBtn = '';
  if (a.dataUrl || a.textPreview) {
    const href = a.dataUrl || `data:text/plain;charset=utf-8,${encodeURIComponent(a.textPreview)}`;
    downloadBtn = `<a class="dv-btn" href="${esc(href)}" download="${esc(a.name)}">Download</a>`;
  }
  document.getElementById('apActions').innerHTML = `<div style="display:flex;gap:8px;flex-wrap:wrap">
    <button type="button" class="dv-btn" onclick="closeModal('assetPreviewOverlay');openAddAssetModal('${esc(a.clientSlug)}',null,'${esc(a.id)}')">Edit Details</button>
    ${safeUrl ? `<a class="dv-btn primary" href="${esc(safeUrl)}" target="_blank" rel="noopener noreferrer">Open Link</a>` : ''}
    ${downloadBtn}
  </div>
  <div style="display:flex;gap:8px">
    <button type="button" class="dv-btn danger" onclick="closeModal('assetPreviewOverlay');removeClientAsset('${esc(a.id)}')">Trash</button>
    <button type="button" class="btn-cancel" onclick="closeModal('assetPreviewOverlay')">Close</button>
  </div>`;
  showModal('assetPreviewOverlay');
}

function removeClientAsset(assetId) {
  const a = STORE.clientAssets.find((x) => x.id === assetId);
  if (!a) return;
  const snap = JSON.parse(JSON.stringify(a));
  const moveAsset = (bucket) => {
    const entryId = moveToVault(bucket, { itemType: 'clientAsset', label: snap.name, clientSlug: snap.clientSlug, payload: snap });
    STORE.clientAssets = STORE.clientAssets.filter((x) => x.id !== assetId);
    persistLocal({ triggerAutoSync: false });
    pushUndo(`${bucket === 'archive' ? 'Archive' : 'Trash'} "${snap.name}"`, () => {
      removeVaultEntrySilent(bucket, entryId);
      STORE.clientAssets.unshift(snap);
      persistLocal({ triggerAutoSync: false });
      renderAllUI();
    });
    renderAllUI();
    if (currentDetailId) {
      const t = findTask(currentDetailId);
      if (t) renderDetailAssets(t);
    }
    toast(`${bucket === 'archive' ? 'Archived' : 'Moved to Trash'} "${snap.name}"`, { undo: true });
  };
  openDeleteModal(
    `Remove asset "${snap.name}"?`,
    'Archive moves it safely to the Archive tab. Hold Trash to keep it in Trash for 30 days.',
    () => moveAsset('trash'),
    { onArchive: () => moveAsset('archive'), archiveLabel: 'Archive Asset', holdLabel: 'Hold to Trash' }
  );
}

// Embedded File Manager inside Task Detail Window
function renderDetailAssets(t) {
  const host = document.getElementById('dAssetsBody');
  const countEl = document.getElementById('dAssetCount');
  if (!host || !t) return;
  ensureDocsAssetArrays();
  const clientAssets = STORE.clientAssets.filter((a) => a.clientSlug === t.client);
  const attached = clientAssets.filter((a) => (a.attachedTaskIds || []).includes(t.id));
  const available = clientAssets.filter((a) => !(a.attachedTaskIds || []).includes(t.id));
  if (countEl) countEl.textContent = `${attached.length} attached · ${available.length} available`;

  const rowHtml = (a, isAttached) => {
    const b = assetKindBadge(a.kind);
    return `<div class="d-asset-row ${isAttached ? 'attached' : ''}">
      <button type="button" class="d-asset-open" onclick="openAssetPreview('${esc(a.id)}')">
        <span class="asset-type-pill ${b.cls}">${b.icon}</span>
        <span class="d-asset-info"><b>${esc(a.name)}</b><small>${esc(a.folder || 'Files')} · ${esc(formatBytes(a.sizeBytes))}</small></span>
      </button>
      <div class="d-asset-btns">
        <button type="button" class="dv-btn" onclick="openAssetPreview('${esc(a.id)}')">View</button>
        <button type="button" class="dv-btn ${isAttached ? '' : 'primary'}" onclick="toggleAssetTaskAttachment('${esc(a.id)}','${esc(t.id)}')">${isAttached ? 'Detach' : 'Attach'}</button>
      </div>
    </div>`;
  };

  if (!clientAssets.length) {
    host.innerHTML = `<div class="d-asset-empty">No assets saved for <b>${esc(t.client)}</b> yet. Use <b>+ Upload</b> or <b>+ Link</b> above to add brand files, designs, or artifacts.</div>`;
    return;
  }

  host.innerHTML = `${attached.length ? `<div class="d-asset-group-label">Attached to this task (${attached.length})</div><div class="d-asset-list">${attached.map((a) => rowHtml(a, true)).join('')}</div>` : '<div class="d-asset-empty" style="margin-bottom:8px">No files attached directly to this task yet.</div>'}
    ${available.length ? `<div class="d-asset-group-label">Available ${esc(t.client)} assets (${available.length})</div><div class="d-asset-list">${available.map((a) => rowHtml(a, false)).join('')}</div>` : ''}`;
}

// ---------------------------------------------------------------- Right-Side Client Quick Actions Rail

function quickLinkMeta(kind) {
  switch (kind) {
    case 'hubspot': return { tag: 'HS', cls: 'ql-hs' };
    case 'edit': return { tag: 'EDIT', cls: 'ql-edit' };
    case 'staging': return { tag: 'STG', cls: 'ql-stg' };
    case 'live': return { tag: 'LIVE', cls: 'ql-live' };
    case 'figma': return { tag: 'FIG', cls: 'ql-fig' };
    case 'docs': return { tag: 'DOC', cls: 'ql-doc' };
    default: return { tag: 'REF', cls: 'ql-ref' };
  }
}

function renderClientQuickRail() {
  const rail = document.getElementById('clientQuickRail');
  const split = document.getElementById('boardSplit');
  if (!rail || !split || !STORE) return;
  if (activeClient === 'all') {
    rail.hidden = true;
    split.classList.remove('has-rail', 'rail-collapsed');
    return;
  }
  const c = getClientRecord(activeClient);
  const actions = Array.isArray(c?.quickActions) ? c.quickActions : [];
  const docN = (STORE.clientDocs || []).filter((d) => d.clientSlug === activeClient).length;
  const assetN = (STORE.clientAssets || []).filter((a) => a.clientSlug === activeClient).length;
  const ai = authStatusInfo(c?.hsAuthStatus);
  rail.hidden = false;
  split.classList.add('has-rail');
  split.classList.toggle('rail-collapsed', quickRailCollapsed);

  if (quickRailCollapsed) {
    rail.innerHTML = `<button type="button" class="cqr-expand-tab" onclick="toggleQuickRailCollapse()" title="Show ${esc(activeClient)} Quick Actions &amp; Links">‹<span>Links (${actions.length})</span></button>`;
    return;
  }

  rail.innerHTML = `<div class="cqr-head">
      <div>
        <div class="cqr-eyebrow">QUICK ACTIONS</div>
        <div class="cqr-title">${esc(activeClient)}</div>
      </div>
      <button type="button" class="icon-btn cqr-min-btn" onclick="toggleQuickRailCollapse()" title="Collapse side panel" aria-label="Collapse quick actions panel">›</button>
    </div>
    <div class="cqr-status-row">
      <span class="cqr-pill">${esc(ai.label)}</span>
      ${c?.hsPortalId ? `<span class="cqr-pill mono">#${esc(c.hsPortalId)}</span>` : ''}
    </div>
    <div class="cqr-links-head">
      <span>HubSpot &amp; Reference Links</span>
      <button type="button" class="dv-btn primary cqr-add-btn" onclick="openQuickActionModal('${esc(activeClient)}')">+ Add</button>
    </div>
    <div class="cqr-links-list">
      ${actions.length ? actions.map((q) => {
        const m = quickLinkMeta(q.kind);
        const safe = safeHttpUrl(q.url);
        return `<div class="cqr-link-item">
          <a class="cqr-link-main" href="${esc(safe || '#')}" ${safe ? 'target="_blank" rel="noopener noreferrer"' : 'onclick="event.preventDefault()"'}>
            <span class="cqr-tag ${m.cls}">${m.tag}</span>
            <span class="cqr-link-txt"><b>${esc(q.label)}</b>${q.note ? `<small>${esc(q.note)}</small>` : ''}</span>
          </a>
          <div class="cqr-link-tools">
            <button type="button" onclick="copyText('${esc(q.url)}','Link copied')" title="Copy URL" aria-label="Copy link">⧉</button>
            <button type="button" onclick="openQuickActionModal('${esc(activeClient)}','${esc(q.id)}')" title="Edit link" aria-label="Edit link">✎</button>
            <button type="button" class="del" onclick="deleteQuickActionLink('${esc(activeClient)}','${esc(q.id)}')" title="Remove link" aria-label="Remove link">×</button>
          </div>
        </div>`;
      }).join('') : `<div class="cqr-empty">No quick links added yet.<br>Add HubSpot Dashboard, Edit Pages, Staging, or Figma links.</div>`}
    </div>
    <div class="cqr-divider"></div>
    <div class="cqr-shortcuts">
      <button type="button" class="dv-btn" onclick="openAddTask('${esc(activeClient)}')">+ New Task</button>
      <button type="button" class="dv-btn" onclick="openClientDocsManager('${esc(activeClient)}','editor')">Docs (${docN})</button>
      <button type="button" class="dv-btn" onclick="openClientDocsManager('${esc(activeClient)}','assets')">Assets (${assetN})</button>
      <button type="button" class="dv-btn" onclick="openClientDevModal('${esc(activeClient)}')">Local Dev</button>
    </div>`;
}

function toggleQuickRailCollapse() {
  quickRailCollapsed = !quickRailCollapsed;
  try { localStorage.setItem(QUICK_RAIL_COLLAPSED_KEY, quickRailCollapsed ? '1' : '0'); } catch {}
  renderClientQuickRail();
}

function openQuickActionModal(clientSlug, editId = null) {
  const c = getClientRecord(clientSlug);
  const existing = editId && c ? (c.quickActions || []).find((q) => q.id === editId) : null;
  document.getElementById('qlModalTitle').textContent = existing ? 'Edit Quick Action Link' : `Add Quick Action — ${clientSlug}`;
  document.getElementById('qlClientSlug').value = clientSlug;
  document.getElementById('qlId').value = existing ? existing.id : '';
  document.getElementById('qlLabel').value = existing ? existing.label : '';
  document.getElementById('qlKind').value = existing ? existing.kind : 'hubspot';
  document.getElementById('qlUrl').value = existing ? existing.url : '';
  document.getElementById('qlNote').value = existing ? (existing.note || '') : '';
  showModal('quickLinkOverlay', 'qlLabel');
}

function applyQuickLinkPreset(label, kind) {
  const l = document.getElementById('qlLabel');
  const k = document.getElementById('qlKind');
  if (l) l.value = label;
  if (k) k.value = kind;
  document.getElementById('qlUrl')?.focus();
}

function saveQuickActionLink() {
  const slug = document.getElementById('qlClientSlug').value.trim();
  const id = document.getElementById('qlId').value.trim();
  const label = document.getElementById('qlLabel').value.trim();
  const kind = document.getElementById('qlKind').value || 'ref';
  const rawUrl = document.getElementById('qlUrl').value.trim();
  const url = safeHttpUrl(rawUrl);
  const note = document.getElementById('qlNote').value.trim();
  if (!label || !url) { toast('Enter a label and valid https:// URL'); return; }
  if (!assertNoSecrets({ Label: label, URL: rawUrl, Note: note }, 'quick action link')) return;
  const c = getClientRecord(slug);
  if (!c) return;
  if (!Array.isArray(c.quickActions)) c.quickActions = [];
  if (id) {
    const item = c.quickActions.find((q) => q.id === id);
    if (item) { item.label = label; item.kind = kind; item.url = url; item.note = note; }
  } else {
    c.quickActions.push({ id: `ql-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 5)}`, label, kind, url, note });
  }
  closeModal('quickLinkOverlay');
  persistLocal({ triggerAutoSync: false });
  renderClientQuickRail();
  toast(id ? 'Quick action updated' : `Added "${label}"`);
}

function deleteQuickActionLink(clientSlug, linkId) {
  const c = getClientRecord(clientSlug);
  if (!c || !Array.isArray(c.quickActions)) return;
  const prev = c.quickActions.find((q) => q.id === linkId);
  if (!prev) return;
  const snap = JSON.parse(JSON.stringify(prev));
  c.quickActions = c.quickActions.filter((q) => q.id !== linkId);
  persistLocal({ triggerAutoSync: false });
  pushUndo(`Remove "${snap.label}"`, () => {
    const cc = getClientRecord(clientSlug);
    if (cc) {
      if (!Array.isArray(cc.quickActions)) cc.quickActions = [];
      cc.quickActions.push(snap);
      persistLocal({ triggerAutoSync: false });
      renderClientQuickRail();
    }
  });
  renderClientQuickRail();
  toast(`Removed "${snap.label}"`, { undo: true });
}

// ---------------------------------------------------------------- Full-Viewport Client Board Top Area Toggle

function isBoardModeView(v = currentView) {
  return ['board', 'list', 'calendar', 'gantt', 'table'].includes(v);
}

function isTopAreaCollapsed() {
  if (!isBoardModeView()) return false;
  if (topAreaCollapsedPref !== null) return topAreaCollapsedPref;
  // Auto-collapse top area when viewing a single client's task board so it fills the viewport
  return activeClient !== 'all';
}

function toggleTopAreaCollapse() {
  if (!isBoardModeView()) return;
  const next = !isTopAreaCollapsed();
  topAreaCollapsedPref = next;
  try { localStorage.setItem(TOP_AREA_COLLAPSE_KEY, next ? '1' : '0'); } catch {}
  applyTopAreaCollapseUI();
  toast(next ? 'Top area hidden — click chevron to restore' : 'Top area restored');
}

function applyTopAreaCollapseUI() {
  const btn = document.getElementById('btnToggleTopArea');
  const appEl = document.getElementById('mainContent');
  const showToggle = isBoardModeView();
  if (btn) btn.hidden = !showToggle;
  const collapsed = showToggle && isTopAreaCollapsed();
  if (appEl) appEl.classList.toggle('board-top-collapsed', collapsed);
  if (btn) {
    btn.classList.toggle('expanded', !collapsed);
    btn.classList.toggle('active', collapsed);
    btn.setAttribute('aria-expanded', collapsed ? 'false' : 'true');
    btn.title = collapsed
      ? 'Show top filters, emails & daily routine'
      : 'Hide top filters, emails & daily routine';
  }
}

async function startBoot() {
  try { applyStyle(loadStyle(), false); } catch { setTheme('light'); }
  try {
    const savedTop = localStorage.getItem(TOP_AREA_COLLAPSE_KEY);
    if (savedTop === '1' || savedTop === '0') topAreaCollapsedPref = savedTop === '1';
    const savedRail = localStorage.getItem(QUICK_RAIL_COLLAPSED_KEY);
    quickRailCollapsed = savedRail === null ? true : savedRail === '1';
  } catch {}
  loadColPrefs();
  initCtaActionGuard();
  loadAppLockConfig();
  loadCliCopyLog();
  try { currentSort = localStorage.getItem('hubSort') || 'default'; } catch {}
  const sortEl = document.getElementById('sortSelect');
  if (sortEl) sortEl.value = currentSort;
  applyTopAreaCollapseUI();
  wireNavigation();
  startSessionLockMonitors();
  await checkServerLockStatus();
  if (isLockActive()) {
    lockWorkspace('startup');
  } else {
    showAuthScreen({ checking: true });
  }

  const beginAuth = () => {
    let lastAuthErr = null;
    window.HubServices.initAuth(
      (user) => {
        if (isAppLocked) {
          updateConnectionControls(user);
          onAuthenticatedStartup({ isReconnect: false });
          return;
        }
        showAppShell(user);
        onAuthenticatedStartup({ isReconnect: false });
      },
      (reason) => {
        if (isAppLocked) return;
        if (reason === 'error') {
          enterLocalMode('error');
          if (lastAuthErr) toast(`Google unavailable (${lastAuthErr}). Using local storage.`);
          return;
        }
        showAuthScreen({
          checking: false,
          notice: reason === 'session-expired'
            ? 'Please sign in again to connect Gmail, Calendar, and Google Sheets, or continue in local storage.'
            : null,
        });
      },
      (errMsg) => {
        lastAuthErr = errMsg || 'Unable to connect to Google';
      }
    );
    refreshPriorityLockAndAuthAlerts({ notifyDesktop: false });
  };

  if (window.HubServices) beginAuth();
  else window.addEventListener('hub-services-ready', beginAuth, { once: true });

  document.addEventListener('click', (e) => {
    const pop = document.getElementById('notifPopover');
    const wrap = document.getElementById('notifWrap');
    if (pop && !pop.hidden && !pop.contains(e.target) && wrap && !wrap.contains(e.target)) {
      pop.hidden = true;
      notifPopoverOpen = false;
    }
  });
  window.addEventListener('resize', () => {
    if (notifPopoverOpen) positionNotifPopover();
  });

  // Update helper command copy previews dynamically when user edits folder/account in modal
  ['cdLocalFolder', 'cdHsAccount'].forEach((id) => {
    document.getElementById(id)?.addEventListener('input', () => renderClientDevQuickButtons());
  });
  initActionHelpTooltips();
}

startBoot();

// ================================================================
// SECRET GUARD (App-Wide Refusal — Never Saves or Echoes Tokens)
// ================================================================

const SECRET_GUARD_RULES = [
  { id: 'private_key', label: 'Private Key Block', re: /-----BEGIN [A-Z0-9 ]*PRIVATE KEY-----/i },
  { id: 'hubspot_pat', label: 'HubSpot Private App / Personal Access Token', re: /\bpat-(?:na\d|eu\d|ap\d|na1|eu1|us1)-[a-z0-9]{8,}-[a-z0-9-]{8,}\b/i },
  { id: 'google_api_key', label: 'Google API Key', re: /\bAIza[0-9A-Za-z_-]{30,}\b/ },
  { id: 'openai_key', label: 'API Secret Key (sk-...)', re: /\bsk-(?:proj-|ant-|live-|test-)?[A-Za-z0-9_-]{20,}\b/ },
  { id: 'github_token', label: 'GitHub Access Token', re: /\b(?:gh[pousr]_[A-Za-z0-9]{20,}|github_pat_[A-Za-z0-9_]{20,})\b/ },
  { id: 'slack_token', label: 'Slack Access Token', re: /\bxox[baprs]-[A-Za-z0-9-]{16,}\b/ },
  { id: 'stripe_key', label: 'Stripe Secret Key', re: /\b(?:sk|rk)_(?:live|test)_[A-Za-z0-9]{16,}\b/ },
  { id: 'aws_key', label: 'AWS Access Key ID', re: /\bAKIA[0-9A-Z]{16}\b/ },
  { id: 'jwt_token', label: 'JWT Bearer Token', re: /\beyJ[A-Za-z0-9_-]{12,}\.eyJ[A-Za-z0-9_-]{12,}\.[A-Za-z0-9_-]{12,}\b/ },
  { id: 'bearer_auth', label: 'Authorization Bearer Token', re: /\bBearer\s+[A-Za-z0-9._~+/=-]{16,}\b/i },
  { id: 'url_credentials', label: 'URL with Embedded Credentials or Secret Query Param', re: /https?:\/\/[^/\s:@]+:[^/\s@]+@|[?&](?:hapikey|api[_-]?key|access[_-]?token|personal[_-]?access[_-]?token|client[_-]?secret|auth[_-]?token|token|password|secret)=[^&#\s]{6,}/i },
  {
    id: 'secret_assignment',
    label: 'Secret / Token / Password Assignment',
    re: /\b(?:hapikey|api[_-]?key|access[_-]?token|personal[_-]?access[_-]?token|private[_-]?app[_-]?token|client[_-]?secret|auth[_-]?token|secret[_-]?key|passwd|password)\s*[:=]\s*['"]?(?!\{\{|\$|<YOUR|YOUR_|REPLACE_|process\.env)[A-Za-z0-9_./+=-]{8,}/i,
  },
];

function detectSecretText(text) {
  const s = String(text || '');
  if (!s) return null;
  for (const rule of SECRET_GUARD_RULES) {
    if (rule.re.test(s)) {
      return { blocked: true, ruleId: rule.id, label: rule.label };
    }
  }
  return null;
}

function findSecretInFields(fieldsObj) {
  for (const [fieldName, value] of Object.entries(fieldsObj || {})) {
    const hit = detectSecretText(value);
    if (hit) return { ...hit, fieldName };
  }
  return null;
}

function assertNoSecrets(fieldsObj, contextLabel = 'item', opts = {}) {
  const hit = findSecretInFields(fieldsObj);
  if (!hit) return true;
  if (typeof fcRecordSecretHit === 'function') fcRecordSecretHit(contextLabel, hit.label);
  const msg = `Save refused by Secret Guard: ${hit.label} detected in ${hit.fieldName}. Store tokens in your password manager or Settings > Secrets, never inside the ${contextLabel}.`;
  if (opts.alertElId) {
    const box = document.getElementById(opts.alertElId);
    if (box) {
      box.textContent = msg;
      box.hidden = false;
    }
  }
  if (!opts.silent) {
    toast(`Blocked: ${hit.label} cannot be saved`);
    if (!opts.alertElId && typeof showNotice === 'function') {
      showNotice(msg, 'Secret Guard Refused Save');
    }
  }
  return false;
}

function openSecurityRulesModal() {
  showModal('securityRulesOverlay');
}

function ensureToolsAiArrays() {
  if (!STORE) return;
  if (!Array.isArray(STORE.tools)) STORE.tools = [];
  if (!Array.isArray(STORE.aiRuns)) STORE.aiRuns = [];
}

// ================================================================
// DEDICATED TOOLS & COMMANDS TAB (Single-Place Command Center)
// ================================================================

let toolsSearchQuery = '';
let toolsTypeFilter = 'all';
let toolsCategoryFilter = 'all';
let toolsClientFilter = 'all';
let draggedToolId = null;

const ALLOWED_LOCAL_URI_SCHEMES = ['vscode:', 'cursor:', 'slack:', 'figma:', 'mailto:', 'notion:', 'obsidian:', 'linear:'];

function safeLocalShortcutUri(raw) {
  const s = String(raw || '').trim();
  if (!s) return '';
  const low = s.toLowerCase();
  for (const scheme of ALLOWED_LOCAL_URI_SCHEMES) {
    if (low.startsWith(scheme)) return s;
  }
  return '';
}

function isLikelyLocalPath(raw) {
  const s = String(raw || '').trim();
  return /^(\/|[a-zA-Z]:\\|~\/)/.test(s);
}

function renderToolTemplate(tpl, clientSlug) {
  const c = getClientRecord(clientSlug || (activeClient !== 'all' ? activeClient : ''));
  const slug = c?.slug || clientSlug || (activeClient !== 'all' ? activeClient : 'client-slug');
  return String(tpl || '')
    .replace(/\{\{\s*client_name\s*\}\}/gi, slug)
    .replace(/\{\{\s*portal_id\s*\}\}/gi, c?.hsPortalId || c?.hsAccount || '<PORTAL_ID>')
    .replace(/\{\{\s*domain\s*\}\}/gi, c?.domain || `${slug}.com`)
    .replace(/\{\{\s*theme_name\s*\}\}/gi, c?.themeName || 'theme')
    .replace(/\{\{\s*local_folder\s*\}\}/gi, c?.localFolder || `./${slug}`);
}

function toolKindMeta(kind) {
  if (kind === 'command') return { label: 'Command', cls: 'tk-cmd', icon: '>_ ' };
  if (kind === 'local') return { label: 'Local Shortcut', cls: 'tk-local', icon: '↗ ' };
  return { label: 'Web App', cls: 'tk-web', icon: '◈ ' };
}

function getFilteredTools() {
  ensureToolsAiArrays();
  const q = toolsSearchQuery.trim().toLowerCase();
  const list = [...STORE.tools].sort((a, b) => (a.order ?? 0) - (b.order ?? 0));
  return list.filter((t) => {
    if (toolsTypeFilter !== 'all' && t.kind !== toolsTypeFilter) return false;
    if (toolsCategoryFilter !== 'all' && (t.category || 'General') !== toolsCategoryFilter) return false;
    if (toolsClientFilter === 'global' && t.clientSlug) return false;
    if (toolsClientFilter !== 'all' && toolsClientFilter !== 'global' && t.clientSlug && t.clientSlug !== toolsClientFilter) return false;
    if (q) {
      const hay = `${t.name || ''} ${t.category || ''} ${t.description || ''} ${t.target || ''} ${t.clientSlug || ''}`.toLowerCase();
      if (!hay.includes(q)) return false;
    }
    return true;
  });
}

function renderToolCardHtml(tool, { compact = false } = {}) {
  const meta = toolKindMeta(tool.kind);
  const scopeLabel = tool.clientSlug ? tool.clientSlug : 'Global';
  const renderedTarget = tool.kind === 'command' ? renderToolTemplate(tool.target, tool.clientSlug || activeClient) : String(tool.target || '');
  const webUrl = tool.kind === 'web' ? safeHttpUrl(tool.target) : '';
  const localUri = tool.kind === 'local' ? safeLocalShortcutUri(tool.target) : '';

  let actionHtml = '';
  if (tool.kind === 'web') {
    actionHtml = webUrl
      ? `<a class="dv-btn primary" href="${esc(webUrl)}" target="_blank" rel="noopener noreferrer">Open ↗</a>`
      : `<span class="tool-warn-pill">Invalid URL</span>`;
    actionHtml += `<button type="button" class="dv-btn" onclick="copyToolPath('${esc(tool.id)}')">Copy</button>`;
  } else if (tool.kind === 'command') {
    actionHtml = `<button type="button" class="dv-btn primary" onclick="copyToolCommand('${esc(tool.id)}')">Copy Command</button>`;
  } else {
    if (localUri) {
      actionHtml = `<a class="dv-btn primary" href="${esc(localUri)}" rel="noopener noreferrer">Launch ↗</a>`;
    }
    actionHtml += `<button type="button" class="dv-btn ${localUri ? '' : 'primary'}" onclick="copyToolPath('${esc(tool.id)}')">Copy ${localUri ? 'URI' : 'Path'}</button>`;
  }

  return `
    <article class="tool-card ${compact ? 'compact' : ''}" draggable="true" data-tool-id="${esc(tool.id)}"
      ondragstart="onToolDragStart(event,'${esc(tool.id)}')"
      ondragover="event.preventDefault();this.classList.add('drag-over')"
      ondragleave="this.classList.remove('drag-over')"
      ondrop="onToolDrop(event,'${esc(tool.id)}');this.classList.remove('drag-over')"
      ondragend="this.classList.remove('dragging')">
      <div class="tool-card-top">
        <div class="tool-card-badges">
          <span class="tool-kind-badge ${meta.cls}">${esc(meta.label)}</span>
          <span class="tool-cat-chip">${esc(tool.category || 'General')}</span>
          <span class="tool-scope-chip">${esc(scopeLabel)}</span>
        </div>
        <div class="tool-card-icons">
          <button type="button" class="tool-icon-btn ${tool.pinned ? 'pinned' : ''}" onclick="togglePinTool('${esc(tool.id)}')" title="${tool.pinned ? 'Unpin' : 'Pin to favorites'}" aria-label="Pin tool">${tool.pinned ? '★' : '☆'}</button>
          <button type="button" class="tool-icon-btn" onclick="openToolItemModal('${esc(tool.id)}')" title="Edit tool" aria-label="Edit tool">✎</button>
          <button type="button" class="tool-icon-btn del" onclick="deleteToolItem('${esc(tool.id)}')" title="Remove tool (Undo available)" aria-label="Remove tool">×</button>
        </div>
      </div>
      <div class="tool-card-title">${esc(tool.name)}</div>
      ${tool.description ? `<div class="tool-card-desc">${esc(tool.description)}</div>` : ''}
      <div class="tool-card-target mono" title="${esc(renderedTarget)}">${esc(renderedTarget)}</div>
      <div class="tool-card-actions">${actionHtml}</div>
    </article>
  `;
}

function renderToolsView() {
  const wrap = document.getElementById('toolsWrap');
  if (!wrap || !STORE) return;
  ensureToolsAiArrays();
  const allTools = STORE.tools;
  const categories = [...new Set(allTools.map((t) => t.category || 'General'))].sort();
  const clients = clientNames();
  const filtered = getFilteredTools();
  const pinned = allTools.filter((t) => t.pinned).sort((a, b) => (a.order ?? 0) - (b.order ?? 0));

  wrap.innerHTML = `
    <div class="tools-shell">
      <div class="tools-hero">
        <div>
          <h2 class="tools-title">Tools &amp; Commands Command Center</h2>
          <p class="tools-sub">Attach client portals, reusable copy-only commands, and local app shortcuts in one place. Secret Guard blocks tokens &amp; keys, and the AI assistant cannot read or run entries here.</p>
        </div>
        <div class="tools-hero-actions">
          <button type="button" class="dv-btn" onclick="openSecurityRulesModal()">Security Rules</button>
          <button type="button" class="btn-save" onclick="openToolItemModal()">+ Add Tool / Command</button>
        </div>
      </div>

      ${pinned.length ? `
        <section class="tools-pinned-strip" aria-label="Pinned tools">
          <div class="tools-section-label">Pinned Favorites <span class="mono">(${pinned.length})</span></div>
          <div class="tools-pinned-grid">${pinned.map((t) => renderToolCardHtml(t, { compact: true })).join('')}</div>
        </section>
      ` : ''}

      <div class="tools-toolbar">
        <input type="search" class="tools-search" id="toolsSearchInput" placeholder="Search tools, URLs, commands, or categories…" value="${esc(toolsSearchQuery)}" oninput="toolsSearchQuery=this.value;renderToolsGridOnly()">
        <div class="tools-type-seg" role="group" aria-label="Filter by tool type">
          ${[
            ['all', 'All'],
            ['web', 'Web Apps'],
            ['command', 'Commands'],
            ['local', 'Local Shortcuts'],
          ].map(([val, lbl]) => `<button type="button" class="tools-seg-btn ${toolsTypeFilter === val ? 'active' : ''}" onclick="toolsTypeFilter='${val}';renderToolsView()">${lbl}</button>`).join('')}
        </div>
        <select class="tool-btn" onchange="toolsCategoryFilter=this.value;renderToolsGridOnly()" aria-label="Filter by category">
          <option value="all" ${toolsCategoryFilter === 'all' ? 'selected' : ''}>All Categories</option>
          ${categories.map((c) => `<option value="${esc(c)}" ${toolsCategoryFilter === c ? 'selected' : ''}>${esc(c)}</option>`).join('')}
        </select>
        <select class="tool-btn" onchange="toolsClientFilter=this.value;renderToolsGridOnly()" aria-label="Filter by client scope">
          <option value="all" ${toolsClientFilter === 'all' ? 'selected' : ''}>All Scopes</option>
          <option value="global" ${toolsClientFilter === 'global' ? 'selected' : ''}>Global Only</option>
          ${clients.map((cl) => `<option value="${esc(cl)}" ${toolsClientFilter === cl ? 'selected' : ''}>${esc(cl)}</option>`).join('')}
        </select>
      </div>

      <div id="toolsGridContainer">${buildToolsGridMarkup(filtered, allTools.length)}</div>
    </div>
  `;
}

function buildToolsGridMarkup(filtered, totalCount) {
  if (totalCount === 0) {
    return `
      <div class="tools-empty">
        <div class="tools-empty-title">Your Command Center is empty</div>
        <p>Attach client portals, copy-ready HubSpot CLI or QA commands, and local desktop shortcuts to handle every client from one tab.</p>
        <button type="button" class="btn-save" onclick="openToolItemModal()">Add First Tool</button>
      </div>
    `;
  }
  if (filtered.length === 0) {
    return `
      <div class="tools-empty">
        <div class="tools-empty-title">No matching tools</div>
        <p>Try clearing your search or switching type, category, or client filters.</p>
        <button type="button" class="dv-btn" onclick="toolsSearchQuery='';toolsTypeFilter='all';toolsCategoryFilter='all';toolsClientFilter='all';renderToolsView()">Reset Filters</button>
      </div>
    `;
  }
  return `<div class="tools-grid">${filtered.map((t) => renderToolCardHtml(t)).join('')}</div>`;
}

function renderToolsGridOnly() {
  const el = document.getElementById('toolsGridContainer');
  if (!el) return;
  el.innerHTML = buildToolsGridMarkup(getFilteredTools(), (STORE?.tools || []).length);
}

function openToolItemModal(editId = null) {
  ensureToolsAiArrays();
  const existing = editId ? STORE.tools.find((t) => t.id === editId) : null;
  document.getElementById('tiId').value = existing ? existing.id : '';
  document.getElementById('toolModalTitle').textContent = existing ? 'Edit Tool or Command' : 'Add Tool or Command';
  document.getElementById('tiName').value = existing ? existing.name : '';
  document.getElementById('tiKind').value = existing ? existing.kind : 'web';
  document.getElementById('tiCategory').value = existing ? (existing.category || '') : 'HubSpot';
  document.getElementById('tiTarget').value = existing ? (existing.target || '') : '';
  document.getElementById('tiDescription').value = existing ? (existing.description || '') : '';
  document.getElementById('tiPinned').checked = existing ? Boolean(existing.pinned) : false;

  const alertBox = document.getElementById('tiSecretAlert');
  if (alertBox) { alertBox.hidden = true; alertBox.textContent = ''; }

  const clSel = document.getElementById('tiClient');
  const names = clientNames();
  clSel.innerHTML = `<option value="">Global (all clients)</option>${names.map((n) => `<option value="${esc(n)}">${esc(n)}</option>`).join('')}`;
  clSel.value = existing ? (existing.clientSlug || '') : (activeClient !== 'all' ? activeClient : '');

  syncToolModalFields();
  showModal('toolItemOverlay', 'tiName');
}

function syncToolModalFields() {
  const kind = document.getElementById('tiKind')?.value || 'web';
  const lbl = document.getElementById('tiTargetLabel');
  const inp = document.getElementById('tiTarget');
  const hint = document.getElementById('tiTargetHint');
  const chips = document.getElementById('tiVarChips');
  if (kind === 'command') {
    if (lbl) lbl.textContent = 'Command Template (Copy-only — never auto-executed)';
    if (inp) inp.placeholder = 'hs cms watch {{local_folder}} {{theme_name}}';
    if (hint) hint.textContent = 'Commands copy cleanly to your clipboard with live client variables. Tokens and secret values are blocked.';
    if (chips) chips.hidden = false;
  } else if (kind === 'local') {
    if (lbl) lbl.textContent = 'Desktop App URI or Local Path';
    if (inp) inp.placeholder = 'vscode://file/Users/agency/project  or  /Users/agency/clients';
    if (hint) hint.textContent = 'Allowed launch schemes: vscode://, cursor://, slack://, figma://, notion://, obsidian://, linear://, mailto:. Local paths get 1-click Copy Path.';
    if (chips) chips.hidden = true;
  } else {
    if (lbl) lbl.textContent = 'Web URL (https://…)';
    if (inp) inp.placeholder = 'https://app.hubspot.com/…';
    if (hint) hint.textContent = 'Only http:// and https:// links are allowed. URLs containing tokens or credentials are refused by Secret Guard.';
    if (chips) chips.hidden = true;
  }
  updateToolModalPreview();
}

function insertToolVar(token) {
  const inp = document.getElementById('tiTarget');
  if (!inp) return;
  const start = inp.selectionStart ?? inp.value.length;
  const end = inp.selectionEnd ?? inp.value.length;
  inp.value = inp.value.slice(0, start) + token + inp.value.slice(end);
  inp.focus();
  inp.setSelectionRange(start + token.length, start + token.length);
  updateToolModalPreview();
}

function updateToolModalPreview() {
  const kind = document.getElementById('tiKind')?.value || 'web';
  const prev = document.getElementById('tiLivePreview');
  const raw = document.getElementById('tiTarget')?.value || '';
  const cl = document.getElementById('tiClient')?.value || '';
  if (!prev) return;
  if (kind === 'command' && raw.trim()) {
    prev.textContent = `Preview: ${renderToolTemplate(raw, cl)}`;
    prev.hidden = false;
  } else {
    prev.hidden = true;
  }
}

function saveToolItem() {
  ensureToolsAiArrays();
  const id = document.getElementById('tiId').value.trim();
  const name = document.getElementById('tiName').value.trim().slice(0, 100);
  const kind = ['web', 'command', 'local'].includes(document.getElementById('tiKind').value) ? document.getElementById('tiKind').value : 'web';
  const category = (document.getElementById('tiCategory').value.trim() || 'General').slice(0, 40);
  const clientSlug = document.getElementById('tiClient').value.trim();
  const target = document.getElementById('tiTarget').value.trim().slice(0, 1000);
  const description = document.getElementById('tiDescription').value.trim().slice(0, 240);
  const pinned = Boolean(document.getElementById('tiPinned').checked);

  const alertBox = document.getElementById('tiSecretAlert');
  if (alertBox) { alertBox.hidden = true; alertBox.textContent = ''; }

  if (!name) { toast('Enter a tool or command name'); return; }
  if (!target) { toast('Enter a URL, command template, or local path'); return; }

  // Strict Secret Guard refusal across all fields
  if (!assertNoSecrets({ Name: name, Category: category, Target: target, Description: description }, 'tool entry', { alertElId: 'tiSecretAlert' })) {
    return;
  }

  if (kind === 'web' && !safeHttpUrl(target)) {
    if (alertBox) {
      alertBox.textContent = 'Web App URLs must start with http:// or https://.';
      alertBox.hidden = false;
    }
    return;
  }
  if (kind === 'local' && !safeLocalShortcutUri(target) && !isLikelyLocalPath(target)) {
    if (alertBox) {
      alertBox.textContent = 'Use an allowed app URI (vscode://, cursor://, slack://, figma://, notion://, obsidian://, linear://, mailto:) or a local path starting with /, ~/, or C:\\.';
      alertBox.hidden = false;
    }
    return;
  }

  const now = new Date().toISOString();
  if (id) {
    const existing = STORE.tools.find((t) => t.id === id);
    if (existing) {
      const snap = JSON.parse(JSON.stringify(existing));
      Object.assign(existing, { name, kind, category, clientSlug, target, description, pinned, updatedAt: now });
      pushUndo(`Edit tool "${name}"`, () => {
        const i = STORE.tools.findIndex((x) => x.id === snap.id);
        if (i >= 0) STORE.tools[i] = snap;
        persistLocal({ triggerAutoSync: false });
        renderAllUI();
      });
    }
  } else {
    const maxOrd = STORE.tools.reduce((m, t) => Math.max(m, t.order ?? 0), -1);
    const created = {
      id: `tool-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 5)}`,
      name, kind, category, clientSlug, target, description, pinned,
      order: maxOrd + 1, createdAt: now, updatedAt: now,
    };
    STORE.tools.push(created);
    pushUndo(`Add tool "${name}"`, () => {
      STORE.tools = STORE.tools.filter((x) => x.id !== created.id);
      persistLocal({ triggerAutoSync: false });
      renderAllUI();
    });
  }

  closeModal('toolItemOverlay');
  persistLocal({ triggerAutoSync: false });
  renderAllUI();
  toast(id ? `Updated "${name}"` : `Added "${name}"`, { undo: true });
}

function togglePinTool(id) {
  const t = (STORE?.tools || []).find((x) => x.id === id);
  if (!t) return;
  t.pinned = !t.pinned;
  persistLocal({ triggerAutoSync: false });
  renderToolsView();
}

function deleteToolItem(id) {
  const t = (STORE?.tools || []).find((x) => x.id === id);
  if (!t) return;
  const snap = JSON.parse(JSON.stringify(t));
  STORE.tools = STORE.tools.filter((x) => x.id !== id);
  persistLocal({ triggerAutoSync: false });
  pushUndo(`Remove tool "${snap.name}"`, () => {
    STORE.tools.push(snap);
    persistLocal({ triggerAutoSync: false });
    renderAllUI();
  });
  renderAllUI();
  toast(`Removed "${snap.name}"`, { undo: true });
}

function copyPlainText(text, successMsg = 'Copied') {
  if (!navigator.clipboard) { toast('Clipboard unavailable'); return; }
  navigator.clipboard.writeText(String(text || '')).then(() => toast(successMsg)).catch(() => toast('Could not copy'));
}

function copyToolCommand(id) {
  const t = (STORE?.tools || []).find((x) => x.id === id);
  if (!t) return;
  copyPlainText(renderToolTemplate(t.target, t.clientSlug || activeClient), `Copied "${t.name}"`);
}

function copyToolPath(id) {
  const t = (STORE?.tools || []).find((x) => x.id === id);
  if (!t) return;
  copyPlainText(t.target, `Copied path for "${t.name}"`);
}

function onToolDragStart(ev, id) {
  draggedToolId = id;
  ev.currentTarget?.classList.add('dragging');
  try { ev.dataTransfer.setData('text/plain', id); } catch {}
}

function onToolDrop(ev, targetId) {
  ev.preventDefault();
  const srcId = draggedToolId || ev.dataTransfer?.getData('text/plain');
  draggedToolId = null;
  if (!srcId || srcId === targetId) return;
  const sorted = [...STORE.tools].sort((a, b) => (a.order ?? 0) - (b.order ?? 0));
  const srcIdx = sorted.findIndex((t) => t.id === srcId);
  const tgtIdx = sorted.findIndex((t) => t.id === targetId);
  if (srcIdx < 0 || tgtIdx < 0) return;
  const [moved] = sorted.splice(srcIdx, 1);
  sorted.splice(tgtIdx, 0, moved);
  sorted.forEach((t, i) => { t.order = i; });
  persistLocal({ triggerAutoSync: false });
  renderToolsView();
}

// ================================================================
// TRANSPARENT APPROVAL-FIRST AI DASHBOARD ASSISTANT
// (Strictly Tasks Only · Local Save Only · NEVER Auto-Syncs Sheets)
// ================================================================

let aiDrawerOpen = false;
let aiDrawerTab = 'assistant';
let activeAiRun = null;
let aiEditingActionId = null;
let aiIsPlanning = false;

function toggleAiDrawer() {
  if (!isModuleEnabled('assistant')) {
    toast('AI Assistant is disabled in Settings → Workspace Modules.');
    return;
  }
  if (aiDrawerOpen) closeAiDrawer();
  else openAiDrawer();
}

function openAiDrawer() {
  if (isAppLocked || !isModuleEnabled('assistant')) return;
  ensureToolsAiArrays();
  aiDrawerOpen = true;
  const drawer = document.getElementById('aiDrawer');
  const backdrop = document.getElementById('aiDrawerBackdrop');
  if (backdrop) backdrop.hidden = false;
  if (drawer) {
    drawer.hidden = false;
    requestAnimationFrame(() => drawer.classList.add('open'));
  }
  document.getElementById('aiFab')?.setAttribute('aria-expanded', 'true');
  document.getElementById('btnAiAssistant')?.setAttribute('aria-expanded', 'true');

  const scopeSel = document.getElementById('aiScopeSel');
  if (scopeSel) {
    const activeOpt = scopeSel.querySelector('option[value="active"]');
    if (activeOpt) {
      activeOpt.textContent = activeClient !== 'all' ? `Current client (${activeClient})` : 'All clients (active)';
    }
  }
  renderAiDrawer();
  setTimeout(() => document.getElementById('aiPromptInput')?.focus(), 120);
}

function closeAiDrawer() {
  aiDrawerOpen = false;
  const drawer = document.getElementById('aiDrawer');
  const backdrop = document.getElementById('aiDrawerBackdrop');
  if (drawer) {
    drawer.classList.remove('open');
    setTimeout(() => { if (!aiDrawerOpen && drawer) drawer.hidden = true; }, 180);
  }
  if (backdrop) backdrop.hidden = true;
  document.getElementById('aiFab')?.setAttribute('aria-expanded', 'false');
  document.getElementById('btnAiAssistant')?.setAttribute('aria-expanded', 'false');
}

function switchAiDrawerTab(tab) {
  aiDrawerTab = tab === 'history' ? 'history' : 'assistant';
  document.getElementById('aiTabAssistant')?.classList.toggle('active', aiDrawerTab === 'assistant');
  document.getElementById('aiTabAssistant')?.setAttribute('aria-selected', aiDrawerTab === 'assistant' ? 'true' : 'false');
  document.getElementById('aiTabHistory')?.classList.toggle('active', aiDrawerTab === 'history');
  document.getElementById('aiTabHistory')?.setAttribute('aria-selected', aiDrawerTab === 'history' ? 'true' : 'false');
  const comp = document.getElementById('aiComposer');
  if (comp) comp.hidden = aiDrawerTab !== 'assistant';
  renderAiDrawer();
}

function clearAiSecretAlert() {
  const el = document.getElementById('aiSecretAlert');
  if (el) { el.hidden = true; el.textContent = ''; }
}

function buildSafeAiSnapshot(scope) {
  const useActive = scope === 'active' && activeClient !== 'all';
  const statuses = getAllStatusOptions().map((o) => ({ id: o.value, label: o.label }));
  const clients = clientNames()
    .filter((slug) => !useActive || slug === activeClient)
    .map((slug) => ({ slug }));
  // Strictly task metadata only — NEVER Tools, Custom Commands, Docs, Assets, Emails, or Secrets
  const tasks = (STORE?.tasks || [])
    .filter((t) => !useActive || t.client === activeClient)
    .slice(0, 120)
    .map((t) => ({
      id: t.id,
      client: t.client,
      title: String(t.title || '').slice(0, 180),
      status: t.status || 'queue',
      priority: t.priority || 'normal',
      due: t.due || '',
      blocker: String(t.blocker || '').slice(0, 180),
      notes: String(t.notes || '').slice(0, 240),
      subtaskCount: Array.isArray(t.subtasks) ? t.subtasks.length : 0,
    }));
  return { statuses, clients, tasks };
}

function useAiStarterPrompt(promptText) {
  const inp = document.getElementById('aiPromptInput');
  if (!inp) return;
  inp.value = promptText;
  inp.focus();
  clearAiSecretAlert();
}

function saveAiRunToHistory(runObj) {
  ensureToolsAiArrays();
  const clean = JSON.parse(JSON.stringify(runObj));
  delete clean.undoTasksSnapshot;
  const idx = STORE.aiRuns.findIndex((r) => r.id === clean.id);
  if (idx >= 0) STORE.aiRuns[idx] = clean;
  else STORE.aiRuns.unshift(clean);
  if (STORE.aiRuns.length > 25) STORE.aiRuns.length = 25;
  // History is strictly local only
  persistLocal({ triggerAutoSync: false });
  const countEl = document.getElementById('aiHistoryCount');
  if (countEl) countEl.textContent = String(STORE.aiRuns.length);
}

async function submitAiAssistantPrompt(retryPrompt = null) {
  if (aiIsPlanning) return;
  const inp = document.getElementById('aiPromptInput');
  const prompt = String(retryPrompt !== null ? retryPrompt : (inp?.value || '')).trim();
  clearAiSecretAlert();
  if (!prompt) { toast('Enter a task request for the assistant'); return; }

  // Client-side Secret Guard blocks BEFORE calling server or Gemini
  if (!assertNoSecrets({ Prompt: prompt }, 'AI prompt', { alertElId: 'aiSecretAlert', silent: true })) {
    toast('Blocked by Secret Guard — remove token before sending');
    return;
  }

  const scope = document.getElementById('aiScopeSel')?.value === 'active' ? 'active' : 'all';
  const snapshot = buildSafeAiSnapshot(scope);
  aiDrawerTab = 'assistant';
  aiIsPlanning = true;
  aiEditingActionId = null;

  activeAiRun = {
    id: `plan-${Date.now().toString(36)}`,
    createdAt: new Date().toISOString(),
    prompt,
    scope,
    activeClient: scope === 'active' ? activeClient : 'all',
    status: 'planning',
    reply: '',
    error: '',
    errorCode: '',
    savedLocallyOnly: true,
    steps: [],
    proposedActions: [],
    blockedIntents: [],
  };
  renderAiDrawer();

  try {
    const resp = await fetch('/api/assistant/plan', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ prompt, scope, activeClient: activeClient !== 'all' ? activeClient : '', snapshot }),
    });
    const data = await resp.json().catch(() => ({}));
    if (!resp.ok) {
      if (data.code === 'SECRET_BLOCKED') {
        const box = document.getElementById('aiSecretAlert');
        if (box) { box.textContent = data.error; box.hidden = false; }
      }
      activeAiRun.status = 'error';
      activeAiRun.error = data.error || `Request failed (${resp.status})`;
      activeAiRun.errorCode = data.code || '';
      activeAiRun.steps = [{
        id: `${activeAiRun.id}-err`,
        order: 1,
        kind: 'error',
        title: data.code === 'SECRET_BLOCKED' ? 'Refused by Secret Guard' : (data.code === 'AI_NOT_CONFIGURED' ? 'AI key not configured' : 'Assistant request failed'),
        summary: activeAiRun.error,
        status: 'failed',
      }];
      if (data.code !== 'SECRET_BLOCKED') saveAiRunToHistory(activeAiRun);
      return;
    }

    activeAiRun = {
      ...activeAiRun,
      id: data.runId || activeAiRun.id,
      reply: data.reply || '',
      steps: Array.isArray(data.steps) ? data.steps : [],
      proposedActions: Array.isArray(data.proposedActions) ? data.proposedActions : [],
      blockedIntents: Array.isArray(data.blockedIntents) ? data.blockedIntents : [],
      savedLocallyOnly: true,
      status: (data.proposedActions || []).some((a) => a.validation === 'valid')
        ? 'awaiting_approval'
        : ((data.blockedIntents || []).length > 0 ? 'blocked' : 'completed'),
    };
    if (inp && retryPrompt === null) inp.value = '';
    saveAiRunToHistory(activeAiRun);
  } catch (err) {
    activeAiRun.status = 'error';
    activeAiRun.error = err?.message || 'Network error while reaching the planning service.';
    activeAiRun.steps = [{
      id: `${activeAiRun.id}-err`,
      order: 1,
      kind: 'error',
      title: 'Network error',
      summary: activeAiRun.error,
      status: 'failed',
    }];
  } finally {
    aiIsPlanning = false;
    renderAiDrawer();
  }
}

function setAiActionDecision(actionId, decision) {
  if (!activeAiRun) return;
  const act = (activeAiRun.proposedActions || []).find((a) => a.id === actionId);
  if (!act || act.validation !== 'valid') return;
  if (act.decision === 'applied') return;
  act.decision = decision;
  const step = (activeAiRun.steps || []).find((s) => s.actionId === actionId);
  if (step) step.status = decision === 'approved' ? 'done' : (decision === 'skipped' ? 'skipped' : 'pending');
  saveAiRunToHistory(activeAiRun);
  renderAiDrawer();
}

function toggleAiActionEdit(actionId) {
  aiEditingActionId = aiEditingActionId === actionId ? null : actionId;
  renderAiDrawer();
}

function saveAiActionEdit(actionId) {
  if (!activeAiRun) return;
  const act = (activeAiRun.proposedActions || []).find((a) => a.id === actionId);
  if (!act || act.decision === 'applied') return;
  const titleEl = document.getElementById(`aie-title-${actionId}`);
  const statusEl = document.getElementById(`aie-status-${actionId}`);
  const priEl = document.getElementById(`aie-pri-${actionId}`);
  const dueEl = document.getElementById(`aie-due-${actionId}`);

  const candidateTitle = titleEl ? titleEl.value.trim() : act.payload.title;
  if (!assertNoSecrets({ Title: candidateTitle || '' }, 'task proposal')) return;

  const statusMap = new Map(getAllStatusOptions().map((o) => [o.value, o.label]));
  if (titleEl && candidateTitle) {
    act.payload.title = candidateTitle;
    act.taskLabel = candidateTitle;
    const ch = act.changes.find((c) => c.field === 'title');
    if (ch) ch.after = candidateTitle;
    else act.changes.push({ field: 'title', label: 'Title', before: '—', after: candidateTitle });
  }
  if (statusEl && statusEl.value) {
    act.payload.status = statusEl.value;
    const ch = act.changes.find((c) => c.field === 'status');
    if (ch) ch.after = statusMap.get(statusEl.value) || statusEl.value;
    else act.changes.push({ field: 'status', label: 'Column', before: '—', after: statusMap.get(statusEl.value) || statusEl.value });
  }
  if (priEl && priEl.value) {
    act.payload.priority = priEl.value;
    const ch = act.changes.find((c) => c.field === 'priority');
    if (ch) ch.after = priEl.value;
    else act.changes.push({ field: 'priority', label: 'Priority', before: '—', after: priEl.value });
  }
  if (dueEl) {
    act.payload.due = dueEl.value || '';
    const ch = act.changes.find((c) => c.field === 'due');
    if (ch) ch.after = dueEl.value || '—';
    else if (dueEl.value) act.changes.push({ field: 'due', label: 'Due', before: '—', after: dueEl.value });
  }
  act.validation = 'valid';
  act.validationError = '';
  aiEditingActionId = null;
  saveAiRunToHistory(activeAiRun);
  renderAiDrawer();
  toast('Proposal updated');
}

function approveAndApplyAiActions(onlyApproved = false) {
  if (!activeAiRun || activeAiRun.status === 'planning') return;
  const targets = (activeAiRun.proposedActions || []).filter((a) =>
    a.validation === 'valid' &&
    a.decision !== 'applied' &&
    (onlyApproved ? a.decision === 'approved' : (a.decision === 'pending' || a.decision === 'approved'))
  );
  if (!targets.length) { toast('No valid actions selected to apply'); return; }

  // Belt-and-suspenders Secret Guard check before mutating STORE
  for (const act of targets) {
    if (!assertNoSecrets(act.payload, 'approved task action')) return;
  }

  const prevTasksSnapshot = JSON.parse(JSON.stringify(STORE.tasks || []));
  const now = new Date().toISOString();
  let appliedCount = 0;
  let failedCount = 0;
  const aiStatusChanges = [];
  const runId = activeAiRun.id;

  for (const act of targets) {
    try {
      if (act.tool === 'create_task') {
        const p = act.payload;
        const createdId = nextTaskId();
        const createdTitle = String(p.title || '').trim();
        const createdClient = sanitizeSlug(p.client || (activeClient !== 'all' ? activeClient : 'general')) || 'general';
        const createdStatus = p.status || 'queue';
        const newTask = {
          id: createdId,
          title: createdTitle,
          client: createdClient,
          status: createdStatus,
          priority: p.priority || 'normal',
          due: p.due || todayStr(),
          blocker: null,
          notes: String(p.notes || ''),
          created: now,
          started: createdStatus === 'progress' ? now : null,
          done: createdStatus === 'done' ? now : null,
          updatedAt: now,
        };
        recordTaskActorEvent(newTask, {
          actor: 'assistant',
          action: 'Task created by AI',
          detail: `Created in ${statusLabel(createdStatus)} (${newTask.priority} priority)`,
          fromStatus: null,
          toStatus: createdStatus,
          runId,
        });
        STORE.tasks.push(newTask);
        logActivity('task', `AI created "${createdTitle}" in ${statusLabel(createdStatus)}`, createdClient, {
          actor: 'assistant',
          taskId: createdId,
          toStatus: createdStatus,
          actionKind: 'create_task',
          runId,
        });
        aiStatusChanges.push({
          taskId: createdId,
          taskTitle: createdTitle,
          client: createdClient,
          action: 'create_task',
          fromStatus: null,
          fromLabel: 'New',
          toStatus: createdStatus,
          toLabel: statusLabel(createdStatus),
          reason: act.reason || activeAiRun.prompt || 'Approved AI task creation',
        });
        act.decision = 'applied';
        appliedCount++;
      } else {
        const t = findTask(act.taskId || act.payload?.taskId);
        if (!t) throw new Error('Task no longer exists');
        const prevStatus = t.status;
        if (act.tool === 'move_task') {
          const nextStatus = act.payload.status;
          t.status = nextStatus;
          t.blocker = nextStatus === 'blocked' ? (act.payload.blocker || t.blocker || 'Blocked') : null;
          if ((t.status === 'progress' || t.status === 'review' || t.status === 'blocked') && !t.started) t.started = now;
          if (t.status === 'done') { if (!t.done) t.done = now; } else t.done = '';
          recordTaskActorEvent(t, {
            actor: 'assistant',
            action: 'Status changed by AI',
            detail: `${statusLabel(prevStatus)} → ${statusLabel(nextStatus)}${t.blocker ? ` (${t.blocker})` : ''}`,
            fromStatus: prevStatus,
            toStatus: nextStatus,
            runId,
          });
          logActivity('task', `AI moved "${t.title}": ${statusLabel(prevStatus)} → ${statusLabel(nextStatus)}`, t.client, {
            actor: 'assistant',
            taskId: t.id,
            fromStatus: prevStatus,
            toStatus: nextStatus,
            actionKind: 'move_task',
            runId,
          });
          if (prevStatus !== nextStatus) {
            aiStatusChanges.push({
              taskId: t.id,
              taskTitle: t.title,
              client: t.client,
              action: 'move_task',
              fromStatus: prevStatus,
              fromLabel: statusLabel(prevStatus),
              toStatus: nextStatus,
              toLabel: statusLabel(nextStatus),
              reason: act.reason || activeAiRun.prompt || 'Approved AI status update',
            });
          }
        } else if (act.tool === 'set_task_priority') {
          const prevPri = t.priority || 'normal';
          t.priority = act.payload.priority;
          recordTaskActorEvent(t, {
            actor: 'assistant',
            action: 'Priority updated by AI',
            detail: `${prevPri} → ${t.priority}`,
            runId,
          });
          logActivity('task', `AI set priority of "${t.title}": ${prevPri} → ${t.priority}`, t.client, {
            actor: 'assistant',
            taskId: t.id,
            actionKind: 'set_task_priority',
            runId,
          });
        } else if (act.tool === 'edit_task') {
          const changedFields = [];
          if (act.payload.title !== undefined && act.payload.title !== t.title) { t.title = act.payload.title; changedFields.push('title'); }
          if (act.payload.notes !== undefined && act.payload.notes !== t.notes) { t.notes = act.payload.notes; changedFields.push('notes'); }
          if (act.payload.due !== undefined && act.payload.due !== t.due) { t.due = act.payload.due; changedFields.push('due date'); }
          if (act.payload.blocker !== undefined) { t.blocker = act.payload.blocker || null; changedFields.push('blocker'); }
          recordTaskActorEvent(t, {
            actor: 'assistant',
            action: 'Task edited by AI',
            detail: changedFields.length ? `Updated ${changedFields.join(', ')}` : 'Updated details',
            runId,
          });
          logActivity('task', `AI edited "${t.title}"${changedFields.length ? ` (${changedFields.join(', ')})` : ''}`, t.client, {
            actor: 'assistant',
            taskId: t.id,
            actionKind: 'edit_task',
            runId,
          });
        }
        t.updatedAt = now;
        act.decision = 'applied';
        appliedCount++;
      }
      const st = (activeAiRun.steps || []).find((s) => s.actionId === act.id);
      if (st) { st.status = 'applied'; st.summary = 'Applied locally (Sheets sync skipped)'; }
    } catch (err) {
      act.decision = 'failed';
      act.validationError = err?.message || 'Could not apply';
      const st = (activeAiRun.steps || []).find((s) => s.actionId === act.id);
      if (st) { st.status = 'failed'; st.summary = act.validationError; }
      failedCount++;
    }
  }

  let generatedReport = null;
  if (aiStatusChanges.length > 0) {
    generatedReport = generateAiStatusChangeReport(activeAiRun, aiStatusChanges);
  }

  activeAiRun.undoTasksSnapshot = prevTasksSnapshot;
  activeAiRun.status = failedCount > 0 && appliedCount > 0 ? 'partially_applied' : (appliedCount > 0 ? 'completed' : 'error');
  activeAiRun.steps.push({
    id: `${activeAiRun.id}-exec-${Date.now().toString(36)}`,
    order: activeAiRun.steps.length + 1,
    kind: 'execution',
    title: `Applied ${appliedCount} task change(s)${failedCount ? ` · ${failedCount} failed` : ''}`,
    summary: generatedReport
      ? `Saved locally with AI badges & auto-generated status-change report (${aiStatusChanges.length} change${aiStatusChanges.length === 1 ? '' : 's'}). Sheets sync skipped.`
      : 'Saved locally with AI badges. Automatic Google Sheets sync was intentionally skipped — click Sync to Sheets manually whenever you are ready.',
    status: appliedCount > 0 ? 'applied' : 'failed',
  });

  if (generatedReport) {
    logActivity('report', `Auto-generated AI status-change report (${aiStatusChanges.length} transition${aiStatusChanges.length === 1 ? '' : 's'})`, activeAiRun.activeClient || 'all', {
      actor: 'assistant',
      actionKind: 'status_report',
      runId,
    });
  }

  // HARD BOUNDARY: AI runs ALWAYS pass triggerAutoSync: false!
  persistLocal({ triggerAutoSync: false });
  pushUndo(`AI Run (${appliedCount} task update${appliedCount === 1 ? '' : 's'})`, () => {
    STORE.tasks = prevTasksSnapshot;
    if (activeAiRun) activeAiRun.status = 'undone';
    logActivity('task', `Human undid AI Assistant run (${appliedCount} change${appliedCount === 1 ? '' : 's'})`, activeAiRun?.activeClient || 'all', { actor: 'human' });
    persistLocal({ triggerAutoSync: false });
    renderAllUI();
    if (aiDrawerOpen) renderAiDrawer();
  });

  saveAiRunToHistory(activeAiRun);
  renderAllUI();
  renderAiDrawer();
  if (currentView === 'updates') renderUpdates();
  toast(
    generatedReport
      ? `AI applied ${appliedCount} update(s) & generated status report in Updates & Reports`
      : `Applied ${appliedCount} locally with AI badges — sync Sheets manually when ready`,
    { undo: true }
  );
}

function rejectAllAiActions() {
  if (!activeAiRun) return;
  (activeAiRun.proposedActions || []).forEach((act) => {
    if (act.decision === 'pending' || act.decision === 'approved') {
      act.decision = 'rejected';
      const st = (activeAiRun.steps || []).find((s) => s.actionId === act.id);
      if (st) { st.status = 'rejected'; st.summary = 'Rejected by user — no data changed'; }
    }
  });
  activeAiRun.status = 'rejected';
  saveAiRunToHistory(activeAiRun);
  renderAiDrawer();
  toast('Proposals rejected — no tasks changed');
}

function undoActiveAiRun() {
  if (!activeAiRun?.undoTasksSnapshot) {
    undoLastAction();
    return;
  }
  STORE.tasks = JSON.parse(JSON.stringify(activeAiRun.undoTasksSnapshot));
  activeAiRun.undoTasksSnapshot = null;
  activeAiRun.status = 'undone';
  activeAiRun.steps.push({
    id: `${activeAiRun.id}-undo`,
    order: activeAiRun.steps.length + 1,
    kind: 'execution',
    title: 'Run undone',
    summary: 'Restored tasks to the exact snapshot before this assistant run (local only).',
    status: 'done',
  });
  logActivity('task', 'Undid AI Assistant run and restored previous task snapshot', activeAiRun.activeClient || 'all', { actor: 'human', runId: activeAiRun.id });
  persistLocal({ triggerAutoSync: false });
  saveAiRunToHistory(activeAiRun);
  renderAllUI();
  renderAiDrawer();
  toast('AI run undone');
}

function openAiHistoryRun(runId) {
  ensureToolsAiArrays();
  const found = STORE.aiRuns.find((r) => r.id === runId);
  if (!found) return;
  activeAiRun = JSON.parse(JSON.stringify(found));
  switchAiDrawerTab('assistant');
}

function clearAiHistory() {
  ensureToolsAiArrays();
  STORE.aiRuns = [];
  persistLocal({ triggerAutoSync: false });
  renderAiDrawer();
  toast('Assistant run history cleared');
}

function renderAiDrawer() {
  ensureToolsAiArrays();
  const countEl = document.getElementById('aiHistoryCount');
  if (countEl) countEl.textContent = String(STORE.aiRuns.length);
  const body = document.getElementById('aiDrawerBody');
  const bar = document.getElementById('aiApprovalBar');
  if (!body || !bar) return;

  if (aiDrawerTab === 'history') {
    bar.hidden = true;
    const runs = STORE.aiRuns;
    body.innerHTML = runs.length === 0
      ? `<div class="ai-empty"><div class="ai-empty-title">No assistant runs yet</div><p>Your task plans, step timelines, and guardrail blocks will appear here for auditing.</p></div>`
      : `
        <div class="ai-hist-head">
          <span class="mono">${runs.length} run(s) saved locally</span>
          <button type="button" class="dv-btn" onclick="clearAiHistory()">Clear History</button>
        </div>
        <div class="ai-hist-list">
          ${runs.map((r) => `
            <button type="button" class="ai-hist-item" onclick="openAiHistoryRun('${esc(r.id)}')">
              <div class="ai-hist-top">
                <span class="ai-status-badge st-${esc(r.status || 'done')}">${esc(String(r.status || 'done').replace(/_/g, ' '))}</span>
                <span class="ai-hist-time mono">${esc(relTime(r.createdAt))}</span>
              </div>
              <div class="ai-hist-prompt">${esc(r.prompt || '')}</div>
              <div class="ai-hist-meta mono">${(r.proposedActions || []).length} proposal(s) · ${(r.blockedIntents || []).length} blocked</div>
            </button>
          `).join('')}
        </div>
      `;
    return;
  }

  if (!activeAiRun) {
    bar.hidden = true;
    const clLabel = activeClient !== 'all' ? activeClient : 'acme-solar';
    body.innerHTML = `
      <div class="ai-empty">
        <div class="ai-empty-title">Transparent Task Assistant</div>
        <p>Describe what you want organized—or ask how any feature works. I have built-in access to the complete <b>Help Guide</b> and safe task metadata, show every reasoning step, and wait for your approval before editing tasks.</p>
        <div class="ai-starter-list">
          <button type="button" class="ai-starter-btn" onclick="useAiStarterPrompt('Create 2 launch QA tasks for ${esc(clLabel)} due this Friday with high priority')">+ Create 2 launch QA tasks</button>
          <button type="button" class="ai-starter-btn" onclick="useAiStarterPrompt('Review my current tasks and suggest which ones should be prioritized urgent')">↑ Recommend urgent priorities</button>
          <button type="button" class="ai-starter-btn" onclick="useAiStarterPrompt('How do I check client status and revert local Git changes safely?')">? How to check status &amp; Git revert</button>
          <button type="button" class="ai-starter-btn" onclick="useAiStarterPrompt('Explain how the CMS Bulk Editor works and why drafts are protected')">? How CMS Bulk Editor works</button>
        </div>
      </div>
    `;
    return;
  }

  const run = activeAiRun;
  if (run.status === 'planning') {
    bar.hidden = true;
    body.innerHTML = `
      <div class="ai-run-prompt-card">
        <div class="ai-run-label">REQUEST</div>
        <div class="ai-run-prompt-text">${esc(run.prompt)}</div>
      </div>
      <div class="ai-skeleton-stack">
        <div class="ai-skel-row"></div>
        <div class="ai-skel-row tall"></div>
        <div class="ai-skel-row"></div>
      </div>
    `;
    return;
  }

  const actMap = new Map((run.proposedActions || []).map((a) => [a.id, a]));
  const statusOpts = getAllStatusOptions();

  const stepsHtml = (run.steps || []).map((step, idx) => {
    const act = step.actionId ? actMap.get(step.actionId) : null;
    const isEditing = act && aiEditingActionId === act.id;
    let bodyHtml = '';

    if (step.kind === 'reasoning') {
      bodyHtml = `
        <details class="ai-thought-details" open>
          <summary>View reasoning summary</summary>
          <div class="ai-thought-body">${esc(step.summary || '')}</div>
        </details>
      `;
    } else if (step.kind === 'proposal' && act) {
      const verbCls = { create_task: 'av-create', edit_task: 'av-edit', move_task: 'av-move', set_task_priority: 'av-pri' }[act.tool] || 'av-edit';
      const verbLbl = { create_task: 'CREATE', edit_task: 'EDIT', move_task: 'MOVE', set_task_priority: 'PRIORITY' }[act.tool] || act.tool;
      bodyHtml = `
        <div class="ai-proposal-card">
          <div class="ai-prop-head">
            <span class="ai-verb-badge ${verbCls}">${esc(verbLbl)}</span>
            <span class="ai-val-badge ${act.validation === 'valid' ? 'ok' : 'bad'}">${act.validation === 'valid' ? 'Ready' : 'Invalid'}</span>
            <span class="ai-dec-badge dec-${esc(act.decision)}">${esc(act.decision)}</span>
          </div>
          ${act.validationError ? `<div class="ai-prop-err">${esc(act.validationError)}</div>` : ''}
          ${act.changes.length ? `
            <div class="ai-diff-table">
              ${act.changes.map((c) => `
                <div class="ai-diff-row">
                  <span class="ai-diff-field">${esc(c.label)}</span>
                  <span class="ai-diff-before mono">${esc(String(c.before || '—'))}</span>
                  <span class="ai-diff-arrow">→</span>
                  <span class="ai-diff-after mono">${esc(String(c.after || '—'))}</span>
                </div>
              `).join('')}
            </div>
          ` : ''}
          ${isEditing ? `
            <div class="ai-inline-edit">
              ${act.tool === 'create_task' || act.tool === 'edit_task' ? `<input type="text" id="aie-title-${esc(act.id)}" value="${esc(act.payload.title || act.taskLabel)}" placeholder="Task title">` : ''}
              <div class="ai-inline-edit-row">
                ${act.tool === 'create_task' || act.tool === 'move_task' ? `
                  <select id="aie-status-${esc(act.id)}">${statusOpts.map((o) => `<option value="${esc(o.value)}" ${act.payload.status === o.value ? 'selected' : ''}>${esc(o.label)}</option>`).join('')}</select>
                ` : ''}
                ${act.tool === 'create_task' || act.tool === 'set_task_priority' ? `
                  <select id="aie-pri-${esc(act.id)}">${['low', 'normal', 'high', 'urgent'].map((p) => `<option value="${p}" ${(act.payload.priority || 'normal') === p ? 'selected' : ''}>${p}</option>`).join('')}</select>
                ` : ''}
                ${act.tool === 'create_task' || act.tool === 'edit_task' ? `<input type="date" id="aie-due-${esc(act.id)}" value="${esc(act.payload.due || '')}">` : ''}
              </div>
              <div class="ai-inline-edit-actions">
                <button type="button" class="dv-btn" onclick="toggleAiActionEdit('${esc(act.id)}')">Cancel</button>
                <button type="button" class="dv-btn primary" onclick="saveAiActionEdit('${esc(act.id)}')">Save Edit</button>
              </div>
            </div>
          ` : ''}
          ${act.validation === 'valid' && act.decision !== 'applied' ? `
            <div class="ai-prop-actions">
              <button type="button" class="dv-btn ${act.decision === 'approved' ? 'primary' : ''}" onclick="setAiActionDecision('${esc(act.id)}','approved')">${act.decision === 'approved' ? 'Approved' : 'Approve'}</button>
              <button type="button" class="dv-btn" onclick="toggleAiActionEdit('${esc(act.id)}')">Edit</button>
              <button type="button" class="dv-btn" onclick="setAiActionDecision('${esc(act.id)}','skipped')">Skip</button>
            </div>
          ` : ''}
        </div>
      `;
    } else {
      bodyHtml = `<div class="ai-step-summary">${esc(step.summary || '')}</div>`;
    }

    return `
      <div class="ai-step ai-step-${esc(step.kind)} st-${esc(step.status || 'done')}">
        <div class="ai-step-rail">
          <span class="ai-step-num mono">${idx + 1}</span>
        </div>
        <div class="ai-step-content">
          <div class="ai-step-head">
            <span class="ai-step-title">${esc(step.title || '')}</span>
            <span class="ai-step-pill pill-${esc(step.status || 'done')}">${esc(step.status || 'done')}</span>
          </div>
          ${bodyHtml}
        </div>
      </div>
    `;
  }).join('');

  body.innerHTML = `
    <div class="ai-run-prompt-card">
      <div class="ai-run-head-row">
        <span class="ai-run-label">RUN · ${esc(run.scope === 'active' ? (run.activeClient || 'active') : 'ALL CLIENTS')}</span>
        <div class="ai-run-head-btns">
          ${run.undoTasksSnapshot ? `<button type="button" class="dv-btn" onclick="undoActiveAiRun()">Undo Run</button>` : ''}
          <button type="button" class="dv-btn" onclick="activeAiRun=null;renderAiDrawer()">New</button>
        </div>
      </div>
      <div class="ai-run-prompt-text">${esc(run.prompt)}</div>
      ${run.status === 'error' ? `<button type="button" class="dv-btn primary" style="margin-top:8px" onclick="retryActiveAiRun()">Retry</button>` : ''}
    </div>
    ${run.reply ? `<div class="ai-reply-card">${esc(run.reply)}</div>` : ''}
    <div class="ai-timeline">${stepsHtml}</div>
  `;

  const actionable = (run.proposedActions || []).filter((a) => a.validation === 'valid' && (a.decision === 'pending' || a.decision === 'approved'));
  const approvedOnly = actionable.filter((a) => a.decision === 'approved');
  if (actionable.length > 0 && run.status !== 'completed' && run.status !== 'undone') {
    bar.hidden = false;
    bar.innerHTML = `
      <div class="ai-app-count mono">${actionable.length} ready · local save only</div>
      <div class="ai-app-btns">
        <button type="button" class="dv-btn" onclick="rejectAllAiActions()">Reject All</button>
        ${approvedOnly.length > 0 && approvedOnly.length < actionable.length
          ? `<button type="button" class="btn-save" onclick="approveAndApplyAiActions(true)">Apply Approved (${approvedOnly.length})</button>`
          : `<button type="button" class="btn-save" onclick="approveAndApplyAiActions(false)">Approve All (${actionable.length})</button>`}
      </div>
    `;
  } else {
    bar.hidden = true;
  }
}

function retryActiveAiRun() {
  if (!activeAiRun?.prompt) return;
  submitAiAssistantPrompt(activeAiRun.prompt);
}

// ================================================================
// GLOBAL ACTION HELP-TEXT TOOLTIP ENGINE (Every Clickable Item)
// ================================================================

const ACTION_HELP_MAP = {
  'approve': 'Approve this proposed task change for local application',
  'approved': 'Approved — ready to apply locally when you click Apply',
  'approve all': 'Apply all valid proposed task changes locally (skips Google Sheets sync)',
  'reject all': 'Reject all pending proposals without modifying any task',
  'skip': 'Skip this proposed change without modifying the task',
  'edit': 'Edit this item’s details before saving or applying',
  'save': 'Save your changes (checked by Secret Guard first)',
  'save edit': 'Update this proposal and recompute its before → after diff',
  'save tool': 'Save this tool, command, or shortcut (Secret Guard enforced)',
  'cancel': 'Close without saving changes',
  'close': 'Close this dialog or panel (shortcut: Esc)',
  'undo': 'Undo the most recent action (shortcut: Ctrl+Z)',
  'undo run': 'Restore all tasks to their state before this AI assistant run',
  'new': 'Start a fresh assistant prompt run',
  'retry': 'Retry the failed request with the same prompt',
  'plan': 'Send request to the approval-first AI task planner (local save only)',
  'rules': 'View app-wide Secret Guard refusal rules & AI boundaries',
  'security rules': 'View app-wide Secret Guard refusal rules & AI boundaries',
  'got it': 'Close the Security Rules summary',
  'clear history': 'Clear locally saved AI assistant run history',
  'open': 'Open this link in a new browser tab',
  'launch': 'Launch this allowlisted local desktop application shortcut',
  'copy': 'Copy this value to your clipboard',
  'copy command': 'Copy this command rendered with active client variables (never auto-executed)',
  'copy path': 'Copy this local folder or file path to your clipboard',
  'copy uri': 'Copy this desktop shortcut URI to your clipboard',
  'add': 'Add this new item',
  'add first tool': 'Add your first client portal, custom command, or local shortcut',
  '+ add tool / command': 'Attach a new web app, copy-only command, or local shortcut',
  'reset filters': 'Clear search and restore all filters',
  'select all': 'Select every currently visible task for bulk actions',
  'move': 'Move all selected tasks to the chosen status column',
  'set priority': 'Set the chosen priority on all selected tasks',
  'archive': 'Move selected item(s) to the Archive vault (recoverable)',
  'trash': 'Move item(s) to Trash with 30-day safety retention',
  'clear': 'Clear current task selection',
  'assistant': 'Open the approval-first AI Dashboard Assistant drawer (Alt+A)',
  'history': 'Browse past AI assistant runs, diffs, and guardrail blocks',
  'all': 'Show all items without type filtering',
  'web apps': 'Show only external web app and portal links',
  'commands': 'Show only copy-ready custom command templates',
  'local shortcuts': 'Show only local app URI shortcuts and folder paths',
  'overview': 'Show the workspace executive summary overview',
  'board': 'Show the Kanban Task Board view',
  'list': 'Show the grouped Task List view',
  'calendar': 'Show the Calendar view',
  'gantt': 'Show the Gantt timeline view',
  'table': 'Show the compact Table view',
  'docs': 'Open Docs & Client Assets',
  'tools': 'Open Tools & Commands center',
  'cli': 'Open HubSpot CLI helper',
  'emails': 'Open Email Activity inbox',
  'critical': 'Open Critical & Support alerts',
  'settings': 'Open Settings & Rules',
  'delete': 'Delete this item (recoverable via Undo or Trash)',
  'remove': 'Remove this item (Undo available)',
  'restore': 'Restore this item back to the active workspace',
  'duplicate': 'Create a duplicate copy of this item',
  'export': 'Export this content to a downloadable file',
  'start timer': 'Start tracking billable time on this task',
  'stop': 'Stop timer and log elapsed time to this task',
  'all clients': 'Show items across every client workspace',
  'global': 'Show items shared across all clients',
  'add task': 'Create a new task card (shortcut: N)',
  'add column': 'Add a custom status column to the board',
};

function resolveElementHelpText(el) {
  if (!el || el.nodeType !== 1) return '';
  const explicit = el.getAttribute('data-help') || el.getAttribute('data-help-orig') || el.getAttribute('title');
  if (explicit && explicit.trim()) return explicit.trim();

  const aria = el.getAttribute('aria-label');
  if (aria && aria.trim()) return aria.trim();

  const rawText = String(el.textContent || '')
    .replace(/\s+/g, ' ')
    .replace(/[↗×★☆✎⋮■+]/g, '')
    .trim()
    .toLowerCase();

  if (ACTION_HELP_MAP[rawText]) return ACTION_HELP_MAP[rawText];
  for (const key of Object.keys(ACTION_HELP_MAP)) {
    if (key.length >= 5 && rawText.startsWith(key)) return ACTION_HELP_MAP[key];
  }

  if (el.matches('a[href]')) {
    const label = String(el.textContent || '').replace(/\s+/g, ' ').trim();
    return label ? `Open "${label.slice(0, 60)}"` : 'Open this link';
  }
  if (el.dataset?.client) return `Filter workspace to client "${el.dataset.client}"`;
  if (el.dataset?.taskId) return 'Click to open task details, subtasks, timer & attached assets';
  if (el.dataset?.toolId) return 'Drag to reorder, or use buttons to open, copy, pin, or edit';
  if (el.matches('.card, .task-card')) return 'Click to open task details, drag to move between columns';
  if (el.matches('.subtask-row')) return 'Click to inspect/edit subtask, drag to reorder, or add a child';
  if (el.matches('.ai-starter-btn')) return 'Insert this starter prompt into the assistant composer';
  if (el.matches('.ai-hist-item')) return 'Open this saved assistant run to review its steps and diffs';
  if (el.matches('.chip, .client-chip')) return `Filter tasks to ${String(el.textContent || '').trim()}`;
  if (el.matches('.check-item, .check-item input')) return 'Toggle completion for this daily routine item';
  if (el.matches('select')) return 'Click to choose an option from this dropdown';
  if (el.matches('input[type="checkbox"], input[type="radio"]')) return 'Toggle this option on or off';
  if (el.matches('summary')) return 'Click to expand or collapse this section';

  const shortLbl = String(el.textContent || '').replace(/\s+/g, ' ').trim().slice(0, 56);
  if (shortLbl) return `Click to trigger: ${shortLbl}`;
  return '';
}

function initActionHelpTooltips() {
  if (document.body.dataset.helpTipsWired === '1') return;
  document.body.dataset.helpTipsWired = '1';

  const CLICKABLE_SEL = [
    'button',
    'a[href]',
    'select',
    'summary',
    'input[type="checkbox"]',
    'input[type="radio"]',
    '[role="button"]',
    '[role="tab"]',
    '[onclick]',
    '[data-help]',
    '.view-tab',
    '.nav-item',
    '.mv-tab',
    '.card',
    '.chip',
    '.ai-starter-btn',
    '.ai-hist-item',
    '.tool-icon-btn',
  ].join(',');

  let tipEl = document.getElementById('appHelpTip');
  if (!tipEl) {
    tipEl = document.createElement('div');
    tipEl.id = 'appHelpTip';
    tipEl.className = 'app-help-tip';
    tipEl.setAttribute('role', 'tooltip');
    tipEl.hidden = true;
    document.body.appendChild(tipEl);
  }

  let showTimer = null;
  let activeEl = null;

  const restoreTitle = (el) => {
    if (!el || el.nodeType !== 1) return;
    const orig = el.getAttribute('data-help-orig');
    if (orig !== null) {
      if (orig) el.setAttribute('title', orig);
      el.removeAttribute('data-help-orig');
    }
  };

  const hideTip = () => {
    clearTimeout(showTimer);
    showTimer = null;
    if (activeEl) {
      restoreTitle(activeEl);
      activeEl = null;
    }
    tipEl.hidden = true;
    tipEl.classList.remove('show');
  };

  const positionTip = (el) => {
    const rect = el.getBoundingClientRect();
    if (!rect.width && !rect.height) { hideTip(); return; }
    tipEl.hidden = false;
    const tipRect = tipEl.getBoundingClientRect();
    const pad = 8;
    let left = rect.left + rect.width / 2 - tipRect.width / 2;
    left = Math.max(pad, Math.min(left, window.innerWidth - tipRect.width - pad));
    let top = rect.bottom + 8;
    if (top + tipRect.height + pad > window.innerHeight) {
      top = Math.max(pad, rect.top - tipRect.height - 8);
    }
    tipEl.style.left = `${Math.round(left)}px`;
    tipEl.style.top = `${Math.round(top)}px`;
    tipEl.classList.add('show');
  };

  const scheduleShow = (el, delay = 180) => {
    if (!el || el === document.body) return;
    if (el.id === 'notifBellBtn' && typeof notifPopoverOpen !== 'undefined' && notifPopoverOpen) {
      hideTip();
      return;
    }
    if (el.hasAttribute('data-flyout') && document.getElementById('sidebar')?.classList.contains('sidebar-collapsed')) {
      hideTip();
      return;
    }
    const text = resolveElementHelpText(el);
    if (!text) { hideTip(); return; }

    if (activeEl && activeEl !== el) restoreTitle(activeEl);
    activeEl = el;
    // Temporarily move native title so browser tooltip doesn't duplicate our styled help tip
    if (el.hasAttribute('title') && !el.hasAttribute('data-help-orig')) {
      el.setAttribute('data-help-orig', el.getAttribute('title') || '');
      el.removeAttribute('title');
    }

    clearTimeout(showTimer);
    showTimer = setTimeout(() => {
      if (activeEl !== el || !document.body.contains(el)) return;
      tipEl.textContent = text;
      positionTip(el);
    }, delay);
  };

  document.addEventListener('pointerover', (e) => {
    const el = e.target?.closest?.(CLICKABLE_SEL);
    if (!el) { hideTip(); return; }
    if (el === activeEl) return;
    scheduleShow(el, 180);
  });

  document.addEventListener('pointerout', (e) => {
    if (!activeEl) return;
    const to = e.relatedTarget?.closest?.(CLICKABLE_SEL);
    if (to !== activeEl) hideTip();
  });

  document.addEventListener('focusin', (e) => {
    const el = e.target?.closest?.(CLICKABLE_SEL);
    if (el) scheduleShow(el, 120);
  });

  document.addEventListener('focusout', hideTip);
  document.addEventListener('pointerdown', hideTip, true);
  document.addEventListener('scroll', hideTip, true);
  document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') hideTip();
  });
}

// ================================================================
// INTERACTIVE DARK-MODE WATERFALL FLOWCHART & SPIDERWEB SYSTEM MAP
// Extensible Registry: call window.registerSystemFlowNode(nodeDef)
// whenever a new feature is added so it automatically joins the tree.
// ================================================================

const SYSTEM_FLOW_BASE_NODES = [
  {
    id: 'root', parent: null, category: 'core',
    title: 'HubSpot Client Commands Center',
    subtitle: 'Single-place agency command workspace',
    purpose: 'Centralize client tasks, subtasks, time logs, docs, assets, portals, CLI commands, and safe AI planning with full human oversight.',
    trigger: 'App boot (DOM load → auth check → workspace shell)',
    steps: ['Load local workspace store', 'Check Google sign-in or enter Local mode', 'Render sidebar, full-visibility header & active view', 'Activate Secret Guard, CTA Guard, Keyboard & Help Tooltip engines'],
    loops: ['State → Render → User Action → Guard → Persist → Re-render loop'],
    editOptions: ['All modules support inline/modal editing', 'Undo stack restores prior snapshot', 'Theme & Custom Styling live customization'],
    tech: ['HTML5', 'CSS3 Glass/Neon', 'Vanilla ES JS', 'Express.js', 'localStorage', 'SVG'],
    links: ['principles', 'auth-security', 'core-features', 'integrations', 'failure-flows'],
    onFail: 'Auth unavailable falls back to Local-only mode; corrupt storage resets safely to an empty workspace.',
    recovery: 'Toast explains fallback; user can continue working offline or restore an encrypted backup.',
    boundary: 'Single-user browser-first control center with server proxy only for external APIs.',
    jumpView: 'overview',
  },
  // --- BRANCH 1: Core Principles & Technologies ---
  {
    id: 'principles', parent: 'root', category: 'tech',
    title: 'Principles & Technologies',
    subtitle: 'Local-first · Transparent · Fast UX',
    purpose: 'Defines the engineering principles, runtime stack, safety loops, and ergonomics powering every screen.',
    trigger: 'Initialized automatically during boot sequence',
    steps: ['Initialize local state store', 'Attach global event guards', 'Sync light/dark theme tokens', 'Enable keyboard navigation & help tooltips'],
    loops: ['Continuous input → validation → persistence → UI update feedback loop'],
    editOptions: ['Custom Styling hue & font controls', 'Light / Dark theme switch', 'Keyboard shortcuts guide (?)'],
    tech: ['Vanilla JS SPA', 'Express 4 proxy', 'CSS Custom Properties', 'Tabular Monospace'],
    links: ['local-first', 'undo-loop'],
    onFail: 'Missing optional libraries degrade gracefully without crashing the main board.',
    recovery: 'Zero-dependency core keeps tasks, docs, and tools responsive offline.',
    boundary: 'No inline secrets, no raw HTML injection, no unguarded double-clicks.',
  },
  {
    id: 'tech-stack', parent: 'principles', category: 'tech',
    title: 'Tech Stack & Proxy',
    subtitle: 'Frontend SPA + Express API proxy',
    purpose: 'Clean separation between fast browser UI and server-side API proxies keeping keys private.',
    trigger: 'Dev server starts on port 3000',
    steps: ['Express serves static assets from /public', 'API routes (/api/gmail/*, /api/sheets/*, /api/calendar/*, /api/assistant/*) proxy external calls', 'Client exchanges JSON + Bearer token only when needed'],
    loops: ['Request → Validation → External API / Gemini → JSON response → State update'],
    editOptions: ['Environment vars managed in Settings > Secrets', 'No API key UI in browser'],
    tech: ['Node.js', 'Express.js', '@google/genai', 'Firebase Auth SDK', 'SheetJS XLSX'],
    links: ['ai-assistant', 'gmail-sync', 'sheets-sync', 'calendar-sync'],
    onFail: 'Unknown API path returns 404 JSON; missing Gemini key returns 503 AI_NOT_CONFIGURED.',
    recovery: 'UI displays the exact error and actionable next step (e.g., check Settings > Secrets).',
    boundary: 'Private API keys never enter browser bundles or localStorage.',
  },
  {
    id: 'local-first', parent: 'principles', category: 'loop',
    title: 'Local-First Storage Loop',
    subtitle: 'localStorage + opt-in manual sync',
    purpose: 'Persists every edit instantaneously in browser storage with zero latency and zero accidental external writes.',
    trigger: 'Any create, edit, reorder, or delete action via persistLocal()',
    steps: ['Serialize STORE snapshot', 'Write safely to localStorage', 'Update sync status badge', 'Only schedule Sheets sync if human-enabled AND triggerAutoSync !== false'],
    loops: ['Edit → persistLocal() → UI refresh → optional manual Sheet push'],
    editOptions: ['Export/Import AES-256-GCM encrypted backup', 'Toggle Demo Data cleanly', 'Manual Sync to Sheets'],
    tech: ['localStorage JSON', 'Store Normalizer', 'Web Crypto API'],
    links: ['sheets-sync', 'enc-backup', 'ai-guardrails'],
    onFail: 'Storage quota error logs warning and shows non-blocking failure toast.',
    recovery: 'Delete large unused assets or export backup to free browser storage.',
    boundary: 'AI Assistant runs ALWAYS pass triggerAutoSync: false (local-only save).',
  },
  {
    id: 'undo-loop', parent: 'principles', category: 'loop',
    title: 'Global Undo Safety Loop',
    subtitle: 'Ctrl+Z · Toast Undo · Batch restore',
    purpose: 'Makes edits, moves, column removals, tool changes, and entire AI runs reversible in one click.',
    trigger: 'Every reversible mutation calls pushUndo(label, restoreFn)',
    steps: ['Capture pre-mutation deep snapshot', 'Push restore callback onto undoStack', 'Enable topbar Undo icon & Toast Undo button', 'On Ctrl+Z or click → restore snapshot → persistLocal → re-render'],
    loops: ['Mutate → Snapshot → Undo Stack → Restore → Persist → Re-render'],
    editOptions: ['Single-action undo', 'Grouped AI Run undo', 'Bulk task undo'],
    tech: ['In-memory snapshot stack', 'Keyboard Ctrl+Z handler'],
    links: ['tasks-board', 'ai-assistant', 'tools-hub', 'subtask-tree'],
    onFail: 'If target record changed elsewhere, safe index lookup prevents crashes.',
    recovery: 'Vault holds deleted/archived records for 30 days as a second safety net.',
    boundary: 'Rejected Secret Guard inputs are never pushed onto Undo history.',
  },
  {
    id: 'cta-guard', parent: 'principles', category: 'loop',
    title: 'Anti-Double-Press CTA Guard',
    subtitle: '320ms Processing fill animation',
    purpose: 'Prevents accidental duplicate submissions on primary buttons with crisp tactile feedback.',
    trigger: 'Capturing-phase click on primary CTA buttons',
    steps: ['Intercept first click', 'Disable button & lock width', 'Animate Processing… fill sweep (320ms)', 'Replay single verified click → flash done state'],
    loops: ['Click → Lock → Fill Sweep → Execute → Unlock'],
    editOptions: ['Opt out cleanly via data-no-cta-delay="1" on pure toggles'],
    tech: ['DOM Capture Event Listener', 'CSS Keyframe Sweep'],
    links: ['tasks-board', 'demo-toggle', 'ai-assistant'],
    onFail: 'If handler throws, finally block restores original button label and enabled state.',
    recovery: 'Button unlocks cleanly so user can retry immediately.',
    boundary: 'Never interferes with 3-second hold-to-delete buttons.',
  },
  {
    id: 'help-engine', parent: 'principles', category: 'tech',
    title: 'Keyboard & Help-Text Engine',
    subtitle: 'Tooltips on every action + shortcuts',
    purpose: 'Makes every clickable control self-explanatory on hover/focus and enables fast keyboard-first operation.',
    trigger: 'Hover, keyboard focus, or shortcut keydown (Alt+A, Ctrl+K, ?, /, J/K)',
    steps: ['Resolve explicit title/data-help or smart action map', 'Suppress duplicate native tooltip cleanly', 'Position viewport-clamped popover above content', 'Hide on click, scroll, blur, or Escape'],
    loops: ['Hover/Focus → Resolve Help Text → Position → Display → Hide'],
    editOptions: ['Keyboard Shortcuts Guide (?)', 'Quick Jump Palette (Ctrl+K)'],
    tech: ['Delegated Pointer/Focus Events', 'Dynamic Tooltip Popover'],
    links: ['root', 'ai-assistant'],
    onFail: 'Zero-size/hidden elements hide tooltip automatically.',
    recovery: 'Original title attribute is always restored on pointer leave.',
    boundary: 'Tooltip stays below max z-index alert dropdown so critical alerts remain visible.',
  },

  // --- BRANCH 2: Auth, Security & Guardrails ---
  {
    id: 'auth-security', parent: 'root', category: 'security',
    title: 'Auth, Security & Guardrails',
    subtitle: 'Zero-secret storage & safe boundaries',
    purpose: 'Protects client credentials, blocks unsafe inputs/URLs, and enforces human control over critical actions.',
    trigger: 'Active at boot and on every save, submit, and API call',
    steps: ['Check Firebase session', 'Scan all write paths with Secret Guard', 'Validate URL/URI schemes', 'Protect destructive actions with 3s hold & vault'],
    loops: ['Write Attempt → Secret Guard Scan → Allow OR Hard Refuse'],
    editOptions: ['Security Rules modal reference', 'Workspace Lock passcode', 'Encrypted backup export/import'],
    tech: ['Firebase Auth', 'Regex Secret Scanner', 'XSS HTML Sanitizer', 'AES-256-GCM'],
    links: ['secret-guard', 'ai-guardrails', 'fail-secret-hit'],
    onFail: 'Any suspicious token or secret hard-blocks the save before touching storage or network.',
    recovery: 'User removes the token and re-saves; existing records stay untouched.',
    boundary: 'Never echoes raw matched secret strings into alerts, logs, or history.',
  },
  {
    id: 'firebase-auth', parent: 'auth-security', category: 'integration',
    title: 'Google Sign-In (Firebase Auth)',
    subtitle: 'Popup OAuth + ephemeral token',
    purpose: 'Authenticates the operator for optional Gmail, Calendar, and Google Sheets access.',
    trigger: 'Sign in click or startup auth check',
    steps: ['Launch Firebase Google popup', 'Capture scoped OAuth access token in memory', 'Show signed-in email & connect integrations', 'Sign out clears token immediately'],
    loops: ['Boot → Check Auth → Connected OR Local Mode Fallback'],
    editOptions: ['Sign in / Sign out', 'Continue in Local storage mode'],
    tech: ['Firebase Authentication', 'Google OAuth 2.0 (in-memory token)'],
    links: ['gmail-sync', 'sheets-sync', 'calendar-sync', 'fail-oauth'],
    onFail: 'Expired/cancelled OAuth returns user cleanly to auth screen or Local-only mode.',
    recovery: 'Click Sync Email / Reconnect anytime without losing local data.',
    boundary: 'OAuth access tokens are held in memory only—never written to localStorage.',
  },
  {
    id: 'secret-guard', parent: 'auth-security', category: 'security',
    title: 'App-Wide Secret Guard',
    subtitle: 'Refuses PATs, API keys & creds',
    purpose: 'Hard-refuses storing or transmitting HubSpot PATs, API keys, Bearer/JWT tokens, private keys, password assignments, or credential URLs anywhere in the app.',
    trigger: 'Every save path (Tasks, Subtasks, Docs, Assets, Quick Links, CLI, Tools, AI Prompts) + Server API',
    steps: ['Scan all input fields against 12 secret rules', 'On hit: abort save immediately', 'Show rule category alert (never raw secret value)', 'Keep previous stored record unchanged'],
    loops: ['User Input → Client Secret Scan → Server Re-Scan → Model Output Scan'],
    editOptions: ['View rules via Security Rules button', 'Edit field to remove secret & retry'],
    tech: ['Client + Server Secret Guard Engine', 'Zero-Echo Alerting'],
    links: ['tasks-board', 'docs-assets', 'tools-hub', 'ai-assistant', 'fail-secret-hit'],
    onFail: 'Blocks both browser saves and server requests (400 SECRET_BLOCKED).',
    recovery: 'Store credentials in your password manager or Settings > Secrets instead.',
    boundary: 'Hard refusal—no override allowed even if pasted intentionally.',
  },
  {
    id: 'workspace-lock', parent: 'auth-security', category: 'security',
    title: 'Workspace Lock Screen',
    subtitle: 'Hide client data on idle or click',
    purpose: 'Conceals workspace client data quickly while keeping critical task alerts active.',
    trigger: 'Topbar Lock icon or idle lock setting',
    steps: ['Conceal workspace shell behind lock overlay', 'Block keyboard shortcuts while locked', 'Verify passcode to restore active view'],
    loops: ['Unlock → Work → Lock → Unlock'],
    editOptions: ['Configure lock options in Settings & Rules'],
    tech: ['Overlay Lock Gate', 'Passcode Verification'],
    links: ['secret-guard', 'local-first', 'ai-guardrails'],
    onFail: 'Wrong passcode stays locked with clear error.',
    recovery: 'Retry passcode.',
    boundary: 'AI Assistant shortcut (Alt+A) is disabled while locked.',
  },
  {
    id: 'enc-backup', parent: 'auth-security', category: 'security',
    title: 'Encrypted Backup',
    subtitle: 'AES-256-GCM + PBKDF2 200k',
    purpose: 'Exports and imports full workspace snapshots safely encrypted with a user passphrase.',
    trigger: 'Settings → Export/Import Encrypted Backup',
    steps: ['Enter passphrase', 'Derive AES-256 key via PBKDF2 (200k)', 'Encrypt JSON locally & download .hubbackup', 'Decrypt & verify on import'],
    loops: ['Backup → Store Offsite → Restore if Needed'],
    editOptions: ['Export encrypted file', 'Import encrypted backup'],
    tech: ['Web Crypto API (AES-GCM, PBKDF2)'],
    links: ['local-first'],
    onFail: 'Wrong passphrase or tampered file fails decryption safely.',
    recovery: 'Existing workspace remains intact until decryption succeeds.',
    boundary: 'Lock passcodes are excluded; encryption happens 100% in browser.',
  },
  {
    id: 'vault-safety', parent: 'auth-security', category: 'security',
    title: 'Trash & Archive Vault',
    subtitle: '3s Hold Delete · 30d Retention',
    purpose: 'Protects against accidental permanent deletion of tasks, documents, and client artifacts.',
    trigger: 'Archive or Trash action on any task/doc or bulk selection',
    steps: ['Move record to Archive or Trash', 'For permanent/bulk delete, require 3-second hold progress bar', 'Allow instant Restore back to active board'],
    loops: ['Active → Trash/Archive → Restore OR Permanent Remove'],
    editOptions: ['Search/filter vault', 'Restore items', '3s hold delete'],
    tech: ['Hold-Progress Interaction', 'Vault State Store'],
    links: ['tasks-board', 'docs-assets', 'ai-guardrails'],
    onFail: 'Releasing hold before 3s cancels delete automatically.',
    recovery: 'Click Restore in Trash & Archive anytime within 30 days.',
    boundary: 'Completely blocked from the AI Assistant (human-only).',
    jumpView: 'vault',
  },

  // --- BRANCH 3: Core Workspace Features ---
  {
    id: 'core-features', parent: 'root', category: 'feature',
    title: 'Workspace Features',
    subtitle: 'Tasks, Docs, Assets, Tools & Reports',
    purpose: 'Everything required to manage multiple HubSpot clients day to day from a single interface.',
    trigger: 'Sidebar navigation, mobile view tabs, or keyboard shortcuts',
    steps: ['Switch active client filter', 'Open desired workspace view', 'Execute actions guarded by Secret Guard & Undo', 'Inspect updates across synchronized views'],
    loops: ['Select Client → Work across Board / Docs / Tools / CLI / Reports'],
    editOptions: ['Full CRUD across clients, tasks, subtasks, columns, docs, assets, tools'],
    tech: ['Modular DOM Renderers', 'HTML5 Drag & Drop', 'ContentEditable Sanitizer'],
    links: ['clients-rail', 'tasks-board', 'subtask-tree', 'docs-assets', 'tools-hub'],
    onFail: 'Invalid inputs show inline notices without wiping entered text.',
    recovery: 'Undo stack & Demo Data toggle let you experiment safely.',
    boundary: 'Every action displays crisp hover/focus help text.',
  },
  {
    id: 'clients-rail', parent: 'core-features', category: 'feature',
    title: 'Clients & Quick Actions Rail',
    subtitle: 'Per-client links + full-viewport board',
    purpose: 'Pins HubSpot Dashboard, Edit Pages, Staging, Live, Figma, and Reference links beside each client board.',
    trigger: 'Select a client in sidebar/chips or click header arrow toggle',
    steps: ['Filter header shows full non-truncated client pill', 'Right rail loads client quickActions links', 'Toggle arrow-down button hides top area for full-viewport Kanban'],
    loops: ['Switch Client → Load Quick Links → Open / Copy / Edit'],
    editOptions: ['Add/Edit/Copy/Delete Quick Links', 'Preset templates', 'Collapse/expand rail & top area'],
    tech: ['Per-client STORE array', 'safeHttpUrl()', 'Secret Guard'],
    links: ['secret-guard', 'tasks-board'],
    onFail: 'Non-http(s) URLs or URLs containing secrets are refused.',
    recovery: 'Delete supports immediate Undo.',
    boundary: 'Full client name always stays visible after Workspace /.',
    jumpView: 'board',
  },
  {
    id: 'tasks-board', parent: 'core-features', category: 'feature',
    title: 'Tasks & Multi-View Board',
    subtitle: 'Board · List · Calendar · Gantt · Table',
    purpose: 'Track client deliverables across statuses, priorities, due dates, blockers, time logs, and attachments.',
    trigger: 'Task Board view, Quick Add (N), or Bulk Selection bar',
    steps: ['Create/edit task inside modal', 'Drag cards across flexible columns', 'Multi-select for bulk move, priority, archive, or trash', 'Search & sort live'],
    loops: ['Queue → Next → In Progress → Revision → Blocked → Done'],
    editOptions: ['Create', 'Edit fields', 'Reorder detail sections', 'Bulk move/archive/trash', 'Drag cards'],
    tech: ['HTML5 Drag & Drop', 'Multi-select Set', 'Dynamic View Switcher'],
    links: ['columns-custom', 'subtask-tree', 'task-timer', 'undo-loop', 'secret-guard', 'ai-assistant'],
    onFail: 'Secret detected in title/notes/blocker refuses save immediately.',
    recovery: 'Undo restores task moves, edits, and bulk actions.',
    boundary: 'All core and custom columns sync dynamically to the AI planner status allowlist.',
    jumpView: 'board',
  },
  {
    id: 'columns-custom', parent: 'core-features', category: 'feature',
    title: 'Flexible Custom Columns',
    subtitle: 'Add, rename, color, reorder & remove',
    purpose: 'Makes board workflows fully customizable instead of fixed rigid columns.',
    trigger: 'Add Column / Rename & Colors / column × or drag ⋮⋮ handle',
    steps: ['Create custom column with color', 'Drag column handles to reorder', 'Remove unwanted columns safely (with restore card)'],
    loops: ['Customize Columns → Re-render Board → Update Status Dropdowns & AI Allowlist'],
    editOptions: ['Add', 'Rename', 'Color picker', 'Drag reorder', 'Remove & restore'],
    tech: ['CUSTOM_COLS & COL_COLORS state', 'HTML5 Drag & Drop'],
    links: ['tasks-board', 'ai-assistant'],
    onFail: 'Removing a column preserves tasks via fallback/restore options.',
    recovery: 'Restore removed columns anytime from board controls.',
    boundary: 'AI Assistant cannot add/delete/rename columns.',
    jumpView: 'board',
  },
  {
    id: 'subtask-tree', parent: 'core-features', category: 'feature',
    title: 'Subtasks Waterfall Tree',
    subtitle: '3-level neon SVG tree + Inspector',
    purpose: 'Visualizes nested task breakdowns with bright pulsing neon dependency wires and inline editing.',
    trigger: 'Open subtasks popup from any task card or detail modal',
    steps: ['Render root task & nested child branches', 'Draw animated multi-layer neon SVG wires', 'Click node to open Inspector panel', 'Add inline child subtasks or drag to reparent'],
    loops: ['Create Subtask → Update Status → Animate Branch → Reparent → Re-render SVG'],
    editOptions: ['Add root/child', 'Click to edit details', 'Drag reparent/reorder', 'Set status/priority/due', 'Keyboard controls'],
    tech: ['Dynamic SVG Bezier Wires', 'Neon Spectrum Pulse CSS', 'Recursive Tree Layout'],
    links: ['tasks-board', 'secret-guard', 'undo-loop'],
    onFail: 'Circular reparent drops are ignored safely; secret subtask text is refused.',
    recovery: 'Undo restores previous subtask tree structure.',
    boundary: 'All subtask names pass Secret Guard.',
  },
  {
    id: 'task-timer', parent: 'core-features', category: 'loop',
    title: 'Client Time Tracking Loop',
    subtitle: 'Live topbar timer chip + time logs',
    purpose: 'Tracks focused client work directly on tasks with persistent elapsed time logs.',
    trigger: 'Click Start Timer on any task detail modal',
    steps: ['Start live timer stored in activeTimer', 'Render ticking chip in header bar', 'Click ■ Stop to append time log entry to task'],
    loops: ['Start → Tick (1s interval) → Stop → Log Time → Update Total'],
    editOptions: ['Start / Stop', 'Inspect logged entries', 'Jump to active task'],
    tech: ['setInterval Ticker', 'Tabular Monospace Display'],
    links: ['tasks-board', 'daily-reports'],
    onFail: 'Removing a timed demo task clears activeTimer safely to avoid orphan chips.',
    recovery: 'Logs stay saved locally inside each task.',
    boundary: 'Purely local tracking; never sends telemetry externally.',
  },
  {
    id: 'docs-assets', parent: 'core-features', category: 'feature',
    title: 'Docs Editor & Client Assets',
    subtitle: 'Rich editor + 1.2MB file manager',
    purpose: 'Stores client updates, SOPs, meeting docs, and attached artifacts viewable inside task windows.',
    trigger: 'Docs & Assets tab or Task Detail Assets section',
    steps: ['Create/edit rich formatted documents', 'Upload or drag-and-drop client assets (1.2 MB cap)', 'Attach files to specific tasks (📎 chips)', 'Preview, download, export .md, or archive'],
    loops: ['Draft → Format → Secret Scan → Save → Attach to Tasks → Export'],
    editOptions: ['Formatting toolbar', 'Insert date/tasks/code/links', 'Pin/Duplicate', 'Grid/List assets', 'Attach/Detach'],
    tech: ['ContentEditable + sanitizeDocHtml()', 'FileReader DataURL', 'Folder Filters'],
    links: ['secret-guard', 'tasks-board', 'vault-safety'],
    onFail: 'Files over 1.2 MB are rejected cleanly; scripts/XSS are stripped; secrets block save.',
    recovery: 'Undo restores previous doc version; archive keeps old docs recoverable.',
    boundary: 'Excluded completely from AI Assistant context snapshot.',
    jumpView: 'docs',
  },
  {
    id: 'tools-hub', parent: 'core-features', category: 'feature',
    title: 'Tools & Commands Hub',
    subtitle: 'Web portals · Commands · Local URIs',
    purpose: 'Makes the dashboard a single-place command center for every portal, custom command, and desktop app shortcut.',
    trigger: 'Tools tab in main sidebar or mobile tabs',
    steps: ['Add Web App, Copy-Only Command, or Local Shortcut', 'Render {{client_name}}/{{portal_id}} variables live', 'Pin favorites, search, filter, drag-reorder', '1-click Open, Launch, or Copy'],
    loops: ['Attach Tool → Pin/Filter/Reorder → Live Preview → Launch or Copy'],
    editOptions: ['Add', 'Edit', 'Pin/Unpin', 'Drag reorder', 'Delete (Undo)', 'Search & multi-filter'],
    tech: ['Allowlisted URI Schemes', 'Template Variable Engine', 'Secret Guard'],
    links: ['secret-guard', 'undo-loop', 'cli-hub'],
    onFail: 'Unsafe schemes (javascript:, data:), secrets, or invalid paths are hard-refused.',
    recovery: 'Remove supports immediate Undo.',
    boundary: 'Commands are copy-only (zero shell exec) and 100% isolated from the AI Assistant.',
    jumpView: 'tools',
  },
  {
    id: 'cli-hub', parent: 'core-features', category: 'feature',
    title: 'HubSpot CLI v8 Helper',
    subtitle: 'Client-scoped copyable CLI templates',
    purpose: 'Speeds up HubSpot theme/CMS workflows with copy-ready commands and copy audit history.',
    trigger: 'HubSpot CLI tab in sidebar',
    steps: ['Pick client context', 'Preview generated HubSpot CLI command', 'Click Copy to clipboard & log copy event'],
    loops: ['Select Client → Render Template → Copy → Log'],
    editOptions: ['Add/Edit custom CLI buttons', 'Include --account flag toggle', 'Filter by category'],
    tech: ['Template Engine', 'Clipboard API', 'Secret Guard'],
    links: ['tools-hub', 'secret-guard'],
    onFail: 'Secrets inside command templates are refused before saving.',
    recovery: 'Clipboard failure surfaces toast alert.',
    boundary: 'Browser never executes CLI commands directly.',
    jumpView: 'cli',
  },
  {
    id: 'daily-reports', parent: 'core-features', category: 'feature',
    title: 'Reports, Updates & Daily Log',
    subtitle: 'One-click client status & email draft',
    purpose: 'Turns task progress and time logs into polished client updates and daily operational summaries.',
    trigger: 'Updates & Reports tab or Generate Daily Log',
    steps: ['Aggregate completed, in-progress, and blocked tasks', 'Include time logged totals', 'Copy formatted report or Open in Doc Editor'],
    loops: ['Work Tasks → Log Time → Generate Report → Send Manually'],
    editOptions: ['Select client', 'Copy update draft', 'Open in Doc Editor'],
    tech: ['Task Aggregator', 'Markdown/HTML Export'],
    links: ['tasks-board', 'task-timer', 'docs-assets'],
    onFail: 'Empty client shows friendly zero-state prompt.',
    recovery: 'Drafts never auto-send without human action.',
    boundary: 'Emails are drafted for manual copy/send only.',
    jumpView: 'updates',
  },
  {
    id: 'demo-toggle', parent: 'core-features', category: 'loop',
    title: 'Demo Data Toggle Loop',
    subtitle: 'Add / Remove Demo Data (header CTA)',
    purpose: 'Lets you test every feature with safe fake clients, nested subtasks, docs, assets, tools, and emails—and remove them cleanly anytime.',
    trigger: 'Topbar Add Demo Data / Remove Demo Data button',
    steps: ['Click Add Demo Data (with CTA Processing sweep)', 'Insert records tagged isDemo: true', 'Label switches to Remove Demo Data', 'Click again to purge only demo records + Undo'],
    loops: ['Add Demo → Explore/Test → Remove Demo → Undo if needed'],
    editOptions: ['One-click toggle', 'Full Undo on add or remove'],
    tech: ['isDemo Tag Isolation', 'buildDemoRecords()'],
    links: ['tasks-board', 'docs-assets', 'tools-hub', 'cta-guard'],
    onFail: 'Clears active demo timer & doc pointers safely on removal.',
    recovery: 'Real user data is never touched by Remove Demo Data.',
  },

  // --- BRANCH 4: External Integrations & AI ---
  {
    id: 'integrations', parent: 'root', category: 'integration',
    title: 'Integrations & AI Assistant',
    subtitle: 'Gemini · Gmail · Sheets · Calendar',
    purpose: 'Connects the dashboard to AI planning and Google Workspace services through clean server-side proxies.',
    trigger: 'Drawer shortcut (Alt+A), Sync Email, Calendar view, or manual Sheets sync',
    steps: ['Verify auth / server key', 'Send minimal scoped request to Express proxy', 'Validate response & render clearly', 'Require human approval for external writes'],
    loops: ['Trigger → Proxy → Validate → Preview → Human Confirmation'],
    editOptions: ['Sync schedules', 'Email matching rules', 'Manual Sheet link'],
    tech: ['@google/genai', 'Gmail REST API', 'Sheets REST API', 'Calendar REST API'],
    links: ['tech-stack', 'firebase-auth', 'failure-flows'],
    onFail: 'Each integration has an explicit failure & recovery branch.',
    recovery: 'Core dashboard remains 100% usable offline/locally.',
  },
  {
    id: 'ai-assistant', parent: 'integrations', category: 'integration',
    title: 'Transparent AI Assistant',
    subtitle: 'Slide-out drawer (Alt+A) · Approval-first',
    purpose: 'Plans task creations, edits, moves, and priorities from natural language while showing every step, reasoning summary, and before → after diff.',
    trigger: 'Header Assistant button, floating launcher, or Alt+A',
    steps: ['Scan prompt with Secret Guard (client + server)', 'Send minimal task/column snapshot to POST /api/assistant/plan', 'Gemini (gemini-helium, store: false) emits reasoning + typed tool calls', 'Render live timeline with diffs & inline quick-edit', 'User clicks Approve / Skip / Approve All / Reject All', 'Apply approved batch locally (triggerAutoSync: false) with Undo'],
    loops: ['Prompt → Guard → Plan Timeline → Review/Edit Diffs → Approve → Local Save → Undo'],
    editOptions: ['Switch Current vs All clients scope', 'Inline edit proposals before applying', 'Approve per card or batch', 'Audit History tab (25 runs)'],
    tech: ['@google/genai', 'gemini-helium', 'store: false', 'Interactions API Tools'],
    links: ['ai-guardrails', 'secret-guard', 'undo-loop', 'fail-missing-key', 'fail-validation'],
    onFail: 'Missing key (503), Secret hit (400), invalid proposal, or network error (502) shows exact reason.',
    recovery: 'Retry preserves prompt; Undo Run restores exact pre-run task snapshot.',
    boundary: 'Tasks ONLY · Local Save ONLY · Never auto-syncs Google Sheets.',
  },
  {
    id: 'ai-guardrails', parent: 'ai-assistant', category: 'security',
    title: 'AI Human-Only Isolation',
    subtitle: 'Blocks Sheets Sync & critical actions',
    purpose: 'Guarantees critical or external actions always require direct human intervention outside the assistant.',
    trigger: 'Enforced across 3 layers: prompt intent scanner, 4-tool allowlist, local-only execution flag',
    steps: ['Detect blocked intents (Sheets sync, delete, email, secrets, tools/CLI, docs/settings)', 'Render crimson Blocked by Guardrail step in timeline', 'Only 4 task tools exist on server', 'Force persistLocal({ triggerAutoSync: false }) on approval'],
    loops: ['Prohibited Request → Guardrail Step → Clear Explanation → Manual Human Option'],
    editOptions: ['Read-only policy inside Security Rules modal'],
    tech: ['Intent Guardrail Scanner', 'Strict Tool Allowlist', 'triggerAutoSync: false'],
    links: ['sheets-sync', 'vault-safety', 'tools-hub', 'secret-guard'],
    onFail: 'Unknown tool calls from model are rejected automatically by server validator.',
    recovery: 'User performs restricted actions manually using standard dashboard buttons.',
    boundary: 'Zero override allowed; AI cannot read or run Tools/Commands.',
  },
  {
    id: 'gmail-sync', parent: 'integrations', category: 'integration',
    title: 'Gmail Sync & AI Summarizer',
    subtitle: 'Read-only inbox + urgency briefs',
    purpose: 'Fetches matching client emails read-only and summarizes urgency, action items, and reply needs.',
    trigger: 'Manual Sync Email button or chosen schedule interval',
    steps: ['Fetch Gmail messages via Bearer header', 'Match messages to clients via Email Rules', 'Summarize via /api/gmail/summarize (gemini-helium)', 'Update badges, notifications & briefing strip'],
    loops: ['Manual / Interval Sync → Match Rules → Summarize → Alert → Create Task'],
    editOptions: ['Email matching rules', 'Sync interval (Manual default)', 'Convert email to task'],
    tech: ['Gmail REST API (read-only)', '@google/genai'],
    links: ['firebase-auth', 'fail-oauth', 'fail-missing-key'],
    onFail: '401/403 triggers reconnect notice; missing Gemini key skips AI summary cleanly.',
    recovery: 'Retry sync or adjust email rules in Settings.',
    boundary: 'Read-only Gmail access; never sends emails automatically.',
    jumpView: 'activity',
  },
  {
    id: 'sheets-sync', parent: 'integrations', category: 'integration',
    title: 'Google Sheets Sync (Human-Only)',
    subtitle: 'Manual push to linked spreadsheet',
    purpose: 'Backs up structured workspace tables into your linked Google Sheet when triggered by a human.',
    trigger: 'Admin → Sync Tracker & Sheet or manual Settings sync',
    steps: ['Verify Google OAuth token', 'Serialize Clients, Tasks, Rules & Logs tabs', 'Push batch update via /api/sheets/* proxy', 'Update last sync timestamp'],
    loops: ['Human Edit → Local Save → Optional Manual Sync → Timestamp Update'],
    editOptions: ['Create/link sheet', 'Toggle manual auto-sync for human edits', 'Push now'],
    tech: ['Google Sheets API v4', 'Express Proxy'],
    links: ['firebase-auth', 'local-first', 'ai-guardrails', 'fail-oauth'],
    onFail: 'Offline or expired token queues sync flag safely without losing local edits.',
    recovery: 'Reconnect Google and click Sync manually.',
    boundary: 'STRICTLY BLOCKED from AI Assistant runs.',
    jumpView: 'settings',
  },
  {
    id: 'calendar-sync', parent: 'integrations', category: 'integration',
    title: 'Google Calendar Sync',
    subtitle: 'Events beside task due dates',
    purpose: 'Displays client meetings and lets you create, edit, or delete Google Calendar events from Calendar view.',
    trigger: 'Opening Calendar view while signed in to Google',
    steps: ['Load events for visible month', 'Overlay task due dates', 'Create/Update/Delete via /api/calendar/events/*'],
    loops: ['Change Month → Load Events → Edit → Refresh Grid'],
    editOptions: ['Create event', 'Edit time/attendees', 'Delete event'],
    tech: ['Google Calendar API v3', 'Express Proxy'],
    links: ['firebase-auth', 'tasks-board', 'fail-oauth'],
    onFail: '401/403/404 surfaces readable error toast.',
    recovery: 'Reconnect Google to refresh calendar access.',
    boundary: 'Separate from AI task-only scope.',
    jumpView: 'calendar',
  },

  // --- BRANCH 5: Failure & Recovery Waterfalls ---
  {
    id: 'failure-flows', parent: 'root', category: 'failure',
    title: 'Failure & Recovery Waterfalls',
    subtitle: 'What happens when anything fails',
    purpose: 'Maps every error scenario from its exact trigger point through safe containment to user recovery.',
    trigger: 'Validation error, Secret Guard hit, Auth expiry, missing API key, or network failure',
    steps: ['Catch error cleanly at boundary', 'Protect existing local data (zero partial writes)', 'Explain exact cause in plain English', 'Provide direct next step (Retry / Fix / Undo / Reconnect)'],
    loops: ['Error → Safe Containment → Plain Explanation → Recovery Action → Resume'],
    editOptions: ['No silent failures or fabricated AI outputs allowed'],
    tech: ['Try/Catch Boundaries', 'HTTP Status Classifiers', 'Inline Alerts & Toasts'],
    links: ['fail-missing-key', 'fail-secret-hit', 'fail-oauth', 'fail-upstream', 'fail-validation'],
    onFail: 'Every path avoids blank screens and preserves prior workspace state.',
    recovery: 'Follow the highlighted action shown directly in the card or toast.',
    boundary: 'Never echoes private secrets or masks errors with mock data.',
  },
  {
    id: 'fail-missing-key', parent: 'failure-flows', category: 'failure',
    title: 'Missing GEMINI_API_KEY',
    subtitle: 'Starts at: AI Assistant / Email Summary',
    purpose: 'Explains what happens if the server has no Gemini API key configured.',
    trigger: 'POST /api/assistant/plan or /api/gmail/summarize when env var is unset',
    steps: ['Server returns 503 AI_NOT_CONFIGURED', 'Drawer renders red error step (never fake AI data)', 'Points user to Settings > Secrets'],
    loops: ['Request → 503 → Add Secret → Retry'],
    editOptions: ['Retry button preserves prompt'],
    tech: ['Express 503 Guard', 'Server env check'],
    links: ['ai-assistant', 'gmail-sync'],
    onFail: 'Blocks AI plan cleanly without touching any task.',
    recovery: 'Set GEMINI_API_KEY in Settings > Secrets, then click Retry.',
    boundary: 'Never shows an API key input field inside the app UI.',
  },
  {
    id: 'fail-secret-hit', parent: 'failure-flows', category: 'failure',
    title: 'Secret Guard Hit',
    subtitle: 'Starts at: Any save form or AI prompt',
    purpose: 'Shows the exact waterfall when a token, API key, or password is entered anywhere.',
    trigger: 'Submitting a task, subtask, doc, asset, tool, quick link, CLI template, or AI prompt with a secret',
    steps: ['Regex scanner flags rule category', 'Browser aborts save/send immediately', 'Server re-scan returns 400 SECRET_BLOCKED if bypassed', 'Inline crimson alert names category only (zero echo)', 'Existing data & Undo history stay untouched'],
    loops: ['Secret Hit → Hard Refuse → Edit Input → Re-Scan → Save'],
    editOptions: ['Remove secret text and re-submit'],
    tech: ['Client + Server Secret Guard'],
    links: ['secret-guard', 'ai-assistant', 'tools-hub'],
    onFail: 'Refuses save outright—zero override.',
    recovery: 'Move credentials to a password manager or Settings > Secrets.',
    boundary: 'Rejected secret text is never written to logs, history, or toasts.',
  },
  {
    id: 'fail-oauth', parent: 'failure-flows', category: 'failure',
    title: 'Google OAuth Expired / Offline',
    subtitle: 'Starts at: Gmail, Sheets, or Calendar sync',
    purpose: 'Handles expired sessions or offline access gracefully without interrupting local work.',
    trigger: '401/403 response or cancelled sign-in popup',
    steps: ['Clear expired in-memory token', 'Keep all local tasks/docs/tools working', 'Queue pendingSheetSync if needed', 'Show Reconnect notice'],
    loops: ['401/403 → Local Fallback → Reconnect → Resume Sync'],
    editOptions: ['Sign in again', 'Continue locally'],
    tech: ['Firebase Auth Listener', 'Local Fallback Mode'],
    links: ['firebase-auth', 'gmail-sync', 'sheets-sync', 'calendar-sync'],
    onFail: 'External sync pauses cleanly; zero data loss.',
    recovery: 'Click Sync Email or Sign in again anytime.',
    boundary: 'No stale tokens stored in localStorage.',
  },
  {
    id: 'fail-upstream', parent: 'failure-flows', category: 'failure',
    title: 'Network / Upstream Timeout',
    subtitle: 'Starts at: Any /api/* fetch call',
    purpose: 'Protects user input when network drops or an external API returns 502.',
    trigger: 'Fetch rejection or non-OK upstream response',
    steps: ['Stop loading skeletons safely', 'Display plain-English error card', 'Keep user prompt/form text intact', 'Expose Retry CTA'],
    loops: ['Timeout → Preserve Input → Retry → Success'],
    editOptions: ['Click Retry', 'Continue offline'],
    tech: ['Fetch Try/Catch', 'Error Classifier'],
    links: ['ai-assistant', 'tech-stack'],
    onFail: 'No task or local record is corrupted.',
    recovery: 'Check connectivity and click Retry.',
    boundary: 'Errors are surfaced honestly—never silently faked.',
  },
  {
    id: 'fail-validation', parent: 'failure-flows', category: 'failure',
    title: 'Invalid AI Proposal / URL',
    subtitle: 'Starts at: AI tool call or Tool/Link form',
    purpose: 'Prevents bad task IDs, unknown columns, invalid dates, or unsafe URL schemes from mutating state.',
    trigger: 'Server proposal validator or client URL/URI validator',
    steps: ['Flag proposal as Invalid (crimson badge)', 'Auto-skip invalid action from Approve All', 'Allow user inline Edit to fix OR Skip cleanly'],
    loops: ['Invalid Flag → Inline Fix → Re-validate → Ready → Approve'],
    editOptions: ['Inline edit title/column/priority/due', 'Skip proposal'],
    tech: ['Allowlist Validator', 'safeHttpUrl()', 'safeLocalShortcutUri()'],
    links: ['ai-assistant', 'tools-hub'],
    onFail: 'Invalid actions cannot be executed.',
    recovery: 'Click Edit on the proposal card to adjust, or click Skip.',
    boundary: 'Blocks javascript: and data: link schemes.',
  },
];

// Extensible registry: future features can call window.registerSystemFlowNode(nodeDef)
const SYSTEM_FLOW_DYNAMIC_NODES = [];
window.registerSystemFlowNode = function registerSystemFlowNode(nodeDef) {
  if (!nodeDef || !nodeDef.id || !nodeDef.title) return false;
  const normalized = {
    parent: nodeDef.parent || 'core-features',
    category: nodeDef.category || 'feature',
    subtitle: nodeDef.subtitle || '',
    purpose: nodeDef.purpose || '',
    trigger: nodeDef.trigger || 'User interaction',
    steps: Array.isArray(nodeDef.steps) ? nodeDef.steps : [],
    loops: Array.isArray(nodeDef.loops) ? nodeDef.loops : [],
    editOptions: Array.isArray(nodeDef.editOptions) ? nodeDef.editOptions : [],
    tech: Array.isArray(nodeDef.tech) ? nodeDef.tech : [],
    links: Array.isArray(nodeDef.links) ? nodeDef.links : [],
    onFail: nodeDef.onFail || 'Shows error toast and preserves prior state.',
    recovery: nodeDef.recovery || 'Retry or Undo last change.',
    boundary: nodeDef.boundary || 'Secret Guard enforced.',
    jumpView: nodeDef.jumpView || '',
    ...nodeDef,
  };
  const i = SYSTEM_FLOW_DYNAMIC_NODES.findIndex((n) => n.id === normalized.id);
  if (i >= 0) SYSTEM_FLOW_DYNAMIC_NODES[i] = normalized;
  else SYSTEM_FLOW_DYNAMIC_NODES.push(normalized);
  if (currentView === 'flowchart') renderFlowchartView();
  return true;
};

let fcExpanded = new Set(['root', 'principles', 'auth-security', 'core-features', 'integrations', 'failure-flows']);
let fcSelectedId = 'root';
let fcInspectorOpen = false;
let fcFilter = 'all';
let fcSearch = '';
let fcZoom = 1;
let fcShowSpiderweb = true;
let fcResizeObs = null;
let fcIssuesExpanded = false;

function ensureFlowNodesArray() {
  if (!STORE) return;
  if (!Array.isArray(STORE.customFlowNodes)) STORE.customFlowNodes = [];
}

function getAllFlowNodes() {
  ensureFlowNodesArray();
  const custom = (STORE?.customFlowNodes || []).map((n) => ({ ...n, isCustom: true }));
  return [...SYSTEM_FLOW_BASE_NODES, ...SYSTEM_FLOW_DYNAMIC_NODES, ...custom];
}

// Live App Analyzer state (strictly read-only diagnostics, zero secrets)
const fcRuntimeErrors = [];
let fcSecretHitCount = 0;
let fcLastSecretHitLabel = '';
let fcHealthScanning = false;
let fcHealthReport = {
  checkedAt: null,
  serverReachable: null,
  serverData: null,
  assetStatus: {}, // path -> http status or 0
  brokenFlowLinks: [],
  brokenAppUrls: [],
  nodeStatus: {}, // nodeId -> { state: 'ok'|'warn'|'error', label, summary, issues: string[] }
  counts: { ok: 0, warn: 0, error: 0 },
};

function fcRecordRuntimeError(kind, message) {
  const safeMsg = String(message || 'Unknown error').replace(/(pat-[a-z0-9-]+|AIza[0-9A-Za-z_-]+|gh[pousr]_[A-Za-z0-9]+|sk-[A-Za-z0-9_-]+)/gi, '[REDACTED]').slice(0, 180);
  fcRuntimeErrors.unshift({ kind, message: safeMsg, at: new Date().toLocaleTimeString() });
  if (fcRuntimeErrors.length > 25) fcRuntimeErrors.length = 25;
}

function fcRecordSecretHit(contextLabel, ruleLabel) {
  fcSecretHitCount += 1;
  fcLastSecretHitLabel = `${ruleLabel} (${contextLabel})`;
}

try {
  if (!window.__hubFcErrorHooked) {
    window.__hubFcErrorHooked = true;
    window.addEventListener('error', (ev) => {
      if (ev?.message) fcRecordRuntimeError('JS Error', ev.message);
    });
    window.addEventListener('unhandledrejection', (ev) => {
      const msg = ev?.reason?.message || String(ev?.reason || 'Unhandled promise rejection');
      fcRecordRuntimeError('Promise', msg);
    });
  }
} catch {}

function getStatusVisual(state) {
  if (state === 'error') return { state: 'error', label: 'Critical', color: '#ef4444', glow: 'rgba(239, 68, 68, 0.42)' };
  if (state === 'warn') return { state: 'warn', label: 'Warning', color: '#f59e0b', glow: 'rgba(245, 158, 11, 0.38)' };
  return { state: 'ok', label: 'Running', color: '#22c55e', glow: 'rgba(34, 197, 94, 0.36)' };
}

function getFlowNodeHealth(nodeId) {
  const h = fcHealthReport.nodeStatus?.[nodeId];
  if (h) return h;
  return { state: 'ok', label: 'Pending', summary: 'Click Analyze Now to run live checks', issues: [] };
}

function fcCombineWorst(states) {
  if (states.includes('error')) return 'error';
  if (states.includes('warn')) return 'warn';
  return 'ok';
}

function fcIsValidExternalUrl(raw) {
  const s = String(raw || '').trim();
  if (!s) return { empty: true, ok: false };
  try {
    const u = new URL(s);
    if (!['http:', 'https:', 'mailto:'].includes(u.protocol) && !['vscode:', 'cursor:', 'slack:', 'figma:', 'notion:', 'obsidian:', 'linear:'].includes(u.protocol)) {
      return { empty: false, ok: false, reason: `Unsupported protocol (${u.protocol})` };
    }
    return { empty: false, ok: true };
  } catch {
    return { empty: false, ok: false, reason: 'Malformed URL' };
  }
}

async function runFlowchartHealthScan(opts = {}) {
  if (fcHealthScanning) return;
  fcHealthScanning = true;
  if (currentView === 'flowchart') renderFlowchartView();

  const probeAssets = opts.probeAssets !== false;
  let serverReachable = false;
  let serverData = null;
  const assetStatus = {};

  // 1) Live server health probe
  try {
    const ctrl = typeof AbortController !== 'undefined' ? new AbortController() : null;
    const t = ctrl ? setTimeout(() => ctrl.abort(), 5000) : null;
    const res = await fetch('/api/system/health', { cache: 'no-store', signal: ctrl?.signal });
    if (t) clearTimeout(t);
    if (res.ok) {
      serverReachable = true;
      serverData = await res.json();
    } else {
      serverReachable = false;
      fcRecordRuntimeError('API', `/api/system/health returned HTTP ${res.status}`);
    }
  } catch {
    serverReachable = false;
    fcRecordRuntimeError('Network', 'Unable to reach /api/system/health');
  }

  // 2) Live core static asset & vendor probe (detects 404/broken files)
  if (probeAssets) {
    const targets = ['/app.css', '/app.js', '/help-manual.js', '/sw.js', '/vendor/bootstrap-grid.min.css', '/vendor/bootstrap-utilities.min.css', '/api/help-manual'];
    await Promise.all(targets.map(async (p) => {
      try {
        const r = await fetch(p, { method: 'HEAD', cache: 'no-store' });
        assetStatus[p] = r.status;
      } catch {
        assetStatus[p] = 0;
      }
    }));
  }

  // 3) Evaluate broken flowchart internal links, DOM views & app URLs
  const allNodes = getAllFlowNodes();
  const byId = new Map(allNodes.map((n) => [n.id, n]));
  const knownViews = new Set([
    'overview', 'cockpit', 'board', 'list', 'calendar', 'gantt', 'table',
    'cli', 'cms-bulk', 'activity', 'updates', 'ai-audit', 'docs',
    'tools', 'flowchart', 'support', 'vault', 'settings', 'help',
  ]);
  const brokenFlowLinks = [];
  for (const n of allNodes) {
    if (n.parent && !byId.has(n.parent)) {
      brokenFlowLinks.push({ nodeId: n.id, detail: `Missing parent node "${n.parent}"` });
    }
    if (Array.isArray(n.links)) {
      n.links.forEach((lk) => {
        if (!byId.has(lk)) brokenFlowLinks.push({ nodeId: n.id, detail: `Broken flowchart link "${lk}"` });
      });
    }
    if (n.jumpView && !knownViews.has(n.jumpView)) {
      brokenFlowLinks.push({ nodeId: n.id, detail: `Unknown view target "${n.jumpView}"` });
    }
  }

  const brokenAppUrls = [];
  (STORE?.clients || []).forEach((c) => {
    (c.quickActions || []).forEach((qa) => {
      const check = fcIsValidExternalUrl(qa.url);
      if (!check.empty && !check.ok) {
        brokenAppUrls.push({ scope: 'client-link', client: c.slug, label: qa.label || qa.url, reason: check.reason });
      }
    });
  });
  (STORE?.tools || []).forEach((tl) => {
    if (tl.url) {
      const check = fcIsValidExternalUrl(tl.url);
      if (!check.ok) {
        brokenAppUrls.push({ scope: 'tool-link', label: tl.title || tl.name || tl.url, reason: check.reason });
      }
    }
  });
  (STORE?.clientAssets || []).forEach((a) => {
    if (a.url) {
      const check = fcIsValidExternalUrl(a.url);
      if (!check.ok) {
        brokenAppUrls.push({ scope: 'asset-link', client: a.clientSlug || '', label: a.name || a.url, reason: check.reason });
      }
    }
  });

  // 4) Check localStorage read/write health
  let storageOk = true;
  try {
    localStorage.setItem('__hub_health_ping', '1');
    localStorage.removeItem('__hub_health_ping');
  } catch {
    storageOk = false;
  }

  const hasToken = Boolean(window.HubServices?.getAccessToken?.());
  const badAssets = Object.entries(assetStatus).filter(([, code]) => code !== 200).map(([p, code]) => `${p} (HTTP ${code || 'offline'})`);
  const bsOk = Boolean(serverData?.bootstrap?.grid && serverData?.bootstrap?.utilities && (assetStatus['/vendor/bootstrap-grid.min.css'] ?? 200) === 200 && (assetStatus['/vendor/bootstrap-utilities.min.css'] ?? 200) === 200);
  const manualOk = Boolean(globalThis.HELP_MANUAL_DATA?.ENTRIES?.length && serverData?.helpManual?.loaded !== false && (assetStatus['/help-manual.js'] ?? 200) === 200);
  const geminiConfigured = Boolean(serverData?.gemini?.configured ?? (aiConfigured === true));
  const clientsList = STORE?.clients || [];
  let clientRed = 0;
  let clientWarn = 0;
  clientsList.forEach((c) => {
    const hs = typeof getClientHsBadge === 'function' ? getClientHsBadge(c) : { state: 'off' };
    const gh = typeof getClientGitBadge === 'function' ? getClientGitBadge(c) : { state: 'off' };
    if (hs.state === 'error' || hs.state === 'red' || gh.state === 'error' || gh.state === 'red') clientRed++;
    else if (hs.state === 'warn' || hs.state === 'orange' || gh.state === 'warn' || gh.state === 'orange') clientWarn++;
  });
  const secretGuardOk = typeof assertNoSecrets === 'function';
  const lockEnabled = Boolean(serverData?.appLock?.passwordSet || appLockConfig?.enabled);
  const lockRecoveryOk = Boolean(serverData?.appLock?.recoverySet);
  const vaultItems = Array.isArray(STORE?.vault?.trash) ? STORE.vault.trash.length : 0;
  const criticalTasks = (STORE?.tasks || []).filter((t) => t.status !== 'done' && (t.priority === 'urgent' || t.status === 'blocked')).length;

  const nodeStatus = {};
  const setStatus = (id, state, summary, issues = []) => {
    const vis = getStatusVisual(state);
    nodeStatus[id] = { state, label: vis.label, summary, issues };
  };

  // Tech & Principles
  setStatus('tech-stack',
    (!serverReachable || !bsOk || badAssets.length > 0) ? 'error' : 'ok',
    !serverReachable ? 'Server offline / unreachable' : (!bsOk ? 'Bootstrap CSS missing' : (badAssets.length ? `${badAssets.length} broken asset(s)` : 'Server & Bootstrap 5.3.9 healthy')),
    [...(!serverReachable ? ['Local API server did not respond'] : []), ...(!bsOk ? ['Bootstrap 5 grid/utilities CSS missing or 404'] : []), ...badAssets.map((a) => `Broken asset: ${a}`)]
  );
  setStatus('local-first', storageOk ? 'ok' : 'error', storageOk ? 'localStorage read/write OK' : 'localStorage blocked or full', storageOk ? [] : ['Browser refused localStorage write — changes may not save']);
  setStatus('undo-loop', typeof pushUndo === 'function' ? 'ok' : 'error', typeof pushUndo === 'function' ? 'Undo stack active' : 'Undo handler missing', typeof pushUndo === 'function' ? [] : ['pushUndo function unavailable']);
  setStatus('cta-guard', typeof showModal === 'function' ? 'ok' : 'error', typeof showModal === 'function' ? 'Modal & action guards active' : 'Modal guard missing', typeof showModal === 'function' ? [] : ['showModal unavailable']);
  setStatus('help-engine', manualOk ? 'ok' : 'error', manualOk ? `${globalThis.HELP_MANUAL_DATA.ENTRIES.length} guides searchable` : 'Help Manual failed to load', manualOk ? [] : ['help-manual.js or /api/help-manual failed']);
  setStatus('principles', fcCombineWorst(['tech-stack', 'local-first', 'undo-loop', 'cta-guard', 'help-engine'].map((k) => nodeStatus[k].state)), 'Core runtime & offline stack', []);

  // Auth, Security & Guardrails
  const fbPresent = Boolean(serverData?.firebaseConfig?.present);
  setStatus('firebase-auth',
    !fbPresent ? 'warn' : (hasToken ? 'ok' : 'warn'),
    !fbPresent ? 'Firebase config not added (local mode)' : (hasToken ? 'Google OAuth connected' : 'Signed out — local-only mode'),
    !fbPresent ? ['firebase-applet-config.json not found — running locally'] : (!hasToken ? ['Sign in with Google to enable live Gmail, Sheets & Calendar sync'] : [])
  );
  setStatus('secret-guard',
    !secretGuardOk ? 'error' : (fcSecretHitCount > 0 ? 'warn' : 'ok'),
    !secretGuardOk ? 'Secret Guard missing!' : (fcSecretHitCount > 0 ? `${fcSecretHitCount} blocked attempt(s) this session` : 'Scanning all forms & AI prompts'),
    !secretGuardOk ? ['assertNoSecrets() missing'] : (fcSecretHitCount > 0 ? [`Latest block: ${fcLastSecretHitLabel}`] : [])
  );
  setStatus('workspace-lock',
    (lockEnabled && !lockRecoveryOk) ? 'warn' : (lockEnabled ? 'ok' : 'warn'),
    lockEnabled ? (lockRecoveryOk ? 'App Lock + Recovery Key set' : 'Lock ON, no Recovery Key') : 'App Lock currently disabled',
    lockEnabled && !lockRecoveryOk ? ['Add APP_LOCK_RECOVERY_KEY so forgotten passwords can be recovered'] : (!lockEnabled ? ['Optional: enable App Lock in Settings & Rules'] : [])
  );
  setStatus('enc-backup', (window.crypto && window.crypto.subtle) ? 'ok' : 'warn', (window.crypto && window.crypto.subtle) ? 'Web Crypto AES-256 ready' : 'Web Crypto unavailable', (window.crypto && window.crypto.subtle) ? [] : ['Requires HTTPS or localhost for encrypted backups']);
  setStatus('vault-safety', Array.isArray(STORE?.vault?.trash) ? 'ok' : 'warn', `${vaultItems} item(s) in Trash`, []);
  setStatus('auth-security', fcCombineWorst(['firebase-auth', 'secret-guard', 'workspace-lock', 'enc-backup', 'vault-safety'].map((k) => nodeStatus[k].state)), 'Security & access boundaries', []);

  // Core Features & Broken Link Checks
  const clientIssues = [];
  if (clientRed > 0) clientIssues.push(`${clientRed} client(s) in red sync/error state`);
  if (clientWarn > 0) clientIssues.push(`${clientWarn} client(s) out of sync or unlinked`);
  const clientLinkBroken = brokenAppUrls.filter((b) => b.scope === 'client-link');
  clientLinkBroken.forEach((b) => clientIssues.push(`Broken client link (${b.client}): ${b.label} — ${b.reason}`));
  setStatus('clients-rail',
    (clientRed > 0 || clientLinkBroken.length > 0) ? 'error' : (clientWarn > 0 || !clientsList.length ? 'warn' : 'ok'),
    clientLinkBroken.length ? `${clientLinkBroken.length} broken link(s)` : (clientRed ? `${clientRed} client error(s)` : `${clientsList.length} client(s) healthy`),
    clientIssues
  );
  setStatus('tasks-board', document.getElementById('board') ? (criticalTasks > 0 ? 'warn' : 'ok') : 'error', !document.getElementById('board') ? 'Board container missing' : (criticalTasks > 0 ? `${criticalTasks} urgent/blocked task(s)` : `${(STORE?.tasks || []).length} tasks OK`), !document.getElementById('board') ? ['DOM #board missing'] : []);
  setStatus('columns-custom', Array.isArray(COLS) && COLS.length ? 'ok' : 'error', `${allVisibleCols().length} visible / ${HIDDEN_COLS.size} hidden`, []);
  setStatus('subtask-tree', typeof normalizeSubtask === 'function' ? 'ok' : 'error', 'Subtask waterfall ready', []);
  setStatus('task-timer', STORE?.activeTimer ? 'ok' : 'ok', STORE?.activeTimer ? 'Timer running live' : 'Timer idle & ready', []);
  const assetBroken = brokenAppUrls.filter((b) => b.scope === 'asset-link');
  const docsDb = serverData?.clientDocsDb;
  const docsDbOk = Boolean(docsDb?.ok);
  const docsDbErr = docsDb && !docsDb.ok;
  const docsIssues = [
    ...assetBroken.map((b) => `Broken asset link (${b.client || 'all'}): ${b.label} — ${b.reason}`),
    ...(docsDbErr ? ['SQLite integrity check reported an error'] : []),
    ...(!docsDbOk && serverReachable ? ['SQLite client docs database unreachable'] : []),
  ];
  setStatus('docs-assets',
    (assetBroken.length || docsDbErr || (serverReachable && !docsDbOk)) ? 'error' : (docsDb?.encryptedAtRest ? 'ok' : (docsDbOk ? 'ok' : 'warn')),
    assetBroken.length
      ? `${assetBroken.length} broken asset URL(s)`
      : (docsDbOk
          ? `SQLite ${docsDb.encryptedAtRest ? 'AES-256' : 'WAL'} OK · ${docsDb.activeDocs} doc(s)`
          : `${(STORE?.clientDocs || []).length} docs · ${(STORE?.clientAssets || []).length} assets`),
    docsIssues
  );
  const toolBroken = brokenAppUrls.filter((b) => b.scope === 'tool-link');
  setStatus('tools-hub', toolBroken.length ? 'error' : 'ok', toolBroken.length ? `${toolBroken.length} broken tool link(s)` : `${(STORE?.tools || []).length} tools OK`, toolBroken.map((b) => `Broken tool URL: ${b.label} — ${b.reason}`));
  setStatus('cli-hub', isModuleEnabled('cli') ? 'ok' : 'warn', isModuleEnabled('cli') ? 'HubSpot CLI hub enabled' : 'Module disabled in Settings', []);
  setStatus('daily-reports', isModuleEnabled('updates') ? 'ok' : 'warn', isModuleEnabled('updates') ? 'Reports & updates ready' : 'Module disabled in Settings', []);
  setStatus('demo-toggle', 'ok', 'Toggleable demo dataset', []);
  setStatus('core-features', fcCombineWorst(['clients-rail', 'tasks-board', 'columns-custom', 'subtask-tree', 'task-timer', 'docs-assets', 'tools-hub', 'cli-hub', 'daily-reports'].map((k) => nodeStatus[k].state)), 'Workspace modules & links', brokenAppUrls.map((b) => `Broken URL: ${b.label} (${b.reason})`));

  // Integrations & AI
  setStatus('ai-assistant',
    !serverReachable ? 'error' : (!geminiConfigured ? 'error' : (aiError ? 'error' : 'ok')),
    !serverReachable ? 'Server offline' : (!geminiConfigured ? 'GEMINI_API_KEY missing' : (aiError ? String(aiError).slice(0, 60) : 'Gemini AI configured & ready')),
    !serverReachable ? ['Server unreachable'] : (!geminiConfigured ? ['Set GEMINI_API_KEY in Settings > Secrets'] : (aiError ? [String(aiError)] : []))
  );
  setStatus('ai-guardrails', typeof assertNoSecrets === 'function' ? 'ok' : 'error', 'Human-only gates enforced', []);
  setStatus('gmail-sync',
    gmailError ? 'error' : (!hasToken ? 'warn' : 'ok'),
    gmailError ? 'Gmail sync error' : (!hasToken ? 'Not connected (OAuth signed out)' : 'Connected & error-free'),
    gmailError ? [String(gmailError)] : (!hasToken ? ['Connect Google OAuth to sync Gmail inbox'] : [])
  );
  setStatus('sheets-sync',
    sheetSyncState === 'error' || sheetSyncError ? 'error' : (!hasToken || sheetSyncState === 'idle' ? 'warn' : 'ok'),
    sheetSyncError ? 'Sheets sync failed' : (!hasToken ? 'OAuth signed out' : (sheetSyncState === 'ok' ? 'Synced cleanly' : 'Not synced yet')),
    sheetSyncError ? [String(sheetSyncError)] : (!hasToken ? ['Connect Google OAuth to sync Google Sheets'] : [])
  );
  setStatus('calendar-sync',
    calendarError ? 'error' : (!hasToken ? 'warn' : (calendarLoadedKey ? 'ok' : 'warn')),
    calendarError ? 'Calendar sync error' : (!hasToken ? 'OAuth signed out' : (calendarLoadedKey ? `${calendarEvents.length} event(s) loaded` : 'Not fetched yet')),
    calendarError ? [String(calendarError)] : (!hasToken ? ['Connect Google OAuth to sync Google Calendar'] : [])
  );
  setStatus('integrations', fcCombineWorst(['ai-assistant', 'ai-guardrails', 'gmail-sync', 'sheets-sync', 'calendar-sync'].map((k) => nodeStatus[k].state)), 'AI, Gmail, Sheets & Calendar', []);

  // Failure & Recovery Path Monitors (GREEN = clear, ORANGE = watch, RED = actively failing!)
  setStatus('fail-missing-key', geminiConfigured ? 'ok' : 'error', geminiConfigured ? 'OK — key configured' : 'ACTIVE — key missing', geminiConfigured ? [] : ['AI features cannot run until GEMINI_API_KEY is set']);
  setStatus('fail-secret-hit', fcSecretHitCount > 0 ? 'warn' : 'ok', fcSecretHitCount > 0 ? `${fcSecretHitCount} hit(s) blocked` : 'OK — zero leaks blocked', fcSecretHitCount > 0 ? [`Latest: ${fcLastSecretHitLabel}`] : []);
  setStatus('fail-oauth', (gmailError || calendarError || sheetSyncError) ? 'error' : (!hasToken ? 'warn' : 'ok'), (gmailError || calendarError || sheetSyncError) ? 'ACTIVE — sync error' : (!hasToken ? 'Offline / signed out' : 'OK — OAuth active'), [...(gmailError ? [`Gmail: ${gmailError}`] : []), ...(calendarError ? [`Calendar: ${calendarError}`] : []), ...(sheetSyncError ? [`Sheets: ${sheetSyncError}`] : [])]);
  setStatus('fail-upstream', (!serverReachable || badAssets.length || fcRuntimeErrors.length) ? 'error' : 'ok', (!serverReachable || badAssets.length) ? 'ACTIVE — server/asset error' : (fcRuntimeErrors.length ? `${fcRuntimeErrors.length} runtime error(s)` : 'OK — zero fetch/JS errors'), [...(!serverReachable ? ['Server /api/system/health unreachable'] : []), ...badAssets.map((a) => `Asset failed: ${a}`), ...fcRuntimeErrors.slice(0, 5).map((e) => `${e.kind}: ${e.message}`)]);
  setStatus('fail-validation', (brokenFlowLinks.length || brokenAppUrls.length) ? 'error' : 'ok', (brokenFlowLinks.length || brokenAppUrls.length) ? `${brokenFlowLinks.length + brokenAppUrls.length} broken link(s)` : 'OK — all links valid', [...brokenFlowLinks.map((b) => `${b.nodeId}: ${b.detail}`), ...brokenAppUrls.map((b) => `${b.label}: ${b.reason}`)]);
  setStatus('failure-flows', fcCombineWorst(['fail-missing-key', 'fail-secret-hit', 'fail-oauth', 'fail-upstream', 'fail-validation'].map((k) => nodeStatus[k].state)), 'Live failure monitor', []);

  // Any custom / dynamic nodes get link-check status
  allNodes.forEach((n) => {
    if (nodeStatus[n.id]) return;
    const myBroken = brokenFlowLinks.filter((b) => b.nodeId === n.id).map((b) => b.detail);
    setStatus(n.id, myBroken.length ? 'error' : 'ok', myBroken.length ? `${myBroken.length} broken link(s)` : 'Custom node OK', myBroken);
  });

  // Root overall system status
  const pillarStates = ['principles', 'auth-security', 'core-features', 'integrations', 'failure-flows'].map((k) => nodeStatus[k].state);
  const rootState = fcCombineWorst(pillarStates);
  const counts = { ok: 0, warn: 0, error: 0 };
  allNodes.forEach((n) => {
    if (n.id === 'root') return;
    const st = nodeStatus[n.id]?.state || 'ok';
    counts[st] = (counts[st] || 0) + 1;
  });
  setStatus('root', rootState,
    rootState === 'error' ? `${counts.error} critical issue(s) found` : (rootState === 'warn' ? `${counts.warn} warning(s) to check` : 'All services running smoothly'),
    []
  );

  fcHealthReport = {
    checkedAt: new Date().toLocaleTimeString(),
    serverReachable,
    serverData,
    assetStatus,
    brokenFlowLinks,
    brokenAppUrls,
    nodeStatus,
    counts,
  };
  fcHealthScanning = false;
  if (currentView === 'flowchart') renderFlowchartView();
}

function getFlowCatMeta(cat) {
  switch (cat) {
    case 'core': return { label: 'Core', color: '#38bdf8', glow: 'rgba(56, 189, 248, 0.35)' };
    case 'tech': return { label: 'Tech', color: '#818cf8', glow: 'rgba(129, 140, 248, 0.32)' };
    case 'loop': return { label: 'Loop', color: '#fbbf24', glow: 'rgba(251, 191, 36, 0.32)' };
    case 'security': return { label: 'Security', color: '#c084fc', glow: 'rgba(192, 132, 252, 0.34)' };
    case 'integration': return { label: 'Integration', color: '#34d399', glow: 'rgba(52, 211, 153, 0.34)' };
    case 'failure': return { label: 'Failure Path', color: '#fb7185', glow: 'rgba(251, 113, 133, 0.35)' };
    default: return { label: 'Feature', color: '#7dd3fc', glow: 'rgba(125, 211, 252, 0.32)' };
  }
}

function getVisibleFlowColumns(allNodes) {
  const byId = new Map(allNodes.map((n) => [n.id, n]));
  const childrenMap = new Map();
  for (const n of allNodes) {
    const p = n.parent && byId.has(n.parent) ? n.parent : (n.id === 'root' ? null : 'root');
    if (p) {
      if (!childrenMap.has(p)) childrenMap.set(p, []);
      childrenMap.get(p).push(n);
    }
  }

  const q = fcSearch.trim().toLowerCase();
  const matchesFilter = (n) => {
    if (fcFilter === 'status-error' && getFlowNodeHealth(n.id).state !== 'error') return false;
    if (fcFilter === 'status-warn' && getFlowNodeHealth(n.id).state !== 'warn') return false;
    if (fcFilter === 'status-ok' && getFlowNodeHealth(n.id).state !== 'ok') return false;
    if (fcFilter === 'custom' && !n.isCustom) return false;
    if (fcFilter !== 'all' && fcFilter !== 'custom' && !fcFilter.startsWith('status-') && n.category !== fcFilter) return false;
    if (q) {
      const hl = getFlowNodeHealth(n.id);
      const hay = `${n.id} ${n.title} ${n.subtitle || ''} ${n.purpose || ''} ${hl.summary || ''} ${(hl.issues || []).join(' ')} ${(n.tech || []).join(' ')} ${(n.steps || []).join(' ')} ${n.onFail || ''}`.toLowerCase();
      if (!hay.includes(q)) return false;
    }
    return true;
  };

  // BFS waterfall depth columns obeying expand/collapse state (or auto-expanding on search/filter)
  const isFiltering = Boolean(q || fcFilter !== 'all');
  const cols = [[], [], [], []];
  const visibleIds = new Set();

  if (isFiltering) {
    allNodes.forEach((n) => {
      if (n.id === 'root' || matchesFilter(n)) {
        visibleIds.add(n.id);
        let d = 0;
        let cur = n;
        const guard = new Set();
        while (cur?.parent && byId.has(cur.parent) && !guard.has(cur.id)) {
          guard.add(cur.id);
          d++;
          cur = byId.get(cur.parent);
        }
        const bucket = Math.min(3, d);
        cols[bucket].push(n);
      }
    });
  } else {
    const queue = [{ id: 'root', depth: 0 }];
    const seen = new Set();
    while (queue.length) {
      const { id, depth } = queue.shift();
      if (seen.has(id)) continue;
      seen.add(id);
      const node = byId.get(id);
      if (!node) continue;
      visibleIds.add(id);
      cols[Math.min(3, depth)].push(node);
      if (fcExpanded.has(id)) {
        const kids = childrenMap.get(id) || [];
        kids.forEach((k) => queue.push({ id: k.id, depth: depth + 1 }));
      }
    }
  }

  return { cols: cols.filter((c) => c.length > 0), childrenMap, visibleIds, byId };
}

function toggleFlowNode(nodeId, ev) {
  if (ev) ev.stopPropagation();
  const allNodes = getAllFlowNodes();
  const hasKids = allNodes.some((n) => n.parent === nodeId);
  fcSelectedId = nodeId;
  fcInspectorOpen = true;
  if (hasKids) {
    if (fcExpanded.has(nodeId) && nodeId !== 'root' && ev?.currentTarget?.dataset?.toggleOnly === '1') {
      fcExpanded.delete(nodeId);
    } else if (ev?.currentTarget?.dataset?.toggleOnly === '1') {
      fcExpanded.add(nodeId);
    } else {
      if (fcExpanded.has(nodeId) && nodeId !== 'root') fcExpanded.delete(nodeId);
      else fcExpanded.add(nodeId);
    }
  }
  renderFlowchartView();
}

function closeFlowInspector() {
  if (!fcInspectorOpen) return;
  fcInspectorOpen = false;
  const insp = document.getElementById('fcInspector');
  if (insp) {
    insp.classList.remove('is-open');
    insp.setAttribute('aria-hidden', 'true');
  }
  document.querySelectorAll('.fc-node.is-selected').forEach((el) => el.classList.remove('is-selected'));
}

function expandAllFlowNodes() {
  getAllFlowNodes().forEach((n) => fcExpanded.add(n.id));
  renderFlowchartView();
}

function collapseToCoreFlowNodes() {
  fcExpanded = new Set(['root']);
  fcSelectedId = 'root';
  fcInspectorOpen = false;
  renderFlowchartView();
}

function setFlowZoom(nextZoom) {
  fcZoom = Math.max(0.65, Math.min(1.4, Math.round(nextZoom * 20) / 20));
  const stage = document.getElementById('fcStageInner');
  if (stage) stage.style.transform = `scale(${fcZoom})`;
  const lbl = document.getElementById('fcZoomLbl');
  if (lbl) lbl.textContent = `${Math.round(fcZoom * 100)}%`;
  requestAnimationFrame(drawFlowchartWires);
}

function jumpToFlowNode(nodeId) {
  const all = getAllFlowNodes();
  const byId = new Map(all.map((n) => [n.id, n]));
  let cur = byId.get(nodeId);
  const guard = new Set();
  while (cur && !guard.has(cur.id)) {
    guard.add(cur.id);
    fcExpanded.add(cur.id);
    cur = cur.parent ? byId.get(cur.parent) : null;
  }
  fcSelectedId = nodeId;
  fcInspectorOpen = true;
  fcFilter = 'all';
  fcSearch = '';
  renderFlowchartView();
}

function openAddFlowNodeModal() {
  ensureFlowNodesArray();
  const all = getAllFlowNodes();
  const sel = document.getElementById('fnParent');
  if (sel) {
    sel.innerHTML = all.map((n) => `<option value="${esc(n.id)}" ${n.id === fcSelectedId ? 'selected' : ''}>${esc(n.title)} (${esc(n.id)})</option>`).join('');
  }
  ['fnTitle', 'fnLinks', 'fnPurpose', 'fnSteps', 'fnEdits', 'fnTech', 'fnFail'].forEach((id) => {
    const el = document.getElementById(id);
    if (el) el.value = '';
  });
  const ab = document.getElementById('fnSecretAlert');
  if (ab) { ab.hidden = true; ab.textContent = ''; }
  showModal('addFlowNodeOverlay', 'fnTitle');
}

function saveCustomFlowNode() {
  ensureFlowNodesArray();
  const title = document.getElementById('fnTitle').value.trim().slice(0, 80);
  const category = document.getElementById('fnCategory').value || 'feature';
  const parent = document.getElementById('fnParent').value || 'core-features';
  const links = document.getElementById('fnLinks').value.split(',').map((s) => s.trim()).filter(Boolean);
  const purpose = document.getElementById('fnPurpose').value.trim().slice(0, 320);
  const steps = document.getElementById('fnSteps').value.split('\n').map((s) => s.trim()).filter(Boolean);
  const editOptions = document.getElementById('fnEdits').value.split(',').map((s) => s.trim()).filter(Boolean);
  const tech = document.getElementById('fnTech').value.split(',').map((s) => s.trim()).filter(Boolean);
  const onFail = document.getElementById('fnFail').value.trim().slice(0, 240);

  if (!title) { toast('Enter a feature node title'); return; }
  if (!assertNoSecrets({ Title: title, Purpose: purpose, Steps: steps.join(' '), Tech: tech.join(' '), Fail: onFail }, 'flowchart node', { alertElId: 'fnSecretAlert' })) {
    return;
  }
  const node = {
    id: `custom-${Date.now().toString(36)}`,
    parent, category, title,
    subtitle: 'Custom added feature',
    purpose: purpose || 'Custom dashboard capability added to the live dependency map.',
    trigger: 'Custom trigger',
    steps, loops: [], editOptions, tech, links,
    onFail: onFail || 'Displays error notice and keeps prior state intact.',
    recovery: 'Retry or Undo last change.',
    boundary: 'Secret Guard enforced.',
    isCustom: true,
  };
  STORE.customFlowNodes.push(node);
  fcExpanded.add(parent);
  fcSelectedId = node.id;
  persistLocal({ triggerAutoSync: false });
  closeModal('addFlowNodeOverlay');
  renderFlowchartView();
  toast(`Added "${title}" to Flowchart`);
}

function deleteCustomFlowNode(id) {
  ensureFlowNodesArray();
  const prev = STORE.customFlowNodes.find((n) => n.id === id);
  if (!prev) return;
  const snap = JSON.parse(JSON.stringify(prev));
  STORE.customFlowNodes = STORE.customFlowNodes.filter((n) => n.id !== id);
  if (fcSelectedId === id) fcSelectedId = 'root';
  persistLocal({ triggerAutoSync: false });
  pushUndo(`Remove flow node "${snap.title}"`, () => {
    STORE.customFlowNodes.push(snap);
    persistLocal({ triggerAutoSync: false });
    if (currentView === 'flowchart') renderFlowchartView();
  });
  renderFlowchartView();
  toast(`Removed "${snap.title}"`, { undo: true });
}

function drawFlowchartWires() {
  const svg = document.getElementById('fcWiresSvg');
  const inner = document.getElementById('fcStageInner');
  if (!svg || !inner) return;
  const innerRect = inner.getBoundingClientRect();
  const w = Math.max(inner.scrollWidth, innerRect.width / fcZoom);
  const h = Math.max(inner.scrollHeight, innerRect.height / fcZoom);
  svg.setAttribute('viewBox', `0 0 ${Math.ceil(w)} ${Math.ceil(h)}`);
  svg.style.width = `${Math.ceil(w)}px`;
  svg.style.height = `${Math.ceil(h)}px`;

  const allNodes = getAllFlowNodes();
  const nodeEls = new Map();
  inner.querySelectorAll('.fc-node[data-fc-id]').forEach((el) => nodeEls.set(el.dataset.fcId, el));

  const getRel = (el) => {
    const r = el.getBoundingClientRect();
    return {
      left: (r.left - innerRect.left) / fcZoom,
      right: (r.right - innerRect.left) / fcZoom,
      top: (r.top - innerRect.top) / fcZoom,
      bottom: (r.bottom - innerRect.top) / fcZoom,
      cx: (r.left + r.width / 2 - innerRect.left) / fcZoom,
      cy: (r.top + r.height / 2 - innerRect.top) / fcZoom,
    };
  };

  const lite = isLiteModeEnabled();
  const fcDefs = lite ? '' : `<defs>
    <filter id="fcElectronGlow" x="-120%" y="-120%" width="340%" height="340%">
      <feGaussianBlur stdDeviation="2.6" result="eb"/>
      <feMerge><feMergeNode in="eb"/><feMergeNode in="SourceGraphic"/></feMerge>
    </filter>
  </defs>`;
  const paths = fcDefs ? [fcDefs] : [];
  let edgeIdx = 0;

  // 1) Vertically descending waterfall parent -> child edges (static crisp lines in Lite Mode)
  for (const n of allNodes) {
    if (!n.parent || !nodeEls.has(n.id) || !nodeEls.has(n.parent)) continue;
    const pRect = getRel(nodeEls.get(n.parent));
    const cRect = getRel(nodeEls.get(n.id));
    const health = getFlowNodeHealth(n.id);
    const vis = fcHealthReport.checkedAt ? getStatusVisual(health.state) : getFlowCatMeta(n.category);
    const active = fcInspectorOpen && (fcSelectedId === n.id || fcSelectedId === n.parent);
    const vGap = cRect.top - pRect.bottom;
    const dy = Math.max(32, Math.abs(vGap) * 0.54);
    const d = `M ${pRect.cx.toFixed(1)} ${pRect.bottom.toFixed(1)} C ${pRect.cx.toFixed(1)} ${(pRect.bottom + dy).toFixed(1)}, ${cRect.cx.toFixed(1)} ${(cRect.top - dy).toFixed(1)}, ${cRect.cx.toFixed(1)} ${cRect.top.toFixed(1)}`;
    const eDur = active ? '1.35s' : `${(2.05 + (edgeIdx % 3) * 0.32).toFixed(2)}s`;
    const eOff1 = `-${((edgeIdx * 0.37) % 2.1).toFixed(2)}s`;
    const eOff2 = `-${(((edgeIdx * 0.37) + 1.05) % 2.1).toFixed(2)}s`;
    edgeIdx += 1;
    if (lite) {
      paths.push(`<path class="fc-wire-core ${active ? 'is-active' : ''}" d="${d}" stroke="${vis.color}" />`);
      continue;
    }
    paths.push(`<path class="fc-wire-glow ${active ? 'is-active' : ''}" d="${d}" stroke="${vis.color}" />`);
    paths.push(`<path class="fc-wire-core ${active ? 'is-active' : ''}" d="${d}" stroke="${vis.color}" />`);
    paths.push(`<path class="fc-wire-pulse ${active ? 'is-active' : ''}" d="${d}" stroke="${active ? '#ffffff' : vis.color}" />`);
    paths.push(`<g class="fc-electron ${active ? 'is-active' : ''}" filter="url(#fcElectronGlow)">
      <circle r="${active ? '4.8' : '3.6'}" fill="${vis.color}" opacity="${active ? '0.88' : '0.68'}"/>
      <circle r="${active ? '2.1' : '1.5'}" fill="#ffffff"/>
      <animateMotion dur="${eDur}" begin="${eOff1}" repeatCount="indefinite" path="${d}"/>
    </g>`);
    paths.push(`<g class="fc-electron ${active ? 'is-active' : ''}">
      <circle r="${active ? '3.4' : '2.4'}" fill="${vis.color}" opacity="${active ? '0.72' : '0.52'}"/>
      <circle r="${active ? '1.5' : '1.1'}" fill="#ffffff"/>
      <animateMotion dur="${eDur}" begin="${eOff2}" repeatCount="indefinite" path="${d}"/>
    </g>`);
  }

  // 2) Spiderweb cross-dependency arcs
  if (fcShowSpiderweb) {
    const drawn = new Set();
    let webIdx = 0;
    for (const n of allNodes) {
      if (!nodeEls.has(n.id) || !Array.isArray(n.links)) continue;
      for (const targetId of n.links) {
        if (!nodeEls.has(targetId) || targetId === n.parent) continue;
        const pairKey = [n.id, targetId].sort().join('::');
        if (drawn.has(pairKey)) continue;
        drawn.add(pairKey);
        const a = getRel(nodeEls.get(n.id));
        const b = getRel(nodeEls.get(targetId));
        const active = fcInspectorOpen && (fcSelectedId === n.id || fcSelectedId === targetId);
        const meta = getFlowCatMeta(n.category);
        const sameCol = Math.abs(a.cx - b.cx) < 70;
        const mx = (a.cx + b.cx) / 2 + (sameCol ? 42 : 0);
        const my = (a.cy + b.cy) / 2 - (sameCol ? 0 : 28);
        const d = `M ${a.cx.toFixed(1)} ${a.cy.toFixed(1)} Q ${mx.toFixed(1)} ${my.toFixed(1)}, ${b.cx.toFixed(1)} ${b.cy.toFixed(1)}`;
        const wDur = active ? '1.65s' : `${(2.85 + (webIdx % 3) * 0.45).toFixed(2)}s`;
        const wOff = `-${((webIdx * 0.51) % 2.8).toFixed(2)}s`;
        webIdx += 1;
        paths.push(`<path class="fc-web-arc ${active ? 'is-active' : ''}" d="${d}" stroke="${active ? meta.color : 'rgba(125,211,252,0.28)'}" />`);
        if (!lite) {
          paths.push(`<g class="fc-electron fc-electron-web ${active ? 'is-active' : ''}" filter="url(#fcElectronGlow)">
            <circle r="${active ? '4.0' : '2.8'}" fill="${active ? meta.color : '#38bdf8'}" opacity="${active ? '0.85' : '0.6'}"/>
            <circle r="${active ? '1.7' : '1.2'}" fill="#ffffff"/>
            <animateMotion dur="${wDur}" begin="${wOff}" repeatCount="indefinite" path="${d}"/>
          </g>`);
        }
      }
    }
  }

  svg.innerHTML = paths.join('');
}

function renderFlowInspector(node, byId) {
  if (!node) return '';
  const meta = getFlowCatMeta(node.category);
  const health = getFlowNodeHealth(node.id);
  const vis = fcHealthReport.checkedAt ? getStatusVisual(health.state) : meta;
  const parentNode = node.parent ? byId.get(node.parent) : null;
  const kids = getAllFlowNodes().filter((n) => n.parent === node.id);
  const linkNodes = (node.links || []).map((id) => byId.get(id)).filter(Boolean);

  return `
    <div class="fc-insp-head">
      <div class="fc-insp-head-top">
        <div class="fc-insp-badges">
          <span class="fc-cat-tag" style="--fc-c:${vis.color};--fc-g:${vis.glow}">${esc(fcHealthReport.checkedAt ? vis.label : meta.label)}</span>
          <span class="fc-id-tag mono">${esc(node.id)}</span>
          ${node.isCustom ? `<span class="fc-custom-tag">Custom</span>` : ''}
        </div>
        <button type="button" class="close-btn fc-insp-close" onclick="closeFlowInspector()" aria-label="Slide out details panel" title="Slide out panel (Esc or click empty space)">×</button>
      </div>
      <h3 class="fc-insp-title">${esc(node.title)}</h3>
      ${node.subtitle ? `<p class="fc-insp-sub">${esc(node.subtitle)}</p>` : ''}
      <div class="fc-insp-top-actions">
        <button type="button" class="fc-btn-ghost" onclick="runFlowchartHealthScan()" title="Re-run live analyzer check">${fcHealthScanning ? 'Scanning…' : '↻ Re-check'}</button>
        ${node.jumpView ? `<button type="button" class="fc-btn-neon" onclick="setView('${esc(node.jumpView)}')" title="Open this live dashboard view">Open Live View ↗</button>` : ''}
        <button type="button" class="fc-btn-ghost" onclick="openAddFlowNodeModal()" title="Attach a new child feature under this node">+ Add Child</button>
        ${node.isCustom ? `<button type="button" class="fc-btn-danger" onclick="deleteCustomFlowNode('${esc(node.id)}')" title="Remove this custom flowchart node (Undo available)">Remove</button>` : ''}
      </div>
    </div>

    <div class="fc-insp-section fc-insp-health-box is-${esc(fcHealthReport.checkedAt ? health.state : 'pending')}">
      <div class="fc-sec-lbl">Live Analyzer Status</div>
      <div class="fc-insp-health-row">
        <span class="fc-status-dot is-${esc(fcHealthReport.checkedAt ? health.state : 'pending')}"></span>
        <strong>${esc(fcHealthReport.checkedAt ? vis.label : 'Not scanned yet')}</strong>
        <span class="fc-muted mono">${esc(fcHealthReport.checkedAt || '')}</span>
      </div>
      <p class="fc-sec-txt" style="margin-top:5px">${esc(health.summary || 'Run Analyze Now to inspect live connections, broken links, and runtime errors.')}</p>
      ${health.issues?.length ? `<ul class="fc-issue-list">${health.issues.map((iss) => `<li>${esc(iss)}</li>`).join('')}</ul>` : ''}
    </div>

    <div class="fc-insp-section">
      <div class="fc-sec-lbl">General Purpose &amp; Where It Starts</div>
      <p class="fc-sec-txt">${esc(node.purpose || '—')}</p>
      <div class="fc-origin-box"><span>Starts from:</span> <strong>${esc(node.trigger || '—')}</strong></div>
    </div>

    ${node.steps?.length ? `
      <div class="fc-insp-section">
        <div class="fc-sec-lbl">Step-by-Step Waterfall Flow</div>
        <ol class="fc-step-list">${node.steps.map((s) => `<li>${esc(s)}</li>`).join('')}</ol>
      </div>
    ` : ''}

    ${node.loops?.length ? `
      <div class="fc-insp-section">
        <div class="fc-sec-lbl">Feedback Loops</div>
        <ul class="fc-loop-list">${node.loops.map((l) => `<li>${esc(l)}</li>`).join('')}</ul>
      </div>
    ` : ''}

    ${node.editOptions?.length ? `
      <div class="fc-insp-section">
        <div class="fc-sec-lbl">Edit Options</div>
        <div class="fc-chip-row">${node.editOptions.map((e) => `<span class="fc-soft-chip">${esc(e)}</span>`).join('')}</div>
      </div>
    ` : ''}

    ${node.tech?.length ? `
      <div class="fc-insp-section">
        <div class="fc-sec-lbl">Technologies Used</div>
        <div class="fc-chip-row">${node.tech.map((t) => `<span class="fc-tech-chip mono">${esc(t)}</span>`).join('')}</div>
      </div>
    ` : ''}

    <div class="fc-insp-section fc-fail-box">
      <div class="fc-sec-lbl">If It Fails → Recovery Waterfall</div>
      <p class="fc-sec-txt"><strong>What happens:</strong> ${esc(node.onFail || 'Contained gracefully.')}</p>
      <p class="fc-sec-txt" style="margin-top:6px"><strong>Recovery:</strong> ${esc(node.recovery || 'Retry or Undo.')}</p>
      <p class="fc-sec-txt fc-bound" style="margin-top:6px"><strong>Boundary:</strong> ${esc(node.boundary || 'Secret Guard enforced.')}</p>
    </div>

    <div class="fc-insp-section">
      <div class="fc-sec-lbl">Dependencies &amp; Spiderweb Links</div>
      <div class="fc-dep-links">
        ${parentNode ? `<button type="button" class="fc-dep-btn" onclick="jumpToFlowNode('${esc(parentNode.id)}')" title="Jump to parent node">↑ Parent: ${esc(parentNode.title)}</button>` : ''}
        ${kids.map((k) => `<button type="button" class="fc-dep-btn" onclick="jumpToFlowNode('${esc(k.id)}')" title="Jump to child dependency">↓ ${esc(k.title)}</button>`).join('')}
        ${linkNodes.map((lk) => `<button type="button" class="fc-dep-btn web" onclick="jumpToFlowNode('${esc(lk.id)}')" title="Follow spiderweb dependency link">◈ ${esc(lk.title)}</button>`).join('')}
        ${!parentNode && !kids.length && !linkNodes.length ? `<span class="fc-muted">No linked dependencies</span>` : ''}
      </div>
    </div>
  `;
}

function renderFlowchartView() {
  const wrap = document.getElementById('flowchartWrap');
  if (!wrap) return;
  if (!fcHealthReport.checkedAt && !fcHealthScanning) {
    setTimeout(() => runFlowchartHealthScan({ probeAssets: true }), 40);
  }
  const allNodes = getAllFlowNodes();
  const { cols, childrenMap, byId } = getVisibleFlowColumns(allNodes);
  if (!byId.has(fcSelectedId)) fcSelectedId = 'root';
  const selectedNode = byId.get(fcSelectedId) || allNodes[0];
  const counts = fcHealthReport.counts || { ok: 0, warn: 0, error: 0 };
  const flaggedNodes = fcHealthReport.checkedAt
    ? allNodes.filter((n) => n.id !== 'root' && ['error', 'warn'].includes(getFlowNodeHealth(n.id).state))
        .sort((a, b) => (getFlowNodeHealth(a.id).state === 'error' ? -1 : 1) - (getFlowNodeHealth(b.id).state === 'error' ? -1 : 1))
    : [];

  wrap.innerHTML = `
    <div class="fc-shell">
      <div class="fc-topbar">
        <div class="fc-title-block">
          <div class="fc-eyebrow">LIVE APP ANALYZER &amp; DEBUGGER FLOWCHART</div>
          <h2 class="fc-heading">System Waterfall Flowchart <span class="fc-count mono">${allNodes.length} nodes</span></h2>
        </div>
        <div class="fc-controls">
          <button type="button" class="fc-btn-neon" onclick="runFlowchartHealthScan({probeAssets:true})" ${fcHealthScanning ? 'disabled' : ''} title="Run live check against server, assets, broken links, integrations & runtime errors">${fcHealthScanning ? 'Scanning…' : '↻ Analyze Now'}</button>
          <input type="search" class="fc-search" id="fcSearchInput" value="${esc(fcSearch)}" placeholder="Search services, errors, links…" title="Filter nodes by name, error, technology, or failure path" oninput="fcSearch=this.value;renderFlowchartView()">
          <button type="button" class="fc-btn-ghost ${fcShowSpiderweb ? 'active' : ''}" onclick="fcShowSpiderweb=!fcShowSpiderweb;drawFlowchartWires();this.classList.toggle('active',fcShowSpiderweb)" title="Toggle spiderweb cross-dependency arcs between related systems">Spiderweb</button>
          <button type="button" class="fc-btn-ghost" onclick="expandAllFlowNodes()" title="Expand every branch and dependency tree">Expand All</button>
          <button type="button" class="fc-btn-ghost" onclick="collapseToCoreFlowNodes()" title="Collapse tree back to top-level pillars">Collapse</button>
          <div class="fc-zoom-group" role="group" aria-label="Canvas zoom">
            <button type="button" class="fc-btn-ghost" onclick="setFlowZoom(fcZoom-0.1)" title="Zoom out">−</button>
            <span class="fc-zoom-lbl mono" id="fcZoomLbl">${Math.round(fcZoom * 100)}%</span>
            <button type="button" class="fc-btn-ghost" onclick="setFlowZoom(fcZoom+0.1)" title="Zoom in">+</button>
          </div>
          <button type="button" class="fc-btn-ghost" onclick="openAddFlowNodeModal()" title="Add a new feature or future integration node to the live flowchart">+ Add Feature</button>
        </div>
      </div>

      <div class="fc-health-strip">
        <button type="button" class="fc-health-pill is-ok ${fcFilter === 'status-ok' ? 'active' : ''}" onclick="fcFilter=fcFilter==='status-ok'?'all':'status-ok';renderFlowchartView()"><span class="fc-status-dot is-ok"></span>${counts.ok} Running</button>
        <button type="button" class="fc-health-pill is-warn ${fcFilter === 'status-warn' ? 'active' : ''}" onclick="fcFilter=fcFilter==='status-warn'?'all':'status-warn';renderFlowchartView()"><span class="fc-status-dot is-warn"></span>${counts.warn} Warnings</button>
        <button type="button" class="fc-health-pill is-error ${fcFilter === 'status-error' ? 'active' : ''}" onclick="fcFilter=fcFilter==='status-error'?'all':'status-error';renderFlowchartView()"><span class="fc-status-dot is-error"></span>${counts.error} Critical</button>
        <span class="fc-health-meta mono">${fcHealthScanning ? 'Running live health scan…' : (fcHealthReport.checkedAt ? `Last scan: ${esc(fcHealthReport.checkedAt)} · ${fcRuntimeErrors.length} JS error(s) · ${fcHealthReport.brokenAppUrls.length + fcHealthReport.brokenFlowLinks.length} broken link(s)` : 'Preparing live scan…')}</span>
        ${flaggedNodes.length ? `<button type="button" class="fc-btn-ghost" style="margin-left:auto" onclick="fcIssuesExpanded=!fcIssuesExpanded;renderFlowchartView()">${fcIssuesExpanded ? 'Hide Issues' : `Debug ${flaggedNodes.length} Issue${flaggedNodes.length === 1 ? '' : 's'}`}</button>` : ''}
      </div>

      ${(flaggedNodes.length && fcIssuesExpanded) ? `
        <div class="fc-issues-bar">
          ${flaggedNodes.map((n) => {
            const hl = getFlowNodeHealth(n.id);
            return `<button type="button" class="fc-issue-chip is-${hl.state}" onclick="jumpToFlowNode('${esc(n.id)}')">
              <span class="fc-status-dot is-${hl.state}"></span>
              <strong>${esc(n.title)}</strong>
              <span>${esc(hl.summary || '')}</span>
            </button>`;
          }).join('')}
        </div>
      ` : ''}

      <div class="fc-filter-bar" role="group" aria-label="Filter flowchart category">
        ${[
          ['all', 'All Systems'],
          ['status-error', 'Critical Errors'],
          ['status-warn', 'Warnings'],
          ['status-ok', 'Running'],
          ['core', 'Core'],
          ['tech', 'Technologies'],
          ['feature', 'Features'],
          ['integration', 'Integrations'],
          ['security', 'Security'],
          ['loop', 'Loops'],
          ['failure', 'Failures & Recovery'],
          ['custom', 'Custom Added'],
        ].map(([id, lbl]) => `<button type="button" class="fc-filter-chip ${fcFilter === id ? 'active' : ''}" onclick="fcFilter='${id}';renderFlowchartView()" title="Filter flowchart to ${esc(lbl)}">${lbl}</button>`).join('')}
      </div>

      <div class="fc-workspace">
        <div class="fc-canvas" id="fcCanvas" onclick="if(!event.target.closest('.fc-node, button, input, select, a')) closeFlowInspector();">
          <div class="fc-stage-inner" id="fcStageInner" style="transform:scale(${fcZoom});transform-origin:top left">
            <svg class="fc-wires-svg" id="fcWiresSvg" aria-hidden="true"></svg>
            <div class="fc-cols">
              ${cols.map((colNodes, ci) => `
                <div class="fc-col" data-depth="${ci}">
                  <div class="fc-col-lbl mono">${['ORIGIN', 'PILLARS', 'MODULES & FLOWS', 'RECOVERY & DETAILS'][ci] || 'DETAILS'}</div>
                  <div class="fc-tier-nodes">
                    ${colNodes.map((n) => {
                      const meta = getFlowCatMeta(n.category);
                      const health = getFlowNodeHealth(n.id);
                      const vis = fcHealthReport.checkedAt ? getStatusVisual(health.state) : meta;
                      const kids = childrenMap.get(n.id) || [];
                      const expanded = fcExpanded.has(n.id);
                      const selected = fcInspectorOpen && fcSelectedId === n.id;
                      const linkedToSelected = fcInspectorOpen && selectedNode && (
                        (selectedNode.links || []).includes(n.id) ||
                        (n.links || []).includes(selectedNode.id) ||
                        selectedNode.parent === n.id ||
                        n.parent === selectedNode.id
                      );
                      return `
                        <div class="fc-node fc-status-${esc(fcHealthReport.checkedAt ? health.state : 'pending')} ${selected ? 'is-selected' : ''} ${linkedToSelected ? 'is-linked' : ''}" data-fc-id="${esc(n.id)}" style="--fc-c:${vis.color};--fc-g:${vis.glow}" role="button" tabindex="0" onclick="toggleFlowNode('${esc(n.id)}', event)" onkeydown="if(event.key==='Enter'||event.key===' '){event.preventDefault();toggleFlowNode('${esc(n.id)}',event);}" title="${esc(n.title)} — ${esc(health.summary || '')}">
                          <div class="fc-node-top">
                            <span class="fc-node-cat"><span class="fc-status-dot is-${esc(fcHealthReport.checkedAt ? health.state : 'pending')}"></span>${esc(fcHealthReport.checkedAt ? vis.label : meta.label)}</span>
                            ${kids.length ? `<span class="fc-node-kids mono">${expanded ? '−' : '+'} ${kids.length}</span>` : ''}
                          </div>
                          <div class="fc-node-title">${esc(n.title)}</div>
                          <div class="fc-node-sub">${esc(fcHealthReport.checkedAt ? (health.summary || n.subtitle || '') : (n.subtitle || ''))}</div>
                        </div>
                      `;
                    }).join('')}
                  </div>
                </div>
              `).join('')}
            </div>
          </div>
        </div>

        <aside class="fc-inspector${fcInspectorOpen ? ' is-open' : ''}" id="fcInspector" aria-label="Selected node details" aria-hidden="${fcInspectorOpen ? 'false' : 'true'}">
          ${renderFlowInspector(selectedNode, byId)}
        </aside>
      </div>
    </div>
  `;

  requestAnimationFrame(() => {
    drawFlowchartWires();
    const canvas = document.getElementById('fcCanvas');
    if (canvas && typeof ResizeObserver !== 'undefined') {
      if (fcResizeObs) fcResizeObs.disconnect();
      fcResizeObs = new ResizeObserver(() => requestAnimationFrame(drawFlowchartWires));
      fcResizeObs.observe(canvas);
    }
  });
}

// ================================================================
// SLOT CONFLICT DETECTION, COMBINED UPCOMING & PC AUTO-START (PWA)
// ================================================================

function parseTimeToMinutes(hhmm) {
  const m = String(hhmm || '').match(/^(\d{1,2}):(\d{2})/);
  if (!m) return null;
  const h = Number(m[1]);
  const min = Number(m[2]);
  if (h < 0 || h > 23 || min < 0 || min > 59) return null;
  return h * 60 + min;
}

function fmtMinutes12h(totalMin) {
  const m = ((totalMin % 1440) + 1440) % 1440;
  const h24 = Math.floor(m / 60);
  const mm = String(m % 60).padStart(2, '0');
  const suffix = h24 >= 12 ? 'PM' : 'AM';
  const h12 = h24 % 12 === 0 ? 12 : h24 % 12;
  return `${h12}:${mm} ${suffix}`;
}

function getEventMinuteRangeOnDate(ev, dateIso) {
  if (!ev || ev.allDay) return null;
  const s = new Date(ev.start);
  if (Number.isNaN(s.getTime())) return null;
  const pad = (n) => String(n).padStart(2, '0');
  const evDate = `${s.getFullYear()}-${pad(s.getMonth() + 1)}-${pad(s.getDate())}`;
  if (evDate !== dateIso) return null;
  const e = ev.end ? new Date(ev.end) : new Date(s.getTime() + 60 * 60 * 1000);
  const startMin = s.getHours() * 60 + s.getMinutes();
  let dur = Math.round((e.getTime() - s.getTime()) / 60000);
  if (!Number.isFinite(dur) || dur <= 0) dur = 60;
  return { startMin, endMin: Math.min(1440, startMin + dur) };
}

function findSlotConflicts({ date, startTime, durationMin = 60, excludeTaskId = null, excludeEventId = null }) {
  const result = { timedConflicts: [], sameDayItems: [] };
  if (!date) return result;
  const reqStart = parseTimeToMinutes(startTime);
  const reqEnd = reqStart !== null ? Math.min(1440, reqStart + Math.max(15, Number(durationMin) || 60)) : null;

  // 1. Check live Google Calendar events (meetings, Google Meets, all-day bookings)
  (calendarEvents || []).forEach((ev) => {
    if (!ev || (excludeEventId && ev.id === excludeEventId)) return;
    if (!eventOccursDates(ev).includes(date)) return;
    const isMeet = Boolean(ev.isMeet || ev.meetLink || ev.hangoutLink);
    const kindLbl = isMeet ? 'Google Meet' : 'Calendar Event';
    if (ev.allDay) {
      result.sameDayItems.push({ kind: 'allday', label: `${kindLbl}: ${ev.summary}`, timeText: 'All day', url: ev.meetLink || ev.hangoutLink || ev.htmlLink || '' });
      return;
    }
    const rng = getEventMinuteRangeOnDate(ev, date);
    if (!rng) return;
    const timeText = `${fmtMinutes12h(rng.startMin)} – ${fmtMinutes12h(rng.endMin)}`;
    if (reqStart !== null && reqStart < rng.endMin && rng.startMin < reqEnd) {
      result.timedConflicts.push({ kind: isMeet ? 'meet' : 'event', label: `${kindLbl}: ${ev.summary}`, timeText, url: ev.meetLink || ev.hangoutLink || ev.htmlLink || '' });
    } else {
      result.sameDayItems.push({ kind: isMeet ? 'meet' : 'event', label: `${kindLbl}: ${ev.summary}`, timeText, url: ev.meetLink || ev.hangoutLink || ev.htmlLink || '' });
    }
  });

  // 2. Check existing non-done dashboard tasks on the same date
  (STORE?.tasks || []).forEach((t) => {
    if (!t || t.status === 'done' || (excludeTaskId && t.id === excludeTaskId)) return;
    if (String(t.due || '').slice(0, 10) !== date) return;
    const tStart = parseTimeToMinutes(t.dueTime);
    if (tStart === null) {
      result.sameDayItems.push({ kind: 'task', label: `Task: ${t.title} (${t.client})`, timeText: 'No hour set' });
      return;
    }
    const tEnd = Math.min(1440, tStart + Math.max(15, Number(t.durationMin) || 60));
    const timeText = `${fmtMinutes12h(tStart)} – ${fmtMinutes12h(tEnd)}`;
    if (reqStart !== null && reqStart < tEnd && tStart < reqEnd) {
      result.timedConflicts.push({ kind: 'task', label: `Task: ${t.title} (${t.client})`, timeText });
    } else {
      result.sameDayItems.push({ kind: 'task', label: `Task: ${t.title} (${t.client})`, timeText });
    }
  });

  return result;
}

function renderSlotConflictBox(elId, { date, startTime, durationMin, excludeTaskId, excludeEventId }) {
  const el = document.getElementById(elId);
  if (!el) return;
  if (!date) { el.hidden = true; el.innerHTML = ''; return; }
  const { timedConflicts, sameDayItems } = findSlotConflicts({ date, startTime, durationMin, excludeTaskId, excludeEventId });
  if (!timedConflicts.length && !sameDayItems.length) {
    if (startTime) {
      el.hidden = false;
      el.className = 'slot-conflict-box is-clear';
      el.innerHTML = `<span>✓ Slot <b>${esc(date)} · ${esc(fmtMinutes12h(parseTimeToMinutes(startTime) || 0))}</b> is open — no conflicts found.</span>`;
    } else {
      el.hidden = true;
      el.innerHTML = '';
    }
    return;
  }
  el.hidden = false;
  if (timedConflicts.length) {
    el.className = 'slot-conflict-box is-conflict';
    el.innerHTML = `<div class="scb-head">⚠ Already booked at this date &amp; hour (${timedConflicts.length} overlap${timedConflicts.length === 1 ? '' : 's'})</div>
      <ul class="scb-list">${timedConflicts.map((c) => `<li><b>${esc(c.timeText)}</b> — ${esc(c.label)}${c.url ? ` <a href="${esc(safeHref(c.url))}" target="_blank" rel="noopener noreferrer">Open ↗</a>` : ''}</li>`).join('')}</ul>`;
    return;
  }
  el.className = 'slot-conflict-box is-info';
  el.innerHTML = `<div class="scb-head">Other items on ${esc(date)} (${sameDayItems.length})${startTime ? ' — your selected hour is free' : ' — pick a time above to check hourly overlap'}</div>
    <ul class="scb-list">${sameDayItems.slice(0, 4).map((c) => `<li><b>${esc(c.timeText)}</b> — ${esc(c.label)}</li>`).join('')}${sameDayItems.length > 4 ? `<li>…and ${sameDayItems.length - 4} more</li>` : ''}</ul>`;
}

function refreshAddSlotConflict() {
  renderSlotConflictBox('aSlotConflictBox', {
    date: document.getElementById('aDue')?.value || '',
    startTime: document.getElementById('aDueTime')?.value || '',
    durationMin: Number(document.getElementById('aDuration')?.value || 60),
  });
}

function refreshDetailSlotConflict() {
  renderSlotConflictBox('dSlotConflictBox', {
    date: document.getElementById('dDueEdit')?.value || '',
    startTime: document.getElementById('dDueTimeEdit')?.value || '',
    durationMin: Number(document.getElementById('dDurationEdit')?.value || 60),
    excludeTaskId: currentDetailId || null,
  });
}

function refreshEventSlotConflict() {
  const allDay = Boolean(document.getElementById('evAllDay')?.checked);
  if (allDay) {
    renderSlotConflictBox('evSlotConflictBox', {
      date: document.getElementById('evStartDate')?.value || '',
      startTime: '',
      excludeEventId: editingCalendarEvent?.id || null,
    });
    return;
  }
  const sVal = document.getElementById('evStartDT')?.value || '';
  const eVal = document.getElementById('evEndDT')?.value || '';
  if (!sVal) { renderSlotConflictBox('evSlotConflictBox', { date: '' }); return; }
  const sDate = new Date(sVal);
  const eDate = eVal ? new Date(eVal) : new Date(sDate.getTime() + 3600000);
  if (Number.isNaN(sDate.getTime())) return;
  const pad = (n) => String(n).padStart(2, '0');
  const date = `${sDate.getFullYear()}-${pad(sDate.getMonth() + 1)}-${pad(sDate.getDate())}`;
  const startTime = `${pad(sDate.getHours())}:${pad(sDate.getMinutes())}`;
  const durationMin = Math.max(15, Math.round((eDate - sDate) / 60000) || 60);
  renderSlotConflictBox('evSlotConflictBox', { date, startTime, durationMin, excludeEventId: editingCalendarEvent?.id || null });
}

function detectDaySlotConflicts(dateIso) {
  const slots = [];
  (calendarEvents || []).forEach((ev) => {
    const rng = getEventMinuteRangeOnDate(ev, dateIso);
    if (rng) slots.push({ id: `e:${ev.id}`, label: ev.summary, startMin: rng.startMin, endMin: rng.endMin });
  });
  (STORE?.tasks || []).forEach((t) => {
    if (!t || t.status === 'done' || String(t.due || '').slice(0, 10) !== dateIso) return;
    const sm = parseTimeToMinutes(t.dueTime);
    if (sm !== null) slots.push({ id: `t:${t.id}`, label: t.title, startMin: sm, endMin: Math.min(1440, sm + Math.max(15, Number(t.durationMin) || 60)) });
  });
  const pairs = [];
  for (let i = 0; i < slots.length; i++) {
    for (let j = i + 1; j < slots.length; j++) {
      if (slots[i].startMin < slots[j].endMin && slots[j].startMin < slots[i].endMin) {
        pairs.push([slots[i].id, slots[j].id]);
      }
    }
  }
  return pairs;
}

function getCombinedUpcomingForDate(dateIso) {
  const conflictIds = new Set();
  detectDaySlotConflicts(dateIso).forEach(([a, b]) => { conflictIds.add(a); conflictIds.add(b); });
  const items = [];
  (calendarEvents || []).forEach((ev) => {
    if (!eventOccursDates(ev).includes(dateIso)) return;
    const rng = getEventMinuteRangeOnDate(ev, dateIso);
    items.push({
      kind: 'event',
      sortMin: ev.allDay ? -1 : (rng ? rng.startMin : 1440),
      timeLabel: ev.allDay ? 'All day' : (rng ? fmtMinutes12h(rng.startMin) : formatEventTimeShort(ev)),
      isConflict: conflictIds.has(`e:${ev.id}`),
      raw: ev,
    });
  });
  (STORE?.tasks || []).forEach((t) => {
    if (!t || t.status === 'done' || String(t.due || '').slice(0, 10) !== dateIso) return;
    const sm = parseTimeToMinutes(t.dueTime);
    items.push({
      kind: 'task',
      sortMin: sm !== null ? sm : 1439,
      timeLabel: sm !== null ? fmtMinutes12h(sm) : 'Due today',
      isConflict: conflictIds.has(`t:${t.id}`),
      raw: t,
    });
  });
  return items.sort((a, b) => a.sortMin - b.sortMin);
}

// PWA Install & PC Auto-Start Helper
let deferredPwaPrompt = null;
window.addEventListener('beforeinstallprompt', (e) => {
  e.preventDefault();
  deferredPwaPrompt = e;
  const btn = document.getElementById('btnPwaInstall');
  if (btn) { btn.disabled = false; btn.textContent = 'Install App'; }
  const hint = document.getElementById('asInstallHint');
  if (hint) hint.innerHTML = 'Ready to install! Click <b>Install App</b> to create a standalone desktop app window.';
});

window.addEventListener('appinstalled', () => {
  deferredPwaPrompt = null;
  const hint = document.getElementById('asInstallHint');
  if (hint) hint.textContent = 'Installed! You can now add this app to Windows Startup or macOS Login Items.';
  toast('Dashboard installed as desktop app');
});

if ('serviceWorker' in navigator && /^https?:/.test(location.protocol)) {
  window.addEventListener('load', () => {
    navigator.serviceWorker.register('/sw.js').catch(() => {});
  });
}

function openAutoStartModal() {
  const startupUrl = `${window.location.origin}/?startup=1`;
  const urlEl = document.getElementById('asStartupUrl');
  if (urlEl) urlEl.textContent = startupUrl;
  const winEl = document.getElementById('asWinCmd');
  if (winEl) winEl.textContent = `msedge.exe --app="${startupUrl}"`;
  const chk = document.getElementById('asShowAgendaCheck');
  if (chk) chk.checked = STORE?.settings?.showStartupAgenda !== false;
  const btn = document.getElementById('btnPwaInstall');
  const hint = document.getElementById('asInstallHint');
  if (window.matchMedia?.('(display-mode: standalone)').matches) {
    if (btn) { btn.disabled = true; btn.textContent = 'Already Installed'; }
    if (hint) hint.textContent = 'Running in standalone desktop app mode.';
  } else if (!deferredPwaPrompt && hint) {
    hint.innerHTML = 'In Chrome/Edge, click the <b>Install</b> icon on the right side of the address bar (or menu → <b>Save and share → Install page as app</b>).';
  }
  showModal('autoStartOverlay');
}

async function triggerPwaInstall() {
  if (!deferredPwaPrompt) {
    toast('Use your browser address-bar Install icon to install as an app');
    return;
  }
  deferredPwaPrompt.prompt();
  try {
    const choice = await deferredPwaPrompt.userChoice;
    if (choice?.outcome === 'accepted') toast('Installing dashboard app…');
  } catch {}
  deferredPwaPrompt = null;
}

function copyTextValue(text, msg = 'Copied') {
  if (!text) return;
  if (navigator.clipboard?.writeText) {
    navigator.clipboard.writeText(text).then(() => toast(msg)).catch(() => toast('Copy failed — select and copy manually'));
  } else {
    toast('Select and copy manually');
  }
}

// Register Calendar Slot Conflict & PC Auto-Start nodes into the live System Flowchart
if (typeof window.registerSystemFlowNode === 'function') {
  window.registerSystemFlowNode({
    id: 'slot-conflict-guard',
    parent: 'calendar-sync',
    category: 'integration',
    title: 'Calendar Slot Conflict Guard',
    subtitle: 'Prevents double-booking tasks & Google Meets',
    purpose: 'Compares any new/edited task hour or calendar event against live Google Calendar bookings (including Google Meets) and timed tasks.',
    trigger: 'Task Add/Edit time picker or New Event modal',
    steps: ['Parse date, start time, and duration', 'Check overlaps with Google Calendar timed events & Meets', 'Check overlaps with non-done tasks', 'Show live warning box + require confirmation before double-booking'],
    loops: ['Pick Date/Hour → Live Check → Adjust or Confirm Booking'],
    editOptions: ['Set optional task time & duration', 'Book anyway or reschedule'],
    tech: ['Google Calendar Events API', 'Overlap Range Engine', 'Google Meet conferenceData'],
    links: ['tasks-board', 'calendar-sync'],
    onFail: 'If Calendar is offline, still checks overlapping local tasks and prompts Connect Google.',
    recovery: 'Click Connect Google Calendar in Calendar or Overview.',
    boundary: 'Read-only event fetch never mutates calendars without explicit user confirm.',
    jumpView: 'calendar',
  });
  window.registerSystemFlowNode({
    id: 'pwa-autostart',
    parent: 'core-features',
    category: 'feature',
    title: 'PWA Install & PC Auto-Start',
    subtitle: 'Desktop app install + boot launch setup',
    purpose: 'Lets users install the dashboard as a standalone app and launch it automatically at PC startup with today’s agenda ready.',
    trigger: 'Auto-Start button in Overview / Calendar / Settings',
    steps: ['Register lightweight network-first service worker', 'Expose manifest.json with start_url /?startup=1', 'Guide Windows shell:startup or macOS Login Items setup', 'Sync today’s Calendar & show upcoming summary on launch'],
    loops: ['PC Boot → App Opens → Auto-Sync Calendar → Upcoming Agenda'],
    editOptions: ['Install App', 'Copy Startup URL / Windows command', 'Toggle startup summary toast'],
    tech: ['Web App Manifest', 'Service Worker (network-first)', 'beforeinstallprompt'],
    links: ['calendar-sync', 'local-first'],
    onFail: 'If browser blocks auto-prompt, displays manual address-bar Install steps.',
    recovery: 'Copy the startup URL into browser On Startup settings.',
    boundary: 'Never modifies OS registry or caches /api/ responses.',
    jumpView: 'overview',
  });
}

// ================================================================
// HUBSPOT-STYLE EXPANDABLE ICON RAIL SIDEBAR & FLOATING FLYOUTS
// ================================================================

const SIDEBAR_EXPANDED_KEY = 'hubSidebarExpanded';
let hsFlyoutCloseTimer = null;
let hsFlyoutActiveBtn = null;

function applySidebarCollapsedState(expanded) {
  const sb = document.getElementById('sidebar');
  const btn = document.getElementById('btnSidebarToggle');
  if (!sb) return;
  const collapsed = !expanded;
  sb.classList.toggle('sidebar-collapsed', collapsed);
  if (btn) {
    btn.setAttribute('aria-expanded', expanded ? 'true' : 'false');
    btn.setAttribute('title', expanded ? 'Collapse sidebar to icon rail' : 'Expand navigation sidebar');
    const lbl = btn.querySelector('.nav-label');
    if (lbl) lbl.textContent = expanded ? 'Collapse Sidebar' : 'Expand Sidebar';
  }
  if (!collapsed) hideHsFlyout();
}

function toggleSidebarExpanded() {
  const sb = document.getElementById('sidebar');
  if (!sb) return;
  const nextExpanded = sb.classList.contains('sidebar-collapsed');
  try { localStorage.setItem(SIDEBAR_EXPANDED_KEY, nextExpanded ? '1' : '0'); } catch {}
  applySidebarCollapsedState(nextExpanded);
}

function buildHsFlyoutConfig(key) {
  const clients = (STORE?.clients || []).slice(0, 12);
  switch (key) {
    case 'overview':
      return {
        title: 'Overview',
        items: [
          { label: 'Daily Overview', action: () => setView('overview') },
          { label: 'Today’s Schedule', action: () => setView('calendar') },
          { label: 'PC Auto-Start Setup', action: () => openAutoStartModal() },
        ],
      };
    case 'board':
      return {
        title: 'Tasks',
        items: [
          { label: 'Board (Kanban)', action: () => setView('board') },
          { label: 'Task List', action: () => setView('list') },
          { label: 'Calendar & Meetings', action: () => setView('calendar') },
          { label: 'Gantt Timeline', action: () => setView('gantt') },
          { label: 'Compact Table', action: () => setView('table') },
        ],
      };
    case 'activity':
      return {
        title: 'Email Activity',
        items: [
          { label: 'All Synced Emails', action: () => openFilteredEmails('all') },
          { label: 'Unread', action: () => openFilteredEmails('unread') },
          { label: 'Urgent', action: () => openFilteredEmails('urgent') },
          { label: 'Needs Reply', action: () => openFilteredEmails('reply') },
        ],
      };
    case 'updates':
      return {
        title: 'Updates & Reports',
        items: [
          { label: 'Weekly Client Update', action: () => setView('updates') },
          { label: 'AI Audit Log', action: () => setView('ai-audit') },
          { label: 'Generate Daily Log', action: () => runAction('daily') },
        ],
      };
    case 'ai-audit':
      return {
        title: 'AI Audit Log',
        items: [
          { label: 'All Human & AI Activity', action: () => { auditActorFilter = 'all'; setView('ai-audit'); } },
          { label: 'AI Actions Only', action: () => { auditActorFilter = 'assistant'; setView('ai-audit'); } },
          { label: 'Human Actions Only', action: () => { auditActorFilter = 'human'; setView('ai-audit'); } },
        ],
      };
    case 'docs':
      return {
        title: 'Docs & Assets',
        items: [
          { label: 'Document Editor', action: () => setView('docs') },
          { label: 'Client Assets Manager', action: () => setView('docs') },
        ],
      };
    case 'tools':
      return {
        title: 'Tools & Commands',
        items: [
          { label: 'Open Tools Hub', action: () => setView('tools') },
          { label: '+ Add Tool / Command', action: () => { setView('tools'); if (typeof openToolItemModal === 'function') openToolItemModal(); } },
        ],
      };
    case 'flowchart':
      return {
        title: 'System Flowchart',
        items: [
          { label: 'Open Waterfall Map', action: () => setView('flowchart') },
          { label: '+ Add Feature Node', action: () => { setView('flowchart'); if (typeof openAddFlowNodeModal === 'function') openAddFlowNodeModal(); } },
        ],
      };
    case 'quick-task':
      return {
        title: 'Quick Add Task',
        items: [
          { label: '+ New Task Card', action: () => openAddTask() },
          { label: 'Open Task Board', action: () => setView('board') },
        ],
      };
    case 'new-client':
      return {
        title: 'New Client',
        items: [
          { label: '+ Create Client Project', action: () => openNewClientWizard() },
        ],
      };
    case 'cli':
      return {
        title: 'HubSpot CLI',
        items: [
          { label: 'CLI Command Center', action: () => setView('cli') },
        ],
      };
    case 'daily':
      return {
        title: 'Daily Checklist',
        items: [
          { label: 'Open Checklist', action: () => setView('daily') },
          { label: 'Generate Daily Log', action: () => runAction('daily') },
        ],
      };
    case 'clients':
      return {
        title: 'Client Projects',
        items: [
          { label: 'All Clients', action: () => { activeClient = 'all'; renderClientsNav(); renderAllUI(); } },
          ...clients.map((c) => ({
            label: c.slug,
            action: () => {
              activeClient = c.slug;
              renderClientsNav();
              if (!['overview', 'cli', 'board', 'list', 'calendar', 'gantt', 'table', 'activity', 'docs', 'tools'].includes(currentView)) setView('board');
              else renderAllUI();
            },
          })),
          { label: '+ New Client', action: () => openNewClientWizard() },
        ],
      };
    case 'support':
      return {
        title: 'Critical & Support',
        items: [
          { label: 'View Critical Alerts', action: () => setView('support') },
        ],
      };
    case 'vault':
      return {
        title: 'Trash & Archive',
        items: [
          { label: 'Open Vault', action: () => setView('vault') },
        ],
      };
    case 'daily-log':
      return {
        title: 'Daily Log',
        items: [
          { label: 'Generate Daily Log', action: () => runAction('daily') },
        ],
      };
    case 'sync-sheet':
      return {
        title: 'Google Sheets Sync',
        items: [
          { label: 'Sync Tracker & Sheet', action: () => runAction('sync') },
          { label: 'Settings & Rules', action: () => setView('settings') },
        ],
      };
    case 'settings':
      return {
        title: 'Settings & Rules',
        items: [
          { label: 'Email & Sheet Rules', action: () => setView('settings') },
          { label: 'PC Auto-Start Setup', action: () => openAutoStartModal() },
          { label: 'Security Rules', action: () => { if (typeof openSecurityRulesModal === 'function') openSecurityRulesModal(); } },
        ],
      };
    case 'account':
      return {
        title: 'Workspace Style & Account',
        items: [
          { label: 'Custom Styling', action: () => openStyleModal() },
          { label: 'Theme: Classic Command', action: () => setThemePreset('classic') },
          { label: 'Theme: Plum Editorial', action: () => setThemePreset('plum') },
          { label: 'Theme: Monday.com Board OS', action: () => setThemePreset('monday') },
          { label: 'Theme: Nordic Ocean', action: () => setThemePreset('ocean') },
          { label: 'Switch to Light Mode', action: () => setTheme('light') },
          { label: 'Switch to Dark Mode', action: () => setTheme('dark') },
          { label: isLiteModeEnabled() ? 'Disable Lite Mode (Full FX)' : 'Enable Lite Mode (Fast)', action: () => toggleLiteMode() },
          { label: window.HubServices?.getCurrentUser() ? 'Sign out' : 'Sign in with Google', action: () => handleUserAuthAction() },
        ],
      };
    default:
      return null;
  }
}

function hideHsFlyout() {
  clearTimeout(hsFlyoutCloseTimer);
  const el = document.getElementById('hsNavFlyout');
  if (el) el.hidden = true;
  hsFlyoutActiveBtn = null;
}

function showHsFlyoutFor(btn) {
  const sb = document.getElementById('sidebar');
  const fly = document.getElementById('hsNavFlyout');
  if (!sb || !fly || !sb.classList.contains('sidebar-collapsed')) return;
  const key = btn?.dataset?.flyout;
  const cfg = buildHsFlyoutConfig(key);
  if (!cfg) return;

  clearTimeout(hsFlyoutCloseTimer);
  hsFlyoutActiveBtn = btn;

  fly.innerHTML = `<div class="hs-fly-title">${esc(cfg.title)}</div>` +
    cfg.items.map((it, i) => `<button type="button" class="hs-fly-item" role="menuitem" data-fly-idx="${i}">${esc(it.label)}</button>`).join('');
  fly.querySelectorAll('.hs-fly-item').forEach((node) => {
    const idx = Number(node.dataset.flyIdx);
    node.addEventListener('click', () => {
      hideHsFlyout();
      cfg.items[idx]?.action?.();
    });
  });

  fly.hidden = false;
  const r = btn.getBoundingClientRect();
  const fRect = fly.getBoundingClientRect();
  const left = Math.round(sb.getBoundingClientRect().right + 8);
  let top = Math.round(r.top - 6);
  if (top + fRect.height + 12 > window.innerHeight) {
    top = Math.max(10, window.innerHeight - fRect.height - 12);
  }
  fly.style.left = `${left}px`;
  fly.style.top = `${Math.max(10, top)}px`;
}

function scheduleHideHsFlyout() {
  clearTimeout(hsFlyoutCloseTimer);
  hsFlyoutCloseTimer = setTimeout(hideHsFlyout, 140);
}

function initHubSpotRailSidebar() {
  const sb = document.getElementById('sidebar');
  const fly = document.getElementById('hsNavFlyout');
  if (!sb || !fly || sb.dataset.hsRailInit) return;
  sb.dataset.hsRailInit = '1';

  let expanded = false;
  try { expanded = localStorage.getItem(SIDEBAR_EXPANDED_KEY) === '1'; } catch {}
  applySidebarCollapsedState(expanded);

  sb.querySelectorAll('[data-flyout]').forEach((btn) => {
    btn.addEventListener('mouseenter', () => showHsFlyoutFor(btn));
    btn.addEventListener('mouseleave', scheduleHideHsFlyout);
    btn.addEventListener('focus', () => showHsFlyoutFor(btn));
    btn.addEventListener('blur', scheduleHideHsFlyout);
  });
  fly.addEventListener('mouseenter', () => clearTimeout(hsFlyoutCloseTimer));
  fly.addEventListener('mouseleave', scheduleHideHsFlyout);
  document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape' && !fly.hidden) hideHsFlyout();
  });
  window.addEventListener('resize', () => {
    if (!fly.hidden && hsFlyoutActiveBtn) showHsFlyoutFor(hsFlyoutActiveBtn);
  });
}

initHubSpotRailSidebar();

// ================================================================
// WORKSPACE MODULES TOGGLES (Disabled modules do not render at all)
// ================================================================

const WORKSPACE_MODULES = [
  { id: 'flowchart', label: 'System Flowchart', desc: 'Interactive vertical waterfall & spiderweb map' },
  { id: 'tools', label: 'Tools & Commands', desc: 'Client portals, copy-only commands & local shortcuts' },
  { id: 'cli', label: 'HubSpot CLI', desc: 'Portal-ready HubSpot CLI v8 command center' },
  { id: 'cms-bulk', label: 'CMS Bulk Editor', desc: 'Bulk edit HubSpot CMS pages as drafts or clones' },
  { id: 'docs', label: 'Docs & Assets', desc: 'Rich editor & client file manager' },
  { id: 'activity', label: 'Email Activity', desc: 'Synced Gmail briefing & urgency rules' },
  { id: 'updates', label: 'Updates & Reports', desc: 'Weekly client updates, status reports & daily log' },
  { id: 'ai-audit', label: 'AI Audit Log', desc: 'Dedicated Human vs AI transparency log & reports' },
  { id: 'daily', label: 'Daily Checklist', desc: 'Morning routine checklist above task board' },
  { id: 'support', label: 'Critical & Support', desc: 'Blocked, overdue & urgent escalation view' },
  { id: 'vault', label: 'Trash & Archive', desc: 'Archived & deleted task recovery vault' },
  { id: 'assistant', label: 'AI Assistant', desc: 'Floating drawer & header Assistant button' },
  { id: 'demoData', label: 'Demo Data Controls', desc: 'Top-bar Add/Clear Demo Data button' },
];

function isModuleEnabled(id) {
  const map = STORE?.settings?.enabledModules;
  if (!map || typeof map !== 'object') return true;
  return map[id] !== false;
}

function toggleWorkspaceModule(id, enabled) {
  if (!STORE) return;
  if (!STORE.settings) STORE.settings = {};
  if (!STORE.settings.enabledModules || typeof STORE.settings.enabledModules !== 'object') {
    STORE.settings.enabledModules = {};
  }
  STORE.settings.enabledModules[id] = Boolean(enabled);
  persistLocal({ triggerAutoSync: false });
  applyEnabledModulesUI();
  if (!enabled && currentView === id) {
    setView('overview');
  } else {
    renderAll();
  }
  if (currentView === 'settings') renderSettings();
  toast(`${WORKSPACE_MODULES.find((m) => m.id === id)?.label || id} ${enabled ? 'enabled' : 'disabled & unloaded'}`);
}

function enableAllWorkspaceModules() {
  if (!STORE) return;
  if (!STORE.settings) STORE.settings = {};
  STORE.settings.enabledModules = {};
  WORKSPACE_MODULES.forEach((m) => { STORE.settings.enabledModules[m.id] = true; });
  persistLocal({ triggerAutoSync: false });
  applyEnabledModulesUI();
  renderAll();
  toast('All workspace modules enabled');
}

function applyEnabledModulesUI() {
  const navViews = ['flowchart', 'tools', 'cli', 'cms-bulk', 'docs', 'activity', 'updates', 'ai-audit', 'daily', 'support', 'vault'];
  navViews.forEach((v) => {
    const on = isModuleEnabled(v);
    document.querySelectorAll(`.sidebar [data-view="${v}"], #mobileViewTabs [data-view="${v}"]`).forEach((el) => {
      el.hidden = !on;
    });
    if (!on) {
      const wrapId = {
        flowchart: 'flowchartWrap', tools: 'toolsWrap', cli: 'cliWrap', 'cms-bulk': 'cmsBulkWrap', docs: 'docsWrap',
        activity: 'activityWrap', updates: 'updatesWrap', 'ai-audit': 'aiAuditWrap', support: 'supportWrap', vault: 'vaultWrap',
      }[v];
      if (wrapId) {
        const w = document.getElementById(wrapId);
        if (w) { w.innerHTML = ''; w.style.display = 'none'; }
      }
    }
  });
  const aiOn = isModuleEnabled('assistant');
  ['btnAiAssistant', 'aiFab'].forEach((id) => {
    const el = document.getElementById(id);
    if (el) el.hidden = !aiOn;
  });
  if (!aiOn && typeof closeAiDrawer === 'function') closeAiDrawer();
  const demoBtn = document.getElementById('btnDemoData');
  if (demoBtn) demoBtn.hidden = !isModuleEnabled('demoData');
  const checkPanel = document.getElementById('checkPanel');
  if (checkPanel && !isModuleEnabled('daily')) checkPanel.style.display = 'none';
}

// ================================================================
// MONDAY.COM-STYLE INLINE CLICK-TO-EDIT AUTO-SAVE (No Save button)
// ================================================================

function showDetailAutoSaved(label = 'Saved automatically') {
  const pill = document.getElementById('dAutoSaveBadge');
  if (!pill) return;
  pill.textContent = `✓ ${label}`;
  pill.classList.add('saved');
  clearTimeout(pill._saveT);
  pill._saveT = setTimeout(() => {
    pill.textContent = 'Auto-saves on edit';
    pill.classList.remove('saved');
  }, 1800);
}

function resetInlineTaskFieldDisplay(field) {
  const map = {
    title: ['dTitle', 'dTitleEdit'],
    notes: ['dNotes', 'dNotesEdit'],
    blocker: ['dBlocker', 'dBlockerEdit'],
  };
  const pair = map[field];
  if (!pair) return;
  const view = document.getElementById(pair[0]);
  const input = document.getElementById(pair[1]);
  if (view) view.hidden = false;
  if (input) input.hidden = true;
}

function startInlineTaskFieldEdit(field, evt) {
  if (evt && evt.target && typeof evt.target.closest === 'function' && evt.target.closest('a')) return;
  const t = findTask(currentDetailId);
  if (!t) return;
  const map = {
    title: ['dTitle', 'dTitleEdit', t.title || ''],
    notes: ['dNotes', 'dNotesEdit', t.notes || ''],
    blocker: ['dBlocker', 'dBlockerEdit', t.blocker || ''],
  };
  const cfg = map[field];
  if (!cfg) return;
  const view = document.getElementById(cfg[0]);
  const input = document.getElementById(cfg[1]);
  if (!view || !input) return;
  delete input.dataset.cancelEdit;
  input.value = cfg[2];
  view.hidden = true;
  input.hidden = false;
  input.focus();
  if (field !== 'notes' && typeof input.select === 'function') input.select();
}

function cancelInlineTaskFieldEdit(field) {
  const input = document.getElementById({ title: 'dTitleEdit', notes: 'dNotesEdit', blocker: 'dBlockerEdit' }[field]);
  if (input) delete input.dataset.cancelEdit;
  resetInlineTaskFieldDisplay(field);
}

function handleInlineFieldKey(e, field) {
  if (e.key === 'Enter') {
    e.preventDefault();
    e.currentTarget.blur();
  } else if (e.key === 'Escape') {
    e.preventDefault();
    e.currentTarget.dataset.cancelEdit = '1';
    e.currentTarget.blur();
  }
}

function commitInlineTaskFieldEdit(field) {
  const t = findTask(currentDetailId);
  const map = {
    title: ['dTitle', 'dTitleEdit'],
    notes: ['dNotes', 'dNotesEdit'],
    blocker: ['dBlocker', 'dBlockerEdit'],
  };
  const pair = map[field];
  if (!pair) return;
  const view = document.getElementById(pair[0]);
  const input = document.getElementById(pair[1]);
  if (!input || input.hidden) return;
  if (input.dataset.cancelEdit === '1') {
    delete input.dataset.cancelEdit;
    resetInlineTaskFieldDisplay(field);
    return;
  }
  const nextVal = input.value.trim();
  if (t) {
    if (field === 'title' && nextVal && nextVal !== t.title) {
      const prev = t.title;
      t.title = nextVal;
      t.updatedAt = new Date().toISOString();
      if (view) view.innerHTML = linkifySafeHtml(nextVal);
      recordTaskActorEvent(t, { actor: 'human', action: 'Title edited', detail: `"${prev}" → "${nextVal}"` });
      logActivity('task', `Renamed task "${prev}" → "${nextVal}"`, t.client, { actor: 'human', taskId: t.id });
      pushUndo('Rename task', () => { t.title = prev; persistLocal({ triggerAutoSync: false }); renderAllUI(); });
      persistLocal({ triggerAutoSync: false });
      renderAllUI();
      renderDetailActorBadgesAndTrail(t);
      showDetailAutoSaved('Title saved');
    } else if (field === 'notes' && nextVal !== (t.notes || '')) {
      if (typeof checkSecretGuard === 'function' && !checkSecretGuard(nextVal, 'task notes')) {
        input.value = t.notes || '';
      } else {
        t.notes = nextVal;
        t.updatedAt = new Date().toISOString();
        if (view) {
          view.innerHTML = nextVal ? linkifySafeHtml(nextVal) : 'Click to write task details, scope, or links…';
          view.classList.toggle('is-empty', !nextVal);
        }
        recordTaskActorEvent(t, { actor: 'human', action: 'Details edited', detail: 'Updated task notes' });
        logActivity('task', `Updated details on "${t.title}"`, t.client, { actor: 'human', taskId: t.id });
        persistLocal({ triggerAutoSync: false });
        renderAllUI();
        renderDetailActorBadgesAndTrail(t);
        showDetailAutoSaved('Notes saved');
      }
    } else if (field === 'blocker' && nextVal !== (t.blocker || '')) {
      t.blocker = nextVal;
      t.updatedAt = new Date().toISOString();
      if (view) {
        view.innerHTML = nextVal ? linkifySafeHtml(nextVal) : 'None — click to add';
        view.classList.toggle('is-empty', !nextVal);
      }
      recordTaskActorEvent(t, { actor: 'human', action: 'Blocker updated', detail: nextVal || 'Cleared blocker' });
      logActivity('task', `${nextVal ? 'Updated blocker' : 'Cleared blocker'} on "${t.title}"`, t.client, { actor: 'human', taskId: t.id });
      persistLocal({ triggerAutoSync: false });
      renderAllUI();
      renderDetailActorBadgesAndTrail(t);
      showDetailAutoSaved('Blocker saved');
    }
  }
  resetInlineTaskFieldDisplay(field);
}

function autoSaveDetailFields() {
  const t = findTask(currentDetailId);
  if (!t) return;
  const prevStatus = t.status;
  const prevPri = t.priority;
  const prevDue = t.due;
  const st = document.getElementById('dStatusSel')?.value;
  const pr = document.getElementById('dPrioritySel')?.value;
  const due = document.getElementById('dDueEdit')?.value;
  const dueTime = document.getElementById('dDueTimeEdit')?.value;
  const dur = Number(document.getElementById('dDurationEdit')?.value || 60);
  if (st) t.status = st;
  if (pr) t.priority = pr;
  t.due = due || '';
  t.dueTime = dueTime || '';
  t.durationMin = dur;
  t.updatedAt = new Date().toISOString();
  if (st && st !== prevStatus) {
    recordTaskActorEvent(t, { actor: 'human', action: 'Status changed', detail: `${statusLabel(prevStatus)} → ${statusLabel(st)}`, fromStatus: prevStatus, toStatus: st });
    logActivity('task', `Changed status of "${t.title}": ${statusLabel(prevStatus)} → ${statusLabel(st)}`, t.client, { actor: 'human', taskId: t.id, fromStatus: prevStatus, toStatus: st });
  } else if (pr && pr !== prevPri) {
    recordTaskActorEvent(t, { actor: 'human', action: 'Priority changed', detail: `${prevPri} → ${pr}` });
    logActivity('task', `Changed priority of "${t.title}": ${prevPri} → ${pr}`, t.client, { actor: 'human', taskId: t.id });
  } else if ((due || '') !== (prevDue || '')) {
    recordTaskActorEvent(t, { actor: 'human', action: 'Due date changed', detail: due || 'Cleared due date' });
    logActivity('task', `Updated due date on "${t.title}"`, t.client, { actor: 'human', taskId: t.id });
  }
  const dSt = document.getElementById('dStatus');
  const dPr = document.getElementById('dPriority');
  const dDu = document.getElementById('dDue');
  if (dSt) dSt.textContent = statusLabel(t.status);
  if (dPr) dPr.textContent = t.priority;
  if (dDu) dDu.textContent = t.due || '—';
  persistLocal({ triggerAutoSync: false });
  renderAllUI();
  renderDetailActorBadgesAndTrail(t);
  showDetailAutoSaved('Saved');
}

function startSubtaskInlineEdit(subId, btnEl, evt) {
  if (evt && evt.target && typeof evt.target.closest === 'function' && evt.target.closest('a')) return;
  const t = findTask(currentDetailId);
  if (!t || !btnEl) return;
  const sub = (t.subtasks || []).find((x) => x.id === subId);
  if (!sub) return;
  const input = document.createElement('input');
  input.type = 'text';
  input.className = 'inline-edit-input subtask-inline-input';
  input.value = sub.text || '';
  input.setAttribute('aria-label', 'Edit subtask title');
  input.addEventListener('paste', handleSmartUrlPaste);
  btnEl.replaceWith(input);
  input.focus();
  input.select();

  let done = false;
  const finish = (save) => {
    if (done) return;
    done = true;
    const val = input.value.trim();
    if (save && val && val !== sub.text) {
      const prevSub = sub.text;
      sub.text = val;
      t.updatedAt = new Date().toISOString();
      recordTaskActorEvent(t, { actor: 'human', action: 'Subtask renamed', detail: `"${prevSub}" → "${val}"` });
      persistLocal({ triggerAutoSync: false });
      renderDetailActorBadgesAndTrail(t);
      showDetailAutoSaved('Subtask saved');
    }
    renderDetailSubtasks(t);
  };
  input.addEventListener('blur', () => finish(true));
  input.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') { e.preventDefault(); finish(true); }
    if (e.key === 'Escape') { e.preventDefault(); finish(false); }
  });
}

// ================================================================
// UNIVERSAL COLLAPSIBLE DETAILS BOXES (Remembered in localStorage)
// ================================================================

const COLLAPSED_BOXES_KEY = 'hubCollapsedBoxes';

function getCollapsedBoxesMap() {
  try { return JSON.parse(localStorage.getItem(COLLAPSED_BOXES_KEY) || '{}') || {}; } catch { return {}; }
}

function toggleCollapsibleBox(box, key, btn) {
  if (!box) return;
  const next = !box.classList.contains('is-box-collapsed');
  box.classList.toggle('is-box-collapsed', next);
  if (btn) {
    btn.setAttribute('aria-expanded', next ? 'false' : 'true');
    btn.title = next ? 'Expand section' : 'Collapse section';
  }
  const map = getCollapsedBoxesMap();
  if (next) map[key] = 1;
  else delete map[key];
  try { localStorage.setItem(COLLAPSED_BOXES_KEY, JSON.stringify(map)); } catch {}
}

function wireCollapsibleBoxes(root) {
  const scope = root || document;
  const map = getCollapsedBoxesMap();
  const candidates = scope.querySelectorAll('.panel-box, .brief-panel, .d-extras-box, .check-card, .d-reorder-sec[data-sec="fields"], .fc-insp-section');
  candidates.forEach((box, idx) => {
    if (box.dataset.collapseWired === '1') return;
    const head = box.querySelector(':scope > .ov-section-head, :scope > .d-extras-head, :scope > .d-sec-drag-head, :scope > .brief-head, :scope > h3, :scope > .fc-sec-lbl, :scope > .label');
    if (!head) return;
    const rawLabel = (head.textContent || '').trim().replace(/\s+/g, ' ').slice(0, 42);
    const key = box.id || box.dataset.sec || `${currentView}:${rawLabel || idx}`;
    box.dataset.collapseWired = '1';
    box.dataset.collapseKey = key;

    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'box-collapse-btn';
    btn.setAttribute('aria-expanded', 'true');
    btn.setAttribute('aria-label', `Collapse or expand ${rawLabel || 'section'}`);
    btn.title = 'Collapse section';
    btn.innerHTML = '<svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"><path d="M6 9l6 6 6-6"/></svg>';
    btn.addEventListener('click', (e) => {
      e.stopPropagation();
      toggleCollapsibleBox(box, key, btn);
    });

    if (head.tagName === 'H3' || head.classList.contains('fc-sec-lbl') || head.classList.contains('label')) {
      head.classList.add('collapsible-head-inline');
      head.appendChild(btn);
    } else {
      head.appendChild(btn);
    }

    if (map[key]) {
      box.classList.add('is-box-collapsed');
      btn.setAttribute('aria-expanded', 'false');
      btn.title = 'Expand section';
    }
  });
}

// ================================================================
// HUMAN vs AI ASSISTANT ACTIVITY TRACKER & STATUS-CHANGE REPORTS
// ================================================================

let activityActorFilter = 'all';

function actorBadgeHtml(actor, extra = '') {
  const isAi = actor === 'assistant';
  const lbl = isAi ? 'AI' : 'Human';
  const title = isAi ? 'Action performed by AI Assistant' : 'Action performed by you (Human)';
  return `<span class="actor-badge ${isAi ? 'actor-ai' : 'actor-human'}" title="${esc(title)}">${isAi ? '✦ ' : ''}${lbl}${extra ? ` · ${esc(extra)}` : ''}</span>`;
}

function taskAiChipHtml(t) {
  if (!t || (!t.aiTouched && !(Array.isArray(t.aiActions) && t.aiActions.length))) return '';
  const n = Number(t.aiActionCount || (Array.isArray(t.aiActions) ? t.aiActions.length : 1));
  const last = Array.isArray(t.aiActions) && t.aiActions[0] ? `${t.aiActions[0].action}: ${t.aiActions[0].detail || ''}` : 'Touched by AI Assistant';
  return `<span class="actor-badge actor-ai actor-xs" title="${esc(`AI Assistant (${n} action${n === 1 ? '' : 's'}) — ${last}`)}">✦ AI${n > 1 ? ` · ${n}` : ''}</span>`;
}

function renderActivityFeedItemHtml(f) {
  const isAi = f?.actor === 'assistant';
  const openAttr = f?.taskId ? ` onclick="openDetail('${esc(f.taskId)}')" style="cursor:pointer" title="Open task ${esc(f.taskId)}"` : '';
  return `<div class="feed-item${isAi ? ' feed-ai' : ''}"${openAttr}>
    <span class="feed-left">${actorBadgeHtml(f?.actor)}<span class="feed-msg">${esc(f?.message || '')}</span></span>
    <span class="feed-time">${esc(relTime(f?.timestamp))}</span>
  </div>`;
}

function recordTaskActorEvent(t, { actor = 'human', action = 'Updated', detail = '', fromStatus = null, toStatus = null, runId = null } = {}) {
  if (!t) return;
  const now = new Date().toISOString();
  const isAi = actor === 'assistant';
  const entry = {
    id: `ev-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 5)}`,
    actor: isAi ? 'assistant' : 'human',
    action,
    detail,
    fromStatus: fromStatus || null,
    toStatus: toStatus || null,
    runId: runId || null,
    timestamp: now,
  };
  if (!Array.isArray(t.actorLog)) t.actorLog = [];
  t.actorLog.unshift(entry);
  if (t.actorLog.length > 60) t.actorLog.length = 60;
  t.lastActor = entry.actor;
  if (toStatus) t.lastStatusActor = entry.actor;
  if (isAi) {
    t.aiTouched = true;
    t.aiActionCount = Number(t.aiActionCount || 0) + 1;
    t.lastAiActionAt = now;
    if (!Array.isArray(t.aiActions)) t.aiActions = [];
    t.aiActions.unshift(entry);
    if (t.aiActions.length > 40) t.aiActions.length = 40;
  }
}

function renderDetailActorBadgesAndTrail(t) {
  if (!t) return;
  const badge = document.getElementById('dActorBadge');
  if (badge) {
    const aiCount = Number(t.aiActionCount || (Array.isArray(t.aiActions) ? t.aiActions.length : 0));
    if (t.aiTouched || aiCount > 0) {
      badge.className = 'actor-badge actor-ai';
      badge.textContent = `✦ AI Assisted · ${aiCount || 1}`;
      badge.title = 'AI Assistant has performed actions on this task — review Activity Trail on the right';
      badge.hidden = false;
    } else {
      badge.className = 'actor-badge actor-human';
      badge.textContent = 'Human';
      badge.title = 'All recorded actions on this task were performed by you';
      badge.hidden = false;
    }
  }
  const stTag = document.getElementById('dStatusAiTag');
  if (stTag) stTag.hidden = t.lastStatusActor !== 'assistant';

  const countEl = document.getElementById('dActivityCount');
  const bodyEl = document.getElementById('dActivityBody');
  if (!bodyEl) return;
  const events = Array.isArray(t.actorLog) ? t.actorLog : [];
  if (countEl) {
    const aiN = events.filter((e) => e.actor === 'assistant').length;
    countEl.textContent = aiN > 0 ? `${events.length} (${aiN} AI)` : `${events.length} event${events.length === 1 ? '' : 's'}`;
  }
  if (!events.length) {
    bodyEl.innerHTML = '<div class="d-extras-empty">No tracked changes on this task yet.</div>';
    return;
  }
  bodyEl.innerHTML = events.slice(0, 20).map((e) => {
    const isAi = e.actor === 'assistant';
    return `<div class="task-act-item${isAi ? ' is-ai' : ''}">
      <div class="task-act-top">
        ${actorBadgeHtml(e.actor)}
        <span class="task-act-action">${esc(e.action || 'Updated')}</span>
        <span class="feed-time">${esc(relTime(e.timestamp))}</span>
      </div>
      ${e.detail ? `<div class="task-act-detail">${esc(e.detail)}</div>` : ''}
    </div>`;
  }).join('');
}

function generateAiStatusChangeReport(run, statusChanges) {
  if (!STORE || !Array.isArray(statusChanges) || !statusChanges.length) return null;
  if (!Array.isArray(STORE.aiStatusReports)) STORE.aiStatusReports = [];
  const createdAt = new Date().toISOString();
  const dateStr = createdAt.slice(0, 10);
  const timeStr = createdAt.slice(11, 16);
  const id = `airpt-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 5)}`;
  const prompt = String(run?.prompt || 'Approved AI task status update').trim();
  const mdLines = [
    `# AI Assistant Status-Change Report`,
    `- **Generated:** ${dateStr} ${timeStr} UTC`,
    `- **Actor:** AI Assistant (Approved by Human)`,
    `- **Trigger Prompt:** ${prompt}`,
    `- **Changes:** ${statusChanges.length}`,
    ``,
    `| Task | Client | Change | Reason |`,
    `|---|---|---|---|`,
    ...statusChanges.map((c) => `| ${c.taskId}: ${c.taskTitle} | ${c.client} | ${c.fromLabel} → ${c.toLabel} | ${String(c.reason || '').replace(/\|/g, '/').slice(0, 120)} |`),
  ];
  const report = {
    id,
    runId: run?.id || null,
    createdAt,
    prompt,
    changeCount: statusChanges.length,
    changes: statusChanges,
    markdown: mdLines.join('\n'),
  };
  STORE.aiStatusReports.unshift(report);
  if (STORE.aiStatusReports.length > 50) STORE.aiStatusReports.length = 50;
  return report;
}

function renderAiStatusReportsListHtml(reports) {
  if (!reports || !reports.length) {
    return '<div class="d-extras-empty" style="padding:12px 0">No AI status-change reports yet. Whenever the AI Assistant creates a task or moves a task status, a transparency report is automatically generated here.</div>';
  }
  return `<div class="ai-reports-list">${reports.slice(0, 12).map((r) => `
    <div class="ai-report-card">
      <div class="ai-report-head">
        <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;min-width:0">
          ${actorBadgeHtml('assistant')}
          <strong class="ai-report-title">${r.changeCount} status change${r.changeCount === 1 ? '' : 's'}</strong>
          <span class="feed-time mono">${esc(relTime(r.createdAt))}</span>
        </div>
        <div style="display:flex;gap:6px;flex-wrap:wrap">
          <button type="button" class="dv-btn" onclick="copyAiStatusReport('${esc(r.id)}')">Copy</button>
          <button type="button" class="dv-btn" onclick="downloadAiStatusReport('${esc(r.id)}')">Download .md</button>
        </div>
      </div>
      <div class="ai-report-prompt">${esc(r.prompt || '')}</div>
      <div class="ai-report-changes">
        ${(r.changes || []).map((c) => `
          <div class="ai-report-change-row" onclick="openDetail('${esc(c.taskId)}')" title="Open ${esc(c.taskId)}">
            <span class="mono ai-rpt-id">${esc(c.taskId)}</span>
            <span class="ai-rpt-title">${esc(c.taskTitle)}</span>
            <span class="ai-status-trans mono">${esc(c.fromLabel)} → <b>${esc(c.toLabel)}</b></span>
          </div>
        `).join('')}
      </div>
    </div>
  `).join('')}</div>`;
}

function setActivityActorFilter(f) {
  activityActorFilter = (f === 'human' || f === 'assistant') ? f : 'all';
  if (currentView === 'updates') renderUpdates();
}

function copyAiStatusReport(id) {
  const r = (STORE?.aiStatusReports || []).find((x) => x.id === id);
  if (!r) return;
  copyTextToClipboard(r.markdown, 'AI status-change report copied');
}

function downloadAiStatusReport(id) {
  const r = (STORE?.aiStatusReports || []).find((x) => x.id === id);
  if (!r) return;
  downloadMarkdownFile(`ai-status-report-${(r.createdAt || '').slice(0, 10) || todayStr()}.md`, r.markdown);
}

function clearAiStatusReports() {
  if (!STORE) return;
  STORE.aiStatusReports = [];
  persistLocal({ triggerAutoSync: false });
  updateAiAuditBadge();
  if (currentView === 'updates') renderUpdates();
  if (currentView === 'ai-audit') renderAiAuditView();
  toast('AI status-change reports cleared');
}

// ================================================================
// TOP TOOLBAR FILTERS DRAWER (Auto-collapsed by default)
// ================================================================

let filtersExpanded = false;

function toggleToolbarFilters() {
  filtersExpanded = !filtersExpanded;
  applyToolbarFiltersUI();
}

function applyToolbarFiltersUI() {
  const bar = document.getElementById('taskToolbar');
  const btn = document.getElementById('btnToggleFilters');
  if (bar) bar.classList.toggle('filters-collapsed', !filtersExpanded);
  if (btn) {
    btn.classList.toggle('active', filtersExpanded);
    btn.setAttribute('aria-expanded', filtersExpanded ? 'true' : 'false');
  }
  updateFiltersToggleBadge();
}

function updateFiltersToggleBadge() {
  const badge = document.getElementById('filtersActiveBadge');
  if (!badge) return;
  let count = 0;
  if (activeClient && activeClient !== 'all') count += 1;
  if (currentSort && currentSort !== 'default') count += 1;
  const q = (document.getElementById('searchInput')?.value || '').trim();
  if (q) count += 1;
  badge.textContent = String(count);
  badge.hidden = count === 0;
}

// ================================================================
// PERFORMANCE / LITE MODE (Disables blurs, glows & SVG animations)
// ================================================================

const LITE_MODE_KEY = 'hubLiteMode';

function isLiteModeEnabled() {
  try { return localStorage.getItem(LITE_MODE_KEY) === '1'; } catch { return false; }
}

function applyLiteModeUI() {
  const on = isLiteModeEnabled();
  document.documentElement.classList.toggle('lite-mode', on);
  const styleChk = document.getElementById('styleLiteModeToggle');
  if (styleChk) styleChk.checked = on;
  const settingsChk = document.getElementById('settingsLiteModeToggle');
  if (settingsChk) {
    settingsChk.checked = on;
    const lbl = settingsChk.parentElement?.querySelector('span');
    if (lbl) lbl.textContent = on ? 'Lite Mode ON' : 'Lite Mode OFF';
  }
}

function setLiteMode(enabled) {
  const on = Boolean(enabled);
  try { localStorage.setItem(LITE_MODE_KEY, on ? '1' : '0'); } catch {}
  applyLiteModeUI();
  if (typeof drawFlowchartWires === 'function' && currentView === 'flowchart') {
    requestAnimationFrame(drawFlowchartWires);
  }
  if (typeof drawSubtaskTreeWires === 'function' && document.getElementById('wtWiresSvg')) {
    requestAnimationFrame(drawSubtaskTreeWires);
  }
  toast(on ? 'Performance / Lite Mode enabled' : 'Full visual effects restored');
}

function toggleLiteMode() {
  setLiteMode(!isLiteModeEnabled());
}

// ================================================================
// DEDICATED AI AUDIT LOG VIEW (Human vs AI Transparency Hub)
// ================================================================

let auditActorFilter = 'all';
let auditSearchQuery = '';

function updateAiAuditBadge() {
  const badge = document.getElementById('ai-audit-badge');
  if (!badge || !STORE) return;
  const n = (Array.isArray(STORE.aiStatusReports) ? STORE.aiStatusReports.length : 0);
  badge.textContent = String(n);
}

function setAuditActorFilter(f) {
  auditActorFilter = (f === 'human' || f === 'assistant') ? f : 'all';
  if (currentView === 'ai-audit') renderAiAuditView();
}

function setAuditSearch(q) {
  auditSearchQuery = String(q || '');
  if (currentView === 'ai-audit') {
    const pos = document.getElementById('auditSearchInput')?.selectionStart || auditSearchQuery.length;
    renderAiAuditView();
    const inp = document.getElementById('auditSearchInput');
    if (inp) { inp.focus(); try { inp.setSelectionRange(pos, pos); } catch {} }
  }
}

function renderAiAuditView() {
  const wrap = document.getElementById('aiAuditWrap');
  if (!wrap || !STORE) return;
  const allFeed = Array.isArray(STORE.activityFeed) ? STORE.activityFeed : [];
  const reports = Array.isArray(STORE.aiStatusReports) ? STORE.aiStatusReports : [];
  const allTasks = Array.isArray(STORE.tasks) ? STORE.tasks : [];
  const aiCount = allFeed.filter((f) => f.actor === 'assistant').length;
  const humanCount = allFeed.length - aiCount;
  const aiTasksCount = allTasks.filter((t) => t.aiTouched || (Array.isArray(t.aiActions) && t.aiActions.length)).length;
  const q = auditSearchQuery.trim().toLowerCase();

  const filtered = allFeed.filter((f) => {
    const isAi = f.actor === 'assistant';
    if (auditActorFilter === 'assistant' && !isAi) return false;
    if (auditActorFilter === 'human' && isAi) return false;
    if (q) {
      const hay = `${f.message || ''} ${f.taskId || ''} ${f.actor || ''}`.toLowerCase();
      if (!hay.includes(q)) return false;
    }
    return true;
  });

  const filteredReports = q
    ? reports.filter((r) => `${r.prompt || ''} ${(r.changes || []).map((c) => `${c.taskId} ${c.taskTitle} ${c.client}`).join(' ')}`.toLowerCase().includes(q))
    : reports;

  wrap.innerHTML = `<div class="dv-head">
    <div>
      <div class="dv-title">AI Audit Log</div>
      <span class="dv-sub">Full transparency across Human vs AI Assistant activity and automated status-change reports.</span>
    </div>
    <div style="display:flex;gap:8px;flex-wrap:wrap">
      ${reports.length ? `<button type="button" class="dv-btn" onclick="clearAiStatusReports()">Clear Reports</button>` : ''}
      <button type="button" class="dv-btn" onclick="setView('updates')">Weekly Updates</button>
    </div>
  </div>

  <div class="audit-kpi-grid">
    <div class="audit-kpi-card">
      <span class="audit-kpi-label">Human Actions</span>
      <span class="audit-kpi-val">${humanCount}</span>
      <span class="audit-kpi-sub">Performed directly by you</span>
    </div>
    <div class="audit-kpi-card is-ai">
      <span class="audit-kpi-label">AI Assistant Actions</span>
      <span class="audit-kpi-val">${aiCount}</span>
      <span class="audit-kpi-sub">Approved on your behalf</span>
    </div>
    <div class="audit-kpi-card is-ai">
      <span class="audit-kpi-label">AI-Touched Tasks</span>
      <span class="audit-kpi-val">${aiTasksCount}</span>
      <span class="audit-kpi-sub">Highlighted across views</span>
    </div>
    <div class="audit-kpi-card">
      <span class="audit-kpi-label">Status-Change Reports</span>
      <span class="audit-kpi-val">${reports.length}</span>
      <span class="audit-kpi-sub">Auto-generated Markdown</span>
    </div>
  </div>

  <div class="panel-box">
    <div class="ov-section-head">
      <div>
        <h3>AI Status-Change Reports <span class="actor-badge actor-ai">AI</span></h3>
        <p class="panel-sub" style="margin-bottom:0">Created automatically whenever the AI Assistant changes a task status.</p>
      </div>
    </div>
    ${renderAiStatusReportsListHtml(filteredReports)}
  </div>

  <div class="panel-box">
    <div class="ov-section-head" style="align-items:center;gap:10px;flex-wrap:wrap">
      <div>
        <h3>Chronological Transparency Feed</h3>
        <p class="panel-sub" style="margin-bottom:0">Click any task-linked row to inspect its details and full actor trail.</p>
      </div>
      <div class="audit-controls">
        <input id="auditSearchInput" type="search" class="s-input audit-search" placeholder="Search actions, task ID, or prompt…" value="${esc(auditSearchQuery)}" oninput="setAuditSearch(this.value)">
        <div class="seg-bar" role="group" aria-label="Filter audit log by actor">
          <button type="button" class="seg-btn ${auditActorFilter === 'all' ? 'active' : ''}" onclick="setAuditActorFilter('all')">All (${allFeed.length})</button>
          <button type="button" class="seg-btn ${auditActorFilter === 'human' ? 'active' : ''}" onclick="setAuditActorFilter('human')">Human (${humanCount})</button>
          <button type="button" class="seg-btn ${auditActorFilter === 'assistant' ? 'active' : ''}" onclick="setAuditActorFilter('assistant')">AI (${aiCount})</button>
        </div>
      </div>
    </div>
    <div class="feed-list audit-feed-list">
      ${filtered.length
        ? filtered.slice(0, 120).map((f) => renderActivityFeedItemHtml(f)).join('')
        : '<div class="d-extras-empty" style="padding:16px 0">No matching audit entries found.</div>'}
    </div>
  </div>`;
}

// ================================================================
// CLIENT-READY WEEKLY STATUS UPDATE GENERATOR (Human-reviewed only)
// ================================================================

let weeklyClient = 'all';
let weeklyFormat = 'email';

function setWeeklyClient(val) {
  weeklyClient = val || 'all';
  if (currentView === 'updates') renderUpdates();
}

function setWeeklyFormat(fmt) {
  weeklyFormat = (fmt === 'slack' || fmt === 'md') ? fmt : 'email';
  if (currentView === 'updates') renderUpdates();
}

function buildWeeklyClientUpdate() {
  const clients = clientNames();
  if (weeklyClient !== 'all' && !clients.includes(weeklyClient)) weeklyClient = 'all';
  const targetLabel = weeklyClient === 'all' ? 'All Clients' : weeklyClient;
  const now = Date.now();
  const weekCutoff = now - 7 * 86400000;
  const nextWeekCutoff = now + 7 * 86400000;

  const scoped = (STORE?.tasks || []).filter((t) => weeklyClient === 'all' || t.client === weeklyClient);
  const inPastWeek = (iso) => {
    const ts = Date.parse(iso || '');
    return !Number.isNaN(ts) && ts >= weekCutoff;
  };
  const isUpcomingDue = (t) => {
    if (t.status === 'done' || !t.due) return false;
    const ts = Date.parse(t.due);
    return !Number.isNaN(ts) && ts <= nextWeekCutoff;
  };

  const completed = scoped.filter((t) => t.status === 'done' && (inPastWeek(t.done || t.updatedAt || t.created) || !t.done));
  const inProgress = scoped.filter((t) => ['progress', 'review', 'next'].includes(t.status) && !String(t.blocker || '').trim());
  const blocked = scoped.filter((t) => t.status === 'blocked' || Boolean(String(t.blocker || '').trim()));
  const upcoming = scoped.filter(isUpcomingDue).sort((a, b) => Date.parse(a.due || 0) - Date.parse(b.due || 0));

  let totalMinutes = 0;
  let aiActionsWeek = 0;
  scoped.forEach((t) => {
    ensureTaskExtras(t);
    (t.timeLogs || []).forEach((l) => {
      if (inPastWeek(l.at)) totalMinutes += Number(l.minutes) || 0;
    });
    (t.aiActions || []).forEach((a) => {
      if (inPastWeek(a.timestamp)) aiActionsWeek += 1;
    });
  });

  const endStr = new Date().toLocaleDateString('en-US', { month: 'short', day: 'numeric', year: 'numeric' });
  const startStr = new Date(weekCutoff).toLocaleDateString('en-US', { month: 'short', day: 'numeric' });
  const subject = `Weekly Status Update — ${targetLabel} (${startStr} – ${endStr})`;

  const lineOf = (t, mode) => {
    const prefix = weeklyClient === 'all' ? `[${t.client}] ` : '';
    const due = t.due ? ` · due ${shortDate(t.due)}` : '';
    const blk = t.blocker ? ` — needs input: ${t.blocker}` : '';
    const sub = getTaskSubtaskStats(t);
    const subTxt = sub.total > 0 ? ` (${sub.done}/${sub.total} subtasks)` : '';
    if (mode === 'slack') return `• *${prefix}${t.title}*${subTxt}${due}${blk}`;
    return `- ${prefix}${t.title}${subTxt}${due}${blk}`;
  };

  const section = (title, arr, mode, emptyMsg) => {
    const head = mode === 'md' ? `## ${title} (${arr.length})` : mode === 'slack' ? `*${title} (${arr.length})*` : `${title} (${arr.length}):`;
    const body = arr.length ? arr.map((t) => lineOf(t, mode)).join('\n') : (mode === 'slack' ? `• ${emptyMsg}` : `- ${emptyMsg}`);
    return `${head}\n${body}`;
  };

  const transparencyNote = aiActionsWeek > 0
    ? `Activity transparency: ${aiActionsWeek} approved AI-assisted task update${aiActionsWeek === 1 ? '' : 's'} logged this week (all reviewed by you).`
    : `Activity transparency: All tracked updates this week were completed directly by you (Human).`;

  const emailText = [
    `Hi team,`,
    ``,
    `Here is your weekly HubSpot progress update for ${targetLabel} (${startStr} – ${endStr}):`,
    ``,
    section('Completed This Week', completed, 'email', 'No completed deliverables logged this week.'),
    ``,
    section('In Progress', inProgress, 'email', 'No active items currently in progress.'),
    ``,
    section('Blocked / Needs Client Input', blocked, 'email', 'Nothing blocked right now.'),
    ``,
    section('Upcoming Deadlines (Next 7 Days)', upcoming, 'email', 'No deadlines due within the next 7 days.'),
    ``,
    `Time Logged This Week: ${formatMinutes(totalMinutes)} (${(totalMinutes / 60).toFixed(2)} hrs)`,
    transparencyNote,
    ``,
    `Please reply with any priority shifts or feedback for next week.`,
    ``,
    `Best regards,`,
  ].join('\n');

  const slackText = [
    `*${subject}*`,
    `${completed.length} done · ${inProgress.length} in progress · ${blocked.length} blocked · ${formatMinutes(totalMinutes)} logged`,
    ``,
    section('Completed This Week', completed, 'slack', 'None this week'),
    ``,
    section('In Progress', inProgress, 'slack', 'None active'),
    ``,
    section('Needs Client Input', blocked, 'slack', 'All clear'),
    ``,
    section('Upcoming Deadlines', upcoming, 'slack', 'None next 7 days'),
    ``,
    `_${transparencyNote}_`,
  ].join('\n');

  const markdown = [
    `# ${subject}`,
    ``,
    `**Executive Summary:** ${completed.length} completed · ${inProgress.length} in progress · ${blocked.length} blocked · ${upcoming.length} due soon · ${formatMinutes(totalMinutes)} logged`,
    ``,
    section('Completed This Week', completed, 'md', 'No completed deliverables logged this week.'),
    ``,
    section('In Progress', inProgress, 'md', 'No active items currently in progress.'),
    ``,
    section('Blocked / Needs Client Input', blocked, 'md', 'Nothing blocked right now.'),
    ``,
    section('Upcoming Deadlines (Next 7 Days)', upcoming, 'md', 'No deadlines due within the next 7 days.'),
    ``,
    `## Transparency & Effort`,
    `- **Time Logged:** ${formatMinutes(totalMinutes)} (${(totalMinutes / 60).toFixed(2)} hrs)`,
    `- ${transparencyNote}`,
  ].join('\n');

  return {
    subject,
    emailText,
    slackText,
    markdown,
    stats: {
      completed: completed.length,
      inProgress: inProgress.length,
      blocked: blocked.length,
      upcoming: upcoming.length,
      totalMinutes,
      aiActionsWeek,
    },
  };
}

function copyWeeklyUpdateEmail() {
  const wk = buildWeeklyClientUpdate();
  copyTextToClipboard(`Subject: ${wk.subject}\n\n${wk.emailText}`, 'Weekly email update copied');
}

function copyWeeklyUpdateSlack() {
  const wk = buildWeeklyClientUpdate();
  copyTextToClipboard(wk.slackText, 'Slack weekly update copied');
}

function copyWeeklyUpdateMd() {
  const wk = buildWeeklyClientUpdate();
  copyTextToClipboard(wk.markdown, 'Weekly markdown update copied');
}

function downloadWeeklyUpdateMd() {
  const wk = buildWeeklyClientUpdate();
  const slug = sanitizeSlug(weeklyClient === 'all' ? 'all-clients' : weeklyClient) || 'client';
  downloadMarkdownFile(`${slug}-weekly-update-${new Date().toISOString().slice(0, 10)}.md`, wk.markdown);
}

function openWeeklyUpdateInDocEditor() {
  const wk = buildWeeklyClientUpdate();
  if (!STORE) return;
  ensureDocsAssetArrays();
  const doc = {
    id: `doc-${Date.now().toString(36)}`,
    title: wk.subject,
    client: weeklyClient === 'all' ? '' : weeklyClient,
    category: 'update',
    content: wk.markdown,
    updatedAt: new Date().toISOString(),
  };
  STORE.clientDocs.unshift(doc);
  persistLocal({ triggerAutoSync: false });
  if (typeof activeDocId !== 'undefined') activeDocId = doc.id;
  setView('docs');
  toast('Weekly update opened in Doc Editor');
}

// ---------------------------------------------------------------- Sticky Quick Commands Bar & Built-in Terminal Drawer

const QUICK_CMD_BAR_KEY = 'hubQuickCmdBarOpen';
let serverLockToken = ''; // Held strictly in JS memory (never localStorage)
let quickTermOpen = false;
let quickTermExpanded = false;
let quickTermBusy = false;
let quickTermHistory = [];
let quickTermHistoryIdx = -1;
let quickTermEntries = [];
let quickCmdDragId = null;

const QUICK_CMD_COLORS = {
  blue: '#3b82f6',
  green: '#10b981',
  orange: '#f97316',
  purple: '#8b5cf6',
  rose: '#f43f5e',
  slate: '#64748b',
};

const DEFAULT_QUICK_COMMANDS = [
  { id: 'qc-git-status', label: 'Git Status', command: 'git status', cwd: '', color: 'blue', mode: 'auto', desc: 'Check modified and staged files' },
  { id: 'qc-node-ver', label: 'Node Version', command: 'node -v', cwd: '', color: 'green', mode: 'auto', desc: 'Show active Node.js runtime version' },
  { id: 'qc-list-files', label: 'List Files', command: 'ls -la', cwd: '', color: 'slate', mode: 'auto', desc: 'List files in the workspace root' },
  { id: 'qc-lint', label: 'Lint Server', command: 'npm run lint', cwd: '', color: 'purple', mode: 'auto', desc: 'Verify server.js syntax check' },
  { id: 'qc-hs-accounts', label: 'HS Accounts', command: 'hs accounts list', cwd: '', color: 'orange', mode: 'auto', desc: 'List HubSpot CLI accounts (local launcher if hs not on server)' },
];

function isQuickCmdBarOpen() {
  try { return localStorage.getItem(QUICK_CMD_BAR_KEY) === '1'; } catch { return false; }
}

function ensureQuickCommands() {
  if (!STORE) return DEFAULT_QUICK_COMMANDS;
  if (!Array.isArray(STORE.quickCommands)) {
    STORE.quickCommands = DEFAULT_QUICK_COMMANDS.map((c) => ({ ...c }));
  }
  return STORE.quickCommands;
}

function setQuickCmdBarOpen(on) {
  const next = Boolean(on);
  try { localStorage.setItem(QUICK_CMD_BAR_KEY, next ? '1' : '0'); } catch {}
  applyQuickCmdBarUI();
  const sToggle = document.getElementById('settingsQuickCmdBarToggle');
  if (sToggle) {
    sToggle.checked = next;
    const lbl = sToggle.nextElementSibling;
    if (lbl) lbl.textContent = next ? 'Quick Bar ON' : 'Quick Bar OFF';
  }
}

function toggleQuickCmdBar() {
  setQuickCmdBarOpen(!isQuickCmdBarOpen());
}

function applyQuickCmdBarUI() {
  const bar = document.getElementById('quickCmdBar');
  const btn = document.getElementById('btnToggleQuickCmdBar');
  const open = isQuickCmdBarOpen();
  if (btn) {
    btn.classList.toggle('is-active', open);
    btn.setAttribute('aria-pressed', open ? 'true' : 'false');
    btn.title = open ? 'Hide sticky Quick Commands bar' : 'Show sticky Quick Commands bar (ON/OFF)';
  }
  if (!bar) return;
  bar.hidden = !open;
  if (open) renderQuickCmdBar();
}

function renderQuickCmdBar() {
  const bar = document.getElementById('quickCmdBar');
  if (!bar) return;
  const cmds = ensureQuickCommands();
  const btnsHtml = cmds.length
    ? cmds.map((c) => {
        const dot = QUICK_CMD_COLORS[c.color] || QUICK_CMD_COLORS.blue;
        const tip = [c.command, c.cwd ? `(in ${c.cwd})` : '', c.desc || ''].filter(Boolean).join(' — ');
        return `<div class="qcb-item" draggable="true" data-qcid="${esc(c.id)}" ondragstart="onQuickCmdDragStart(event, '${esc(c.id)}')" ondragover="onQuickCmdDragOver(event)" ondrop="onQuickCmdDrop(event, '${esc(c.id)}')" ondragend="onQuickCmdDragEnd()">
          <button type="button" class="qcb-btn" onclick="runQuickCommand('${esc(c.id)}')" title="${esc(tip)}">
            <span class="qcb-dot" style="background:${dot}" aria-hidden="true"></span>
            <span class="qcb-btn-label">${esc(c.label)}</span>
            ${c.mode === 'local' ? '<span class="qcb-local-tag">PC</span>' : ''}
          </button>
          <button type="button" class="qcb-edit-mini" onclick="openQuickCmdModal('${esc(c.id)}')" title="Edit ${esc(c.label)}" aria-label="Edit ${esc(c.label)}">✎</button>
        </div>`;
      }).join('')
    : `<span class="qcb-empty">No custom commands yet — click <b>+ Add</b> to create your first button.</span>`;

  bar.innerHTML = `<button type="button" class="qcb-brand" onclick="toggleQuickTerminal()" title="Open or hide the built-in Terminal drawer">
      <svg viewBox="0 0 24 24" width="13" height="13" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"><polyline points="4 17 10 11 4 5"/><line x1="12" y1="19" x2="20" y2="19"/></svg>
      <span>Quick Actions</span>
    </button>
    <div class="qcb-list">${btnsHtml}</div>
    <div class="qcb-actions">
      <button type="button" class="qcb-ctrl qcb-add" onclick="openQuickCmdModal()" title="Add custom command button">+ Add</button>
      <button type="button" class="qcb-ctrl" onclick="toggleQuickTerminal()" title="Open or hide Terminal">${quickTermOpen ? 'Hide Term' : 'Terminal'}</button>
      <button type="button" class="qcb-ctrl qcb-off" onclick="setQuickCmdBarOpen(false)" title="Turn off sticky Quick Commands bar" aria-label="Hide Quick Commands bar">×</button>
    </div>`;
}

// Drag-to-reorder buttons in the sticky Quick Commands bar
function onQuickCmdDragStart(e, id) {
  if (e.target.closest('.qcb-edit-mini')) { e.preventDefault(); return; }
  quickCmdDragId = id;
  e.dataTransfer.effectAllowed = 'move';
  try { e.dataTransfer.setData('text/plain', id); } catch {}
  e.currentTarget.classList.add('qcb-dragging');
}

function onQuickCmdDragOver(e) {
  if (!quickCmdDragId) return;
  e.preventDefault();
  e.dataTransfer.dropEffect = 'move';
  const item = e.currentTarget;
  item.classList.add('qcb-drop-target');
}

function onQuickCmdDrop(e, targetId) {
  if (!quickCmdDragId || quickCmdDragId === targetId) return;
  e.preventDefault();
  const cmds = ensureQuickCommands();
  const fromIdx = cmds.findIndex((c) => c.id === quickCmdDragId);
  const toIdx = cmds.findIndex((c) => c.id === targetId);
  if (fromIdx < 0 || toIdx < 0) return;
  const [moved] = cmds.splice(fromIdx, 1);
  cmds.splice(toIdx, 0, moved);
  persistLocal({ triggerAutoSync: false });
  renderQuickCmdBar();
}

function onQuickCmdDragEnd() {
  quickCmdDragId = null;
  document.querySelectorAll('.qcb-dragging, .qcb-drop-target').forEach((el) => el.classList.remove('qcb-dragging', 'qcb-drop-target'));
}

function openQuickCmdModal(id = '') {
  const cmds = ensureQuickCommands();
  const existing = id ? cmds.find((c) => c.id === id) : null;
  const titleEl = document.getElementById('qcModalTitle');
  const delBtn = document.getElementById('qcDeleteBtn');
  document.getElementById('qcId').value = existing ? existing.id : '';
  document.getElementById('qcLabel').value = existing ? existing.label : '';
  document.getElementById('qcCommand').value = existing ? existing.command : '';
  document.getElementById('qcCwd').value = existing ? (existing.cwd || '') : '';
  document.getElementById('qcColor').value = existing ? (existing.color || 'blue') : 'blue';
  document.getElementById('qcMode').value = existing ? (existing.mode || 'auto') : 'auto';
  document.getElementById('qcDesc').value = existing ? (existing.desc || '') : '';
  if (titleEl) titleEl.textContent = existing ? 'Edit Quick Command' : 'Add Quick Command';
  if (delBtn) delBtn.hidden = !existing;
  showModal('quickCmdOverlay', 'qcLabel');
}

function saveQuickCommandForm() {
  const id = String(document.getElementById('qcId').value || '').trim();
  const label = String(document.getElementById('qcLabel').value || '').trim().slice(0, 40);
  const command = String(document.getElementById('qcCommand').value || '').trim().slice(0, 400);
  const cwd = String(document.getElementById('qcCwd').value || '').trim().slice(0, 140);
  const color = String(document.getElementById('qcColor').value || 'blue');
  const mode = String(document.getElementById('qcMode').value || 'auto') === 'local' ? 'local' : 'auto';
  const desc = String(document.getElementById('qcDesc').value || '').trim().slice(0, 160);

  if (!label) { toast('Enter a button label'); return; }
  if (!command) { toast('Enter a terminal command'); return; }
  if (/(?:pat-[a-z0-9-]+|AIza[0-9A-Za-z_-]{20,}|sk-[A-Za-z0-9_-]{16,}|gh[pousr]_[A-Za-z0-9]{16,})/i.test(command)) {
    toast('Blocked: do not store API keys or tokens in command buttons.');
    return;
  }

  const cmds = ensureQuickCommands();
  if (id) {
    const idx = cmds.findIndex((c) => c.id === id);
    if (idx >= 0) {
      cmds[idx] = { ...cmds[idx], label, command, cwd, color, mode, desc };
    }
  } else {
    cmds.push({
      id: `qc-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 5)}`,
      label,
      command,
      cwd,
      color: QUICK_CMD_COLORS[color] ? color : 'blue',
      mode,
      desc,
    });
  }
  persistLocal({ triggerAutoSync: false });
  if (!isQuickCmdBarOpen()) setQuickCmdBarOpen(true);
  else renderQuickCmdBar();
  closeModal('quickCmdOverlay');
  toast(id ? `Updated "${label}"` : `Added "${label}" to Quick Bar`);
}

function deleteQuickCommandFromModal() {
  const id = String(document.getElementById('qcId').value || '').trim();
  if (!id) return;
  const cmds = ensureQuickCommands();
  const idx = cmds.findIndex((c) => c.id === id);
  if (idx < 0) return;
  const removed = cmds.splice(idx, 1)[0];
  persistLocal({ triggerAutoSync: false });
  renderQuickCmdBar();
  closeModal('quickCmdOverlay');
  toast(`Removed "${removed.label}"`);
}

// ---------------------------------------------------------------- Built-in Quick Terminal Drawer

function openQuickTerminal() {
  if (isAppLocked) return;
  quickTermOpen = true;
  const drawer = document.getElementById('quickTerminalDrawer');
  if (drawer) {
    drawer.hidden = false;
    drawer.classList.toggle('is-expanded', quickTermExpanded);
  }
  document.body.classList.add('has-quick-terminal');
  if (quickTermEntries.length === 0) {
    quickTermEntries.push({
      kind: 'welcome',
      time: new Date().toLocaleTimeString(),
      text: 'Quick Terminal ready. Click any button in the sticky Quick Actions bar or type a command below.\nBuilt-in runner executes safe diagnostic commands live (no shell interpolation). Shell chains and local PC commands open with 1-click Copy & downloadable launcher scripts.',
    });
    renderTerminalEntries();
  }
  renderQuickCmdBar();
  setTimeout(() => document.getElementById('qtCommandInput')?.focus(), 40);
}

function closeQuickTerminal() {
  quickTermOpen = false;
  const drawer = document.getElementById('quickTerminalDrawer');
  if (drawer) drawer.hidden = true;
  document.body.classList.remove('has-quick-terminal');
  if (isQuickCmdBarOpen()) renderQuickCmdBar();
}

function toggleQuickTerminal() {
  if (quickTermOpen) closeQuickTerminal();
  else openQuickTerminal();
}

function toggleTerminalSize() {
  quickTermExpanded = !quickTermExpanded;
  const drawer = document.getElementById('quickTerminalDrawer');
  const btn = document.getElementById('qtSizeBtn');
  if (drawer) drawer.classList.toggle('is-expanded', quickTermExpanded);
  if (btn) btn.textContent = quickTermExpanded ? 'Compact' : 'Expand';
}

function setTerminalStatus(label, state = 'idle') {
  const pill = document.getElementById('qtStatusPill');
  if (!pill) return;
  pill.textContent = label;
  pill.className = `qt-status is-${state}`;
}

function clearTerminalOutput() {
  quickTermEntries = [];
  renderTerminalEntries();
  setTerminalStatus('Ready', 'idle');
}

function copyTerminalOutput() {
  const plain = quickTermEntries.map((e) => {
    if (e.kind === 'welcome') return e.text;
    const head = `[${e.time}] $ ${e.command}`;
    const body = [e.stdout, e.stderr, e.reason].filter(Boolean).join('\n');
    return body ? `${head}\n${body}` : head;
  }).join('\n\n');
  copyTextToClipboard(plain || '(empty terminal output)', 'Terminal output copied');
}

function downloadLauncherScript(cmdIdx, osType) {
  const entry = quickTermEntries[cmdIdx];
  if (!entry || !entry.command) return;
  const cmd = String(entry.command).replace(/[\r\n]+/g, ' ');
  const cwd = String(entry.cwd || '').replace(/[\r\n]+/g, '').trim();
  const safeBase = (entry.label || 'quick-command').toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '').slice(0, 32) || 'quick-command';
  let filename = `${safeBase}.command`;
  let content = '';
  if (osType === 'win') {
    filename = `${safeBase}.bat`;
    content = `@echo off\r\n${cwd && cwd !== '.' ? `cd /d "${cwd.replace(/"/g, '')}"\r\n` : ''}echo Running: ${cmd}\r\n${cmd}\r\npause\r\n`;
  } else {
    filename = `${safeBase}.command`;
    const cdLine = cwd && cwd !== '.' ? `cd "${cwd.replace(/["`$\\]/g, '\\$&')}" || exit 1\n` : '';
    content = `#!/usr/bin/env bash\n${cdLine}echo "Running: ${cmd.replace(/["`$\\]/g, '\\$&')}"\n${cmd}\necho ""\nread -r -p "Press Enter to close..." _\n`;
  }
  const blob = new Blob([content], { type: 'text/plain;charset=utf-8' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
  toast(`Downloaded ${filename}`);
}

function renderTerminalEntries() {
  const out = document.getElementById('qtOutput');
  if (!out) return;
  if (quickTermEntries.length === 0) {
    out.innerHTML = `<div class="qt-empty">Terminal cleared. Click a Quick Action button or enter a command below.</div>`;
    return;
  }
  out.innerHTML = quickTermEntries.map((e, idx) => {
    if (e.kind === 'welcome') {
      return `<div class="qt-entry qt-welcome">${esc(e.text)}</div>`;
    }
    const cwdLabel = e.cwd && e.cwd !== '.' ? e.cwd : './';
    const metaParts = [];
    if (e.statusLabel) metaParts.push(`<span class="qt-entry-badge is-${esc(e.state || 'idle')}">${esc(e.statusLabel)}</span>`);
    if (typeof e.durationMs === 'number') metaParts.push(`<span class="qt-meta">${e.durationMs}ms</span>`);
    let bodyHtml = '';
    if (e.pending) {
      bodyHtml = `<div class="qt-stdout qt-muted">Running…</div>`;
    } else if (e.mode === 'local_only') {
      bodyHtml = `<div class="qt-local-card">
        <div class="qt-local-msg">${esc(e.reason || 'Run this command in your local PC terminal.')}</div>
        <div class="qt-local-actions">
          <button type="button" class="qt-mini-btn" onclick="copyTextToClipboard(quickTermEntries[${idx}].command, 'Command copied')">Copy Command</button>
          <button type="button" class="qt-mini-btn" onclick="downloadLauncherScript(${idx}, 'unix')">Download .command (Mac/Linux)</button>
          <button type="button" class="qt-mini-btn" onclick="downloadLauncherScript(${idx}, 'win')">Download .bat (Windows)</button>
        </div>
      </div>`;
    } else {
      if (e.stdout) bodyHtml += `<pre class="qt-stdout">${esc(e.stdout)}</pre>`;
      if (e.stderr) bodyHtml += `<pre class="qt-stderr">${esc(e.stderr)}</pre>`;
      if (e.truncated) bodyHtml += `<div class="qt-muted">… Output truncated at 64 KB.</div>`;
      if (!e.stdout && !e.stderr) bodyHtml += `<div class="qt-muted">(no output)</div>`;
    }
    return `<div class="qt-entry">
      <div class="qt-cmd-line">
        <span class="qt-time">${esc(e.time)}</span>
        <span class="qt-entry-cwd">${esc(cwdLabel)}</span>
        <span class="qt-prompt-inline">$</span>
        <span class="qt-cmd-text">${esc(e.command)}</span>
        <span class="qt-entry-meta">${metaParts.join('')}</span>
        ${!e.pending ? `<button type="button" class="qt-rerun" onclick="runTerminalCommand(quickTermEntries[${idx}].command, { cwd: quickTermEntries[${idx}].cwd, label: quickTermEntries[${idx}].label, mode: quickTermEntries[${idx}].requestedMode })" title="Re-run command">↻</button>` : ''}
      </div>
      ${bodyHtml}
    </div>`;
  }).join('');
  out.scrollTop = out.scrollHeight;
}

function runQuickCommand(id) {
  const cmds = ensureQuickCommands();
  const cmd = cmds.find((c) => c.id === id);
  if (!cmd) return;
  openQuickTerminal();
  runTerminalCommand(cmd.command, { cwd: cmd.cwd || '', label: cmd.label, mode: cmd.mode || 'auto' });
}

async function runTerminalCommand(rawCommand, opts = {}) {
  const command = String(rawCommand || '').trim();
  if (!command) return;
  if (quickTermBusy) {
    toast('A command is already running — wait a moment.');
    return;
  }
  const cwd = String(opts.cwd || '').trim();
  const requestedMode = opts.mode === 'local' ? 'local' : 'auto';
  const label = String(opts.label || '').trim();

  if (!quickTermOpen) openQuickTerminal();
  const cwdChip = document.getElementById('qtCwdChip');
  if (cwdChip) cwdChip.textContent = cwd ? `./${cwd}` : './';

  if (quickTermHistory[0] !== command) {
    quickTermHistory.unshift(command);
    if (quickTermHistory.length > 40) quickTermHistory.length = 40;
  }
  quickTermHistoryIdx = -1;

  const entry = {
    kind: 'cmd',
    time: new Date().toLocaleTimeString(),
    label,
    command,
    cwd: cwd || '.',
    requestedMode,
    pending: requestedMode !== 'local',
    mode: requestedMode === 'local' ? 'local_only' : 'executed',
    state: requestedMode === 'local' ? 'warn' : 'running',
    statusLabel: requestedMode === 'local' ? 'Local PC' : 'Running…',
    stdout: '',
    stderr: '',
    reason: requestedMode === 'local' ? 'Configured for your local PC terminal. Copy the command or download a launcher script below.' : '',
  };
  quickTermEntries.push(entry);
  if (quickTermEntries.length > 50) quickTermEntries.shift();

  if (requestedMode === 'local') {
    setTerminalStatus('Local PC launcher ready', 'warn');
    renderTerminalEntries();
    return;
  }

  quickTermBusy = true;
  const runBtn = document.getElementById('qtRunBtn');
  if (runBtn) runBtn.disabled = true;
  setTerminalStatus('Running…', 'running');
  renderTerminalEntries();

  try {
    const headers = {
      'Content-Type': 'application/json',
      'X-Requested-With': 'HubSpot-Commands-Center',
    };
    if (serverLockToken) headers['X-Lock-Token'] = serverLockToken;
    const resp = await fetch('/api/terminal/run', {
      method: 'POST',
      headers,
      body: JSON.stringify({ command, cwd }),
    });
    const data = await resp.json().catch(() => ({}));
    entry.pending = false;
    if (!resp.ok) {
      entry.mode = 'executed';
      entry.stderr = data.error || `Request rejected (${resp.status})`;
      entry.state = 'error';
      entry.statusLabel = 'Blocked';
      setTerminalStatus('Blocked', 'error');
    } else if (data.mode === 'local_only') {
      entry.mode = 'local_only';
      entry.reason = data.reason || 'Run this command in your local PC terminal.';
      entry.cwd = data.cwd || entry.cwd;
      entry.state = 'warn';
      entry.statusLabel = 'Local PC';
      setTerminalStatus('Use local launcher', 'warn');
    } else {
      entry.mode = 'executed';
      entry.cwd = data.cwd || entry.cwd;
      entry.stdout = String(data.stdout || '');
      entry.stderr = String(data.stderr || '');
      entry.truncated = Boolean(data.truncated);
      entry.durationMs = typeof data.durationMs === 'number' ? data.durationMs : undefined;
      const code = typeof data.exitCode === 'number' ? data.exitCode : 0;
      entry.state = code === 0 ? 'ok' : 'error';
      entry.statusLabel = data.timedOut ? 'Timeout' : `Exit ${code}`;
      setTerminalStatus(data.timedOut ? 'Timed out' : `Exit ${code}`, code === 0 ? 'ok' : 'error');
    }
  } catch (err) {
    entry.pending = false;
    entry.mode = 'local_only';
    entry.reason = `Could not reach the built-in runner (${err?.message || 'offline'}). Copy or download a launcher script to run locally.`;
    entry.state = 'warn';
    entry.statusLabel = 'Offline';
    setTerminalStatus('Offline — local launcher ready', 'warn');
  } finally {
    quickTermBusy = false;
    if (runBtn) runBtn.disabled = false;
    renderTerminalEntries();
  }
}

function handleTerminalInputSubmit(e) {
  e.preventDefault();
  const inp = document.getElementById('qtCommandInput');
  if (!inp) return;
  const cmd = inp.value.trim();
  if (!cmd) return;
  inp.value = '';
  runTerminalCommand(cmd);
}

function handleTerminalInputKey(e) {
  if (e.key === 'ArrowUp') {
    if (!quickTermHistory.length) return;
    e.preventDefault();
    quickTermHistoryIdx = Math.min(quickTermHistory.length - 1, quickTermHistoryIdx + 1);
    e.target.value = quickTermHistory[quickTermHistoryIdx] || '';
  } else if (e.key === 'ArrowDown') {
    if (!quickTermHistory.length) return;
    e.preventDefault();
    quickTermHistoryIdx = Math.max(-1, quickTermHistoryIdx - 1);
    e.target.value = quickTermHistoryIdx >= 0 ? (quickTermHistory[quickTermHistoryIdx] || '') : '';
  } else if (e.key === 'Escape') {
    closeQuickTerminal();
  }
}

// ---------------------------------------------------------------- Per-Client Git / GitHub Status & Human-Only Consent Gate

const HIGH_RISK_CMD_RE = /\b(?:git\s+(?:push|pull|fetch|reset|revert|restore|checkout|clean|rebase|merge|filter-branch|gc|prune)|force[\s-]?push|rm\s+-|del\s+\/|hs\s+cms\s+(?:upload|watch|fetch))\b|--(?:overwrite|clean|remove|force|hard|delete)\b/i;

let humanConsentState = null;

function sanitizeBranchName(branch) {
  return String(branch || '').trim().replace(/[^a-zA-Z0-9._\/-]/g, '') || 'main';
}

function sanitizeFolderPath(folder, slug) {
  return String(folder || '').trim().replace(/["`$\\;\r\n]/g, '') || `clients/${slug || 'client'}`;
}

function getEffectiveGitRisk(command, declaredRisk = 'safe') {
  if (HIGH_RISK_CMD_RE.test(String(command || ''))) return 'remote';
  if (declaredRisk === 'remote') return 'remote';
  if (declaredRisk === 'local' || /\bgit\s+(?:init|add|commit|stash|tag|branch\s+-[dDmM])\b/i.test(String(command || ''))) return 'local';
  return 'safe';
}

function getDefaultClientGitActions(c) {
  const slug = sanitizeSlug(c?.slug || 'client') || 'client';
  const folder = sanitizeFolderPath(c?.localFolder, slug);
  const branch = sanitizeBranchName(c?.gitBranch);
  const repoUrl = safeExternalUrl(c?.gitRepoUrl || '');
  const cdPrefix = `cd "${folder}" && `;
  const dateTag = todayStr();

  const actions = [
    { id: 'def-status', group: 'safe', label: 'Git Status', command: `${cdPrefix}git status -sb`, risk: 'safe', desc: 'Show current branch and modified/untracked files (read-only).' },
    { id: 'def-log', group: 'safe', label: 'Recent Commits (Log)', command: `${cdPrefix}git log -n 10 --oneline --decorate`, risk: 'safe', desc: 'View the last 10 saved snapshots/commits (read-only).' },
    { id: 'def-diff', group: 'safe', label: 'Changed Files (Diff)', command: `${cdPrefix}git diff --stat`, risk: 'safe', desc: 'Summarize line changes since your last commit (read-only).' },
    { id: 'def-branches', group: 'safe', label: 'Branches & Remotes', command: `${cdPrefix}git branch -vv && git remote -v`, risk: 'safe', desc: 'Inspect local branches and configured GitHub remotes (read-only).' },
    { id: 'def-init', group: 'local', label: 'Initialize Local Git', command: `${cdPrefix}git init -b ${branch}`, risk: 'local', desc: 'Start local code tracking in this client folder — works without GitHub.' },
    { id: 'def-commit', group: 'local', label: 'Save Snapshot (Commit)', command: `${cdPrefix}git add -A && git commit -m "Snapshot ${dateTag} (${slug})"`, risk: 'local', desc: 'Save a local restore point before making edits (check .gitignore first).' },
    { id: 'def-revert-last', group: 'local', label: 'Quick Revert Last Change', command: `${cdPrefix}git restore . && git clean -fd`, risk: 'remote', desc: 'Discard ALL uncommitted edits & untracked files back to the last saved snapshot. High-risk human consent required.' },
    { id: 'def-undo-commit', group: 'local', label: 'Undo Last Commit (Keep Files)', command: `${cdPrefix}git reset --soft HEAD~1`, risk: 'remote', desc: 'Uncommit the latest snapshot while keeping your edited files on disk. Human consent required.' },
  ];

  if (repoUrl) {
    actions.push(
      { id: 'def-fetch', group: 'remote', label: 'Fetch Remote (Check)', command: `${cdPrefix}git fetch origin ${branch}`, risk: 'remote', desc: 'Download remote refs without modifying working files. Human consent required.' },
      { id: 'def-pull', group: 'remote', label: 'Pull Latest from GitHub', command: `${cdPrefix}git pull origin ${branch}`, risk: 'remote', desc: 'Fetch and merge latest GitHub changes into your local client folder. Human consent required.' },
      { id: 'def-push', group: 'remote', label: 'Push Changes to GitHub', command: `${cdPrefix}git push origin ${branch}`, risk: 'remote', desc: 'Upload committed local changes to the linked GitHub repo. Human consent required.' },
    );
  }
  return actions;
}

function interpolateGitTemplate(tpl, c) {
  const slug = sanitizeSlug(c?.slug || 'client') || 'client';
  const folder = sanitizeFolderPath(c?.localFolder, slug);
  const branch = sanitizeBranchName(c?.gitBranch);
  const repo = safeExternalUrl(c?.gitRepoUrl || '') || '';
  return String(tpl || '')
    .replace(/\{slug\}/g, slug)
    .replace(/\{folder\}/g, folder)
    .replace(/\{branch\}/g, branch)
    .replace(/\{repo\}/g, repo)
    .trim();
}

function renderGitActionRow(action, slug, isCustom = false) {
  const risk = getEffectiveGitRisk(action.command, action.risk);
  const riskBadge = risk === 'remote'
    ? '<span class="crit-label">Human Gate</span>'
    : risk === 'local'
      ? '<span class="crit-label warn">Consent</span>'
      : '<span class="crit-label ok">Read-Only</span>';
  const groupLabel = isCustom ? 'Custom' : action.group === 'remote' ? 'GitHub Remote' : action.group === 'local' ? 'Local Git' : 'Status';
  const runBtn = risk === 'safe'
    ? `<button type="button" class="dv-btn" onclick="runSafeGitInTerminal('${esc(slug)}','${esc(action.id)}',${isCustom ? 'true' : 'false'})" title="Run read-only check in Quick Terminal">Terminal</button>`
    : '';
  const primaryLabel = risk === 'safe' ? 'Copy' : 'Review & Run…';
  const editBtns = isCustom
    ? `<button type="button" class="dv-btn" onclick="openGitCustomCmdModal('${esc(slug)}','${esc(action.id)}')">Edit</button>
       <button type="button" class="dv-btn danger" onclick="deleteGitCustomCmd('${esc(slug)}','${esc(action.id)}')">Delete</button>`
    : '';
  return `<div class="git-cmd-row ${risk === 'remote' ? 'is-high-risk' : ''}">
    <div class="git-cmd-info">
      <div class="git-cmd-head">
        <span>${esc(action.label)}</span>
        ${riskBadge}
        <span class="ov-meta-text">${esc(groupLabel)}</span>
      </div>
      <div class="cli-cmd-code mono">${esc(action.command)}</div>
      ${action.desc ? `<div class="cli-cmd-desc">${esc(action.desc)}</div>` : ''}
    </div>
    <div class="git-cmd-actions">
      ${runBtn}
      <button type="button" class="dv-btn ${risk === 'remote' ? 'danger' : 'primary'}" onclick="triggerClientGitAction('${esc(slug)}','${esc(action.id)}',${isCustom ? 'true' : 'false'})">${primaryLabel}</button>
      ${editBtns}
    </div>
  </div>`;
}

function renderClientGitPanel(clientObj) {
  if (!clientObj) return '';
  const slug = clientObj.slug;
  const repoUrl = safeExternalUrl(clientObj.gitRepoUrl || '');
  const enabled = Boolean(clientObj.gitEnabled || repoUrl);
  const branch = sanitizeBranchName(clientObj.gitBranch);
  const info = gitStatusInfo(clientObj.gitSyncStatus, Boolean(repoUrl), enabled);
  const badgeColor = info.state === 'green' ? 'var(--ok)' : info.state === 'orange' ? 'var(--warn)' : info.state === 'red' ? 'var(--danger)' : 'var(--muted)';
  const modeLabel = !enabled ? 'Disabled' : repoUrl ? 'GitHub Repo Linked' : 'Local Git Only (Quick Revert Ready)';
  const defaults = enabled ? getDefaultClientGitActions(clientObj) : [];
  const customList = Array.isArray(clientObj.gitCustomCommands)
    ? clientObj.gitCustomCommands.map((cmd) => ({
      ...cmd,
      command: interpolateGitTemplate(cmd.command, clientObj),
    }))
    : [];

  return `<div class="panel-box git-panel" id="gitClientPanel">
    <div class="ov-section-head">
      <div>
        <h3>Git / GitHub Status &amp; Quick Actions — ${esc(slug)}</h3>
        <div class="git-panel-sub">
          <span class="conn-pill is-${info.state}" style="cursor:default">GH</span>
          <span style="color:${badgeColor};font-weight:700">${esc(info.label)}</span>
          <span>·</span>
          <span>${esc(modeLabel)}</span>
          ${enabled ? `<span>· Branch: <code>${esc(branch)}</code></span>` : ''}
        </div>
      </div>
      <div style="display:flex;gap:8px;flex-wrap:wrap">
        ${repoUrl ? `<a class="dv-btn" href="${esc(repoUrl)}" target="_blank" rel="noopener noreferrer" title="Open linked GitHub repository in a new tab">Open GitHub ↗</a>` : ''}
        ${enabled ? `<button type="button" class="dv-btn" onclick="downloadGitStatusHelper('${esc(slug)}')" title="Download read-only Git status check script (never pushes, pulls, or touches keys)">Status Check (.sh)</button>` : ''}
        ${enabled ? `<button type="button" class="dv-btn" onclick="openGitCustomCmdModal('${esc(slug)}')" title="Add a custom Git command for this client">+ Custom Git Action</button>` : ''}
        <button type="button" class="dv-btn primary" onclick="openClientDevModal('${esc(slug)}')" title="Enable/disable Git, set GitHub repo URL, or update sync status">Configure Git</button>
      </div>
    </div>
    <div class="git-guardrail-bar">
      <b>Human-Only Sync Lock:</b> Push, pull, fetch, revert, reset, and HubSpot live portal commands ALWAYS require explicit human consent via the review modal. AI agents and automated tools are strictly blocked from triggering or overriding these actions.
    </div>
    ${!enabled
      ? `<div class="git-empty-state">Git tracking is currently disabled for <b>${esc(slug)}</b>. Click <b>Configure Git</b> to enable either a linked GitHub repository or Local Git Only tracking for quick reverts.</div>`
      : `
        <div class="cli-status-grid" style="margin-bottom:12px">
          <div class="cli-stat-item"><span class="cli-stat-label">Mode</span><span class="cli-stat-val">${repoUrl ? 'GitHub Linked' : 'Local Only'}</span></div>
          <div class="cli-stat-item"><span class="cli-stat-label">Branch</span><span class="cli-stat-val">${esc(branch)}</span></div>
          <div class="cli-stat-item"><span class="cli-stat-label">Repository</span><span class="cli-stat-val" title="${esc(repoUrl || 'No remote linked — local tracking only')}">${repoUrl ? esc(repoUrl.replace(/^https?:\/\//i, '')) : 'None (local revert ready)'}</span></div>
          <div class="cli-stat-item"><span class="cli-stat-label">Status Note</span><span class="cli-stat-val" title="${esc(clientObj.gitNote || '')}">${esc(clientObj.gitNote || (clientObj.gitLastChecked ? `Checked ${relTime(clientObj.gitLastChecked)}` : 'Not checked yet'))}</span></div>
        </div>
        ${!repoUrl ? `<div class="cli-safety-note" style="margin-top:0;margin-bottom:12px"><b>Local Git Only Mode:</b> No GitHub repo is linked for this client. You can still initialize local Git, save snapshots (commits), inspect diffs, and use <b>Quick Revert Last Change</b> if a mistake happens.</div>` : ''}
        <div class="git-section-label">Default Quick Actions (Out of the Box)</div>
        <div class="git-cmd-list">${defaults.map((a) => renderGitActionRow(a, slug, false)).join('')}</div>
        <div class="git-section-label" style="margin-top:14px">Custom Client Git Actions (${customList.length})</div>
        ${customList.length
          ? `<div class="git-cmd-list">${customList.map((a) => renderGitActionRow(a, slug, true)).join('')}</div>`
          : `<div class="git-empty-state" style="padding:10px 12px">No custom Git commands yet for ${esc(slug)}. Click <b>+ Custom Git Action</b> to add one.</div>`}
      `}
  </div>`;
}

function findClientGitAction(slug, actionId, isCustom) {
  const c = getClientRecord(slug);
  if (!c) return null;
  if (isCustom) {
    const raw = (c.gitCustomCommands || []).find((x) => x.id === actionId);
    if (!raw) return null;
    return { ...raw, command: interpolateGitTemplate(raw.command, c), client: c };
  }
  const found = getDefaultClientGitActions(c).find((x) => x.id === actionId);
  return found ? { ...found, client: c } : null;
}

function runSafeGitInTerminal(slug, actionId, isCustom) {
  const act = findClientGitAction(slug, actionId, isCustom);
  if (!act) return;
  const risk = getEffectiveGitRisk(act.command, act.risk);
  if (risk !== 'safe') {
    triggerClientGitAction(slug, actionId, isCustom);
    return;
  }
  const bare = act.command.replace(/^cd\s+"[^"]+"\s*&&\s*/i, '').trim();
  if (HIGH_RISK_CMD_RE.test(bare)) {
    triggerClientGitAction(slug, actionId, isCustom);
    return;
  }
  openQuickTerminal();
  runTerminalCommand(bare, { cwd: act.client?.localFolder || '' });
}

function triggerClientGitAction(slug, actionId, isCustom) {
  const act = findClientGitAction(slug, actionId, isCustom);
  if (!act) return;
  const risk = getEffectiveGitRisk(act.command, act.risk);
  if (risk === 'safe') {
    logActivity('git', `Copied safe Git status "${act.label}" for ${slug}`, slug, { actor: 'human' });
    copyTextToClipboard(act.command, `Copied for ${slug}: ${act.label}`);
    return;
  }
  const isRemote = risk === 'remote';
  const target = act.group === 'remote' || /\b(?:push|pull|fetch)\b/i.test(act.command)
    ? 'GitHub Remote'
    : 'Local Git Repository';
  openHumanConsentGate({
    clientSlug: slug,
    target,
    title: `${act.label} — ${slug}`,
    command: act.command,
    risk,
    desc: isRemote
      ? 'This command can overwrite uncommitted code, rewrite commit history, or push/pull against a live GitHub repository. Explicit human review and confirmation are required.'
      : 'This command modifies local Git tracking metadata or creates a snapshot commit. Review the exact folder and command before proceeding.',
    impactText: /\b(?:restore|clean|reset|revert|checkout)\b/i.test(act.command)
      ? 'I understand this can permanently discard uncommitted local changes in this client folder.'
      : 'I understand this modifies the target repository and verified the branch and client folder.',
    onApprove: (mode) => {
      recordCliCopyLog({ clientSlug: slug, label: `Git: ${act.label}`, riskLevel: isRemote ? 'overwrite' : 'caution', command: act.command });
      logActivity('git', `Human-consented (${mode}) Git "${act.label}" for ${slug}`, slug, { actor: 'human', actionKind: 'human_consent' });
      if (currentView === 'cli') renderCliHub();
    },
  });
}

function openGitCustomCmdModal(slug, cmdId = '') {
  const c = getClientRecord(slug);
  if (!c) return;
  const existing = cmdId ? (c.gitCustomCommands || []).find((x) => x.id === cmdId) : null;
  document.getElementById('gcClientSlug').value = slug;
  document.getElementById('gcCmdId').value = existing ? existing.id : '';
  document.getElementById('gcModalTitle').textContent = existing ? `Edit Git Command — ${slug}` : `Add Custom Git Command — ${slug}`;
  document.getElementById('gcLabel').value = existing ? existing.label : '';
  document.getElementById('gcCommand').value = existing ? existing.command : '';
  document.getElementById('gcRisk').value = existing ? (existing.risk || 'safe') : 'safe';
  document.getElementById('gcDesc').value = existing ? (existing.desc || '') : '';
  showModal('gitCustomCmdOverlay', 'gcLabel');
}

function saveGitCustomCmd() {
  const slug = document.getElementById('gcClientSlug').value;
  const cmdId = document.getElementById('gcCmdId').value;
  const c = getClientRecord(slug);
  if (!c) return;
  const label = (document.getElementById('gcLabel').value || '').trim();
  const command = (document.getElementById('gcCommand').value || '').trim();
  const declaredRisk = document.getElementById('gcRisk').value || 'safe';
  const desc = (document.getElementById('gcDesc').value || '').trim();
  if (!label || !command) {
    showNotice('Enter both an action label and a Git command.');
    return;
  }
  const effectiveRisk = getEffectiveGitRisk(command, declaredRisk);
  c.gitCustomCommands = Array.isArray(c.gitCustomCommands) ? c.gitCustomCommands : [];
  if (cmdId) {
    const idx = c.gitCustomCommands.findIndex((x) => x.id === cmdId);
    if (idx >= 0) c.gitCustomCommands[idx] = { id: cmdId, label, command, risk: effectiveRisk, desc };
  } else {
    c.gitCustomCommands.push({
      id: `gcmd-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 5)}`,
      label,
      command,
      risk: effectiveRisk,
      desc,
    });
  }
  c.updated = todayStr();
  logActivity('git', `${cmdId ? 'Updated' : 'Added'} custom Git command "${label}" for ${slug}`, slug, { actor: 'human' });
  persistLocal({ triggerAutoSync: true });
  closeModal('gitCustomCmdOverlay');
  if (currentView === 'cli') renderCliHub();
  toast(effectiveRisk !== declaredRisk ? `Saved "${label}" (escalated to Human Consent Gate for safety)` : `Saved Git command "${label}"`);
}

function deleteGitCustomCmd(slug, cmdId) {
  const c = getClientRecord(slug);
  if (!c || !Array.isArray(c.gitCustomCommands)) return;
  const item = c.gitCustomCommands.find((x) => x.id === cmdId);
  if (!item) return;
  openDeleteModal({
    eyebrow: 'REMOVE GIT ACTION',
    title: `Remove "${item.label}"?`,
    message: `Hold for 3 seconds to delete this custom Git command from ${slug}.`,
    onConfirm: () => {
      c.gitCustomCommands = c.gitCustomCommands.filter((x) => x.id !== cmdId);
      c.updated = todayStr();
      logActivity('git', `Deleted custom Git command "${item.label}" for ${slug}`, slug, { actor: 'human' });
      persistLocal({ triggerAutoSync: true });
      if (currentView === 'cli') renderCliHub();
      toast(`Deleted "${item.label}"`);
    },
  });
}

function downloadGitStatusHelper(slug) {
  const c = getClientRecord(slug);
  if (!c) return;
  const safeSlug = sanitizeSlug(slug) || 'client';
  const folder = sanitizeFolderPath(c.localFolder, safeSlug);
  const branch = sanitizeBranchName(c.gitBranch);
  const script = `#!/usr/bin/env bash
# Read-only Git status check for client: ${safeSlug}
# Safe: NEVER pushes, pulls, fetches, reverts, or reads secret keys.
set -u

CLIENT_FOLDER="${folder}"
DEFAULT_BRANCH="${branch}"

if [ ! -d "$CLIENT_FOLDER" ]; then
  echo "HUBCMD_GIT: branch=$DEFAULT_BRANCH status=error dirty=0"
  exit 0
fi

cd "$CLIENT_FOLDER" || exit 1
if [ ! -d ".git" ]; then
  echo "HUBCMD_GIT: branch=$DEFAULT_BRANCH status=local_only dirty=0"
  exit 0
fi

BRANCH=$(git rev-parse --abbrev-ref HEAD 2>/dev/null || echo "$DEFAULT_BRANCH")
DIRTY=$(git status --porcelain 2>/dev/null | wc -l | tr -d ' ')
HAS_REMOTE=$(git remote 2>/dev/null | wc -l | tr -d ' ')
CONFLICTS=$(git diff --name-only --diff-filter=U 2>/dev/null | wc -l | tr -d ' ')
AHEAD=0
BEHIND=0
STATUS="synced"

if [ "$CONFLICTS" -gt 0 ]; then
  STATUS="conflict"
elif [ "$HAS_REMOTE" -eq 0 ]; then
  if [ "$DIRTY" -gt 0 ]; then STATUS="dirty"; else STATUS="local_only"; fi
else
  COUNTS=$(git rev-list --left-right --count HEAD...@{upstream} 2>/dev/null || echo "0 0")
  AHEAD=$(echo "$COUNTS" | awk '{print $1}')
  BEHIND=$(echo "$COUNTS" | awk '{print $2}')
  if [ "$DIRTY" -gt 0 ]; then STATUS="dirty"
  elif [ "$AHEAD" -gt 0 ]; then STATUS="ahead"
  elif [ "$BEHIND" -gt 0 ]; then STATUS="behind"
  else STATUS="synced"; fi
fi

echo "HUBCMD_GIT: branch=$BRANCH status=$STATUS dirty=$DIRTY ahead=$AHEAD behind=$BEHIND"
`;
  downloadTextFile(`check-git-${safeSlug}.sh`, script);
  logActivity('git', `Downloaded read-only Git status script for ${slug}`, slug, { actor: 'human' });
  toast(`Downloaded check-git-${safeSlug}.sh — paste HUBCMD_GIT output into Configure Git`);
}

function openHumanConsentGate(opts) {
  const risk = opts.risk === 'remote' ? 'remote' : 'local';
  const expected = 'CONFIRM';
  humanConsentState = { ...opts, risk, expected };

  const targetEl = document.getElementById('hcTargetPill');
  const clientEl = document.getElementById('hcClientPill');
  const riskEl = document.getElementById('hcRiskPill');
  const titleEl = document.getElementById('hcTitle');
  const descEl = document.getElementById('hcDesc');
  const cmdEl = document.getElementById('hcCommandPreview');
  const impactEl = document.getElementById('hcImpactText');
  const chkHuman = document.getElementById('hcCheckHuman');
  const chkImpact = document.getElementById('hcCheckImpact');
  const typeWrap = document.getElementById('hcTypeWrap');
  const typeInput = document.getElementById('hcTypeInput');
  const typeExp = document.getElementById('hcTypeExpected');

  if (targetEl) targetEl.textContent = opts.target || 'Live Target';
  if (clientEl) clientEl.textContent = `Client: ${opts.clientSlug || 'unknown'}`;
  if (riskEl) {
    riskEl.textContent = risk === 'remote' ? 'HIGH-RISK / LIVE SYNC' : 'LOCAL CHANGE';
    riskEl.className = `consent-risk-pill is-${risk}`;
  }
  if (titleEl) titleEl.textContent = opts.title || 'Human Review Required';
  if (descEl) descEl.textContent = opts.desc || 'Review this command carefully before approving.';
  if (cmdEl) cmdEl.textContent = String(opts.command || '');
  if (impactEl) impactEl.textContent = opts.impactText || 'I understand this action can overwrite files or affect a live environment.';
  if (chkHuman) chkHuman.checked = false;
  if (chkImpact) chkImpact.checked = false;
  if (typeWrap) typeWrap.hidden = risk !== 'remote';
  if (typeExp) typeExp.textContent = expected;
  if (typeInput) {
    typeInput.value = '';
    typeInput.placeholder = `${expected} or ${opts.clientSlug || 'slug'}`;
  }
  updateHumanConsentUI();
  showModal('humanConsentOverlay', 'hcCheckHuman');
}

function updateHumanConsentUI() {
  if (!humanConsentState) return;
  const chkHuman = Boolean(document.getElementById('hcCheckHuman')?.checked);
  const chkImpact = Boolean(document.getElementById('hcCheckImpact')?.checked);
  const typed = String(document.getElementById('hcTypeInput')?.value || '').trim();
  const typeOk = humanConsentState.risk !== 'remote'
    || typed.toUpperCase() === 'CONFIRM'
    || (humanConsentState.clientSlug && typed.toLowerCase() === String(humanConsentState.clientSlug).toLowerCase());
  const unlocked = chkHuman && chkImpact && typeOk;
  ['hcCopyBtn', 'hcDownloadMacBtn', 'hcDownloadWinBtn'].forEach((id) => {
    const btn = document.getElementById(id);
    if (btn) btn.disabled = !unlocked;
  });
}

function downloadHumanApprovedLauncher(slug, title, command, osType) {
  const safeBase = sanitizeSlug(`approved-${slug}-${title}`).slice(0, 48) || 'approved-command';
  const cleanCmd = String(command || '').replace(/[\r\n]+/g, ' ');
  if (osType === 'bat') {
    const bat = `@echo off\r\necho Human-approved command for client: ${slug}\r\necho.\r\necho ${cleanCmd}\r\necho.\r\npause\r\n${cleanCmd}\r\necho.\r\npause\r\n`;
    downloadTextFile(`${safeBase}.bat`, bat);
  } else {
    const sh = `#!/usr/bin/env bash\n# Human-approved command for client: ${slug}\n# Review before executing in your local terminal.\necho "Running human-approved command for ${slug}:"\necho ${JSON.stringify(cleanCmd)}\nread -r -p "Press Enter to run (or Ctrl+C to cancel)... "\n${cleanCmd}\n`;
    downloadTextFile(`${safeBase}.command`, sh);
  }
}

function executeHumanConsentAction(mode) {
  if (!humanConsentState) return;
  const chkHuman = Boolean(document.getElementById('hcCheckHuman')?.checked);
  const chkImpact = Boolean(document.getElementById('hcCheckImpact')?.checked);
  const typed = String(document.getElementById('hcTypeInput')?.value || '').trim();
  const typeOk = humanConsentState.risk !== 'remote'
    || typed.toUpperCase() === 'CONFIRM'
    || (humanConsentState.clientSlug && typed.toLowerCase() === String(humanConsentState.clientSlug).toLowerCase());
  if (!chkHuman || !chkImpact || !typeOk) {
    toast('Complete all human consent checks first');
    return;
  }
  const st = humanConsentState;
  if (mode === 'copy') {
    copyTextToClipboard(st.command, `Human-approved command copied for ${st.clientSlug}`);
  } else if (mode === 'sh') {
    downloadHumanApprovedLauncher(st.clientSlug, st.title, st.command, 'sh');
    toast('Downloaded macOS/Linux .command launcher');
  } else if (mode === 'bat') {
    downloadHumanApprovedLauncher(st.clientSlug, st.title, st.command, 'bat');
    toast('Downloaded Windows .bat launcher');
  }
  if (typeof st.onApprove === 'function') st.onApprove(mode);
  humanConsentState = null;
  closeModal('humanConsentOverlay');
}

// ================================================================
// HUBSPOT CMS BULK PAGE EDITOR (Draft / Clone ONLY + Human Diff Gate)
// ================================================================

const cmsBulkState = {
  clientSlug: '',
  type: 'site-pages', // 'site-pages' | 'landing-pages'
  mode: 'seo', // 'seo' | 'replace' | 'clone' | 'create' | 'modules'
  stateFilter: 'all', // 'all' | 'DRAFT' | 'PUBLISHED'
  searchQuery: '',
  tokenStatus: null, // { configured, envVarName, checked }
  sourceMode: 'none', // 'none' | 'live' | 'dryrun_sample'
  loading: false,
  error: '',
  pages: [],
  pagingAfter: null,
  selectedIds: new Set(),
  seoEdits: {}, // pageId -> { name, htmlTitle, metaDescription, slug }
  replaceOpts: { find: '', replace: '', caseSensitive: false, wholeWord: false, scopes: { htmlTitle: true, metaDescription: true, name: false, moduleFields: true } },
  cloneOpts: { namePrefix: '[STAGING] ', nameSuffix: '', slugPrefix: 'staging-' },
  createOpts: { templatePath: '', language: 'en', rows: [{ id: 'cr-1', name: '', slug: '', htmlTitle: '', metaDescription: '', moduleField: '', moduleValue: '' }] },
  moduleOpts: { fieldPath: '', newValue: '' },
  queue: [], // [{ id, action, type, pageId, label, cloneName, payload, changes: [{fieldPath, before, after}], warning }]
  lastResults: null,
  lastRollback: [],
};

function cmsAuthHeaders() {
  const h = {
    'Content-Type': 'application/json',
    'X-Requested-With': 'HubSpot-Commands-Center',
  };
  if (typeof serverLockToken === 'string' && serverLockToken) {
    h['X-Lock-Token'] = serverLockToken;
  }
  return h;
}

function getActiveCmsClientSlug() {
  const names = clientNames();
  if (cmsBulkState.clientSlug && names.includes(cmsBulkState.clientSlug)) return cmsBulkState.clientSlug;
  if (activeClient && activeClient !== 'all' && names.includes(activeClient)) return activeClient;
  return names[0] || '';
}

function updateCmsBulkBadge() {
  const b = document.getElementById('cms-bulk-badge');
  if (!b) return;
  const n = cmsBulkState.queue.length;
  b.textContent = String(n);
  b.hidden = n === 0;
}

async function checkCmsTokenStatus(slug) {
  if (!slug) {
    cmsBulkState.tokenStatus = null;
    return;
  }
  try {
    const res = await fetch(`/api/hubspot-cms/status?client=${encodeURIComponent(slug)}`, { headers: cmsAuthHeaders() });
    const data = await res.json();
    if (res.ok) {
      cmsBulkState.tokenStatus = { configured: Boolean(data.configured), envVarName: data.envVarName || '', checked: true };
    } else {
      cmsBulkState.tokenStatus = { configured: false, envVarName: `HUBSPOT_TOKEN_${slug.toUpperCase().replace(/[^A-Z0-9]/g, '_')}`, checked: true, err: data.error || '' };
    }
  } catch {
    cmsBulkState.tokenStatus = { configured: false, envVarName: `HUBSPOT_TOKEN_${slug.toUpperCase().replace(/[^A-Z0-9]/g, '_')}`, checked: true };
  }
  if (currentView === 'cms-bulk') renderCmsBulkView();
}

async function loadCmsLivePages(append = false) {
  const slug = getActiveCmsClientSlug();
  if (!slug) { toast('Create or select a client first'); return; }
  cmsBulkState.clientSlug = slug;
  cmsBulkState.loading = true;
  cmsBulkState.error = '';
  renderCmsBulkView();
  try {
    const qs = new URLSearchParams({
      client: slug,
      type: cmsBulkState.type,
      limit: '50',
    });
    if (append && cmsBulkState.pagingAfter) qs.set('after', cmsBulkState.pagingAfter);
    if (cmsBulkState.stateFilter !== 'all') qs.set('state', cmsBulkState.stateFilter);
    if (cmsBulkState.searchQuery.trim()) qs.set('q', cmsBulkState.searchQuery.trim());
    const res = await fetch(`/api/hubspot-cms/pages?${qs.toString()}`, { headers: cmsAuthHeaders() });
    const data = await res.json();
    if (!res.ok) {
      cmsBulkState.error = data.error || `Could not load pages (HTTP ${res.status}).`;
      if (data.envVarName) {
        cmsBulkState.tokenStatus = { configured: false, envVarName: data.envVarName, checked: true };
      }
      cmsBulkState.loading = false;
      renderCmsBulkView();
      return;
    }
    const fetched = Array.isArray(data.results) ? data.results : [];
    cmsBulkState.pages = append ? [...cmsBulkState.pages, ...fetched] : fetched;
    cmsBulkState.pagingAfter = data?.paging?.next?.after || null;
    cmsBulkState.sourceMode = 'live';
    if (!append) {
      cmsBulkState.selectedIds = new Set(cmsBulkState.pages.map((p) => p.id));
      cmsBulkState.seoEdits = {};
    }
    toast(`Loaded ${fetched.length} ${cmsBulkState.type === 'landing-pages' ? 'landing' : 'site'} page(s) for ${slug}`);
  } catch (err) {
    cmsBulkState.error = `Connection error: ${err?.message || 'offline'}`;
  } finally {
    cmsBulkState.loading = false;
    renderCmsBulkView();
  }
}

function loadCmsDryRunSamples() {
  const slug = getActiveCmsClientSlug() || 'demo-client';
  const type = cmsBulkState.type;
  const tpl = type === 'landing-pages' ? `${slug}-theme/templates/landing-page.html` : `${slug}-theme/templates/page.html`;
  cmsBulkState.sourceMode = 'dryrun_sample';
  cmsBulkState.error = '';
  cmsBulkState.pagingAfter = null;
  cmsBulkState.pages = [
    {
      id: 'sample-101', type, name: 'Home Page (Sample)', slug: '',
      htmlTitle: `${slug} — Modern Solutions for Growing Teams`,
      metaDescription: `Discover how ${slug} helps businesses ship faster in 2025.`,
      currentState: 'PUBLISHED', templatePath: `${slug}-theme/templates/home.html`, language: 'en', updated: todayStr(), url: '',
      moduleFields: [
        { path: 'layoutSections.dnd_area.rows[0].columns[0].widgets[0].params.heading', module: 'hero-banner', value: 'Grow faster in 2025' },
        { path: 'layoutSections.dnd_area.rows[0].columns[0].widgets[0].params.cta_text', module: 'hero-banner', value: 'Book a Demo' },
        { path: 'layoutSections.dnd_area.rows[1].columns[0].widgets[0].params.html', module: 'rich-text', value: '<p>Contact us at support@example.com for 2025 pricing.</p>' },
      ],
    },
    {
      id: 'sample-102', type, name: 'Pricing & Plans (Sample)', slug: 'pricing',
      htmlTitle: `Pricing — ${slug} 2025 Plans`,
      metaDescription: `Transparent annual and monthly pricing options from ${slug}.`,
      currentState: 'PUBLISHED', templatePath: tpl, language: 'en', updated: todayStr(), url: '',
      moduleFields: [
        { path: 'layoutSections.dnd_area.rows[0].columns[0].widgets[0].params.heading', module: 'hero-banner', value: 'Simple 2025 Pricing' },
        { path: 'layoutSections.dnd_area.rows[0].columns[0].widgets[0].params.cta_text', module: 'hero-banner', value: 'Start Free Trial' },
      ],
    },
    {
      id: 'sample-103', type, name: 'Q2 Campaign Draft (Sample)', slug: 'staging/q2-campaign',
      htmlTitle: `Q2 Special Offer — ${slug}`,
      metaDescription: 'Draft campaign landing page ready for human review before launch.',
      currentState: 'DRAFT', templatePath: tpl, language: 'en', updated: todayStr(), url: '',
      moduleFields: [
        { path: 'layoutSections.dnd_area.rows[0].columns[0].widgets[0].params.heading', module: 'hero-banner', value: 'Limited Q2 Offer' },
        { path: 'layoutSections.dnd_area.rows[0].columns[0].widgets[0].params.cta_text', module: 'hero-banner', value: 'Claim Offer' },
      ],
    },
  ];
  cmsBulkState.selectedIds = new Set(cmsBulkState.pages.map((p) => p.id));
  cmsBulkState.seoEdits = {};
  if (!cmsBulkState.createOpts.templatePath) cmsBulkState.createOpts.templatePath = tpl;
  toast('Loaded 3 offline sample pages for safe dry-run diff preview');
  renderCmsBulkView();
}

function getFilteredCmsPages() {
  const q = cmsBulkState.searchQuery.trim().toLowerCase();
  return cmsBulkState.pages.filter((p) => {
    if (cmsBulkState.stateFilter !== 'all' && String(p.currentState || '').toUpperCase() !== cmsBulkState.stateFilter) return false;
    if (!q) return true;
    return `${p.name} ${p.slug} ${p.htmlTitle} ${p.templatePath} ${p.id}`.toLowerCase().includes(q);
  });
}

function setCmsClient(slug) {
  cmsBulkState.clientSlug = slug;
  cmsBulkState.pages = [];
  cmsBulkState.selectedIds = new Set();
  cmsBulkState.seoEdits = {};
  cmsBulkState.queue = [];
  cmsBulkState.sourceMode = 'none';
  cmsBulkState.error = '';
  cmsBulkState.lastResults = null;
  updateCmsBulkBadge();
  checkCmsTokenStatus(slug);
  renderCmsBulkView();
}

function setCmsType(type) {
  cmsBulkState.type = type === 'landing-pages' ? 'landing-pages' : 'site-pages';
  cmsBulkState.pages = [];
  cmsBulkState.selectedIds = new Set();
  cmsBulkState.seoEdits = {};
  cmsBulkState.pagingAfter = null;
  cmsBulkState.sourceMode = 'none';
  renderCmsBulkView();
}

function setCmsMode(mode) {
  cmsBulkState.mode = mode;
  renderCmsBulkView();
}

function toggleCmsSelectPage(pageId, checked) {
  if (checked) cmsBulkState.selectedIds.add(pageId);
  else cmsBulkState.selectedIds.delete(pageId);
  renderCmsBulkView();
}

function toggleCmsSelectAll(checked) {
  const visible = getFilteredCmsPages();
  visible.forEach((p) => {
    if (checked) cmsBulkState.selectedIds.add(p.id);
    else cmsBulkState.selectedIds.delete(p.id);
  });
  renderCmsBulkView();
}

function updateCmsSeoEdit(pageId, field, value) {
  if (!cmsBulkState.seoEdits[pageId]) cmsBulkState.seoEdits[pageId] = {};
  cmsBulkState.seoEdits[pageId][field] = value;
  const counter = document.getElementById(`cmsLen_${pageId}_${field}`);
  if (counter) {
    const len = String(value || '').length;
    const limit = field === 'htmlTitle' ? 60 : 160;
    counter.textContent = `${len}/${limit}`;
    counter.className = `cms-char-count ${len > limit ? 'is-over' : ''}`;
  }
}

function queueCmsSeoEdits() {
  const pages = cmsBulkState.pages.filter((p) => cmsBulkState.selectedIds.has(p.id));
  const usedSlugs = new Set(cmsBulkState.pages.map((p) => String(p.slug || '').toLowerCase()));
  let added = 0;
  for (const p of pages) {
    const edits = cmsBulkState.seoEdits[p.id];
    if (!edits) continue;
    const changes = [];
    for (const f of ['name', 'htmlTitle', 'metaDescription', 'slug']) {
      if (edits[f] !== undefined && String(edits[f]) !== String(p[f] || '')) {
        changes.push({ fieldPath: f, before: String(p[f] || ''), after: String(edits[f]) });
      }
    }
    if (!changes.length) continue;
    const slugChange = changes.find((c) => c.fieldPath === 'slug');
    let warning = p.currentState === 'PUBLISHED' ? 'Live page — updates draft only (safe).' : '';
    if (slugChange && slugChange.after && usedSlugs.has(slugChange.after.toLowerCase()) && slugChange.after.toLowerCase() !== String(p.slug || '').toLowerCase()) {
      warning = `Slug collision warning: "${slugChange.after}" already exists.`;
    }
    upsertCmsQueueItem({
      id: `q-upd-${p.id}`,
      action: 'update_draft',
      type: p.type,
      pageId: p.id,
      label: p.name || p.id,
      changes,
      warning,
    });
    added++;
  }
  updateCmsBulkBadge();
  renderCmsBulkView();
  toast(added ? `Queued draft SEO/slug updates for ${added} page(s)` : 'Edit at least one selected page field first');
}

function computeReplaceMatches(page) {
  const find = cmsBulkState.replaceOpts.find;
  if (!find) return [];
  const escaped = find.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const pattern = cmsBulkState.replaceOpts.wholeWord ? `\\b${escaped}\\b` : escaped;
  const flags = cmsBulkState.replaceOpts.caseSensitive ? 'g' : 'gi';
  let re;
  try { re = new RegExp(pattern, flags); } catch { return []; }
  const out = [];
  const sc = cmsBulkState.replaceOpts.scopes;
  for (const field of ['htmlTitle', 'metaDescription', 'name']) {
    if (!sc[field]) continue;
    const before = String(page[field] || '');
    if (re.test(before)) {
      re.lastIndex = 0;
      const after = before.replace(re, cmsBulkState.replaceOpts.replace);
      if (after !== before) out.push({ fieldPath: field, before, after });
    }
    re.lastIndex = 0;
  }
  if (sc.moduleFields && Array.isArray(page.moduleFields)) {
    for (const mf of page.moduleFields) {
      const before = String(mf.value || '');
      if (re.test(before)) {
        re.lastIndex = 0;
        const after = before.replace(re, cmsBulkState.replaceOpts.replace);
        if (after !== before) out.push({ fieldPath: mf.path, before, after });
      }
      re.lastIndex = 0;
    }
  }
  return out;
}

function queueCmsReplaceMatches() {
  if (!cmsBulkState.replaceOpts.find) { toast('Enter text to find first'); return; }
  const pages = cmsBulkState.pages.filter((p) => cmsBulkState.selectedIds.has(p.id));
  let added = 0;
  for (const p of pages) {
    const changes = computeReplaceMatches(p);
    if (!changes.length) continue;
    upsertCmsQueueItem({
      id: `q-upd-${p.id}`,
      action: 'update_draft',
      type: p.type,
      pageId: p.id,
      label: p.name || p.id,
      changes,
      warning: p.currentState === 'PUBLISHED' ? 'Live page — edits save to draft only.' : '',
    });
    added++;
  }
  updateCmsBulkBadge();
  renderCmsBulkView();
  toast(added ? `Queued find-and-replace edits on ${added} page(s)` : 'No matching text found in selected pages');
}

function queueCmsClones() {
  const pages = cmsBulkState.pages.filter((p) => cmsBulkState.selectedIds.has(p.id));
  if (!pages.length) { toast('Select at least one page to clone'); return; }
  const { namePrefix, nameSuffix, slugPrefix } = cmsBulkState.cloneOpts;
  pages.forEach((p) => {
    const newName = `${namePrefix || ''}${p.name || 'Page'}${nameSuffix || ''}`.trim();
    const baseSlug = String(p.slug || sanitizeSlug(p.name || 'page')).replace(/^\/+/, '');
    const newSlug = `${slugPrefix || ''}${baseSlug}`.replace(/\/+/g, '/');
    upsertCmsQueueItem({
      id: `q-clone-${p.id}`,
      action: 'clone_draft',
      type: p.type,
      pageId: p.id,
      cloneName: newName,
      label: `Clone → ${newName}`,
      changes: [
        { fieldPath: 'name', before: p.name || '', after: newName },
        { fieldPath: 'slug', before: p.slug || '(root)', after: newSlug },
      ],
      warning: 'Creates a brand-new unpublished draft copy.',
    });
  });
  updateCmsBulkBadge();
  renderCmsBulkView();
  toast(`Queued ${pages.length} staging draft clone(s)`);
}

function addCmsCreateRow() {
  cmsBulkState.createOpts.rows.push({
    id: `cr-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 4)}`,
    name: '', slug: '', htmlTitle: '', metaDescription: '', moduleField: '', moduleValue: '',
  });
  renderCmsBulkView();
}

function removeCmsCreateRow(rowId) {
  cmsBulkState.createOpts.rows = cmsBulkState.createOpts.rows.filter((r) => r.id !== rowId);
  if (!cmsBulkState.createOpts.rows.length) addCmsCreateRow();
  else renderCmsBulkView();
}

function updateCmsCreateRow(rowId, field, value) {
  const row = cmsBulkState.createOpts.rows.find((r) => r.id === rowId);
  if (row) row[field] = value;
}

function downloadCmsCsvTemplate() {
  const csv = 'name,slug,htmlTitle,metaDescription,templatePath,language\n"Example Service Page","services/example","Example Service | Brand","Short meta description here.","my-theme/templates/page.html","en"\n';
  downloadTextFile('hubspot-cms-pages-template.csv', csv);
  toast('Downloaded CSV template');
}

function importCmsSpreadsheet(input) {
  const file = input?.files?.[0];
  if (!file) return;
  const reader = new FileReader();
  reader.onload = (ev) => {
    try {
      let rows = [];
      if (window.XLSX) {
        const wb = window.XLSX.read(ev.target.result, { type: 'array' });
        const ws = wb.Sheets[wb.SheetNames[0]];
        rows = window.XLSX.utils.sheet_to_json(ws, { defval: '' });
      } else {
        const txt = new TextDecoder().decode(ev.target.result);
        const lines = txt.split(/\r?\n/).filter(Boolean);
        const hdr = (lines.shift() || '').split(',').map((s) => s.trim().replace(/^"|"$/g, ''));
        rows = lines.map((line) => {
          const vals = line.split(',').map((s) => s.trim().replace(/^"|"$/g, ''));
          const o = {};
          hdr.forEach((h, i) => { o[h] = vals[i] || ''; });
          return o;
        });
      }
      const mapped = rows.slice(0, 50).map((r, i) => ({
        id: `cr-imp-${Date.now().toString(36)}-${i}`,
        name: String(r.name || r.Name || r.title || '').trim(),
        slug: String(r.slug || r.Slug || r.url || '').trim(),
        htmlTitle: String(r.htmlTitle || r['SEO Title'] || r.seoTitle || '').trim(),
        metaDescription: String(r.metaDescription || r['Meta Description'] || r.meta || '').trim(),
        templatePath: String(r.templatePath || r.Template || '').trim(),
        moduleField: String(r.moduleField || '').trim(),
        moduleValue: String(r.moduleValue || '').trim(),
      })).filter((r) => r.name || r.slug);
      if (!mapped.length) {
        showNotice('No valid rows found. Use columns: name, slug, htmlTitle, metaDescription, templatePath.');
        return;
      }
      if (!cmsBulkState.createOpts.templatePath && mapped[0].templatePath) {
        cmsBulkState.createOpts.templatePath = mapped[0].templatePath;
      }
      cmsBulkState.createOpts.rows = mapped;
      toast(`Imported ${mapped.length} row(s) from ${file.name}`);
      renderCmsBulkView();
    } catch (err) {
      showNotice(`Failed to parse spreadsheet: ${err?.message || 'invalid file'}`);
    } finally {
      input.value = '';
    }
  };
  reader.readAsArrayBuffer(file);
}

function queueCmsCreateRows() {
  const baseTpl = cmsBulkState.createOpts.templatePath.trim();
  const lang = cmsBulkState.createOpts.language.trim() || 'en';
  let added = 0;
  for (const r of cmsBulkState.createOpts.rows) {
    const name = String(r.name || '').trim();
    const tpl = String(r.templatePath || baseTpl).trim();
    if (!name || !tpl) continue;
    const payload = {
      name,
      templatePath: tpl,
      slug: String(r.slug || sanitizeSlug(name)).trim().replace(/^\/+/, ''),
      htmlTitle: String(r.htmlTitle || name).trim(),
      metaDescription: String(r.metaDescription || '').trim(),
      language: lang,
    };
    const changes = [
      { fieldPath: 'name', before: '(new)', after: payload.name },
      { fieldPath: 'templatePath', before: '(new)', after: payload.templatePath },
      { fieldPath: 'slug', before: '(new)', after: payload.slug },
      { fieldPath: 'htmlTitle', before: '(new)', after: payload.htmlTitle },
    ];
    if (payload.metaDescription) changes.push({ fieldPath: 'metaDescription', before: '(new)', after: payload.metaDescription });
    cmsBulkState.queue.push({
      id: `q-create-${r.id}`,
      action: 'create_draft',
      type: cmsBulkState.type,
      pageId: '',
      label: `New Draft → ${name}`,
      payload,
      changes,
      warning: 'Forced to unpublished DRAFT state.',
    });
    added++;
  }
  updateCmsBulkBadge();
  renderCmsBulkView();
  toast(added ? `Queued ${added} new draft page(s)` : 'Provide both a Page Name and Template Path for at least one row');
}

function getDiscoveredModuleFieldPaths() {
  const map = new Map();
  const pages = cmsBulkState.pages.filter((p) => cmsBulkState.selectedIds.has(p.id));
  pages.forEach((p) => {
    (p.moduleFields || []).forEach((mf) => {
      if (!map.has(mf.path)) map.set(mf.path, { path: mf.path, module: mf.module, count: 0, sample: mf.value });
      map.get(mf.path).count++;
    });
  });
  return [...map.values()];
}

function queueCmsModuleUpdates() {
  const fp = cmsBulkState.moduleOpts.fieldPath.trim();
  const val = cmsBulkState.moduleOpts.newValue;
  if (!fp) { toast('Select or enter a target module field path'); return; }
  if (!fp.startsWith('layoutSections.')) {
    showNotice('Module field path must start with layoutSections. (for example: layoutSections.dnd_area.rows[0].columns[0].widgets[0].params.heading).');
    return;
  }
  const pages = cmsBulkState.pages.filter((p) => cmsBulkState.selectedIds.has(p.id));
  let added = 0;
  for (const p of pages) {
    const existing = (p.moduleFields || []).find((m) => m.path === fp);
    const before = existing ? String(existing.value || '') : '(not found on current preview)';
    if (existing && String(existing.value) === String(val)) continue;
    upsertCmsQueueItem({
      id: `q-upd-${p.id}`,
      action: 'update_draft',
      type: p.type,
      pageId: p.id,
      label: p.name || p.id,
      changes: [{ fieldPath: fp, before, after: String(val) }],
      warning: p.currentState === 'PUBLISHED' ? 'Live page — merges into draft only (preserves untouched modules).' : 'Merges into draft layoutSections safely.',
    });
    added++;
  }
  updateCmsBulkBadge();
  renderCmsBulkView();
  toast(added ? `Queued module field update on ${added} page(s)` : 'Select at least one page to queue this module edit');
}

function upsertCmsQueueItem(item) {
  const idx = cmsBulkState.queue.findIndex((q) => q.id === item.id);
  if (idx < 0) {
    cmsBulkState.queue.push(item);
    return;
  }
  // Merge field changes on same page update
  if (item.action === 'update_draft' && cmsBulkState.queue[idx].action === 'update_draft') {
    const merged = [...cmsBulkState.queue[idx].changes];
    for (const ch of item.changes) {
      const ci = merged.findIndex((x) => x.fieldPath === ch.fieldPath);
      if (ci >= 0) merged[ci] = ch;
      else merged.push(ch);
    }
    cmsBulkState.queue[idx] = { ...cmsBulkState.queue[idx], changes: merged, warning: item.warning || cmsBulkState.queue[idx].warning };
  } else {
    cmsBulkState.queue[idx] = item;
  }
}

function removeCmsQueueItem(id) {
  cmsBulkState.queue = cmsBulkState.queue.filter((q) => q.id !== id);
  updateCmsBulkBadge();
  renderCmsBulkView();
}

function clearCmsQueue() {
  cmsBulkState.queue = [];
  updateCmsBulkBadge();
  renderCmsBulkView();
}

function exportCmsBatchJson() {
  const payload = {
    clientSlug: getActiveCmsClientSlug(),
    type: cmsBulkState.type,
    mode: 'draft_and_clone_only',
    exportedAt: new Date().toISOString(),
    items: cmsBulkState.queue,
  };
  downloadTextFile(`cms-batch-dryrun-${sanitizeSlug(payload.clientSlug || 'client')}.json`, JSON.stringify(payload, null, 2));
  toast('Exported dry-run batch JSON');
}

function downloadCmsRollbackSnapshot() {
  if (!cmsBulkState.lastRollback.length) { toast('No rollback snapshot yet'); return; }
  const slug = sanitizeSlug(getActiveCmsClientSlug() || 'client');
  downloadTextFile(`cms-rollback-${slug}-${todayStr()}.json`, JSON.stringify({
    clientSlug: slug,
    capturedAt: new Date().toISOString(),
    note: 'Pre-edit draft field snapshot before the human-approved batch update.',
    pages: cmsBulkState.lastRollback,
  }, null, 2));
  toast('Downloaded pre-edit rollback snapshot');
}

function openCmsDiffReviewGate() {
  if (!cmsBulkState.queue.length) { toast('Queue at least one change first'); return; }
  const slug = getActiveCmsClientSlug() || 'client';
  const liveReady = Boolean(cmsBulkState.tokenStatus?.configured && cmsBulkState.sourceMode === 'live');
  const metaEl = document.getElementById('cdcMeta');
  const listEl = document.getElementById('cdcDiffList');
  const btn = document.getElementById('cdcExecuteBtn');
  if (metaEl) {
    metaEl.innerHTML = `<span class="consent-pill">Client: ${esc(slug)}</span>
      <span class="consent-pill">${cmsBulkState.queue.length} queued page(s)</span>
      <span class="consent-risk-pill is-local">${liveReady ? 'LIVE API — DRAFT / CLONE ONLY' : 'OFFLINE DRY-RUN MODE'}</span>`;
  }
  if (listEl) {
    listEl.innerHTML = cmsBulkState.queue.map((item) => `
      <div class="cms-diff-card">
        <div class="cms-diff-card-head">
          <b>${esc(item.label)}</b>
          <span class="ov-meta-text">${esc(item.action.replace('_', ' ').toUpperCase())} · ${esc(item.type)}</span>
        </div>
        ${item.warning ? `<div class="cms-diff-warn">${esc(item.warning)}</div>` : ''}
        <div class="cms-diff-rows">
          ${(item.changes || []).map((ch) => `
            <div class="cms-diff-row">
              <div class="cms-diff-field mono">${esc(ch.fieldPath)}</div>
              <div class="cms-diff-before">${esc(String(ch.before || '(empty)').slice(0, 220))}</div>
              <div class="cms-diff-arrow" aria-hidden="true">→</div>
              <div class="cms-diff-after">${esc(String(ch.after || '(empty)').slice(0, 220))}</div>
            </div>`).join('')}
        </div>
      </div>`).join('');
  }
  document.getElementById('cdcCheckHuman').checked = false;
  document.getElementById('cdcCheckDraftOnly').checked = false;
  document.getElementById('cdcTypeInput').value = '';
  document.getElementById('cdcTypeInput').placeholder = `CONFIRM or ${slug}`;
  if (btn) btn.textContent = liveReady ? 'Push Approved Drafts' : 'Run Dry-Run Simulation';
  updateCmsDiffConsentUI();
  showModal('cmsDiffConsentOverlay', 'cdcCheckHuman');
}

function updateCmsDiffConsentUI() {
  const slug = getActiveCmsClientSlug();
  const c1 = Boolean(document.getElementById('cdcCheckHuman')?.checked);
  const c2 = Boolean(document.getElementById('cdcCheckDraftOnly')?.checked);
  const typed = String(document.getElementById('cdcTypeInput')?.value || '').trim();
  const ok = c1 && c2 && (typed.toUpperCase() === 'CONFIRM' || (slug && typed.toLowerCase() === slug.toLowerCase()));
  const btn = document.getElementById('cdcExecuteBtn');
  if (btn) btn.disabled = !ok;
}

async function executeCmsApprovedBatch() {
  const slug = getActiveCmsClientSlug();
  const c1 = Boolean(document.getElementById('cdcCheckHuman')?.checked);
  const c2 = Boolean(document.getElementById('cdcCheckDraftOnly')?.checked);
  const typed = String(document.getElementById('cdcTypeInput')?.value || '').trim();
  const ok = c1 && c2 && (typed.toUpperCase() === 'CONFIRM' || (slug && typed.toLowerCase() === slug.toLowerCase()));
  if (!ok) { toast('Complete all human diff consent checks first'); return; }

  const liveReady = Boolean(cmsBulkState.tokenStatus?.configured && cmsBulkState.sourceMode === 'live');
  const btn = document.getElementById('cdcExecuteBtn');
  if (btn) btn.disabled = true;

  if (!liveReady) {
    // Safe Offline Dry-Run Mode: builds rollback snapshot & simulated results locally without calling HubSpot
    const snapshots = cmsBulkState.queue.map((q) => ({
      id: q.pageId || '(new)',
      type: q.type,
      label: q.label,
      fields: Object.fromEntries((q.changes || []).map((c) => [c.fieldPath, c.before])),
    }));
    const results = cmsBulkState.queue.map((q) => ({
      ok: true, action: q.action, type: q.type, pageId: q.pageId || 'dryrun-new', label: q.label, state: 'DRAFT',
      message: 'Offline dry-run validated (no call made to HubSpot).',
    }));
    cmsBulkState.lastRollback = snapshots;
    cmsBulkState.lastResults = { mode: 'dryrun', succeeded: results.length, failed: 0, results };
    logActivity('cms', `Human-reviewed CMS dry-run batch (${results.length} page(s)) for ${slug}`, slug, { actor: 'human', actionKind: 'human_consent' });
    cmsBulkState.queue = [];
    updateCmsBulkBadge();
    closeModal('cmsDiffConsentOverlay');
    renderCmsBulkView();
    toast(`Dry-run complete for ${results.length} page(s) — rollback snapshot ready`);
    return;
  }

  try {
    const res = await fetch('/api/hubspot-cms/batch-execute', {
      method: 'POST',
      headers: cmsAuthHeaders(),
      body: JSON.stringify({
        clientSlug: slug,
        humanConsent: {
          confirmed: true,
          reviewAcknowledged: c1,
          impactAcknowledged: c2,
          typedConfirm: typed,
        },
        items: cmsBulkState.queue,
      }),
    });
    const data = await res.json();
    if (!res.ok) {
      showNotice(data.error || `CMS batch failed (HTTP ${res.status}).`);
      if (btn) btn.disabled = false;
      return;
    }
    cmsBulkState.lastRollback = Array.isArray(data.rollbackSnapshots) ? data.rollbackSnapshots : [];
    cmsBulkState.lastResults = { mode: 'live', succeeded: data.succeeded || 0, failed: data.failed || 0, results: data.results || [] };
    logActivity('cms', `Human-approved CMS draft batch (${data.succeeded || 0} ok, ${data.failed || 0} failed) for ${slug}`, slug, { actor: 'human', actionKind: 'human_consent' });
    if ((data.failed || 0) === 0) cmsBulkState.queue = [];
    updateCmsBulkBadge();
    closeModal('cmsDiffConsentOverlay');
    renderCmsBulkView();
    toast(`Draft batch finished: ${data.succeeded || 0} succeeded, ${data.failed || 0} failed`);
  } catch (err) {
    showNotice(`Request failed: ${err?.message || 'offline'}`);
    if (btn) btn.disabled = false;
  }
}

function renderCmsModeBody(visiblePages) {
  const mode = cmsBulkState.mode;
  if (mode === 'create') {
    const rowsHtml = cmsBulkState.createOpts.rows.map((r) => `
      <tr>
        <td><input type="text" class="cms-cell-input" value="${esc(r.name)}" placeholder="Page name" oninput="updateCmsCreateRow('${esc(r.id)}','name',this.value)"></td>
        <td><input type="text" class="cms-cell-input mono" value="${esc(r.slug)}" placeholder="services/page-slug" oninput="updateCmsCreateRow('${esc(r.id)}','slug',this.value)"></td>
        <td><input type="text" class="cms-cell-input" value="${esc(r.htmlTitle)}" placeholder="SEO title" oninput="updateCmsCreateRow('${esc(r.id)}','htmlTitle',this.value)"></td>
        <td><input type="text" class="cms-cell-input" value="${esc(r.metaDescription)}" placeholder="Meta description" oninput="updateCmsCreateRow('${esc(r.id)}','metaDescription',this.value)"></td>
        <td><button type="button" class="dv-btn danger" onclick="removeCmsCreateRow('${esc(r.id)}')">×</button></td>
      </tr>`).join('');
    return `<div class="cms-mode-box">
      <div class="row g-3 mb-3">
        <div class="col-12 col-md-7">
          <label class="field-label mt-0">Base Template Path (required by HubSpot)</label>
          <input type="text" class="dlg-input mono w-100" value="${esc(cmsBulkState.createOpts.templatePath)}" placeholder="my-theme/templates/page.html" oninput="cmsBulkState.createOpts.templatePath=this.value">
        </div>
        <div class="col-12 col-md-2">
          <label class="field-label mt-0">Language</label>
          <input type="text" class="dlg-input mono w-100" value="${esc(cmsBulkState.createOpts.language)}" placeholder="en" oninput="cmsBulkState.createOpts.language=this.value">
        </div>
        <div class="col-12 col-md-3 d-flex align-items-end gap-2 flex-wrap">
          <label class="dv-btn" style="cursor:pointer;margin:0">Import CSV/XLSX<input type="file" accept=".csv,.xlsx,.xls" hidden onchange="importCmsSpreadsheet(this)"></label>
          <button type="button" class="dv-btn" onclick="downloadCmsCsvTemplate()">CSV Template</button>
        </div>
      </div>
      <div class="cms-table-scroll">
        <table class="cms-table">
          <thead><tr><th>Page Name</th><th>Slug</th><th>SEO Title</th><th>Meta Description</th><th style="width:46px"></th></tr></thead>
          <tbody>${rowsHtml}</tbody>
        </table>
      </div>
      <div class="d-flex align-items-center justify-content-between gap-2 flex-wrap mt-3">
        <button type="button" class="dv-btn" onclick="addCmsCreateRow()">+ Add Row</button>
        <button type="button" class="dv-btn primary" onclick="queueCmsCreateRows()">Queue New Draft Pages</button>
      </div>
    </div>`;
  }

  if (!visiblePages.length) {
    return `<div class="git-empty-state">No pages loaded yet. Click <b>Load Live Pages</b> (requires server token) or <b>Load Sample Pages (Dry-Run)</b> to preview all bulk actions safely offline.</div>`;
  }

  if (mode === 'seo') {
    const rowsHtml = visiblePages.map((p) => {
      const checked = cmsBulkState.selectedIds.has(p.id);
      const ed = cmsBulkState.seoEdits[p.id] || {};
      const nameVal = ed.name !== undefined ? ed.name : p.name;
      const titleVal = ed.htmlTitle !== undefined ? ed.htmlTitle : p.htmlTitle;
      const metaVal = ed.metaDescription !== undefined ? ed.metaDescription : p.metaDescription;
      const slugVal = ed.slug !== undefined ? ed.slug : p.slug;
      return `<tr>
        <td><input type="checkbox" ${checked ? 'checked' : ''} onchange="toggleCmsSelectPage('${esc(p.id)}',this.checked)"></td>
        <td>
          <input type="text" class="cms-cell-input" value="${esc(nameVal)}" oninput="updateCmsSeoEdit('${esc(p.id)}','name',this.value)">
          <div class="cms-sub-line">${esc(p.currentState)} · ID ${esc(p.id)}</div>
        </td>
        <td>
          <input type="text" class="cms-cell-input mono" value="${esc(slugVal)}" placeholder="(root)" oninput="updateCmsSeoEdit('${esc(p.id)}','slug',this.value)">
        </td>
        <td>
          <input type="text" class="cms-cell-input" value="${esc(titleVal)}" oninput="updateCmsSeoEdit('${esc(p.id)}','htmlTitle',this.value)">
          <span class="cms-char-count ${titleVal.length > 60 ? 'is-over' : ''}" id="cmsLen_${esc(p.id)}_htmlTitle">${titleVal.length}/60</span>
        </td>
        <td>
          <input type="text" class="cms-cell-input" value="${esc(metaVal)}" oninput="updateCmsSeoEdit('${esc(p.id)}','metaDescription',this.value)">
          <span class="cms-char-count ${metaVal.length > 160 ? 'is-over' : ''}" id="cmsLen_${esc(p.id)}_metaDescription">${metaVal.length}/160</span>
        </td>
      </tr>`;
    }).join('');
    return `<div class="cms-mode-box">
      <div class="cms-table-scroll">
        <table class="cms-table">
          <thead><tr><th style="width:36px"><input type="checkbox" ${visiblePages.every((p) => cmsBulkState.selectedIds.has(p.id)) ? 'checked' : ''} onchange="toggleCmsSelectAll(this.checked)"></th><th>Page Name / State</th><th>Slug</th><th>SEO Title</th><th>Meta Description</th></tr></thead>
          <tbody>${rowsHtml}</tbody>
        </table>
      </div>
      <div class="d-flex justify-content-end mt-3">
        <button type="button" class="dv-btn primary" onclick="queueCmsSeoEdits()">Queue SEO &amp; Slug Draft Updates</button>
      </div>
    </div>`;
  }

  if (mode === 'replace') {
    const selectedPages = visiblePages.filter((p) => cmsBulkState.selectedIds.has(p.id));
    const previewRows = cmsBulkState.replaceOpts.find
      ? selectedPages.map((p) => ({ page: p, hits: computeReplaceMatches(p) })).filter((x) => x.hits.length)
      : [];
    const totalHits = previewRows.reduce((s, r) => s + r.hits.length, 0);
    return `<div class="cms-mode-box">
      <div class="row g-3 mb-3">
        <div class="col-12 col-md-5"><label class="field-label mt-0">Find text</label><input type="text" class="dlg-input w-100" value="${esc(cmsBulkState.replaceOpts.find)}" placeholder="e.g. 2025" oninput="cmsBulkState.replaceOpts.find=this.value"></div>
        <div class="col-12 col-md-5"><label class="field-label mt-0">Replace with</label><input type="text" class="dlg-input w-100" value="${esc(cmsBulkState.replaceOpts.replace)}" placeholder="e.g. 2026" oninput="cmsBulkState.replaceOpts.replace=this.value"></div>
        <div class="col-12 col-md-2 d-flex align-items-end"><button type="button" class="dv-btn w-100" onclick="renderCmsBulkView()">Preview Hits</button></div>
      </div>
      <div class="d-flex align-items-center gap-3 flex-wrap mb-3" style="font-size:12.5px">
        <label class="ev-check-label"><input type="checkbox" ${cmsBulkState.replaceOpts.caseSensitive ? 'checked' : ''} onchange="cmsBulkState.replaceOpts.caseSensitive=this.checked;renderCmsBulkView()"> Case sensitive</label>
        <label class="ev-check-label"><input type="checkbox" ${cmsBulkState.replaceOpts.wholeWord ? 'checked' : ''} onchange="cmsBulkState.replaceOpts.wholeWord=this.checked;renderCmsBulkView()"> Whole word</label>
        <span class="ov-meta-text">Scopes:</span>
        <label class="ev-check-label"><input type="checkbox" ${cmsBulkState.replaceOpts.scopes.htmlTitle ? 'checked' : ''} onchange="cmsBulkState.replaceOpts.scopes.htmlTitle=this.checked;renderCmsBulkView()"> SEO Title</label>
        <label class="ev-check-label"><input type="checkbox" ${cmsBulkState.replaceOpts.scopes.metaDescription ? 'checked' : ''} onchange="cmsBulkState.replaceOpts.scopes.metaDescription=this.checked;renderCmsBulkView()"> Meta</label>
        <label class="ev-check-label"><input type="checkbox" ${cmsBulkState.replaceOpts.scopes.name ? 'checked' : ''} onchange="cmsBulkState.replaceOpts.scopes.name=this.checked;renderCmsBulkView()"> Name</label>
        <label class="ev-check-label"><input type="checkbox" ${cmsBulkState.replaceOpts.scopes.moduleFields ? 'checked' : ''} onchange="cmsBulkState.replaceOpts.scopes.moduleFields=this.checked;renderCmsBulkView()"> Module/Body Content</label>
      </div>
      ${previewRows.length
        ? `<div class="cms-diff-list mb-3">${previewRows.map(({ page, hits }) => `<div class="cms-diff-card">
            <div class="cms-diff-card-head"><b>${esc(page.name)}</b><span class="ov-meta-text">${hits.length} field match(es)</span></div>
            ${hits.map((h) => `<div class="cms-diff-row"><div class="cms-diff-field mono">${esc(h.fieldPath)}</div><div class="cms-diff-before">${esc(h.before.slice(0, 180))}</div><div class="cms-diff-arrow">→</div><div class="cms-diff-after">${esc(h.after.slice(0, 180))}</div></div>`).join('')}
          </div>`).join('')}</div>`
        : `<div class="git-empty-state mb-3">${cmsBulkState.replaceOpts.find ? 'No matches found across the selected pages.' : 'Enter text above and click Preview Hits to inspect exact before/after snippets.'}</div>`}
      <div class="d-flex align-items-center justify-content-between gap-2 flex-wrap">
        <span class="ov-meta-text">${totalHits} field replacement(s) across ${previewRows.length} page(s)</span>
        <button type="button" class="dv-btn primary" onclick="queueCmsReplaceMatches()">Queue Find &amp; Replace Drafts</button>
      </div>
    </div>`;
  }

  if (mode === 'clone') {
    const selectedPages = visiblePages.filter((p) => cmsBulkState.selectedIds.has(p.id));
    return `<div class="cms-mode-box">
      <div class="row g-3 mb-3">
        <div class="col-12 col-md-4"><label class="field-label mt-0">Clone name prefix</label><input type="text" class="dlg-input w-100" value="${esc(cmsBulkState.cloneOpts.namePrefix)}" oninput="cmsBulkState.cloneOpts.namePrefix=this.value"></div>
        <div class="col-12 col-md-4"><label class="field-label mt-0">Clone name suffix</label><input type="text" class="dlg-input w-100" value="${esc(cmsBulkState.cloneOpts.nameSuffix)}" placeholder="e.g. (v2)" oninput="cmsBulkState.cloneOpts.nameSuffix=this.value"></div>
        <div class="col-12 col-md-4"><label class="field-label mt-0">Slug prefix</label><input type="text" class="dlg-input mono w-100" value="${esc(cmsBulkState.cloneOpts.slugPrefix)}" placeholder="staging-" oninput="cmsBulkState.cloneOpts.slugPrefix=this.value"></div>
      </div>
      <div class="cms-table-scroll mb-3">
        <table class="cms-table">
          <thead><tr><th style="width:36px"><input type="checkbox" ${visiblePages.every((p) => cmsBulkState.selectedIds.has(p.id)) ? 'checked' : ''} onchange="toggleCmsSelectAll(this.checked)"></th><th>Source Page</th><th>Planned Staging Clone Name</th><th>Planned Slug</th></tr></thead>
          <tbody>${visiblePages.map((p) => {
            const cName = `${cmsBulkState.cloneOpts.namePrefix || ''}${p.name || 'Page'}${cmsBulkState.cloneOpts.nameSuffix || ''}`.trim();
            const cSlug = `${cmsBulkState.cloneOpts.slugPrefix || ''}${String(p.slug || sanitizeSlug(p.name || 'page')).replace(/^\/+/, '')}`;
            return `<tr>
              <td><input type="checkbox" ${cmsBulkState.selectedIds.has(p.id) ? 'checked' : ''} onchange="toggleCmsSelectPage('${esc(p.id)}',this.checked)"></td>
              <td><b>${esc(p.name)}</b><div class="cms-sub-line">${esc(p.currentState)} · ID ${esc(p.id)}</div></td>
              <td>${esc(cName)}</td>
              <td class="mono">${esc(cSlug)}</td>
            </tr>`;
          }).join('')}</tbody>
        </table>
      </div>
      <div class="d-flex align-items-center justify-content-between gap-2 flex-wrap">
        <span class="ov-meta-text">${selectedPages.length} page(s) selected for staging draft cloning</span>
        <button type="button" class="dv-btn primary" onclick="queueCmsClones()">Queue Staging Draft Clones</button>
      </div>
    </div>`;
  }

  // mode === 'modules'
  const discovered = getDiscoveredModuleFieldPaths();
  return `<div class="cms-mode-box">
    <div class="row g-3 mb-3">
      <div class="col-12 col-md-7">
        <label class="field-label mt-0">Discovered module / layout field path</label>
        <select class="s-select w-100" onchange="cmsBulkState.moduleOpts.fieldPath=this.value;renderCmsBulkView()">
          <option value="">Select a discovered field path…</option>
          ${discovered.map((d) => `<option value="${esc(d.path)}" ${cmsBulkState.moduleOpts.fieldPath === d.path ? 'selected' : ''}>[${esc(d.module)}] ${esc(d.path)} (${d.count} pg)</option>`).join('')}
        </select>
      </div>
      <div class="col-12 col-md-5">
        <label class="field-label mt-0">Or enter dot-path manually</label>
        <input type="text" class="dlg-input mono w-100" value="${esc(cmsBulkState.moduleOpts.fieldPath)}" placeholder="layoutSections.dnd_area..." oninput="cmsBulkState.moduleOpts.fieldPath=this.value">
      </div>
    </div>
    <div class="mb-3">
      <label class="field-label mt-0">New field value (merges safely without wiping untouched modules)</label>
      <textarea class="dlg-input w-100" rows="3" placeholder="Enter updated module text, heading, CTA label, or HTML snippet…" oninput="cmsBulkState.moduleOpts.newValue=this.value">${esc(cmsBulkState.moduleOpts.newValue)}</textarea>
    </div>
    ${cmsBulkState.moduleOpts.fieldPath ? `<div class="cms-table-scroll mb-3">
      <table class="cms-table">
        <thead><tr><th>Page</th><th>Current Value</th><th>New Draft Value</th></tr></thead>
        <tbody>${visiblePages.filter((p) => cmsBulkState.selectedIds.has(p.id)).map((p) => {
          const mf = (p.moduleFields || []).find((m) => m.path === cmsBulkState.moduleOpts.fieldPath);
          return `<tr>
            <td><b>${esc(p.name)}</b></td>
            <td class="mono">${esc(mf ? mf.value.slice(0, 120) : '(field absent on this page)')}</td>
            <td class="mono">${esc(cmsBulkState.moduleOpts.newValue.slice(0, 120) || '(empty)')}</td>
          </tr>`;
        }).join('')}</tbody>
      </table>
    </div>` : ''}
    <div class="d-flex align-items-center justify-content-between gap-2 flex-wrap">
      <span class="ov-meta-text">${discovered.length} editable module field(s) discovered across selected pages</span>
      <button type="button" class="dv-btn primary" onclick="queueCmsModuleUpdates()">Queue Module Draft Updates</button>
    </div>
  </div>`;
}

function renderCmsBulkView() {
  const wrap = document.getElementById('cmsBulkWrap');
  if (!wrap || !STORE) return;
  const names = clientNames();
  const slug = getActiveCmsClientSlug();
  if (slug && cmsBulkState.clientSlug !== slug) {
    cmsBulkState.clientSlug = slug;
    cmsBulkState.tokenStatus = { configured: false, envVarName: `HUBSPOT_TOKEN_${slug.toUpperCase().replace(/[^A-Z0-9]/g, '_')}`, checked: true };
    checkCmsTokenStatus(slug);
  } else if (slug && !cmsBulkState.tokenStatus?.checked) {
    cmsBulkState.tokenStatus = { configured: false, envVarName: `HUBSPOT_TOKEN_${slug.toUpperCase().replace(/[^A-Z0-9]/g, '_')}`, checked: true };
    checkCmsTokenStatus(slug);
  }
  const tok = cmsBulkState.tokenStatus;
  const visiblePages = getFilteredCmsPages();
  const tokenLabel = tok?.configured
    ? `Server token ready (${tok.envVarName})`
    : `Offline dry-run mode — set ${tok?.envVarName || 'HUBSPOT_TOKEN_<SLUG>'} in Settings → Secrets for live reads`;

  wrap.innerHTML = `<div class="dv-head">
    <div class="dv-title">HubSpot CMS Bulk Page Editor</div>
    <select class="s-select" onchange="setCmsClient(this.value)" aria-label="Select client for CMS Bulk Editor">
      ${names.length ? names.map((n) => `<option value="${esc(n)}" ${n === slug ? 'selected' : ''}>Client: ${esc(n)}</option>`).join('') : '<option value="">No clients yet</option>'}
    </select>
    <div class="seg-bar">
      <button type="button" class="seg-btn ${cmsBulkState.type === 'site-pages' ? 'active' : ''}" onclick="setCmsType('site-pages')">Site Pages</button>
      <button type="button" class="seg-btn ${cmsBulkState.type === 'landing-pages' ? 'active' : ''}" onclick="setCmsType('landing-pages')">Landing Pages</button>
    </div>
    <button type="button" class="dv-btn" onclick="loadCmsDryRunSamples()" title="Load 3 sample pages offline to safely preview diffs and test bulk operations">Load Sample Pages (Dry-Run)</button>
    <button type="button" class="dv-btn primary" onclick="loadCmsLivePages(false)" ${cmsBulkState.loading ? 'disabled' : ''}>${cmsBulkState.loading ? 'Loading…' : 'Load Live Pages'}</button>
  </div>

  <div class="panel-box">
    <div class="ov-section-head">
      <div>
        <h3>Connection &amp; Draft-Only Safety</h3>
        <div class="cms-status-line">
          <span class="conn-pill is-${tok?.configured ? 'green' : 'orange'}" style="cursor:default">API</span>
          <span>${esc(tokenLabel)}</span>
          <span>·</span>
          <span>Draft &amp; Clone Only (no live publish endpoint)</span>
        </div>
      </div>
      <div class="d-flex align-items-center gap-2 flex-wrap">
        <input type="search" class="dlg-input" style="min-width:180px;padding:7px 11px" placeholder="Filter pages…" value="${esc(cmsBulkState.searchQuery)}" oninput="cmsBulkState.searchQuery=this.value;renderCmsBulkView()">
        <select class="s-select" onchange="cmsBulkState.stateFilter=this.value;renderCmsBulkView()">
          <option value="all" ${cmsBulkState.stateFilter === 'all' ? 'selected' : ''}>All States</option>
          <option value="PUBLISHED" ${cmsBulkState.stateFilter === 'PUBLISHED' ? 'selected' : ''}>Published</option>
          <option value="DRAFT" ${cmsBulkState.stateFilter === 'DRAFT' ? 'selected' : ''}>Draft</option>
        </select>
      </div>
    </div>
    ${cmsBulkState.error ? `<div class="git-guardrail-bar">${esc(cmsBulkState.error)}</div>` : ''}
    <div class="cms-safety-note">Credentials stay strictly in server environment variables (never browser storage or Google Sheets). Every update merges onto the latest draft and passes through the <b>Human Diff Review Gate</b> before sending.</div>
  </div>

  <div class="panel-box">
    <div class="ov-section-head">
      <div class="seg-bar">
        <button type="button" class="seg-btn ${cmsBulkState.mode === 'seo' ? 'active' : ''}" onclick="setCmsMode('seo')">SEO &amp; Slugs</button>
        <button type="button" class="seg-btn ${cmsBulkState.mode === 'replace' ? 'active' : ''}" onclick="setCmsMode('replace')">Find &amp; Replace</button>
        <button type="button" class="seg-btn ${cmsBulkState.mode === 'clone' ? 'active' : ''}" onclick="setCmsMode('clone')">Clone to Staging</button>
        <button type="button" class="seg-btn ${cmsBulkState.mode === 'create' ? 'active' : ''}" onclick="setCmsMode('create')">Create / Sheet</button>
        <button type="button" class="seg-btn ${cmsBulkState.mode === 'modules' ? 'active' : ''}" onclick="setCmsMode('modules')">Modules &amp; Layout</button>
      </div>
      <span class="ov-meta-text">${visiblePages.length} shown · ${cmsBulkState.selectedIds.size} selected</span>
    </div>
    ${renderCmsPresetBar(slug)}
    ${renderCmsModeBody(visiblePages)}
    ${cmsBulkState.pagingAfter ? `<div class="d-flex justify-content-center mt-3"><button type="button" class="dv-btn" onclick="loadCmsLivePages(true)">Load Next Page Batch</button></div>` : ''}
  </div>

  <div class="panel-box">
    <div class="ov-section-head">
      <div>
        <h3>Staged Batch Queue (${cmsBulkState.queue.length})</h3>
        <div class="ov-meta-text">Inspect every queued diff before pushing drafts or exporting a dry-run bundle.</div>
      </div>
      <div class="d-flex align-items-center gap-2 flex-wrap">
        ${cmsBulkState.lastRollback.length ? `<button type="button" class="dv-btn" onclick="downloadCmsRollbackSnapshot()">Download Rollback (.json)</button>` : ''}
        ${cmsBulkState.queue.length ? `<button type="button" class="dv-btn" onclick="exportCmsBatchJson()">Export Dry-Run JSON</button><button type="button" class="dv-btn danger" onclick="clearCmsQueue()">Clear Queue</button>` : ''}
        <button type="button" class="dv-btn primary" onclick="openCmsDiffReviewGate()" ${cmsBulkState.queue.length ? '' : 'disabled'}>Review &amp; Push Drafts</button>
      </div>
    </div>
    ${cmsBulkState.queue.length
      ? `<div class="cms-diff-list">${cmsBulkState.queue.map((item) => `
          <div class="cms-diff-card">
            <div class="cms-diff-card-head">
              <div><b>${esc(item.label)}</b> <span class="ov-meta-text">· ${esc(item.action.replace('_', ' '))} · ${esc(item.type)}</span></div>
              <button type="button" class="dv-btn danger" onclick="removeCmsQueueItem('${esc(item.id)}')">Remove</button>
            </div>
            ${item.warning ? `<div class="cms-diff-warn">${esc(item.warning)}</div>` : ''}
            <div class="cms-diff-rows">${(item.changes || []).map((ch) => `
              <div class="cms-diff-row">
                <div class="cms-diff-field mono">${esc(ch.fieldPath)}</div>
                <div class="cms-diff-before">${esc(String(ch.before || '(empty)').slice(0, 140))}</div>
                <div class="cms-diff-arrow">→</div>
                <div class="cms-diff-after">${esc(String(ch.after || '(empty)').slice(0, 140))}</div>
              </div>`).join('')}</div>
          </div>`).join('')}</div>`
      : `<div class="git-empty-state">No staged changes queued yet. Edit fields in any mode above and click <b>Queue</b> to stage them for diff review.</div>`}
  </div>

  ${cmsBulkState.lastResults ? `<div class="panel-box">
    <div class="ov-section-head">
      <h3>Last Batch Results (${esc(cmsBulkState.lastResults.mode === 'live' ? 'HubSpot Draft API' : 'Offline Dry-Run')})</h3>
      <span class="ov-meta-text">${cmsBulkState.lastResults.succeeded} succeeded · ${cmsBulkState.lastResults.failed} failed</span>
    </div>
    <div class="cms-diff-list">
      ${cmsBulkState.lastResults.results.map((r) => `<div class="cms-diff-card">
        <div class="cms-diff-card-head">
          <b>${esc(r.label)}</b>
          <span style="color:${r.ok ? 'var(--ok)' : 'var(--danger)'};font-weight:700">${r.ok ? esc(r.state || 'OK') : 'FAILED'}</span>
        </div>
        <div class="ov-meta-text">${esc(r.ok ? (r.message || 'Done') : (r.error || 'Error'))}</div>
      </div>`).join('')}
    </div>
  </div>` : ''}`;
}

// ================================================================
// USER MANUAL & HELP GUIDE (Smart Context Search + AI-Accessible)
// ================================================================

const helpGuideState = {
  query: '',
  category: 'all',
  compact: false,
  expandedIds: new Set(),
};

function getHelpManualData() {
  return window.HELP_MANUAL_DATA || { CATEGORIES: [], CONTEXT_SUGGESTIONS: [], ENTRIES: [], search: () => [], tokenize: () => [] };
}

function openHelpGuideWithQuery(query) {
  helpGuideState.query = String(query || '').trim();
  helpGuideState.category = 'all';
  setView('help');
  const inp = document.getElementById('helpSearchInput');
  if (inp) {
    inp.value = helpGuideState.query;
    inp.focus();
  }
  renderHelpGuideResults();
}

function setHelpCategory(catId) {
  helpGuideState.category = catId || 'all';
  document.querySelectorAll('#helpCategoryBar .help-cat-btn').forEach((btn) => {
    btn.classList.toggle('active', btn.dataset.cat === helpGuideState.category);
  });
  renderHelpGuideResults();
}

function applyHelpSuggestion(text) {
  helpGuideState.query = String(text || '');
  helpGuideState.category = 'all';
  const inp = document.getElementById('helpSearchInput');
  if (inp) {
    inp.value = helpGuideState.query;
    inp.focus();
  }
  document.querySelectorAll('#helpCategoryBar .help-cat-btn').forEach((btn) => {
    btn.classList.toggle('active', btn.dataset.cat === 'all');
  });
  renderHelpGuideResults();
}

function clearHelpSearch() {
  helpGuideState.query = '';
  const inp = document.getElementById('helpSearchInput');
  if (inp) {
    inp.value = '';
    inp.focus();
  }
  renderHelpGuideResults();
}

function toggleHelpCompactMode() {
  helpGuideState.compact = !helpGuideState.compact;
  helpGuideState.expandedIds.clear();
  const btn = document.getElementById('helpCompactToggle');
  if (btn) btn.textContent = helpGuideState.compact ? 'Expand All' : 'Compact List';
  renderHelpGuideResults();
}

function toggleHelpEntryCard(id) {
  if (helpGuideState.expandedIds.has(id)) helpGuideState.expandedIds.delete(id);
  else helpGuideState.expandedIds.add(id);
  renderHelpGuideResults();
}

function runHelpEntryAction(entryId) {
  const data = getHelpManualData();
  const entry = (data.ENTRIES || []).find((e) => e.id === entryId);
  if (!entry) return;
  if (entry.action) {
    if (entry.action === 'openAddTask' && typeof openAddTask === 'function') return openAddTask();
    if (entry.action === 'openNewClientWizard' && typeof openNewClientWizard === 'function') return openNewClientWizard();
    if (entry.action === 'toggleAiDrawer' && typeof toggleAiDrawer === 'function') return toggleAiDrawer();
    if (entry.action === 'openCmdPalette' && typeof openCmdPalette === 'function') return openCmdPalette();
    if (entry.action === 'openShortcutsModal' && typeof openShortcutsModal === 'function') return openShortcutsModal();
    if (entry.action === 'toggleDemoData' && typeof toggleDemoData === 'function') return toggleDemoData();
  }
  if (entry.view) {
    setView(entry.view);
  }
}

function askAiAboutHelpEntry(entryId) {
  const data = getHelpManualData();
  const entry = (data.ENTRIES || []).find((e) => e.id === entryId);
  if (!entry) return;
  if (!isModuleEnabled('assistant')) {
    toast('AI Assistant is disabled in Settings → Workspace Modules.');
    return;
  }
  if (typeof openAiDrawer === 'function') openAiDrawer();
  else if (typeof toggleAiDrawer === 'function' && !aiDrawerOpen) toggleAiDrawer();
  setTimeout(() => {
    const inp = document.getElementById('aiPromptInput');
    if (inp) {
      inp.value = `Explain how to use "${entry.title}" with steps and an example.`;
      inp.focus();
    }
  }, 60);
}

function exportHelpManualMarkdown() {
  const data = getHelpManualData();
  const catMap = Object.fromEntries((data.CATEGORIES || []).map((c) => [c.id, c.label]));
  const lines = [
    '# HubSpot Client Commands Center — User Manual & Help Guide',
    '',
    `Generated: ${todayStr()}`,
    `Total Guides: ${(data.ENTRIES || []).length}`,
    '',
    '> Note: This manual is built into the app and accessible to the AI Assistant by default.',
    '',
  ];
  (data.ENTRIES || []).forEach((e, idx) => {
    lines.push(`## ${idx + 1}. ${e.title}`);
    lines.push(`Category: ${catMap[e.category] || e.category}${e.shortcut ? ` | Shortcut: ${e.shortcut}` : ''}`);
    lines.push('');
    lines.push(e.summary);
    lines.push('');
    lines.push(`- **Why:** ${e.why}`);
    lines.push(`- **Where:** ${e.where}`);
    lines.push('- **How:**');
    (e.how || []).forEach((s, i) => lines.push(`  ${i + 1}. ${s}`));
    lines.push(`- **Example:** ${e.example}`);
    if (e.safety) lines.push(`- **Safety:** ${e.safety}`);
    lines.push('');
  });
  downloadTextFile('hubspot-command-center-user-manual.md', lines.join('\n'));
  toast('Downloaded User Manual (.md)');
}

function buildHelpLiveContextHtml(query) {
  const qRaw = String(query || '').trim();
  if (!qRaw || !STORE) return '';
  const low = qRaw.toLowerCase();
  const intent = typeof parseSearchIntent === 'function' ? parseSearchIntent(qRaw) : { keywords: [], clientFilter: '', urgent: false, blocked: false, overdue: false };
  const terms = getHelpManualData().tokenize(qRaw);
  const wantsStatus = /\b(status|client|clients|health|progress|sync|portal|overview)\b/.test(low);
  const clients = Array.isArray(STORE.clients) ? STORE.clients : [];
  const allTasks = Array.isArray(STORE.tasks) ? STORE.tasks : [];
  const allDocs = Array.isArray(STORE.clientDocs) ? STORE.clientDocs : [];
  const allEmails = Array.isArray(STORE.emailSummaries) ? STORE.emailSummaries : [];

  // 1. Live client status cards
  const matchedClients = [];
  const seenSlugs = new Set();
  const candidateClients = [...clients];
  clientNames().forEach((s) => {
    if (!clients.some((c) => c.slug === s)) candidateClients.push({ slug: s });
  });
  candidateClients.forEach((c) => {
    if (!c.slug || seenSlugs.has(c.slug)) return;
    seenSlugs.add(c.slug);
    const hay = `${c.slug} ${c.phase || ''} ${c.status || ''} ${c.hsPortalId || ''} ${c.notes || ''} ${c.gitSyncStatus || ''} ${c.hsAuthStatus || ''}`.toLowerCase();
    const hitByText = terms.some((t) => hay.includes(t));
    if (wantsStatus || hitByText || (intent.clientFilter && intent.clientFilter.toLowerCase() === c.slug.toLowerCase())) {
      const cTasks = allTasks.filter((t) => t.client === c.slug);
      const open = cTasks.filter((t) => t.status !== 'done');
      const urgent = open.filter((t) => String(t.priority || '').toLowerCase() === 'urgent').length;
      const blocked = open.filter((t) => t.status === 'blocked').length;
      const overdue = open.filter((t) => typeof isTaskOverdue === 'function' && isTaskOverdue(t)).length;
      const done = cTasks.filter((t) => t.status === 'done').length;
      matchedClients.push({ c, openCount: open.length, doneCount: done, urgent, blocked, overdue });
    }
  });

  // 2. Live matching tasks
  const matchedTasks = allTasks.filter((t) => {
    if (intent.urgent && String(t.priority || '').toLowerCase() !== 'urgent') return false;
    if (intent.blocked && t.status !== 'blocked') return false;
    if (intent.overdue && !(typeof isTaskOverdue === 'function' && isTaskOverdue(t))) return false;
    if (intent.clientFilter && String(t.client || '').toLowerCase() !== intent.clientFilter.toLowerCase()) return false;
    const hay = `${t.title || ''} ${t.client || ''} ${t.status || ''} ${t.priority || ''} ${t.blocker || ''} ${t.notes || ''}`.toLowerCase();
    if (intent.urgent || intent.blocked || intent.overdue) return true;
    return terms.length > 0 && terms.every((tk) => hay.includes(tk));
  }).slice(0, 6);

  // 3. Live matching docs & emails
  const matchedDocs = allDocs.filter((d) => {
    const body = typeof stripHtmlPlain === 'function' ? stripHtmlPlain(d.contentHtml || '') : '';
    const hay = `${d.title || ''} ${d.clientSlug || ''} ${body}`.toLowerCase();
    return terms.length > 0 && terms.some((tk) => hay.includes(tk));
  }).slice(0, 4);

  const matchedEmails = allEmails.filter((m) => {
    const hay = `${m.subject || ''} ${m.clientSlug || ''} ${m.summary || ''} ${m.fromName || ''}`.toLowerCase();
    return terms.length > 0 && terms.some((tk) => hay.includes(tk));
  }).slice(0, 4);

  if (!matchedClients.length && !matchedTasks.length && !matchedDocs.length && !matchedEmails.length) {
    return '';
  }

  const clientCardsHtml = matchedClients.slice(0, 6).map(({ c, openCount, doneCount, urgent, blocked, overdue }) => {
    const hsOk = c.hsAuthStatus === 'connected' || c.hsAuthStatus === 'ok';
    const ghState = c.gitEnabled ? (c.gitSyncStatus === 'synced' || c.gitSyncStatus === 'clean' ? 'green' : (c.gitSyncStatus === 'error' ? 'red' : 'orange')) : 'muted';
    return `<button type="button" class="help-live-client" onclick="setActiveClient('${esc(c.slug)}');setView('overview')">
      <div class="help-live-client-top">
        <b>${esc(c.slug)}</b>
        <span class="help-live-badges">
          <span class="conn-pill is-${hsOk ? 'green' : 'orange'}">HS</span>
          ${c.gitEnabled ? `<span class="conn-pill is-${ghState}">GH</span>` : ''}
        </span>
      </div>
      <div class="help-live-client-meta tabular-nums">
        <span>${openCount} open</span>
        <span aria-hidden="true">·</span>
        <span>${doneCount} done</span>
        ${urgent ? `<span aria-hidden="true">·</span><span class="is-danger">${urgent} urgent</span>` : ''}
        ${blocked ? `<span aria-hidden="true">·</span><span class="is-warn">${blocked} blocked</span>` : ''}
        ${overdue ? `<span aria-hidden="true">·</span><span class="is-danger">${overdue} overdue</span>` : ''}
      </div>
    </button>`;
  }).join('');

  const taskRowsHtml = matchedTasks.map((t) => `<button type="button" class="help-live-item" onclick="openDetail('${esc(t.id)}')">
    <span class="help-live-item-title">${esc(t.title)}</span>
    <span class="help-live-item-meta">${esc(t.client)} · ${esc(statusLabel(t.status))}${t.priority === 'urgent' ? ' · Urgent' : ''}</span>
  </button>`).join('');

  const docRowsHtml = matchedDocs.map((d) => `<button type="button" class="help-live-item" onclick="openClientDocById('${esc(d.id)}','${esc(d.clientSlug || 'general')}')">
    <span class="help-live-item-title">${esc(d.title || 'Untitled Document')}</span>
    <span class="help-live-item-meta">Doc · ${esc(d.clientSlug || 'general')}</span>
  </button>`).join('');

  const emailRowsHtml = matchedEmails.map((m) => `<button type="button" class="help-live-item" onclick="openEmailFromNotif('${esc(m.messageId)}')">
    <span class="help-live-item-title">${esc(m.subject || '(No subject)')}</span>
    <span class="help-live-item-meta">Email · ${esc(m.clientSlug || 'unassigned')}</span>
  </button>`).join('');

  return `<section class="panel-box help-live-box" aria-label="Live Workspace Context Matches">
    <div class="help-live-head">
      <div>
        <h3>Live Workspace Matches</h3>
        <div class="ov-meta-text">Real-time status, tasks, docs, and emails matching "${esc(qRaw)}"</div>
      </div>
      <button type="button" class="dv-btn" onclick="openCmdPalette();applyCmdPaletteSuggestion('${esc(qRaw.replace(/'/g, ''))}')">Open Full Search</button>
    </div>
    ${clientCardsHtml ? `<div class="help-subhead">Clients &amp; Live Status (${matchedClients.length})</div><div class="help-live-client-grid">${clientCardsHtml}</div>` : ''}
    ${taskRowsHtml ? `<div class="help-subhead">Matching Tasks (${matchedTasks.length})</div><div class="help-live-list">${taskRowsHtml}</div>` : ''}
    ${(docRowsHtml || emailRowsHtml) ? `<div class="help-subhead">Related Docs &amp; Emails</div><div class="help-live-list">${docRowsHtml}${emailRowsHtml}</div>` : ''}
  </section>`;
}

function renderHelpGuideResults() {
  const host = document.getElementById('helpResultsHost');
  const countEl = document.getElementById('helpResultCount');
  const clearBtn = document.getElementById('helpClearBtn');
  if (!host) return;
  const data = getHelpManualData();
  const q = helpGuideState.query.trim();
  const terms = data.tokenize(q);
  if (clearBtn) clearBtn.hidden = !q;

  const liveHtml = buildHelpLiveContextHtml(q);
  const results = data.search(q, { category: helpGuideState.category });
  const catMap = Object.fromEntries((data.CATEGORIES || []).map((c) => [c.id, c.label]));

  if (countEl) {
    countEl.textContent = `${results.length} of ${(data.ENTRIES || []).length} guide${results.length === 1 ? '' : 's'}`;
  }

  const hi = (txt) => (typeof highlightMatchesHtml === 'function' ? highlightMatchesHtml(String(txt || ''), terms) : esc(String(txt || '')));

  if (!results.length) {
    host.innerHTML = `${liveHtml}<div class="panel-box help-empty">
      <div class="help-empty-title">No manual entries matched "${esc(q)}"</div>
      <div class="ov-meta-text">Try a broader keyword like <b>client status</b>, <b>git</b>, <b>cms</b>, <b>email</b>, or <b>backup</b>, or ask the AI Assistant.</div>
      <div class="d-flex gap-2 justify-content-center flex-wrap mt-3">
        <button type="button" class="dv-btn" onclick="clearHelpSearch()">Show All Guides</button>
        <button type="button" class="dv-btn primary" onclick="if(typeof openAiDrawer==='function')openAiDrawer()">Ask AI Assistant</button>
      </div>
    </div>`;
    return;
  }

  const cardsHtml = results.map(({ entry: e }) => {
    const isCollapsed = helpGuideState.compact && !helpGuideState.expandedIds.has(e.id);
    const metaParts = [catMap[e.category] || e.category];
    if (e.shortcut) metaParts.push(`Shortcut: ${e.shortcut}`);
    return `<article class="help-card ${isCollapsed ? 'is-compact' : ''}" id="help-entry-${esc(e.id)}">
      <header class="help-card-head">
        <div class="help-card-title-wrap">
          <div class="help-card-meta">${metaParts.map((m) => `<span>${esc(m)}</span>`).join('<span aria-hidden="true">·</span>')}</div>
          <h4 class="help-card-title">${hi(e.title)}</h4>
        </div>
        <div class="help-card-actions">
          ${helpGuideState.compact ? `<button type="button" class="dv-btn" onclick="toggleHelpEntryCard('${esc(e.id)}')">${isCollapsed ? 'Details' : 'Hide'}</button>` : ''}
          <button type="button" class="dv-btn" onclick="askAiAboutHelpEntry('${esc(e.id)}')" title="Ask AI Assistant about this topic">Ask AI</button>
          <button type="button" class="dv-btn primary" onclick="runHelpEntryAction('${esc(e.id)}')">Open</button>
        </div>
      </header>
      <p class="help-card-summary">${hi(e.summary)}</p>
      ${isCollapsed ? '' : `
      <div class="help-detail-grid">
        <div class="help-detail-block">
          <div class="help-detail-label">Why</div>
          <div class="help-detail-text">${hi(e.why)}</div>
        </div>
        <div class="help-detail-block">
          <div class="help-detail-label">Where</div>
          <div class="help-detail-text">${hi(e.where)}</div>
        </div>
      </div>
      <div class="help-detail-block help-how-block">
        <div class="help-detail-label">How to do it</div>
        <ol class="help-steps-list">${(e.how || []).map((st) => `<li>${hi(st)}</li>`).join('')}</ol>
      </div>
      <div class="help-example-row">
        <span class="help-detail-label">Example</span>
        <span class="help-example-text">${hi(e.example)}</span>
      </div>
      ${e.safety ? `<div class="help-safety-row"><span class="help-safety-label">Safety</span><span>${hi(e.safety)}</span></div>` : ''}`}
    </article>`;
  }).join('');

  host.innerHTML = `${liveHtml}<div class="help-cards-grid">${cardsHtml}</div>`;
}

function renderHelpGuideView() {
  const wrap = document.getElementById('helpWrap');
  if (!wrap) return;
  const data = getHelpManualData();

  // Render outer shell only once so the search input keeps focus seamlessly while typing
  if (!document.getElementById('helpSearchInput')) {
    wrap.innerHTML = `<div class="dv-head help-top-head">
      <div>
        <div class="dv-title">User Manual &amp; Help Guide</div>
        <div class="help-top-sub">Every action explained with Why, Where, How, and Examples · Built into the AI Assistant by default</div>
      </div>
      <div class="d-flex align-items-center gap-2 flex-wrap">
        <button type="button" class="dv-btn" id="helpCompactToggle" onclick="toggleHelpCompactMode()">${helpGuideState.compact ? 'Expand All' : 'Compact List'}</button>
        <button type="button" class="dv-btn" onclick="exportHelpManualMarkdown()">Export Manual (.md)</button>
        <button type="button" class="dv-btn primary" onclick="if(typeof openAiDrawer==='function')openAiDrawer()">Ask AI Assistant</button>
      </div>
    </div>

    <div class="panel-box help-search-panel">
      <div class="help-search-row">
        <svg class="help-search-icon" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true"><circle cx="11" cy="11" r="7"/><path d="M21 21l-4.35-4.35"/></svg>
        <input type="search" id="helpSearchInput" class="help-search-input" value="${esc(helpGuideState.query)}" placeholder="Search with context — e.g. &quot;client status&quot;, &quot;urgent tasks&quot;, &quot;github push&quot;, &quot;cms clone&quot;, &quot;app lock&quot;…" autocomplete="off" oninput="helpGuideState.query=this.value;renderHelpGuideResults()">
        <button type="button" class="dv-btn" id="helpClearBtn" onclick="clearHelpSearch()" ${helpGuideState.query ? '' : 'hidden'}>Clear</button>
      </div>
      <div class="help-suggestions-row">
        <span class="help-sugg-label">Try:</span>
        ${(data.CONTEXT_SUGGESTIONS || []).map((s) => `<button type="button" class="help-sugg-btn" onclick="applyHelpSuggestion('${esc(s)}')">${esc(s)}</button>`).join('')}
      </div>
      <div class="help-cat-bar" id="helpCategoryBar" role="tablist" aria-label="Manual categories">
        ${(data.CATEGORIES || []).map((c) => `<button type="button" class="help-cat-btn ${helpGuideState.category === c.id ? 'active' : ''}" data-cat="${esc(c.id)}" role="tab" onclick="setHelpCategory('${esc(c.id)}')">${esc(c.label)}</button>`).join('')}
        <span class="help-result-count tabular-nums" id="helpResultCount"></span>
      </div>
    </div>

    <div id="helpResultsHost"></div>`;
  } else {
    const inp = document.getElementById('helpSearchInput');
    if (inp && document.activeElement !== inp && inp.value !== helpGuideState.query) {
      inp.value = helpGuideState.query;
    }
    document.querySelectorAll('#helpCategoryBar .help-cat-btn').forEach((btn) => {
      btn.classList.toggle('active', btn.dataset.cat === helpGuideState.category);
    });
  }

  renderHelpGuideResults();
}

// ================================================================
// COLLAPSIBLE SIDEBAR GROUPS (Cleaner Navigation, Zero Lost Tabs)
// ================================================================

const SIDE_GROUP_STORAGE_KEY = 'hubSideGroupsV1';
let sideGroupState = { core: true, hubspot: true, docs: false, admin: false };

function loadSideGroupState() {
  try {
    const raw = localStorage.getItem(SIDE_GROUP_STORAGE_KEY);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (parsed && typeof parsed === 'object') {
        sideGroupState = {
          core: parsed.core !== false,
          hubspot: parsed.hubspot !== false,
          docs: Boolean(parsed.docs),
          admin: Boolean(parsed.admin),
        };
      }
    }
  } catch {}
}

function saveSideGroupState() {
  try { localStorage.setItem(SIDE_GROUP_STORAGE_KEY, JSON.stringify(sideGroupState)); } catch {}
}

function applySideGroupState() {
  Object.keys(sideGroupState).forEach((key) => {
    const open = Boolean(sideGroupState[key]);
    const head = document.querySelector(`.side-group-head[data-side-group="${key}"]`);
    const body = document.querySelector(`.side-group-body[data-side-body="${key}"]`);
    if (head) head.setAttribute('aria-expanded', open ? 'true' : 'false');
    if (body) body.hidden = !open;
  });
}

function toggleSideGroup(key) {
  if (!(key in sideGroupState)) return;
  sideGroupState[key] = !sideGroupState[key];
  saveSideGroupState();
  applySideGroupState();
}

function autoExpandSideGroupForView(viewId) {
  const map = {
    overview: 'core', cockpit: 'core', board: 'core', list: 'core', calendar: 'core', gantt: 'core', table: 'core', activity: 'core', support: 'core',
    'cms-bulk': 'hubspot', cli: 'hubspot', tools: 'hubspot', flowchart: 'hubspot',
    docs: 'docs', updates: 'docs', daily: 'docs', help: 'docs',
    'ai-audit': 'admin', vault: 'admin', settings: 'admin',
  };
  const grp = map[viewId];
  if (grp && !sideGroupState[grp]) {
    sideGroupState[grp] = true;
    saveSideGroupState();
    applySideGroupState();
  }
}

// ================================================================
// ONE-CLICK EMAIL → TASK CONVERSION (With Subtasks & Undo)
// ================================================================

function quickCreateTaskFromEmail(messageId) {
  if (!STORE) return;
  const m = (STORE.emailSummaries || []).find((x) => x.messageId === messageId);
  if (!m) return;
  const existing = (STORE.tasks || []).find((tk) => tk.sourceEmailId === m.messageId);
  if (existing) {
    openDetail(existing.id);
    toast('Task already linked to this email');
    return;
  }
  const clientSlug = (m.clientSlug && m.clientSlug !== 'unassigned') ? m.clientSlug : (activeClient !== 'all' ? activeClient : (clientNames()[0] || 'general'));
  ensureClientExists(clientSlug);
  const id = `t-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 5)}`;
  const actionItems = Array.isArray(m.actionItems) ? m.actionItems.filter((a) => String(a || '').trim()) : [];
  const subtasks = actionItems.slice(0, 8).map((label, idx) => normalizeSubtask({
    id: `sub-${Date.now().toString(36)}-${idx}-${Math.random().toString(36).slice(2, 5)}`,
    text: String(label).trim().slice(0, 180),
    priority: m.urgency === 'high' ? 'high' : 'normal',
    status: 'queue',
    done: false,
    parentId: null,
  }));
  const notesLines = [
    `From: ${m.fromName || m.fromEmail} <${m.fromEmail || ''}>`,
    m.summary ? `\nSummary: ${m.summary}` : '',
    m.gmailUrl ? `\nGmail: ${m.gmailUrl}` : '',
  ].filter(Boolean).join('\n');
  const priority = m.urgency === 'high' ? 'high' : m.urgency === 'low' ? 'low' : 'normal';
  const task = {
    id,
    title: String(m.subject || 'Follow up on client email').trim().slice(0, 180),
    client: clientSlug,
    status: m.urgency === 'high' ? 'next' : 'queue',
    priority,
    due: todayStr(),
    blocker: '',
    notes: notesLines,
    sourceEmailId: m.messageId,
    subtasks,
    comments: [],
    timeLogs: [],
    created: new Date().toISOString(),
    started: '',
    done: '',
  };
  STORE.tasks.unshift(task);
  logActivity('task', `1-click created task "${task.title}" from email`, clientSlug, { actor: 'human' });
  persistLocal({ triggerAutoSync: false });
  pushUndo(`Create "${task.title}"`, () => {
    STORE.tasks = (STORE.tasks || []).filter((x) => x.id !== id);
    persistLocal({ triggerAutoSync: false });
    renderAllUI();
  });
  renderAllUI();
  toast(`Created task for ${clientSlug}${subtasks.length ? ` (${subtasks.length} subtask${subtasks.length === 1 ? '' : 's'})` : ''}`, { undo: true });
}

// ================================================================
// UNIFIED CLIENT COCKPIT (Strictly Isolated Single-Client Hub)
// ================================================================

const cockpitState = {
  clientSlug: '',
  taskFilter: 'active', // 'active' | 'urgent' | 'blocked' | 'done' | 'all'
};

function getCockpitClientSlug() {
  const names = clientNames();
  if (cockpitState.clientSlug && names.includes(cockpitState.clientSlug)) return cockpitState.clientSlug;
  if (activeClient && activeClient !== 'all' && names.includes(activeClient)) return activeClient;
  return names[0] || '';
}

function setCockpitClient(slug) {
  cockpitState.clientSlug = slug;
  if (slug && clientNames().includes(slug)) setActiveClient(slug);
  renderClientCockpit();
}

function setCockpitTaskFilter(filter) {
  cockpitState.taskFilter = filter || 'active';
  renderClientCockpit();
}

function copyIsolatedClientBrief(slug) {
  if (!STORE || !slug) return;
  const c = getClientRecord(slug) || { slug };
  const cTasks = (STORE.tasks || []).filter((t) => t.client === slug);
  const open = cTasks.filter((t) => t.status !== 'done');
  const blocked = open.filter((t) => t.status === 'blocked');
  const urgent = open.filter((t) => t.priority === 'urgent');
  const cEmails = (STORE.emailSummaries || []).filter((m) => m.clientSlug === slug);
  const unread = cEmails.filter((m) => m.unread);
  const cDocs = (STORE.clientDocs || []).filter((d) => d.clientSlug === slug);
  const cAssets = (STORE.clientAssets || []).filter((a) => a.clientSlug === slug);
  const brief = [
    `# Client Context Brief — ${slug} (Isolated Read-Only Snapshot)`,
    `Generated: ${todayStr()}`,
    `HubSpot Portal ID: ${c.hsPortalId || 'Not set'} | CLI Alias: ${c.hsAccount || 'Not set'}`,
    `Git Mode: ${c.gitEnabled ? (c.gitRepoUrl ? `GitHub Linked (${c.gitBranch || 'main'})` : 'Local Git Only') : 'Disabled'} | Sync: ${c.gitSyncStatus || 'unchecked'}`,
    '',
    `## Task Status (${open.length} open · ${urgent.length} urgent · ${blocked.length} blocked)`,
    ...open.slice(0, 15).map((t) => `- [${statusLabel(t.status)}${t.priority === 'urgent' ? ' / URGENT' : ''}] ${t.title}${t.due ? ` (due ${t.due})` : ''}${t.blocker ? ` — Blocker: ${t.blocker}` : ''}`),
    '',
    `## Recent Emails (${cEmails.length} total · ${unread.length} unread)`,
    ...cEmails.slice(0, 8).map((m) => `- ${m.unread ? '[UNREAD] ' : ''}${m.subject || '(No subject)'} — ${m.fromName || m.fromEmail || ''}`),
    '',
    `## Docs & Assets (${cDocs.length} docs · ${cAssets.length} assets)`,
    ...cDocs.slice(0, 10).map((d) => `- Doc: ${d.title || 'Untitled'}`),
    ...cAssets.slice(0, 10).map((a) => `- Asset: ${a.name || 'Unnamed'}`),
    '',
    'Note: Strictly isolated to this client only. Contains zero credentials, tokens, or other clients.',
  ].join('\n');
  copyTextToClipboard(brief, `Copied isolated brief for ${slug} (zero other clients or secrets)`);
}

function renderClientCockpit() {
  const wrap = document.getElementById('cockpitWrap');
  if (!wrap || !STORE) return;
  const names = clientNames();
  if (!names.length) {
    wrap.innerHTML = `<div class="panel-box help-empty">
      <div class="help-empty-title">No client workspaces yet</div>
      <div class="ov-meta-text">Create your first client to open its unified, isolated Client Cockpit with tasks, emails, docs, assets, Git, and quick links in one view.</div>
      <div class="mt-3"><button type="button" class="dv-btn primary" onclick="openNewClientWizard()">+ New Client</button></div>
    </div>`;
    return;
  }

  const slug = getCockpitClientSlug();
  cockpitState.clientSlug = slug;
  const c = getClientRecord(slug) || { slug };
  const hs = getClientHsBadge(c);
  const gh = getClientGitBadge(c);

  // Strictly isolated data for THIS client only (zero cross-client bleed)
  const cTasksAll = (STORE.tasks || []).filter((t) => t.client === slug);
  const openTasks = cTasksAll.filter((t) => t.status !== 'done');
  const urgentTasks = openTasks.filter((t) => t.priority === 'urgent');
  const blockedTasks = openTasks.filter((t) => t.status === 'blocked');
  const doneTasks = cTasksAll.filter((t) => t.status === 'done');

  const visibleTasks = cockpitState.taskFilter === 'active'
    ? openTasks
    : cockpitState.taskFilter === 'urgent'
      ? urgentTasks
      : cockpitState.taskFilter === 'blocked'
        ? blockedTasks
        : cockpitState.taskFilter === 'done'
          ? doneTasks
          : cTasksAll;

  const cEmails = (STORE.emailSummaries || []).filter((m) => m.clientSlug === slug);
  const unreadEmails = cEmails.filter((m) => m.unread);
  const cDocs = (STORE.clientDocs || []).filter((d) => d.clientSlug === slug);
  const cAssets = (STORE.clientAssets || []).filter((a) => a.clientSlug === slug);
  const links = Array.isArray(c.quickActions) ? c.quickActions : [];

  const metaBits = [];
  if (c.phase) metaBits.push(c.phase);
  if (c.hsPortalId) metaBits.push(`Portal #${c.hsPortalId}`);
  if (c.localFolder) metaBits.push(c.localFolder);

  wrap.innerHTML = `<div class="dv-head cockpit-head">
    <div>
      <div class="cockpit-eyebrow">Isolated Single-Client Hub</div>
      <div class="d-flex align-items-center gap-2 flex-wrap">
        <div class="dv-title">${esc(slug)}</div>
        <span class="conn-pill is-${hs.state}" title="${esc(hs.title)}">HS</span>
        <span class="conn-pill is-${gh.state}" title="${esc(gh.title)}">GH</span>
      </div>
      ${metaBits.length ? `<div class="cockpit-sub-meta">${metaBits.map((b) => `<span>${esc(b)}</span>`).join('<span aria-hidden="true">·</span>')}</div>` : ''}
    </div>
    <div class="d-flex align-items-center gap-2 flex-wrap">
      <select class="s-select" onchange="setCockpitClient(this.value)" aria-label="Switch active client in Cockpit">
        ${names.map((n) => `<option value="${esc(n)}" ${n === slug ? 'selected' : ''}>Client: ${esc(n)}</option>`).join('')}
      </select>
      <button type="button" class="dv-btn" onclick="copyIsolatedClientBrief('${esc(slug)}')" title="Copy a strictly read-only brief containing only this client's status">Copy Brief</button>
      <button type="button" class="dv-btn" onclick="openClientDevModal('${esc(slug)}')">Local Dev</button>
      <button type="button" class="dv-btn primary" onclick="openAddTask('${esc(slug)}')">+ New Task</button>
    </div>
  </div>

  <div class="cockpit-kpi-strip tabular-nums">
    <button type="button" class="cockpit-kpi" onclick="setCockpitTaskFilter('active')">
      <span class="cockpit-kpi-lbl">Open Tasks</span>
      <span class="cockpit-kpi-val">${openTasks.length}</span>
    </button>
    <button type="button" class="cockpit-kpi" onclick="setCockpitTaskFilter('urgent')">
      <span class="cockpit-kpi-lbl">Urgent / Blocked</span>
      <span class="cockpit-kpi-val ${(urgentTasks.length || blockedTasks.length) ? 'is-danger' : ''}">${urgentTasks.length} / ${blockedTasks.length}</span>
    </button>
    <button type="button" class="cockpit-kpi" onclick="setActiveClient('${esc(slug)}');setView('activity')">
      <span class="cockpit-kpi-lbl">Unread Emails</span>
      <span class="cockpit-kpi-val ${unreadEmails.length ? 'is-warn' : ''}">${unreadEmails.length}</span>
    </button>
    <button type="button" class="cockpit-kpi" onclick="openClientDocsManager('${esc(slug)}','editor')">
      <span class="cockpit-kpi-lbl">Docs &amp; Assets</span>
      <span class="cockpit-kpi-val">${cDocs.length} / ${cAssets.length}</span>
    </button>
  </div>

  <div class="row g-3">
    <div class="col-12 col-lg-7 d-flex flex-column gap-3">
      <section class="panel-box cockpit-panel">
        <div class="ov-section-head">
          <h3>Tasks (${visibleTasks.length})</h3>
          <div class="seg-bar">
            <button type="button" class="seg-btn ${cockpitState.taskFilter === 'active' ? 'active' : ''}" onclick="setCockpitTaskFilter('active')">Open</button>
            <button type="button" class="seg-btn ${cockpitState.taskFilter === 'urgent' ? 'active' : ''}" onclick="setCockpitTaskFilter('urgent')">Urgent</button>
            <button type="button" class="seg-btn ${cockpitState.taskFilter === 'blocked' ? 'active' : ''}" onclick="setCockpitTaskFilter('blocked')">Blocked</button>
            <button type="button" class="seg-btn ${cockpitState.taskFilter === 'done' ? 'active' : ''}" onclick="setCockpitTaskFilter('done')">Done</button>
          </div>
        </div>
        ${visibleTasks.length ? `<div class="cockpit-list">${visibleTasks.slice(0, 14).map((t) => `
          <button type="button" class="cockpit-row" onclick="openDetail('${esc(t.id)}')">
            <div class="cockpit-row-main">
              <div class="cockpit-row-title">${esc(t.title)}</div>
              <div class="cockpit-row-meta">
                <span>${esc(statusLabel(t.status))}</span>
                ${t.priority === 'urgent' ? '<span aria-hidden="true">·</span><span class="is-danger">Urgent</span>' : (t.priority === 'high' ? '<span aria-hidden="true">·</span><span class="is-warn">High</span>' : '')}
                ${t.due ? `<span aria-hidden="true">·</span><span class="mono">Due ${esc(t.due)}</span>` : ''}
                ${t.blocker ? `<span aria-hidden="true">·</span><span>Blocker: ${esc(String(t.blocker).slice(0, 48))}</span>` : ''}
              </div>
            </div>
            <span class="cockpit-row-go">Open</span>
          </button>`).join('')}</div>` : `<div class="git-empty-state">No ${esc(cockpitState.taskFilter)} tasks for ${esc(slug)}.</div>`}
        <div class="d-flex justify-content-between align-items-center mt-2 pt-2" style="border-top:1px solid var(--line)">
          <button type="button" class="dv-btn" onclick="setActiveClient('${esc(slug)}');setView('board')">Open Board View</button>
          <button type="button" class="dv-btn" onclick="setActiveClient('${esc(slug)}');setView('updates')">Weekly Update Draft</button>
        </div>
      </section>

      <section class="panel-box cockpit-panel">
        <div class="ov-section-head">
          <h3>Recent Emails (${cEmails.length})</h3>
          <button type="button" class="dv-btn" onclick="setActiveClient('${esc(slug)}');setView('activity')">Full Inbox</button>
        </div>
        ${cEmails.length ? `<div class="cockpit-list">${cEmails.slice(0, 6).map((m) => {
          const linked = cTasksAll.find((tk) => tk.sourceEmailId === m.messageId);
          return `<div class="cockpit-email-row ${m.unread ? 'is-unread' : ''}">
            <div class="cockpit-row-main" onclick="openEmailFromNotif('${esc(m.messageId)}')" style="cursor:pointer">
              <div class="cockpit-row-title">${esc(m.subject || '(No subject)')}</div>
              <div class="cockpit-row-meta">
                <span>${esc(m.fromName || m.fromEmail || '')}</span>
                ${m.urgency === 'high' ? '<span aria-hidden="true">·</span><span class="is-danger">High urgency</span>' : ''}
                ${m.unread ? '<span aria-hidden="true">·</span><span class="is-warn">Unread</span>' : ''}
              </div>
            </div>
            <div class="d-flex align-items-center gap-1 flex-none">
              ${linked
                ? `<button type="button" class="dv-btn" onclick="openDetail('${esc(linked.id)}')">Linked ✓</button>`
                : `<button type="button" class="dv-btn primary" onclick="quickCreateTaskFromEmail('${esc(m.messageId)}')" title="Create task with subtasks in one click">→ Task</button>`}
            </div>
          </div>`;
        }).join('')}</div>` : `<div class="git-empty-state">No synced emails matched to ${esc(slug)} yet.</div>`}
      </section>
    </div>

    <div class="col-12 col-lg-5 d-flex flex-column gap-3">
      <section class="panel-box cockpit-panel">
        <div class="ov-section-head">
          <h3>Quick Actions &amp; Links (${links.length})</h3>
          <button type="button" class="dv-btn" onclick="openQuickActionModal('${esc(slug)}')">+ Add Link</button>
        </div>
        ${links.length ? `<div class="cockpit-list">${links.map((lk) => {
          const url = safeHttpUrl(lk.url);
          const meta = quickLinkMeta(lk.kind);
          return `<a class="cockpit-link-row" href="${esc(url || '#')}" ${url ? 'target="_blank" rel="noopener noreferrer"' : 'onclick="event.preventDefault()"'}>
            <span class="cqr-tag ${meta.cls}">${meta.tag}</span>
            <span class="cockpit-row-title">${esc(lk.label)}</span>
            <span class="ov-meta-text">↗</span>
          </a>`;
        }).join('')}</div>` : `<div class="git-empty-state">Add HubSpot Edit, Staging, Live, or Figma links for one-click access.</div>`}
        <div class="d-flex gap-2 flex-wrap mt-2 pt-2" style="border-top:1px solid var(--line)">
          <button type="button" class="dv-btn" onclick="setActiveClient('${esc(slug)}');setCmsClient('${esc(slug)}');setView('cms-bulk')">CMS Bulk Editor</button>
          <button type="button" class="dv-btn" onclick="setActiveClient('${esc(slug)}');setView('cli')">HubSpot CLI</button>
        </div>
      </section>

      <section class="panel-box cockpit-panel">
        <div class="ov-section-head">
          <h3>Docs &amp; Assets (${cDocs.length} · ${cAssets.length})</h3>
          <div class="d-flex gap-1">
            <button type="button" class="dv-btn" onclick="setActiveClient('${esc(slug)}');docsTab='editor';setView('docs');createNewClientDoc('doc')">+ Doc</button>
            <button type="button" class="dv-btn" onclick="openAddAssetModal('${esc(slug)}',null)">+ Asset</button>
          </div>
        </div>
        ${(cDocs.length || cAssets.length) ? `<div class="cockpit-list">
          ${cDocs.slice(0, 5).map((d) => `<button type="button" class="cockpit-row" onclick="openClientDocById('${esc(d.id)}','${esc(slug)}')">
            <div class="cockpit-row-main"><div class="cockpit-row-title">${esc(d.title || 'Untitled Document')}</div><div class="cockpit-row-meta"><span>Doc · ${esc(DOC_CATEGORIES?.[d.category] || d.category || 'note')}</span></div></div>
            <span class="cockpit-row-go">Edit</span>
          </button>`).join('')}
          ${cAssets.slice(0, 4).map((a) => `<button type="button" class="cockpit-row" onclick="openAssetPreview('${esc(a.id)}')">
            <div class="cockpit-row-main"><div class="cockpit-row-title">${esc(a.name || 'Unnamed Asset')}</div><div class="cockpit-row-meta"><span>Asset · ${esc(a.folder || a.kind || 'file')}</span></div></div>
            <span class="cockpit-row-go">View</span>
          </button>`).join('')}
        </div>` : `<div class="git-empty-state">No docs or assets saved for ${esc(slug)} yet.</div>`}
      </section>

      <section class="panel-box cockpit-panel cockpit-isolation-note">
        <div class="ov-meta-text"><b>Isolation active:</b> Everything in this Cockpit is strictly scoped to <b>${esc(slug)}</b> only. Push, pull, revert, and CMS draft actions still require explicit human approval.</div>
      </section>
    </div>
  </div>

  <div class="mt-3">${renderClientGitPanel(c)}</div>`;
}

// ================================================================
// CMS BULK EDITOR — SAVED PRESETS / RECIPES (Human-Only, No Tokens)
// ================================================================

function ensureCmsPresets() {
  if (!STORE) return [];
  if (!Array.isArray(STORE.cmsPresets)) {
    STORE.cmsPresets = [
      {
        id: 'preset-year-2026',
        name: 'Annual Year Refresh (2025 → 2026)',
        clientSlug: '*',
        mode: 'replace',
        data: { find: '2025', replace: '2026', caseSensitive: false, wholeWord: true, scopes: { htmlTitle: true, metaDescription: true, name: false, moduleFields: true } },
      },
      {
        id: 'preset-staging-clone',
        name: 'Staging Draft Prefix',
        clientSlug: '*',
        mode: 'clone',
        data: { namePrefix: '[STAGING] ', nameSuffix: '', slugPrefix: 'staging-' },
      },
      {
        id: 'preset-hero-heading',
        name: 'Hero Banner Heading Field',
        clientSlug: '*',
        mode: 'modules',
        data: { fieldPath: 'layoutSections.dnd_area.rows[0].columns[0].widgets[0].params.heading', newValue: '' },
      },
    ];
  }
  return STORE.cmsPresets;
}

function getVisibleCmsPresets(slug) {
  return ensureCmsPresets().filter((p) => p.clientSlug === '*' || !p.clientSlug || p.clientSlug === slug);
}

function applyCmsPreset(presetId) {
  const preset = ensureCmsPresets().find((p) => p.id === presetId);
  if (!preset) return;
  cmsBulkState.mode = preset.mode || cmsBulkState.mode;
  const d = preset.data || {};
  if (preset.mode === 'replace') {
    cmsBulkState.replaceOpts = {
      find: String(d.find || ''),
      replace: String(d.replace || ''),
      caseSensitive: Boolean(d.caseSensitive),
      wholeWord: Boolean(d.wholeWord),
      scopes: { htmlTitle: true, metaDescription: true, name: false, moduleFields: true, ...(d.scopes || {}) },
    };
  } else if (preset.mode === 'clone') {
    cmsBulkState.cloneOpts = {
      namePrefix: String(d.namePrefix || ''),
      nameSuffix: String(d.nameSuffix || ''),
      slugPrefix: String(d.slugPrefix || ''),
    };
  } else if (preset.mode === 'create') {
    cmsBulkState.createOpts.templatePath = String(d.templatePath || '');
    cmsBulkState.createOpts.language = String(d.language || 'en');
  } else if (preset.mode === 'modules') {
    cmsBulkState.moduleOpts.fieldPath = String(d.fieldPath || '');
    if (d.newValue !== undefined) cmsBulkState.moduleOpts.newValue = String(d.newValue);
  }
  toast(`Loaded preset "${preset.name}" — review & queue manually`);
  renderCmsBulkView();
}

async function saveCurrentCmsPreset() {
  const mode = cmsBulkState.mode;
  if (mode === 'seo') {
    toast('Switch to Find & Replace, Clone, Create, or Modules to save a reusable recipe');
    return;
  }
  const slug = getActiveCmsClientSlug();
  const name = await hubPrompt(`Name this reusable ${mode} preset (saves settings only, never tokens):`, '', 'Save CMS Preset');
  if (!name || !String(name).trim()) return;
  let data = {};
  if (mode === 'replace') data = JSON.parse(JSON.stringify(cmsBulkState.replaceOpts));
  else if (mode === 'clone') data = JSON.parse(JSON.stringify(cmsBulkState.cloneOpts));
  else if (mode === 'create') data = { templatePath: cmsBulkState.createOpts.templatePath, language: cmsBulkState.createOpts.language };
  else if (mode === 'modules') data = JSON.parse(JSON.stringify(cmsBulkState.moduleOpts));

  if (!assertNoSecrets({ Preset: name, Data: JSON.stringify(data) }, 'CMS preset')) return;
  const presets = ensureCmsPresets();
  presets.unshift({
    id: `preset-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 5)}`,
    name: String(name).trim().slice(0, 80),
    clientSlug: slug || '*',
    mode,
    data,
  });
  persistLocal({ triggerAutoSync: false });
  toast(`Saved preset "${String(name).trim()}"`);
  renderCmsBulkView();
}

function deleteCmsPreset(presetId) {
  const presets = ensureCmsPresets();
  const target = presets.find((p) => p.id === presetId);
  if (!target) return;
  STORE.cmsPresets = presets.filter((p) => p.id !== presetId);
  persistLocal({ triggerAutoSync: false });
  pushUndo(`Delete preset "${target.name}"`, () => {
    ensureCmsPresets().unshift(target);
    persistLocal({ triggerAutoSync: false });
    renderCmsBulkView();
  });
  renderCmsBulkView();
  toast(`Deleted preset "${target.name}"`, { undo: true });
}

function renderCmsPresetBar(slug) {
  const presets = getVisibleCmsPresets(slug);
  return `<div class="cms-preset-bar">
    <div class="d-flex align-items-center gap-2 flex-wrap">
      <span class="cms-preset-label">Saved Presets</span>
      ${presets.map((p) => `<span class="cms-preset-item">
        <button type="button" class="cms-preset-btn" onclick="applyCmsPreset('${esc(p.id)}')" title="Apply ${esc(p.mode)} recipe (never auto-executes)">${esc(p.name)}</button>
        <button type="button" class="cms-preset-del" onclick="deleteCmsPreset('${esc(p.id)}')" aria-label="Delete preset ${esc(p.name)}" title="Delete preset">×</button>
      </span>`).join('')}
    </div>
    <button type="button" class="dv-btn" onclick="saveCurrentCmsPreset()" title="Save current mode fields as a reusable recipe (no tokens stored)">+ Save Preset</button>
  </div>`;
}

// ================================================================
// HARDENED SQLITE CLIENT DOCUMENTS BRIDGE (Revisions & Tamper Check)
// ================================================================

const docsDbState = {
  status: 'pending', // 'pending' | 'ok' | 'warn' | 'error'
  encryptedAtRest: false,
  activeDocs: 0,
  revisions: 0,
  initialSynced: false,
  syncing: false,
  lastError: '',
};

function docsApiHeaders(extra = {}) {
  const h = {
    'X-Requested-With': 'HubSpot-Commands-Center',
    ...extra,
  };
  if (typeof serverLockToken !== 'undefined' && serverLockToken) {
    h['X-Lock-Token'] = serverLockToken;
  }
  return h;
}

async function docsApiFetch(url, opts = {}) {
  const res = await fetch(url, {
    ...opts,
    headers: docsApiHeaders(opts.headers || {}),
  });
  let data = null;
  try { data = await res.json(); } catch {}
  if (!res.ok) {
    throw new Error(data?.error || `SQLite API error (HTTP ${res.status})`);
  }
  return data;
}

function updateDocsDbStateFromStats(stats) {
  if (!stats) return;
  docsDbState.status = stats.ok ? 'ok' : 'error';
  docsDbState.encryptedAtRest = Boolean(stats.encryptedAtRest);
  docsDbState.activeDocs = Number(stats.activeDocs || 0);
  docsDbState.revisions = Number(stats.revisions || 0);
  docsDbState.lastError = '';
}

async function syncClientDocsWithSqlite({ quiet = true } = {}) {
  if (!STORE || docsDbState.syncing) return;
  docsDbState.syncing = true;
  try {
    const localDocs = Array.isArray(STORE.clientDocs) ? STORE.clientDocs : [];
    const res = await docsApiFetch('/api/docs/sync-bulk', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ docs: localDocs }),
    });
    updateDocsDbStateFromStats(res.stats);
    docsDbState.initialSynced = true;
    if (Array.isArray(res.docs) && res.docs.length) {
      STORE.clientDocs = res.docs;
      persistLocal({ triggerAutoSync: false });
    }
    if (!quiet) toast(`SQLite synced (${res.docs?.length || 0} docs protected)`);
    if (currentView === 'docs') renderDocsView();
  } catch (err) {
    docsDbState.status = 'warn';
    docsDbState.initialSynced = true;
    docsDbState.lastError = String(err?.message || 'SQLite unavailable');
    if (!quiet) toast(`SQLite sync warning: ${docsDbState.lastError}`);
  } finally {
    docsDbState.syncing = false;
  }
}

async function pushDocToSqlite(doc, revisionNote = 'Saved') {
  if (!doc || !doc.id) return;
  try {
    const res = await docsApiFetch('/api/docs', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ ...doc, revisionNote }),
    });
    updateDocsDbStateFromStats(res.stats);
    const pill = document.querySelector('.doc-db-pill');
    if (pill) {
      pill.className = `doc-db-pill ${docsDbState.status === 'ok' ? 'is-ok' : 'is-error'}`;
      pill.textContent = docsDbState.encryptedAtRest ? 'SQLite Encrypted' : 'SQLite Protected';
    }
  } catch (err) {
    docsDbState.status = 'warn';
    docsDbState.lastError = String(err?.message || 'Write failed');
    toast(`SQLite save refused: ${docsDbState.lastError}`);
  }
}

async function softDeleteDocInSqlite(id) {
  if (!id) return;
  try {
    const res = await docsApiFetch(`/api/docs/${encodeURIComponent(id)}`, { method: 'DELETE' });
    updateDocsDbStateFromStats(res.stats);
  } catch {}
}

async function restoreDocInSqlite(id) {
  if (!id) return;
  try {
    const res = await docsApiFetch(`/api/docs/${encodeURIComponent(id)}/restore`, { method: 'POST' });
    updateDocsDbStateFromStats(res.stats);
  } catch {}
}

async function verifyDocsSqliteIntegrity() {
  try {
    const res = await docsApiFetch('/api/docs/integrity');
    if (res.ok) {
      docsDbState.status = 'ok';
      docsDbState.encryptedAtRest = Boolean(res.encryptedAtRest);
      showNotice(
        `SQLite integrity check passed: ${res.checkedDocs} document(s) verified with zero tampering.\n\nStorage engine: SQLite (WAL)\nEncryption at rest: ${res.encryptedAtRest ? 'AES-256-GCM active' : 'Optional — set DOCS_DB_ENCRYPTION_KEY in Settings > Secrets for AES-256-GCM encryption at rest.'}`,
        'SQLite Integrity Verified'
      );
    } else {
      docsDbState.status = 'error';
      const list = (res.tamperedDocs || []).map((t) => `• ${t.title}: ${t.reason}`).join('\n');
      showNotice(`SQLite detected integrity issues:\n${list || res.sqliteIntegrity}`, 'Integrity Alert');
    }
    if (currentView === 'docs') renderDocsView();
  } catch (err) {
    docsDbState.status = 'warn';
    showNotice(String(err?.message || 'Could not reach SQLite integrity endpoint.'), 'SQLite Check');
  }
}

function closeDocRevisionsModal() {
  const el = document.getElementById('docRevisionsOverlay');
  if (el) el.remove();
}

async function openDocRevisionsModal(docId) {
  if (!docId) return;
  closeDocRevisionsModal();
  const overlay = document.createElement('div');
  overlay.className = 'overlay open';
  overlay.id = 'docRevisionsOverlay';
  overlay.onclick = (e) => { if (e.target === overlay) closeDocRevisionsModal(); };
  overlay.innerHTML = `<div class="modal">
    <div class="modal-head"><div><div class="modal-id">SQLITE HISTORY</div><div class="modal-title">Document Revisions</div></div><button type="button" class="close-btn" onclick="closeDocRevisionsModal()">×</button></div>
    <div id="docRevBody" class="ov-meta-text" style="padding:12px 0">Loading snapshots from SQLite…</div>
    <div class="modal-actions"><button type="button" class="btn-cancel" onclick="closeDocRevisionsModal()">Close</button></div>
  </div>`;
  document.body.appendChild(overlay);
  try {
    const res = await docsApiFetch(`/api/docs/${encodeURIComponent(docId)}/revisions`);
    const body = document.getElementById('docRevBody');
    if (!body) return;
    const revs = Array.isArray(res.revisions) ? res.revisions : [];
    if (!revs.length) {
      body.innerHTML = `<div class="git-empty-state">No previous snapshots yet. Every save automatically keeps a tamper-checked revision inside SQLite.</div>`;
      return;
    }
    body.innerHTML = `<div class="doc-rev-list">${revs.map((r) => `
      <div class="doc-rev-row">
        <div class="doc-rev-meta">
          <div class="doc-rev-title">${esc(r.title)}</div>
          <div class="ov-meta-text mono">${esc(new Date(r.savedAt).toLocaleString())} · ${esc(r.note)} · #${esc(r.hashShort)}${r.encrypted ? ' · AES-256' : ''}</div>
        </div>
        <button type="button" class="dv-btn" ${r.canDecrypt ? '' : 'disabled'} onclick="restoreDocRevision('${esc(docId)}','${esc(r.revId)}')">Restore</button>
      </div>`).join('')}</div>`;
  } catch (err) {
    const body = document.getElementById('docRevBody');
    if (body) body.textContent = String(err?.message || 'Unable to load revisions.');
  }
}

async function restoreDocRevision(docId, revId) {
  try {
    const res = await docsApiFetch(`/api/docs/${encodeURIComponent(docId)}/revisions/${encodeURIComponent(revId)}/restore`, { method: 'POST' });
    if (res.doc) {
      const idx = (STORE.clientDocs || []).findIndex((d) => d.id === res.doc.id);
      if (idx >= 0) STORE.clientDocs[idx] = res.doc;
      else STORE.clientDocs.unshift(res.doc);
      activeDocId = res.doc.id;
      docDirty = false;
      persistLocal({ triggerAutoSync: false });
      updateDocsDbStateFromStats(res.stats);
      closeDocRevisionsModal();
      renderDocsView();
      toast(`Restored snapshot of "${res.doc.title}"`);
    }
  } catch (err) {
    toast(`Restore failed: ${err?.message || 'Unknown error'}`);
  }
}

// Ensure theme preset, Lite Mode, filters drawer, quick commands bar, sidebar groups, and module state sync immediately on load
try {
  loadSideGroupState();
  applySideGroupState();
  const initSt = loadStyle();
  applyThemeAttributes(initSt.theme, initSt.mode);
  syncThemeControlsUI(initSt.theme, initSt.mode);
  applyLiteModeUI();
  applyToolbarFiltersUI();
  applyQuickCmdBarUI();
} catch {}

