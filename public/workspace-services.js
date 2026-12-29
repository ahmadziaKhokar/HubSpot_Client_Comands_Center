import { initializeApp } from 'https://www.gstatic.com/firebasejs/11.4.0/firebase-app.js';
import {
  getAuth,
  GoogleAuthProvider,
  onAuthStateChanged,
  signInWithPopup,
  signOut,
} from 'https://www.gstatic.com/firebasejs/11.4.0/firebase-auth.js';

export const SCOPES = [
  'https://www.googleapis.com/auth/gmail.readonly',
  'https://www.googleapis.com/auth/spreadsheets',
  'https://www.googleapis.com/auth/calendar',
  'https://www.googleapis.com/auth/calendar.acls',
  'https://www.googleapis.com/auth/calendar.acls.readonly',
  'https://www.googleapis.com/auth/calendar.app.created',
  'https://www.googleapis.com/auth/calendar.calendarlist',
  'https://www.googleapis.com/auth/calendar.calendarlist.readonly',
  'https://www.googleapis.com/auth/calendar.calendars',
  'https://www.googleapis.com/auth/calendar.calendars.readonly',
  'https://www.googleapis.com/auth/calendar.events',
  'https://www.googleapis.com/auth/calendar.events.freebusy',
  'https://www.googleapis.com/auth/calendar.events.owned',
  'https://www.googleapis.com/auth/calendar.events.owned.readonly',
  'https://www.googleapis.com/auth/calendar.events.public.readonly',
  'https://www.googleapis.com/auth/calendar.events.readonly',
  'https://www.googleapis.com/auth/calendar.freebusy',
  'https://www.googleapis.com/auth/calendar.readonly',
  'https://www.googleapis.com/auth/calendar.settings.readonly',
];

const STORE_KEY = 'hubCmdStoreV2';

export const DEFAULT_ROUTINE = [
  'Check Email & Startup AI Briefing',
  'Check Slack / Client Messages',
  'Review Board Priorities & Due Today',
  'Update Client Status & Blockers',
  'Follow Up with Urgent / Blocked Clients',
];

export const DEFAULT_CLI_COMMANDS = [
  {
    id: 'preset-cms-list-root',
    label: 'List HubSpot root',
    category: 'cms',
    commandTemplate: 'hs cms list /',
    description: 'Browse top-level folders and themes in HubSpot Design Manager.',
    clientSlug: '*',
    riskLevel: 'safe',
    useAccountFlag: true,
    order: 0,
    isPreset: true,
    createdAt: '2026-01-01T00:00:00.000Z',
  },
  {
    id: 'preset-cms-list-theme',
    label: 'List theme folder',
    category: 'cms',
    commandTemplate: 'hs cms list {theme}',
    description: 'Inspect files inside this client theme in HubSpot.',
    clientSlug: '*',
    riskLevel: 'safe',
    useAccountFlag: true,
    order: 1,
    isPreset: true,
    createdAt: '2026-01-01T00:00:00.000Z',
  },
  {
    id: 'preset-cms-fetch',
    label: 'Fetch theme',
    category: 'cms',
    commandTemplate: 'hs cms fetch {theme} {theme}',
    description: 'HubSpot -> local. Downloads the theme into your current client folder.',
    clientSlug: '*',
    riskLevel: 'safe',
    useAccountFlag: true,
    order: 2,
    isPreset: true,
    createdAt: '2026-01-01T00:00:00.000Z',
  },
  {
    id: 'preset-cms-fetch-overwrite',
    label: 'Fetch theme (overwrite)',
    category: 'cms',
    commandTemplate: 'hs cms fetch {theme} {theme} --overwrite',
    description: 'HubSpot -> local. Replaces existing local edits with HubSpot copies.',
    clientSlug: '*',
    riskLevel: 'overwrite',
    useAccountFlag: true,
    order: 3,
    isPreset: true,
    createdAt: '2026-01-01T00:00:00.000Z',
  },
  {
    id: 'preset-cms-upload-theme',
    label: 'Upload whole theme',
    category: 'cms',
    commandTemplate: 'hs cms upload {theme} {theme}',
    description: 'Local -> HubSpot. Overwrites matching theme files in Design Manager.',
    clientSlug: '*',
    riskLevel: 'overwrite',
    useAccountFlag: true,
    order: 4,
    isPreset: true,
    createdAt: '2026-01-01T00:00:00.000Z',
  },
  {
    id: 'preset-cms-upload-file',
    label: 'Upload single file',
    category: 'cms',
    commandTemplate: 'hs cms upload {theme}/{file} {theme}/{file}',
    description: 'Local -> HubSpot. Pushes one file from your local folder to HubSpot.',
    clientSlug: '*',
    riskLevel: 'caution',
    useAccountFlag: true,
    order: 5,
    isPreset: true,
    createdAt: '2026-01-01T00:00:00.000Z',
  },
  {
    id: 'preset-cms-watch',
    label: 'Watch & auto-upload',
    category: 'cms',
    commandTemplate: 'hs cms watch {theme} {theme} --initial-upload',
    description: 'Local -> HubSpot. Auto-uploads every save (Ctrl+C to stop).',
    clientSlug: '*',
    riskLevel: 'overwrite',
    useAccountFlag: true,
    order: 6,
    isPreset: true,
    createdAt: '2026-01-01T00:00:00.000Z',
  },
  {
    id: 'preset-acc-link',
    label: 'Link client folder',
    category: 'setup',
    commandTemplate: 'cd {folder} && hs account link',
    description: 'One-time setup binding this local directory to the client HubSpot portal.',
    clientSlug: '*',
    riskLevel: 'safe',
    useAccountFlag: false,
    order: 7,
    isPreset: true,
    createdAt: '2026-01-01T00:00:00.000Z',
  },
  {
    id: 'preset-acc-list',
    label: 'List accounts',
    category: 'setup',
    commandTemplate: 'hs account list',
    description: 'Show all HubSpot accounts saved in ~/.hscli/config.yml.',
    clientSlug: '*',
    riskLevel: 'safe',
    useAccountFlag: false,
    order: 8,
    isPreset: true,
    createdAt: '2026-01-01T00:00:00.000Z',
  },
  {
    id: 'preset-acc-auth',
    label: 'Authenticate account',
    category: 'setup',
    commandTemplate: 'hs account auth',
    description: 'Add a HubSpot account using a Personal Access Key (stored locally).',
    clientSlug: '*',
    riskLevel: 'safe',
    useAccountFlag: false,
    order: 9,
    isPreset: true,
    createdAt: '2026-01-01T00:00:00.000Z',
  },
  {
    id: 'preset-acc-use',
    label: 'Set default account',
    category: 'setup',
    commandTemplate: 'hs account use {account}',
    description: 'Change your global default HubSpot account in ~/.hscli/config.yml.',
    clientSlug: '*',
    riskLevel: 'caution',
    useAccountFlag: false,
    order: 10,
    isPreset: true,
    createdAt: '2026-01-01T00:00:00.000Z',
  },
  {
    id: 'preset-acc-unlink',
    label: 'Unlink client folder',
    category: 'setup',
    commandTemplate: 'cd {folder} && hs account unlink',
    description: 'Remove the directory-to-account link for this client folder.',
    clientSlug: '*',
    riskLevel: 'caution',
    useAccountFlag: false,
    order: 11,
    isPreset: true,
    createdAt: '2026-01-01T00:00:00.000Z',
  },
];

const SHEET_HEADERS = {
  Tasks: ['id', 'title', 'client', 'status', 'priority', 'due', 'blocker', 'notes', 'sourceEmailId', 'created', 'started', 'done'],
  Clients: ['slug', 'phase', 'status', 'portal', 'blockers', 'updated', 'notes', 'hsAccount', 'hsPortalId', 'localFolder', 'themeName', 'defaultFile', 'hsAuthStatus', 'hsFolderLinked', 'hsLastChecked', 'hsCheckNote'],
  EmailRules: ['id', 'type', 'pattern', 'clientSlug', 'label', 'enabled', 'createdAt'],
  EmailSummaries: ['messageId', 'threadId', 'clientSlug', 'fromEmail', 'fromName', 'subject', 'date', 'unread', 'snippet', 'summary', 'urgency', 'actionItems', 'needsReply', 'gmailUrl', 'summarizedAt'],
  DailyChecklists: ['date', 'itemIndex', 'label', 'done', 'completedAt'],
  DailyLogs: ['date', 'doneCount', 'totalCount', 'markdown', 'createdAt'],
  CliCommands: ['id', 'label', 'category', 'commandTemplate', 'description', 'clientSlug', 'riskLevel', 'useAccountFlag', 'order', 'isPreset', 'createdAt'],
};

// ---------------------------------------------------------------- Auth state (token kept ONLY in memory)

let auth = null;
let googleProvider = null;
let isSigningIn = false;
let cachedAccessToken = null;
let currentUser = null;
let authInitialized = false;

export async function initAuth(onSuccess, onSignedOut, onError) {
  try {
    if (!authInitialized) {
      const res = await fetch('/api/auth-config');
      if (!res.ok) {
        const errData = await res.json().catch(() => ({}));
        throw new Error(errData.error || 'Google sign-in is not configured.');
      }
      const cfg = await res.json();
      const app = initializeApp(cfg);
      auth = getAuth(app);
      googleProvider = new GoogleAuthProvider();
      SCOPES.forEach((scope) => googleProvider.addScope(scope));
      googleProvider.setCustomParameters({ prompt: 'select_account' });
      authInitialized = true;
    }

    return onAuthStateChanged(auth, (user) => {
      currentUser = user;
      if (user) {
        if (cachedAccessToken) {
          onSuccess?.(user, cachedAccessToken);
        } else if (!isSigningIn) {
          cachedAccessToken = null;
          onSignedOut?.('session-expired');
        }
      } else {
        cachedAccessToken = null;
        onSignedOut?.('signed-out');
      }
    });
  } catch (err) {
    console.error('Auth init failed:', err);
    onError?.(err.message || 'Unable to initialize Google sign-in.');
    onSignedOut?.('error');
    return () => {};
  }
}

export async function googleSignIn() {
  if (!auth || !googleProvider) {
    throw new Error('Google sign-in is still initializing. Please try again.');
  }
  isSigningIn = true;
  try {
    const result = await signInWithPopup(auth, googleProvider);
    const credential = GoogleAuthProvider.credentialFromResult(result);
    if (!credential?.accessToken) {
      throw new Error('Google did not return an access token. Please allow pop-ups and try again.');
    }
    cachedAccessToken = credential.accessToken;
    currentUser = result.user;
    return { user: result.user, accessToken: cachedAccessToken };
  } finally {
    isSigningIn = false;
  }
}

export async function logout() {
  cachedAccessToken = null;
  currentUser = null;
  if (auth) {
    await signOut(auth);
  }
}

export function clearAccessToken() {
  cachedAccessToken = null;
}

export function getAccessToken() {
  return cachedAccessToken;
}

export function getCurrentUser() {
  return currentUser;
}

// ---------------------------------------------------------------- localStorage Store

export function createEmptyStore() {
  return {
    version: 3,
    tasks: [],
    clients: [],
    emailRules: [],
    emailSummaries: [],
    cliCommands: DEFAULT_CLI_COMMANDS.map((c) => ({ ...c })),
    globalBriefing: {
      text: '',
      topPriorities: [],
      generatedAt: null,
    },
    dailyChecklists: {},
    routine: DEFAULT_ROUTINE.slice(),
    dailyLogs: [],
    activityFeed: [],
    trash: [],
    archive: [],
    clientDocs: [],
    clientAssets: [],
    tools: [],
    aiRuns: [],
    activeTimer: null,
    settings: {
      spreadsheetId: '',
      spreadsheetTitle: '',
      spreadsheetUrl: '',
      autoSyncSheet: false,
      syncWindowDays: 7,
      maxEmailsPerSync: 50,
      autoSummarize: true,
      scanAllRecent: true,
      emailSyncInterval: 'manual',
      cliIncludeAccountFlag: false,
      taskAlertsEnabled: true,
      desktopAlerts: false,
      emailSoundEnabled: false,
      seenEmailIds: [],
      emailBaselineSet: false,
      lastEmailSyncAt: null,
      lastSheetSyncAt: null,
    },
  };
}

function normalizeClientRecord(c) {
  return {
    slug: String(c?.slug || '').trim().toLowerCase(),
    phase: String(c?.phase || 'initial-setup'),
    status: String(c?.status || 'todo'),
    portal: String(c?.portal || 'unknown'),
    blockers: Number.parseInt(String(c?.blockers || '0'), 10) || 0,
    updated: String(c?.updated || new Date().toISOString().slice(0, 10)),
    notes: String(c?.notes || ''),
    hsAccount: String(c?.hsAccount || ''),
    hsPortalId: String(c?.hsPortalId || ''),
    localFolder: String(c?.localFolder || ''),
    themeName: String(c?.themeName || ''),
    defaultFile: String(c?.defaultFile || ''),
    hsAuthStatus: ['unchecked', 'connected', 'needs_auth', 'error'].includes(c?.hsAuthStatus) ? c.hsAuthStatus : 'unchecked',
    hsFolderLinked: Boolean(c?.hsFolderLinked),
    hsLastChecked: String(c?.hsLastChecked || ''),
    hsCheckNote: String(c?.hsCheckNote || ''),
    quickActions: Array.isArray(c?.quickActions)
      ? c.quickActions.filter((q) => q && typeof q === 'object' && q.label && q.url)
      : [],
  };
}

export function loadStore() {
  const base = createEmptyStore();
  try {
    const raw = localStorage.getItem(STORE_KEY);
    if (!raw) return base;
    const parsed = JSON.parse(raw);
    if (!parsed || typeof parsed !== 'object') return base;
    const settings = { ...base.settings, ...(parsed.settings || {}) };
    // Migrate away from legacy 1-minute auto-polling to manual default
    if (!['manual', 'startup', '15', '30', '60', '240'].includes(String(settings.emailSyncInterval || ''))) {
      settings.emailSyncInterval = 'manual';
    }
    const cliCommands = Array.isArray(parsed.cliCommands)
      ? parsed.cliCommands
      : DEFAULT_CLI_COMMANDS.map((c) => ({ ...c }));
    return {
      ...base,
      ...parsed,
      tasks: Array.isArray(parsed.tasks) ? parsed.tasks : [],
      clients: Array.isArray(parsed.clients) ? parsed.clients.map(normalizeClientRecord).filter((c) => c.slug) : [],
      emailRules: Array.isArray(parsed.emailRules) ? parsed.emailRules : [],
      emailSummaries: Array.isArray(parsed.emailSummaries) ? parsed.emailSummaries : [],
      cliCommands,
      globalBriefing: { ...base.globalBriefing, ...(parsed.globalBriefing || {}) },
      dailyChecklists: parsed.dailyChecklists && typeof parsed.dailyChecklists === 'object' ? parsed.dailyChecklists : {},
      routine: Array.isArray(parsed.routine) && parsed.routine.length > 0 ? parsed.routine : DEFAULT_ROUTINE.slice(),
      dailyLogs: Array.isArray(parsed.dailyLogs) ? parsed.dailyLogs : [],
      activityFeed: Array.isArray(parsed.activityFeed) ? parsed.activityFeed : [],
      trash: Array.isArray(parsed.trash) ? parsed.trash : [],
      archive: Array.isArray(parsed.archive) ? parsed.archive : [],
      clientDocs: Array.isArray(parsed.clientDocs) ? parsed.clientDocs : [],
      clientAssets: Array.isArray(parsed.clientAssets) ? parsed.clientAssets : [],
      tools: Array.isArray(parsed.tools) ? parsed.tools : [],
      aiRuns: Array.isArray(parsed.aiRuns) ? parsed.aiRuns.slice(0, 25) : [],
      activeTimer: parsed.activeTimer && typeof parsed.activeTimer === 'object' && parsed.activeTimer.taskId ? parsed.activeTimer : null,
      settings,
    };
  } catch (e) {
    console.warn('Could not parse localStorage store, resetting:', e);
    return base;
  }
}

export function saveStore(store) {
  try {
    localStorage.setItem(STORE_KEY, JSON.stringify(store));
    return true;
  } catch (e) {
    console.error('Failed to save to localStorage:', e);
    return false;
  }
}

// ---------------------------------------------------------------- Rule matcher (deterministic)

export function matchRuleForEmail(fromEmail, rules) {
  const email = String(fromEmail || '').trim().toLowerCase();
  if (!email) return null;
  const enabled = (Array.isArray(rules) ? rules : []).filter((r) => r && r.enabled !== false && r.pattern);

  const exact = enabled.find(
    (r) => String(r.type || '').toLowerCase() === 'email' && String(r.pattern || '').trim().toLowerCase() === email
  );
  if (exact) return exact;

  const atIdx = email.lastIndexOf('@');
  if (atIdx !== -1) {
    const domain = email.slice(atIdx + 1);
    const domainMatch = enabled.find((r) => {
      if (String(r.type || '').toLowerCase() !== 'domain') return false;
      const pat = String(r.pattern || '').trim().toLowerCase().replace(/^@+/, '');
      return pat && (domain === pat || domain.endsWith(`.${pat}`));
    });
    if (domainMatch) return domainMatch;
  }
  return null;
}

// ---------------------------------------------------------------- Backend proxy calls

async function apiCall(path, options = {}, requiresGoogleToken = false) {
  const headers = { 'Content-Type': 'application/json', ...(options.headers || {}) };
  if (requiresGoogleToken) {
    if (!cachedAccessToken) {
      const err = new Error('Please sign in with Google again to continue.');
      err.status = 401;
      throw err;
    }
    headers.Authorization = `Bearer ${cachedAccessToken}`;
  }
  const res = await fetch(path, { ...options, headers });
  const data = await res.json().catch(() => ({}));
  if (!res.ok) {
    const err = new Error(data.error || `Request failed (${res.status})`);
    err.status = res.status;
    err.code = data.code || null;
    throw err;
  }
  return data;
}

export function fetchDefaults() {
  return apiCall('/api/defaults', { method: 'GET' }, false);
}

export function fetchClientTemplate() {
  return apiCall('/api/client-template', { method: 'GET' }, false);
}

export function syncGmailMessages({ rules, lookbackDays, maxResults, scanAllRecent }) {
  return apiCall(
    '/api/gmail/sync',
    {
      method: 'POST',
      body: JSON.stringify({ rules, lookbackDays, maxResults, scanAllRecent }),
    },
    true
  );
}

export function summarizeNewEmails({ messages, existingBriefingInput }) {
  return apiCall(
    '/api/gmail/summarize',
    {
      method: 'POST',
      body: JSON.stringify({ messages, existingBriefingInput }),
    },
    false
  );
}

export function refreshStartupBriefing({ summaries }) {
  return apiCall(
    '/api/gmail/briefing',
    {
      method: 'POST',
      body: JSON.stringify({ summaries }),
    },
    false
  );
}

export function sheetsCreate(title) {
  return apiCall('/api/sheets/create', { method: 'POST', body: JSON.stringify({ title }) }, true);
}

export function sheetsMetadata(spreadsheetId) {
  return apiCall('/api/sheets/metadata', { method: 'POST', body: JSON.stringify({ spreadsheetId }) }, true);
}

export function sheetsPush(spreadsheetId, store) {
  const data = {
    tasks: store.tasks,
    clients: store.clients,
    emailRules: store.emailRules,
    emailSummaries: store.emailSummaries,
    dailyChecklists: store.dailyChecklists,
    dailyLogs: store.dailyLogs,
    cliCommands: store.cliCommands,
  };
  return apiCall('/api/sheets/push', { method: 'POST', body: JSON.stringify({ spreadsheetId, data }) }, true);
}

export function sheetsPull(spreadsheetId) {
  return apiCall('/api/sheets/pull', { method: 'POST', body: JSON.stringify({ spreadsheetId }) }, true);
}

// ---------------------------------------------------------------- Google Calendar proxy calls

export function listCalendars() {
  return apiCall('/api/calendar/calendars', { method: 'GET' }, true);
}

export function fetchCalendarEvents({ calendarId = 'primary', timeMin, timeMax, maxResults = 150 }) {
  return apiCall(
    '/api/calendar/events',
    { method: 'POST', body: JSON.stringify({ calendarId, timeMin, timeMax, maxResults }) },
    true
  );
}

export function createCalendarEvent(payload) {
  return apiCall(
    '/api/calendar/events/create',
    { method: 'POST', body: JSON.stringify(payload) },
    true
  );
}

export function updateCalendarEvent(payload) {
  return apiCall(
    '/api/calendar/events/update',
    { method: 'POST', body: JSON.stringify(payload) },
    true
  );
}

export function deleteCalendarEvent({ calendarId = 'primary', eventId }) {
  return apiCall(
    '/api/calendar/events/delete',
    { method: 'POST', body: JSON.stringify({ calendarId, eventId }) },
    true
  );
}

// ---------------------------------------------------------------- Excel (.xlsx) Import / Export via SheetJS

function cellStr(v) {
  if (v === null || v === undefined) return '';
  if (Array.isArray(v)) return JSON.stringify(v);
  if (typeof v === 'boolean') return v ? 'true' : 'false';
  return String(v);
}

function parseBool(v) {
  const s = String(v ?? '').trim().toLowerCase();
  return s === 'true' || s === '1' || s === 'yes';
}

function parseArr(v) {
  if (Array.isArray(v)) return v;
  const s = String(v ?? '').trim();
  if (!s) return [];
  try {
    const p = JSON.parse(s);
    return Array.isArray(p) ? p : [s];
  } catch {
    return s.split(/\n|;/).map((x) => x.trim()).filter(Boolean);
  }
}

export function exportExcelWorkbook(store) {
  const XLSX = window.XLSX;
  if (!XLSX) {
    throw new Error('Excel library is still loading. Please try again.');
  }
  const wb = XLSX.utils.book_new();

  const addTab = (name, rows) => {
    const ws = XLSX.utils.aoa_to_sheet(rows);
    XLSX.utils.book_append_sheet(wb, ws, name);
  };

  addTab('Tasks', [
    SHEET_HEADERS.Tasks,
    ...(store.tasks || []).map((t) => SHEET_HEADERS.Tasks.map((k) => cellStr(t?.[k]))),
  ]);
  addTab('Clients', [
    SHEET_HEADERS.Clients,
    ...(store.clients || []).map((c) => SHEET_HEADERS.Clients.map((k) => cellStr(c?.[k]))),
  ]);
  addTab('EmailRules', [
    SHEET_HEADERS.EmailRules,
    ...(store.emailRules || []).map((r) => SHEET_HEADERS.EmailRules.map((k) => cellStr(r?.[k]))),
  ]);
  addTab('EmailSummaries', [
    SHEET_HEADERS.EmailSummaries,
    ...(store.emailSummaries || []).map((m) => SHEET_HEADERS.EmailSummaries.map((k) => cellStr(m?.[k]))),
  ]);

  const checklistRows = [];
  for (const [date, obj] of Object.entries(store.dailyChecklists || {})) {
    if (!obj || typeof obj !== 'object') continue;
    for (const [key, val] of Object.entries(obj)) {
      const m = key.match(/^check_(\d+)$/);
      checklistRows.push([date, m ? m[1] : key, cellStr(val?.label), cellStr(Boolean(val?.done)), cellStr(val?.time)]);
    }
  }
  addTab('DailyChecklists', [SHEET_HEADERS.DailyChecklists, ...checklistRows]);
  addTab('DailyLogs', [
    SHEET_HEADERS.DailyLogs,
    ...(store.dailyLogs || []).map((l) => SHEET_HEADERS.DailyLogs.map((k) => cellStr(l?.[k]))),
  ]);
  addTab('CliCommands', [
    SHEET_HEADERS.CliCommands,
    ...(store.cliCommands || []).map((cmd) => SHEET_HEADERS.CliCommands.map((k) => cellStr(cmd?.[k]))),
  ]);

  const stamp = new Date().toISOString().slice(0, 10);
  XLSX.writeFile(wb, `hubspot-command-center-${stamp}.xlsx`);
}

export async function parseExcelFile(file) {
  const XLSX = window.XLSX;
  if (!XLSX) {
    throw new Error('Excel library is still loading. Please try again.');
  }
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: 'array' });
  const sheetNames = wb.SheetNames || [];

  const readObjects = (tabName) => {
    const matched = sheetNames.find((n) => n.toLowerCase() === tabName.toLowerCase());
    if (!matched) return null;
    const ws = wb.Sheets[matched];
    return XLSX.utils.sheet_to_json(ws, { defval: '' });
  };

  const data = {};
  const counts = {};

  const taskRows = readObjects('Tasks');
  if (taskRows) {
    data.tasks = taskRows
      .filter((r) => String(r.id || r.title || '').trim())
      .map((r) => ({
        id: String(r.id || `t-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 5)}`),
        title: String(r.title || 'Untitled Task'),
        client: String(r.client || 'hubbase'),
        status: String(r.status || 'queue'),
        priority: String(r.priority || 'normal'),
        due: String(r.due || ''),
        blocker: r.blocker ? String(r.blocker) : null,
        notes: String(r.notes || ''),
        sourceEmailId: r.sourceEmailId ? String(r.sourceEmailId) : null,
        created: String(r.created || new Date().toISOString()),
        started: r.started ? String(r.started) : null,
        done: r.done ? String(r.done) : null,
      }));
    counts.tasks = data.tasks.length;
  }

  const clientRows = readObjects('Clients');
  if (clientRows) {
    data.clients = clientRows
      .filter((r) => String(r.slug || '').trim())
      .map((r) => ({
        slug: String(r.slug).trim().toLowerCase(),
        phase: String(r.phase || 'initial-setup'),
        status: String(r.status || 'todo'),
        portal: String(r.portal || 'unknown'),
        blockers: Number.parseInt(String(r.blockers || '0'), 10) || 0,
        updated: String(r.updated || new Date().toISOString().slice(0, 10)),
        notes: String(r.notes || ''),
        hsAccount: String(r.hsAccount || ''),
        hsPortalId: String(r.hsPortalId || ''),
        localFolder: String(r.localFolder || ''),
        themeName: String(r.themeName || ''),
        defaultFile: String(r.defaultFile || ''),
        hsAuthStatus: ['unchecked', 'connected', 'needs_auth', 'error'].includes(String(r.hsAuthStatus)) ? String(r.hsAuthStatus) : 'unchecked',
        hsFolderLinked: parseBool(r.hsFolderLinked),
        hsLastChecked: String(r.hsLastChecked || ''),
        hsCheckNote: String(r.hsCheckNote || ''),
      }));
    counts.clients = data.clients.length;
  }

  const ruleRows = readObjects('EmailRules');
  if (ruleRows) {
    data.emailRules = ruleRows
      .filter((r) => String(r.pattern || '').trim())
      .map((r) => ({
        id: String(r.id || `r-${Math.random().toString(36).slice(2, 9)}`),
        type: String(r.type || '').toLowerCase() === 'domain' ? 'domain' : 'email',
        pattern: String(r.pattern).trim().toLowerCase(),
        clientSlug: String(r.clientSlug || 'unassigned').trim(),
        label: String(r.label || ''),
        enabled: r.enabled === '' ? true : parseBool(r.enabled),
        createdAt: String(r.createdAt || new Date().toISOString()),
      }));
    counts.emailRules = data.emailRules.length;
  }

  const sumRows = readObjects('EmailSummaries');
  if (sumRows) {
    data.emailSummaries = sumRows
      .filter((r) => String(r.messageId || '').trim())
      .map((r) => ({
        messageId: String(r.messageId),
        threadId: String(r.threadId || r.messageId),
        clientSlug: String(r.clientSlug || 'unassigned'),
        fromEmail: String(r.fromEmail || ''),
        fromName: String(r.fromName || ''),
        subject: String(r.subject || '(No subject)'),
        date: String(r.date || ''),
        unread: parseBool(r.unread),
        snippet: String(r.snippet || ''),
        summary: String(r.summary || ''),
        urgency: ['high', 'normal', 'low'].includes(String(r.urgency)) ? String(r.urgency) : 'normal',
        actionItems: parseArr(r.actionItems),
        needsReply: parseBool(r.needsReply),
        gmailUrl: String(r.gmailUrl || `https://mail.google.com/mail/u/0/#inbox/${r.messageId}`),
        summarizedAt: String(r.summarizedAt || ''),
      }));
    counts.emailSummaries = data.emailSummaries.length;
  }

  const checkRows = readObjects('DailyChecklists');
  if (checkRows) {
    const map = {};
    for (const r of checkRows) {
      const date = String(r.date || '').trim();
      const idx = String(r.itemIndex || '').trim();
      if (!date || !idx) continue;
      if (!map[date]) map[date] = {};
      map[date][`check_${idx}`] = {
        label: String(r.label || ''),
        done: parseBool(r.done),
        time: r.completedAt ? String(r.completedAt) : null,
      };
    }
    data.dailyChecklists = map;
    counts.dailyChecklists = checkRows.length;
  }

  const logRows = readObjects('DailyLogs');
  if (logRows) {
    data.dailyLogs = logRows
      .filter((r) => String(r.date || '').trim() && String(r.markdown || '').trim())
      .map((r) => ({
        date: String(r.date),
        doneCount: Number.parseInt(String(r.doneCount || '0'), 10) || 0,
        totalCount: Number.parseInt(String(r.totalCount || '0'), 10) || 0,
        markdown: String(r.markdown),
        createdAt: String(r.createdAt || new Date().toISOString()),
      }));
    counts.dailyLogs = data.dailyLogs.length;
  }

  const cliRows = readObjects('CliCommands');
  if (cliRows) {
    data.cliCommands = cliRows
      .filter((r) => String(r.label || '').trim() && String(r.commandTemplate || '').trim())
      .map((r, idx) => ({
        id: String(r.id || `cmd-${idx}-${Math.random().toString(36).slice(2, 6)}`),
        label: String(r.label).trim(),
        category: ['setup', 'cms', 'custom'].includes(String(r.category)) ? String(r.category) : 'custom',
        commandTemplate: String(r.commandTemplate).trim(),
        description: String(r.description || ''),
        clientSlug: String(r.clientSlug || '*').trim() || '*',
        riskLevel: ['safe', 'caution', 'overwrite'].includes(String(r.riskLevel)) ? String(r.riskLevel) : 'safe',
        useAccountFlag: r.useAccountFlag === '' ? true : parseBool(r.useAccountFlag),
        order: Number.parseInt(String(r.order || idx), 10) || idx,
        isPreset: parseBool(r.isPreset),
        createdAt: String(r.createdAt || new Date().toISOString()),
      }));
    counts.cliCommands = data.cliCommands.length;
  }

  return { data, counts, sheetNames };
}

window.HubServices = {
  SCOPES,
  DEFAULT_ROUTINE,
  DEFAULT_CLI_COMMANDS,
  initAuth,
  googleSignIn,
  logout,
  clearAccessToken,
  getAccessToken,
  getCurrentUser,
  loadStore,
  saveStore,
  matchRuleForEmail,
  fetchDefaults,
  fetchClientTemplate,
  syncGmailMessages,
  summarizeNewEmails,
  refreshStartupBriefing,
  sheetsCreate,
  sheetsMetadata,
  sheetsPush,
  sheetsPull,
  listCalendars,
  fetchCalendarEvents,
  createCalendarEvent,
  updateCalendarEvent,
  deleteCalendarEvent,
  exportExcelWorkbook,
  parseExcelFile,
};

window.dispatchEvent(new CustomEvent('hub-services-ready'));
