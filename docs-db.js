/**
 * Hardened SQLite Storage for Client Documents (Node.js built-in node:sqlite).
 * - Parameterized prepared statements only (zero SQL concatenation)
 * - Path confined strictly to ./data/client_docs.sqlite (mode 0o600 / dir 0o700)
 * - WAL journaling + foreign keys + busy timeout
 * - Server-side HTML sanitization & Secret Guard scan before every write
 * - SHA-256 integrity checksum per document & revision (tamper detection)
 * - Optional AES-256-GCM encryption at rest via process.env.DOCS_DB_ENCRYPTION_KEY
 * - Automatic revision history (last 30 snapshots per doc) + soft delete/restore
 */
import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import { DatabaseSync } from 'node:sqlite';

const ID_RE = /^[a-zA-Z0-9_-]{3,80}$/;
const SLUG_RE = /^[a-zA-Z0-9_-]{1,64}$/;
const ALLOWED_CATEGORIES = new Set(['doc', 'update', 'notes', 'proposal', 'audit', 'sop', 'brief', 'spec', 'report', 'meeting']);
const ALLOWED_STATUSES = new Set(['draft', 'published', 'archived']);
const MAX_TITLE_LEN = 200;
const MAX_CONTENT_LEN = 500_000;
const MAX_REVISIONS_PER_DOC = 30;

const SERVER_SECRET_RULES = [
  { label: 'Private Key Block', re: /-----BEGIN [A-Z0-9 ]*PRIVATE KEY-----/i },
  { label: 'HubSpot Token', re: /\bpat-(?:na\d|eu\d|ap\d|na1|eu1|us1)-[a-z0-9]{8,}-[a-z0-9-]{8,}\b/i },
  { label: 'Google API Key', re: /\bAIza[0-9A-Za-z_-]{30,}\b/ },
  { label: 'API Secret Key (sk-...)', re: /\bsk-(?:proj-|ant-|live-|test-)?[A-Za-z0-9_-]{20,}\b/ },
  { label: 'GitHub Access Token', re: /\b(?:gh[pousr]_[A-Za-z0-9]{20,}|github_pat_[A-Za-z0-9_]{20,})\b/ },
  { label: 'Slack Access Token', re: /\bxox[baprs]-[A-Za-z0-9-]{16,}\b/ },
  { label: 'Stripe Secret Key', re: /\b(?:sk|rk)_(?:live|test)_[A-Za-z0-9]{16,}\b/ },
  { label: 'AWS Access Key ID', re: /\bAKIA[0-9A-Z]{16}\b/ },
  { label: 'JWT Bearer Token', re: /\beyJ[A-Za-z0-9_-]{12,}\.eyJ[A-Za-z0-9_-]{12,}\.[A-Za-z0-9_-]{12,}\b/ },
];

export function detectServerSecret(text) {
  const s = String(text || '');
  if (!s) return null;
  for (const rule of SERVER_SECRET_RULES) {
    if (rule.re.test(s)) return rule.label;
  }
  return null;
}

/**
 * Strip dangerous tags, event handlers, and unsafe URL protocols on the server.
 */
export function sanitizeServerDocHtml(raw) {
  let html = String(raw || '');
  if (html.length > MAX_CONTENT_LEN) html = html.slice(0, MAX_CONTENT_LEN);
  // Remove dangerous container elements completely
  html = html.replace(/<(script|style|iframe|object|embed|svg|math|form|textarea|select|button|meta|link|base)\b[^>]*>[\s\S]*?<\/\1>/gi, '');
  html = html.replace(/<(script|style|iframe|object|embed|svg|math|form|textarea|select|button|meta|link|base)\b[^>]*\/?>/gi, '');
  // Remove inline event handlers (on*=)
  html = html.replace(/\s+on[a-z]+\s*=\s*(?:"[^"]*"|'[^']*'|[^\s>]+)/gi, '');
  // Neutralize unsafe href/src schemes (javascript:, vbscript:, data:)
  html = html.replace(/\s+(href|src|formaction|xlink:href)\s*=\s*(["']?)\s*(?:javascript|vbscript|data):[^"'>\s]*\2/gi, '');
  // Remove srcdoc attributes
  html = html.replace(/\s+srcdoc\s*=\s*(?:"[^"]*"|'[^']*'|[^\s>]+)/gi, '');
  // Strip style attributes containing expression/url(javascript:)
  html = html.replace(/\s+style\s*=\s*(["'])[^"']*(?:expression|javascript:|vbscript:|behavior:)[^"']*\1/gi, '');
  return html;
}

function sha256(str) {
  return crypto.createHash('sha256').update(String(str || ''), 'utf8').digest('hex');
}

function deriveEncryptionKey() {
  const raw = String(process.env.DOCS_DB_ENCRYPTION_KEY || '').trim();
  if (!raw) return null;
  return crypto.createHash('sha256').update(raw, 'utf8').digest();
}

function encryptText(plain, key) {
  if (!key) return { payload: String(plain || ''), encrypted: 0 };
  const iv = crypto.randomBytes(12);
  const cipher = crypto.createCipheriv('aes-256-gcm', key, iv);
  const enc = Buffer.concat([cipher.update(String(plain || ''), 'utf8'), cipher.final()]);
  const tag = cipher.getAuthTag();
  return {
    payload: `enc:v1:${iv.toString('hex')}:${tag.toString('hex')}:${enc.toString('hex')}`,
    encrypted: 1,
  };
}

function decryptText(stored, encryptedFlag, key) {
  const s = String(stored || '');
  if (!encryptedFlag && !s.startsWith('enc:v1:')) return { text: s, ok: true };
  if (!key) return { text: '', ok: false, error: 'Encryption key missing' };
  const parts = s.split(':');
  if (parts.length !== 5 || parts[0] !== 'enc' || parts[1] !== 'v1') {
    return { text: '', ok: false, error: 'Corrupted ciphertext format' };
  }
  try {
    const iv = Buffer.from(parts[2], 'hex');
    const tag = Buffer.from(parts[3], 'hex');
    const data = Buffer.from(parts[4], 'hex');
    const decipher = crypto.createDecipheriv('aes-256-gcm', key, iv);
    decipher.setAuthTag(tag);
    const out = Buffer.concat([decipher.update(data), decipher.final()]).toString('utf8');
    return { text: out, ok: true };
  } catch {
    return { text: '', ok: false, error: 'Decryption failed (wrong key or tampered data)' };
  }
}

export function createDocsDb(baseDir) {
  const dataDir = path.resolve(baseDir, 'data');
  fs.mkdirSync(dataDir, { recursive: true, mode: 0o700 });
  const dbPath = path.resolve(dataDir, 'client_docs.sqlite');
  if (!dbPath.startsWith(dataDir + path.sep)) {
    throw new Error('SQLite path escaped allowed data directory.');
  }

  const db = new DatabaseSync(dbPath);
  db.exec('PRAGMA journal_mode = WAL;');
  db.exec('PRAGMA foreign_keys = ON;');
  db.exec('PRAGMA busy_timeout = 5000;');

  db.exec(`
    CREATE TABLE IF NOT EXISTS client_docs (
      id TEXT PRIMARY KEY,
      client_slug TEXT NOT NULL,
      title TEXT NOT NULL,
      category TEXT NOT NULL DEFAULT 'doc',
      status TEXT NOT NULL DEFAULT 'draft',
      pinned INTEGER NOT NULL DEFAULT 0,
      content_html TEXT NOT NULL DEFAULT '',
      encrypted INTEGER NOT NULL DEFAULT 0,
      sha256_hash TEXT NOT NULL,
      is_demo INTEGER NOT NULL DEFAULT 0,
      deleted_at TEXT DEFAULT NULL,
      created_at TEXT NOT NULL,
      updated_at TEXT NOT NULL
    );

    CREATE INDEX IF NOT EXISTS idx_client_docs_slug ON client_docs (client_slug, deleted_at, updated_at DESC);

    CREATE TABLE IF NOT EXISTS client_doc_revisions (
      rev_id TEXT PRIMARY KEY,
      doc_id TEXT NOT NULL,
      title TEXT NOT NULL,
      content_html TEXT NOT NULL,
      encrypted INTEGER NOT NULL DEFAULT 0,
      sha256_hash TEXT NOT NULL,
      saved_at TEXT NOT NULL,
      note TEXT NOT NULL DEFAULT 'Auto-snapshot',
      FOREIGN KEY (doc_id) REFERENCES client_docs (id) ON DELETE CASCADE
    );

    CREATE INDEX IF NOT EXISTS idx_doc_revs_doc ON client_doc_revisions (doc_id, saved_at DESC);
  `);

  try { fs.chmodSync(dbPath, 0o600); } catch {}

  const stmts = {
    listAll: db.prepare('SELECT * FROM client_docs WHERE deleted_at IS NULL ORDER BY pinned DESC, updated_at DESC'),
    listAllWithDeleted: db.prepare('SELECT * FROM client_docs ORDER BY pinned DESC, updated_at DESC'),
    listByClient: db.prepare('SELECT * FROM client_docs WHERE client_slug = ? AND deleted_at IS NULL ORDER BY pinned DESC, updated_at DESC'),
    listByClientWithDeleted: db.prepare('SELECT * FROM client_docs WHERE client_slug = ? ORDER BY pinned DESC, updated_at DESC'),
    getById: db.prepare('SELECT * FROM client_docs WHERE id = ?'),
    insertDoc: db.prepare(`
      INSERT INTO client_docs (id, client_slug, title, category, status, pinned, content_html, encrypted, sha256_hash, is_demo, deleted_at, created_at, updated_at)
      VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, NULL, ?, ?)
    `),
    updateDoc: db.prepare(`
      UPDATE client_docs
      SET client_slug = ?, title = ?, category = ?, status = ?, pinned = ?, content_html = ?, encrypted = ?, sha256_hash = ?, is_demo = ?, deleted_at = NULL, updated_at = ?
      WHERE id = ?
    `),
    softDelete: db.prepare('UPDATE client_docs SET deleted_at = ?, updated_at = ? WHERE id = ?'),
    restoreDoc: db.prepare('UPDATE client_docs SET deleted_at = NULL, updated_at = ? WHERE id = ?'),
    hardDelete: db.prepare('DELETE FROM client_docs WHERE id = ?'),
    insertRev: db.prepare(`
      INSERT INTO client_doc_revisions (rev_id, doc_id, title, content_html, encrypted, sha256_hash, saved_at, note)
      VALUES (?, ?, ?, ?, ?, ?, ?, ?)
    `),
    listRevs: db.prepare('SELECT rev_id, doc_id, title, encrypted, sha256_hash, saved_at, note FROM client_doc_revisions WHERE doc_id = ? ORDER BY saved_at DESC LIMIT ?'),
    getRev: db.prepare('SELECT * FROM client_doc_revisions WHERE rev_id = ? AND doc_id = ?'),
    pruneRevs: db.prepare(`
      DELETE FROM client_doc_revisions
      WHERE doc_id = ? AND rev_id NOT IN (
        SELECT rev_id FROM client_doc_revisions WHERE doc_id = ? ORDER BY saved_at DESC LIMIT ?
      )
    `),
    countActive: db.prepare('SELECT COUNT(*) AS cnt FROM client_docs WHERE deleted_at IS NULL'),
    countDeleted: db.prepare('SELECT COUNT(*) AS cnt FROM client_docs WHERE deleted_at IS NOT NULL'),
    countRevs: db.prepare('SELECT COUNT(*) AS cnt FROM client_doc_revisions'),
    integrityCheck: db.prepare('PRAGMA integrity_check'),
  };

  function validateInput(raw, existingId = null) {
    const id = String(existingId || raw?.id || '').trim() || `doc-${Date.now().toString(36)}-${crypto.randomBytes(3).toString('hex')}`;
    if (!ID_RE.test(id)) {
      return { ok: false, error: 'Invalid document ID format.' };
    }
    const clientSlug = String(raw?.clientSlug || raw?.client_slug || 'general').trim().slice(0, 64);
    if (!SLUG_RE.test(clientSlug)) {
      return { ok: false, error: 'Invalid client slug format.' };
    }
    const title = String(raw?.title || 'Untitled Document').trim().slice(0, MAX_TITLE_LEN) || 'Untitled Document';
    const rawCat = String(raw?.category || 'doc').trim().toLowerCase();
    const category = ALLOWED_CATEGORIES.has(rawCat) ? rawCat : 'doc';
    const rawStatus = String(raw?.status || 'draft').trim().toLowerCase();
    const status = ALLOWED_STATUSES.has(rawStatus) ? rawStatus : 'draft';
    const pinned = raw?.pinned ? 1 : 0;
    const isDemo = raw?.isDemo || raw?.is_demo ? 1 : 0;
    const contentHtml = sanitizeServerDocHtml(raw?.contentHtml ?? raw?.content_html ?? '');

    const titleSecret = detectServerSecret(title);
    if (titleSecret) return { ok: false, error: `Secret Guard blocked write: ${titleSecret} detected in title.` };
    const bodySecret = detectServerSecret(contentHtml.replace(/<[^>]+>/g, ' '));
    if (bodySecret) return { ok: false, error: `Secret Guard blocked write: ${bodySecret} detected in document body.` };

    const now = new Date().toISOString();
    const createdAt = (typeof raw?.createdAt === 'string' && !Number.isNaN(Date.parse(raw.createdAt))) ? raw.createdAt : now;
    const updatedAt = (typeof raw?.updatedAt === 'string' && !Number.isNaN(Date.parse(raw.updatedAt))) ? raw.updatedAt : now;
    return {
      ok: true,
      doc: { id, clientSlug, title, category, status, pinned, contentHtml, isDemo, createdAt, updatedAt },
    };
  }

  function rowToApi(row) {
    if (!row) return null;
    const key = deriveEncryptionKey();
    const dec = decryptText(row.content_html, Boolean(row.encrypted), key);
    const computedHash = dec.ok ? sha256(`${row.title}\n${dec.text}`) : '';
    const integrityOk = dec.ok && computedHash === row.sha256_hash;
    return {
      id: row.id,
      clientSlug: row.client_slug,
      title: row.title,
      category: row.category,
      status: row.status,
      pinned: Boolean(row.pinned),
      contentHtml: dec.ok ? dec.text : '',
      encrypted: Boolean(row.encrypted),
      integrityOk,
      integrityError: dec.ok ? (integrityOk ? null : 'Checksum mismatch — possible external tampering') : dec.error,
      isDemo: Boolean(row.is_demo),
      deletedAt: row.deleted_at || null,
      createdAt: row.created_at,
      updatedAt: row.updated_at,
    };
  }

  function saveRevision(existingRow, note = 'Auto-snapshot') {
    if (!existingRow) return;
    const revId = `rev-${Date.now().toString(36)}-${crypto.randomBytes(3).toString('hex')}`;
    stmts.insertRev.run(
      revId,
      existingRow.id,
      existingRow.title,
      existingRow.content_html,
      existingRow.encrypted,
      existingRow.sha256_hash,
      new Date().toISOString(),
      String(note || 'Auto-snapshot').slice(0, 120)
    );
    stmts.pruneRevs.run(existingRow.id, existingRow.id, MAX_REVISIONS_PER_DOC);
  }

  return {
    getStats() {
      const active = Number(stmts.countActive.get()?.cnt || 0);
      const deleted = Number(stmts.countDeleted.get()?.cnt || 0);
      const revisions = Number(stmts.countRevs.get()?.cnt || 0);
      const encEnabled = Boolean(deriveEncryptionKey());
      const pragmaRow = stmts.integrityCheck.get();
      const sqliteOk = String(pragmaRow?.integrity_check || '').toLowerCase() === 'ok';
      return {
        ok: sqliteOk,
        engine: 'SQLite (WAL)',
        activeDocs: active,
        trashedDocs: deleted,
        revisions,
        encryptedAtRest: encEnabled,
        integrityStatus: sqliteOk ? 'ok' : 'error',
      };
    },

    listDocs({ clientSlug = '', includeDeleted = false } = {}) {
      let rows;
      if (clientSlug && clientSlug !== 'all') {
        if (!SLUG_RE.test(clientSlug)) return [];
        rows = includeDeleted ? stmts.listByClientWithDeleted.all(clientSlug) : stmts.listByClient.all(clientSlug);
      } else {
        rows = includeDeleted ? stmts.listAllWithDeleted.all() : stmts.listAll.all();
      }
      return rows.map(rowToApi).filter(Boolean);
    },

    getDoc(id) {
      if (!ID_RE.test(String(id || ''))) return null;
      return rowToApi(stmts.getById.get(id));
    },

    upsertDoc(raw, { idOverride = null, revisionNote = 'Before edit' } = {}) {
      const validated = validateInput(raw, idOverride);
      if (!validated.ok) return { ok: false, status: 400, error: validated.error };
      const d = validated.doc;
      const key = deriveEncryptionKey();
      const hash = sha256(`${d.title}\n${d.contentHtml}`);
      const stored = encryptText(d.contentHtml, key);
      const existing = stmts.getById.get(d.id);

      if (existing) {
        if (existing.sha256_hash !== hash || existing.title !== d.title) {
          saveRevision(existing, revisionNote);
        }
        stmts.updateDoc.run(
          d.clientSlug,
          d.title,
          d.category,
          d.status,
          d.pinned,
          stored.payload,
          stored.encrypted,
          hash,
          d.isDemo,
          new Date().toISOString(),
          d.id
        );
      } else {
        stmts.insertDoc.run(
          d.id,
          d.clientSlug,
          d.title,
          d.category,
          d.status,
          d.pinned,
          stored.payload,
          stored.encrypted,
          hash,
          d.isDemo,
          d.createdAt,
          d.updatedAt
        );
      }
      return { ok: true, doc: rowToApi(stmts.getById.get(d.id)), created: !existing };
    },

    softDeleteDoc(id) {
      if (!ID_RE.test(String(id || ''))) return { ok: false, status: 400, error: 'Invalid document ID.' };
      const existing = stmts.getById.get(id);
      if (!existing) return { ok: false, status: 404, error: 'Document not found.' };
      saveRevision(existing, 'Before trash');
      const now = new Date().toISOString();
      stmts.softDelete.run(now, now, id);
      return { ok: true, id, deletedAt: now };
    },

    restoreDoc(id) {
      if (!ID_RE.test(String(id || ''))) return { ok: false, status: 400, error: 'Invalid document ID.' };
      const existing = stmts.getById.get(id);
      if (!existing) return { ok: false, status: 404, error: 'Document not found.' };
      stmts.restoreDoc.run(new Date().toISOString(), id);
      return { ok: true, doc: rowToApi(stmts.getById.get(id)) };
    },

    hardDeleteDoc(id) {
      if (!ID_RE.test(String(id || ''))) return { ok: false, status: 400, error: 'Invalid document ID.' };
      const res = stmts.hardDelete.run(id);
      return { ok: true, deleted: Number(res?.changes || 0) > 0 };
    },

    listRevisions(docId) {
      if (!ID_RE.test(String(docId || ''))) return [];
      const key = deriveEncryptionKey();
      return stmts.listRevs.all(docId, MAX_REVISIONS_PER_DOC).map((r) => ({
        revId: r.rev_id,
        docId: r.doc_id,
        title: r.title,
        encrypted: Boolean(r.encrypted),
        savedAt: r.saved_at,
        note: r.note,
        hashShort: String(r.sha256_hash || '').slice(0, 12),
        canDecrypt: !r.encrypted || Boolean(key),
      }));
    },

    restoreRevision(docId, revId) {
      if (!ID_RE.test(String(docId || '')) || !ID_RE.test(String(revId || ''))) {
        return { ok: false, status: 400, error: 'Invalid document or revision ID.' };
      }
      const existing = stmts.getById.get(docId);
      if (!existing) return { ok: false, status: 404, error: 'Document not found.' };
      const rev = stmts.getRev.get(revId, docId);
      if (!rev) return { ok: false, status: 404, error: 'Revision not found.' };
      const key = deriveEncryptionKey();
      const dec = decryptText(rev.content_html, Boolean(rev.encrypted), key);
      if (!dec.ok) return { ok: false, status: 409, error: dec.error };
      const verified = sha256(`${rev.title}\n${dec.text}`) === rev.sha256_hash;
      if (!verified) return { ok: false, status: 409, error: 'Revision checksum mismatch — restore aborted.' };
      saveRevision(existing, 'Before revision restore');
      const stored = encryptText(dec.text, key);
      const newHash = sha256(`${rev.title}\n${dec.text}`);
      stmts.updateDoc.run(
        existing.client_slug,
        rev.title,
        existing.category,
        existing.status,
        existing.pinned,
        stored.payload,
        stored.encrypted,
        newHash,
        existing.is_demo,
        new Date().toISOString(),
        docId
      );
      return { ok: true, doc: rowToApi(stmts.getById.get(docId)) };
    },

    bulkSync(incomingDocs) {
      if (!Array.isArray(incomingDocs)) return { ok: false, error: 'docs array is required.' };
      let inserted = 0;
      let updated = 0;
      let skipped = 0;
      const errors = [];
      for (const raw of incomingDocs.slice(0, 500)) {
        const existing = raw?.id && ID_RE.test(String(raw.id)) ? stmts.getById.get(String(raw.id)) : null;
        if (existing) {
          const remoteTs = Date.parse(raw?.updatedAt || 0) || 0;
          const dbTs = Date.parse(existing.updated_at || 0) || 0;
          if (dbTs >= remoteTs) {
            skipped++;
            continue;
          }
        }
        const res = this.upsertDoc(raw, { revisionNote: 'Browser sync' });
        if (res.ok) {
          if (res.created) inserted++;
          else updated++;
        } else {
          errors.push({ id: String(raw?.id || '?'), error: res.error });
        }
      }
      return { ok: true, inserted, updated, skipped, errors, docs: this.listDocs() };
    },

    verifyIntegrity() {
      const pragmaRow = stmts.integrityCheck.get();
      const sqliteOk = String(pragmaRow?.integrity_check || '').toLowerCase() === 'ok';
      const rows = stmts.listAllWithDeleted.all();
      const tampered = [];
      let checked = 0;
      for (const r of rows) {
        checked++;
        const api = rowToApi(r);
        if (!api || !api.integrityOk) {
          tampered.push({ id: r.id, title: r.title, reason: api?.integrityError || 'Integrity verification failed' });
        }
      }
      return {
        ok: sqliteOk && tampered.length === 0,
        sqliteIntegrity: sqliteOk ? 'ok' : String(pragmaRow?.integrity_check || 'error'),
        checkedDocs: checked,
        tamperedDocs: tampered,
        encryptedAtRest: Boolean(deriveEncryptionKey()),
        checkedAt: new Date().toISOString(),
      };
    },
  };
}
