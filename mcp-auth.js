'use strict';

const fs = require('node:fs');
const path = require('node:path');
const crypto = require('node:crypto');
const Database = require('better-sqlite3');

const sha256Hex = s => crypto.createHash('sha256').update(String(s)).digest('hex');
const sha256B64 = s => crypto.createHash('sha256').update(String(s)).digest('base64url');

function fail(code, status = 400, detail) {
  const e = new Error(detail ? `${code}: ${detail}` : code);
  e.code = code;
  e.status = status;
  throw e;
}

function createAuthStore({
  mailSqlitePath = process.env.MAIL_MCP_SQLITE || require('node:path').resolve(__dirname, '../smtp-catcher/data/mcp/mail.sqlite'),
  localStatePath = process.env.OUTLOOK_MCP_DB || path.join(__dirname, 'data', 'outlook-mcp.db'),
} = {}) {
  let tokenDb = null;
  let tokenDbIno = null;
  let stateDb = null;

  function openTokenDb() {
    let st;
    try {
      st = fs.statSync(mailSqlitePath);
    } catch {
      if (tokenDb) {
        try { tokenDb.close(); } catch {}
        tokenDb = null;
        tokenDbIno = null;
      }
      return null;
    }
    if (tokenDb && tokenDbIno === st.ino) return tokenDb;
    if (tokenDb) {
      try { tokenDb.close(); } catch {}
      tokenDb = null;
    }
    try {
      tokenDb = new Database(mailSqlitePath, { readonly: true, fileMustExist: true });
      tokenDb.pragma('busy_timeout = 5000');
      tokenDbIno = st.ino;
      return tokenDb;
    } catch {
      tokenDb = null;
      tokenDbIno = null;
      return null;
    }
  }

  function getStateDb() {
    if (stateDb) return stateDb;
    const dir = path.dirname(localStatePath);
    fs.mkdirSync(dir, { recursive: true, mode: 0o700 });
    const fd = fs.openSync(localStatePath, 'a', 0o600);
    fs.closeSync(fd);
    try { fs.chmodSync(localStatePath, 0o600); } catch {}
    const d = new Database(localStatePath);
    d.pragma('journal_mode = WAL');
    d.pragma('busy_timeout = 5000');
    d.exec(`
      CREATE TABLE IF NOT EXISTS draft_requests (
        client TEXT NOT NULL,
        request_id TEXT NOT NULL,
        mailbox TEXT NOT NULL,
        input_hash TEXT NOT NULL,
        draft_id TEXT NOT NULL,
        created_at TEXT NOT NULL,
        PRIMARY KEY (client, request_id)
      );
      CREATE TABLE IF NOT EXISTS deliveries (
        client TEXT NOT NULL,
        request_id TEXT NOT NULL,
        tool TEXT NOT NULL,
        mailbox TEXT NOT NULL,
        input_hash TEXT NOT NULL,
        status TEXT NOT NULL,
        response_json TEXT,
        error_text TEXT,
        updated_at TEXT NOT NULL,
        PRIMARY KEY (client, request_id)
      );
      CREATE TABLE IF NOT EXISTS oauth_states (
        state TEXT PRIMARY KEY,
        until INTEGER NOT NULL
      );
      CREATE TABLE IF NOT EXISTS oauth_families (
        id TEXT PRIMARY KEY,
        parent TEXT NOT NULL,
        resource TEXT NOT NULL,
        scopes TEXT NOT NULL,
        until INTEGER NOT NULL,
        revoked INTEGER NOT NULL DEFAULT 0
      );
      CREATE TABLE IF NOT EXISTS oauth_keys (
        digest TEXT PRIMARY KEY,
        kind TEXT NOT NULL,
        family TEXT NOT NULL,
        challenge TEXT,
        until INTEGER NOT NULL,
        used INTEGER NOT NULL DEFAULT 0
      );
      CREATE INDEX IF NOT EXISTS idx_oauth_keys_until ON oauth_keys(until);
    `);
    stateDb = d;
    return stateDb;
  }

  function parsePrincipalRow(row) {
    if (!row) return null;
    let scopes;
    try {
      scopes = JSON.parse(row.scopes);
    } catch {
      return null;
    }
    if (!Array.isArray(scopes)) return null;
    return {
      id: row.id,
      client: row.client,
      mailbox: String(row.mailbox || '').toLowerCase(),
      scopes,
      expires: Number(row.expires) || 0,
    };
  }

  function authenticateStatic(rawToken) {
    if (typeof rawToken !== 'string' || !/^[\w-]{43}$/.test(rawToken)) return null;
    const d = openTokenDb();
    if (!d) return null;
    try {
      const row = d
        .prepare('SELECT id, client, mailbox, scopes, expires FROM tokens WHERE digest=? AND revoked=0 AND (expires=0 OR expires>?)')
        .get(sha256Hex(rawToken), Date.now());
      return parsePrincipalRow(row);
    } catch {
      return null;
    }
  }

  function authenticateById(tokenId) {
    if (typeof tokenId !== 'string' || !tokenId) return null;
    const d = openTokenDb();
    if (!d) return null;
    try {
      const row = d
        .prepare('SELECT id, client, mailbox, scopes, expires FROM tokens WHERE id=? AND revoked=0 AND (expires=0 OR expires>?)')
        .get(tokenId, Date.now());
      return parsePrincipalRow(row);
    } catch {
      return null;
    }
  }

  function getDraftIdempotent(client, requestId, mailbox, inputHash) {
    const d = getStateDb();
    const row = d.prepare('SELECT * FROM draft_requests WHERE client=? AND request_id=?').get(client, requestId);
    if (!row) return null;
    if (row.mailbox !== mailbox.toLowerCase() || row.input_hash !== inputHash) {
      fail('request_conflict', 409, 'request_id already used with different draft parameters');
    }
    return row.draft_id;
  }

  function saveDraftIdempotent(client, requestId, mailbox, inputHash, draftId) {
    const d = getStateDb();
    d.prepare(
      'INSERT OR IGNORE INTO draft_requests (client, request_id, mailbox, input_hash, draft_id, created_at) VALUES (?, ?, ?, ?, ?, ?)'
    ).run(client, requestId, mailbox.toLowerCase(), inputHash, draftId, new Date().toISOString());
  }

  function claimDelivery(client, requestId, tool, mailbox, inputHash) {
    const d = getStateDb();
    const box = mailbox.toLowerCase();
    const tx = d.transaction(() => {
      const existing = d.prepare('SELECT * FROM deliveries WHERE client=? AND request_id=?').get(client, requestId);
      if (existing) {
        if (existing.tool !== tool || existing.mailbox !== box || existing.input_hash !== inputHash) {
          fail('request_conflict', 409, 'request_id already used for different parameters');
        }
        if (existing.status === 'sent' && existing.response_json) {
          return { replay: true, response: JSON.parse(existing.response_json) };
        }
        if (existing.status === 'failed') {
          fail('previous_send_failed', 409, existing.error_text || 'previous attempt failed');
        }
        fail('send_in_progress_or_unknown', 409, 'check sent items before retrying with a new request_id');
      }
      d.prepare(
        'INSERT INTO deliveries (client, request_id, tool, mailbox, input_hash, status, updated_at) VALUES (?, ?, ?, ?, ?, ?, ?)'
      ).run(client, requestId, tool, box, inputHash, 'in_progress', new Date().toISOString());
      return { replay: false };
    });
    return tx();
  }

  function finishDelivery(client, requestId, status, payloadOrError) {
    const d = getStateDb();
    const now = new Date().toISOString();
    if (status === 'sent') {
      d.prepare('UPDATE deliveries SET status=?, response_json=?, updated_at=? WHERE client=? AND request_id=?')
        .run('sent', JSON.stringify(payloadOrError), now, client, requestId);
    } else {
      d.prepare('UPDATE deliveries SET status=?, error_text=?, updated_at=? WHERE client=? AND request_id=?')
        .run(status, String(payloadOrError || '').slice(0, 500), now, client, requestId);
    }
  }

  function close() {
    if (tokenDb) {
      try { tokenDb.close(); } catch {}
      tokenDb = null;
      tokenDbIno = null;
    }
    if (stateDb) {
      try { stateDb.close(); } catch {}
      stateDb = null;
    }
  }

  return {
    sha256Hex,
    sha256B64,
    getStateDb,
    authenticateStatic,
    authenticateById,
    getDraftIdempotent,
    saveDraftIdempotent,
    claimDelivery,
    finishDelivery,
    close,
  };
}

module.exports = { createAuthStore, fail, sha256Hex, sha256B64 };
