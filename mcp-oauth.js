'use strict';

const crypto = require('node:crypto');

const CLIENT = 'wutong-chatgpt';
const CALLBACK = 'https://chatgpt.com/connector_platform_oauth_redirect';
const PRM = '/.well-known/oauth-protected-resource/outlook/mcp';
const ASM = '/.well-known/oauth-authorization-server/outlook';
const AUTH = '/outlook/oauth/authorize';
const TOKEN = '/outlook/oauth/token';
const REVOKE = '/outlook/oauth/revoke';
const OAUTH_PATHS = new Set([PRM, ASM, AUTH, TOKEN, REVOKE]);
const SCOPES = ['mail.admin', 'mail.search', 'mail.read', 'draft.write', 'offline_access'];
const MIN = 60000;
const FAMILY_TTL = 30 * 24 * 60 * MIN;
const FORM_COOKIE = '__Host-outlook_mcp_oauth';

const opaque = () => crypto.randomBytes(32).toString('base64url');
const valid43 = s => typeof s === 'string' && /^[A-Za-z0-9_-]{43}$/.test(s);
const mailScopes = scopes => scopes.filter(s => s !== 'offline_access');

function createOAuthHandler(authStore) {
  const pending = new Map();

  function baseOrigin() {
    const s = process.env.MCP_ORIGIN || 'https://mail.example.com';
    if (!s.startsWith('https://') || new URL(s).origin !== s) throw new Error('invalid MCP_ORIGIN');
    return s;
  }

  const issuer = () => baseOrigin() + '/outlook';
  const resource = () => baseOrigin() + '/outlook/mcp';
  const metadataUrl = () => baseOrigin() + PRM;

  function prune(db, now) {
    db.prepare('DELETE FROM oauth_keys WHERE until<=?').run(now);
    db.prepare('DELETE FROM oauth_families WHERE until<=?').run(now);
    db.prepare('DELETE FROM oauth_states WHERE until<=?').run(now);
  }

  function issueKey(db, kind, familyId, until, challenge = null) {
    const prefix = { access: 'oa_', refresh: 'or_', code: 'oc_' }[kind];
    const raw = prefix + opaque();
    db.prepare('INSERT INTO oauth_keys(digest, kind, family, challenge, until) VALUES(?, ?, ?, ?, ?)')
      .run(authStore.sha256B64(raw), kind, familyId, challenge, until);
    return raw;
  }

  function lookup(raw, kind) {
    const prefix = { access: 'oa_', refresh: 'or_', code: 'oc_' }[kind];
    if (typeof raw !== 'string' || raw.slice(0, 3) !== prefix || !valid43(raw.slice(3))) return null;
    const now = Date.now();
    const db = authStore.getStateDb();
    const row = db.prepare(`
      SELECT k.used, k.challenge, f.id, f.parent, f.scopes, f.until, f.resource
      FROM oauth_keys k
      JOIN oauth_families f ON k.family = f.id
      WHERE k.digest = ? AND k.kind = ? AND k.until > ? AND f.until > ? AND f.resource = ? AND f.revoked = 0
    `).get(authStore.sha256B64(raw), kind, now, now, resource());
    if (!row) return null;
    const parent = authStore.authenticateById(row.parent);
    if (!parent || parent.mailbox !== '*' || !parent.scopes.includes('mail.admin')) return null;
    const reqScopes = mailScopes(row.scopes.split(' '));
    if (!reqScopes.every(s => parent.scopes.includes(s))) return null;
    return { ...row, parentExpires: parent.expires };
  }

  function accessPrincipal(raw) {
    const f = lookup(raw, 'access');
    if (!f) return null;
    return {
      id: f.id,
      client: 'chatgpt.' + f.parent,
      mailbox: '*',
      scopes: mailScopes(f.scopes.split(' ')),
    };
  }

  function mintPair(db, f) {
    const now = Date.now();
    const end = Math.min(now + 15 * MIN, f.until, f.parentExpires || Infinity);
    return {
      access_token: issueKey(db, 'access', f.id, end),
      token_type: 'Bearer',
      expires_in: Math.max(0, Math.floor((end - now) / 1000)),
      refresh_token: issueKey(db, 'refresh', f.id, f.until),
      scope: f.scopes,
    };
  }

  function sendJson(res, status, obj) {
    res.writeHead(status, { 'Content-Type': 'application/json' });
    res.end(JSON.stringify(obj));
  }

  function parseSearchParams(sp) {
    const out = Object.create(null);
    for (const [k, v] of sp) {
      if (k in out) return null;
      out[k] = v;
    }
    return out;
  }

  async function readFormBody(req) {
    if (!/^application\/x-www-form-urlencoded(?:\s*;|$)/i.test(req.headers['content-type'] || '') || req.headers['content-encoding']) {
      return null;
    }
    const chunks = [];
    let n = 0;
    for await (const b of req) {
      n += b.length;
      if (n > 8192) return null;
      chunks.push(b);
    }
    return parseSearchParams(new URLSearchParams(Buffer.concat(chunks).toString()));
  }

  function redirect(res, state, result) {
    const u = new URL(CALLBACK);
    for (const [k, v] of Object.entries({ ...result, state, iss: issuer() })) {
      u.searchParams.set(k, v);
    }
    res.writeHead(303, { Location: String(u) });
    res.end();
  }

  function renderAuthorize(req, res, q) {
    if (!q || q.client_id !== CLIENT || q.redirect_uri !== CALLBACK || !q.state || q.state.length > 1024 || /[\x00-\x1f\x7f]/.test(q.state)) {
      return sendJson(res, 400, { error: 'invalid_request' });
    }
    const errRedirect = code => redirect(res, q.state, { error: code });
    if (q.response_type !== 'code') return errRedirect('unsupported_response_type');
    if (q.resource !== resource()) return errRedirect('invalid_target');
    if (!valid43(q.code_challenge) || q.code_challenge_method !== 'S256') return errRedirect('invalid_request');
    const scopes = (q.scope ?? 'mail.admin').split(' ');
    if (!mailScopes(scopes).length || !scopes.every(s => SCOPES.includes(s)) || scopes.length !== new Set(scopes).size) {
      return errRedirect('invalid_scope');
    }
    const now = Date.now();
    for (const [id, v] of pending) if (v.until <= now) pending.delete(id);
    const db = authStore.getStateDb();
    if (db.prepare('SELECT 1 FROM oauth_states WHERE state=? AND until>?').get(authStore.sha256B64(q.state), now)) {
      return errRedirect('invalid_request');
    }
    if (pending.size >= 2048) return sendJson(res, 429, { error: 'temporarily_unavailable' });
    const id = opaque();
    const cookie = opaque();
    pending.set(id, { cookie, scopes, state: q.state, challenge: q.code_challenge, until: now + 5 * MIN });
    res.setHeader('Set-Cookie', `${FORM_COOKIE}=${cookie}; Path=/; Max-Age=300; HttpOnly; Secure; SameSite=Strict`);
    res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8' });
    res.end(
      `<!doctype html><html lang="zh-CN"><meta charset="utf-8"><title>授权访问 Outlook 邮箱池</title>` +
      `<h1>授权 ChatGPT 访问 Wutong Outlook Pool</h1>` +
      `<p>应用：${CLIENT}。范围：${scopes.join(' ')}。适用于 Outlook 邮箱池全部账号。mail.admin 可读取、发送及删除邮件；授权最长 30 天，撤销原令牌即失效。</p>` +
      `<form action="${baseOrigin() + AUTH}" method="post" autocomplete="off">` +
      `<input type="hidden" name="request_id" value="${id}">` +
      `<label>现有管理员 Bearer 令牌（与 Mail MCP 通用，仅在本站输入，不要发到聊天）<input type="password" name="bearer" autocomplete="off" required></label>` +
      `<label><input type="checkbox" name="consent" value="yes" required>我同意授予上述权限</label>` +
      `<button name="decision" value="allow">授权</button>` +
      `<button name="decision" value="deny" formnovalidate>拒绝</button>` +
      `</form></html>`
    );
  }

  function submitConsent(req, res, q) {
    const p = pending.get(q.request_id);
    const cookies = (req.headers.cookie || '').split(';').map(v => v.trim()).filter(v => v.startsWith(FORM_COOKIE + '='));
    if (!p || p.until <= Date.now() || cookies.length !== 1 || cookies[0] !== FORM_COOKIE + '=' + p.cookie) {
      return sendJson(res, 403, { error: 'invalid_request' });
    }
    pending.delete(q.request_id);
    res.setHeader('Set-Cookie', `${FORM_COOKIE}=; Path=/; Max-Age=0; HttpOnly; Secure; SameSite=Strict`);
    const db = authStore.getStateDb();
    const result = db.transaction(() => {
      const now = Date.now();
      prune(db, now);
      if (!db.prepare('INSERT OR IGNORE INTO oauth_states VALUES(?, ?)').run(authStore.sha256B64(p.state), now + 10 * MIN).changes) {
        return { error: 'invalid_request' };
      }
      if (q.decision !== 'allow' || q.consent !== 'yes') return { error: 'access_denied' };
      const parent = authStore.authenticateStatic(q.bearer);
      if (!parent || parent.mailbox !== '*' || !parent.scopes.includes('mail.admin') || !mailScopes(p.scopes).every(s => parent.scopes.includes(s))) {
        return { error: 'access_denied' };
      }
      const id = opaque();
      db.prepare('INSERT INTO oauth_families(id, parent, resource, scopes, until) VALUES(?, ?, ?, ?, ?)')
        .run(id, parent.id, resource(), p.scopes.join(' '), now + FAMILY_TTL);
      return { code: issueKey(db, 'code', id, now + MIN, p.challenge) };
    })();
    redirect(res, p.state, result);
  }

  function exchange(db, q) {
    if (q.client_id !== CLIENT || q.client_secret) return { error: 'invalid_client' };
    if (!['refresh_token', 'authorization_code'].includes(q.grant_type)) return { error: 'unsupported_grant_type' };
    const isCode = q.grant_type === 'authorization_code';
    if ((isCode || q.resource !== undefined) && q.resource !== resource()) return { error: 'invalid_target' };
    const raw = isCode ? q.code : q.refresh_token;
    const f = lookup(raw, isCode ? 'code' : 'refresh');
    if (!f || (isCode && (q.redirect_uri !== CALLBACK || !/^[\w.~-]{43,128}$/.test(q.code_verifier || '') || authStore.sha256B64(q.code_verifier) !== f.challenge))) {
      return { error: 'invalid_grant' };
    }
    if (f.used) {
      db.prepare('UPDATE oauth_families SET revoked=1 WHERE id=?').run(f.id);
      return { error: 'invalid_grant' };
    }
    if (q.scope !== undefined && q.scope !== f.scopes) return { error: 'invalid_scope' };
    db.prepare('UPDATE oauth_keys SET used=1 WHERE digest=?').run(authStore.sha256B64(raw));
    return mintPair(db, f);
  }

  async function handle(req, res, url) {
    res.setHeader('Cache-Control', 'no-store');
    res.setHeader('Pragma', 'no-cache');
    res.setHeader('Referrer-Policy', 'no-referrer');
    res.setHeader('X-Content-Type-Options', 'nosniff');
    res.setHeader('X-Frame-Options', 'DENY');
    res.setHeader('Content-Security-Policy', `default-src 'none'; base-uri 'none'; frame-ancestors 'none'; form-action 'self' ${CALLBACK}`);

    const pathname = url.pathname;
    const origin = baseOrigin();
    const iss = issuer();
    if (process.env.MCP_ENABLED === '0') return sendJson(res, 404, { error: 'not_found' });

    if (req.method === 'GET' && pathname === PRM) {
      return sendJson(res, 200, {
        resource: resource(),
        authorization_servers: [iss],
        scopes_supported: SCOPES,
        bearer_methods_supported: ['header'],
      });
    }
    if (req.method === 'GET' && pathname === ASM) {
      return sendJson(res, 200, {
        issuer: iss,
        authorization_endpoint: origin + AUTH,
        token_endpoint: origin + TOKEN,
        revocation_endpoint: origin + REVOKE,
        scopes_supported: SCOPES,
        response_types_supported: ['code'],
        grant_types_supported: ['authorization_code', 'refresh_token'],
        token_endpoint_auth_methods_supported: ['none'],
        revocation_endpoint_auth_methods_supported: ['none'],
        code_challenge_methods_supported: ['S256'],
        authorization_response_iss_parameter_supported: true,
      });
    }
    if (pathname === AUTH && req.method === 'GET') {
      return renderAuthorize(req, res, parseSearchParams(url.searchParams));
    }
    if (req.method !== 'POST' || ![AUTH, TOKEN, REVOKE].includes(pathname)) {
      return sendJson(res, 405, { error: 'method_not_allowed' });
    }
    if (url.search) return sendJson(res, 400, { error: 'invalid_request' });
    if (pathname === AUTH && (req.headers.origin !== origin || (req.headers['sec-fetch-site'] && req.headers['sec-fetch-site'] !== 'same-origin'))) {
      return sendJson(res, 403, { error: 'invalid_request' });
    }
    const q = await readFormBody(req);
    if (!q || req.headers.authorization) return sendJson(res, 400, { error: 'invalid_request' });
    if (pathname === AUTH) return submitConsent(req, res, q);
    const db = authStore.getStateDb();
    if (pathname === TOKEN) {
      const out = db.transaction(() => exchange(db, q))();
      return sendJson(res, out.error ? 400 : 200, out);
    }
    if (q.client_id !== CLIENT || q.client_secret || !q.token) return sendJson(res, 400, { error: 'invalid_request' });
    db.transaction(() => {
      const f = lookup(q.token, 'refresh') || lookup(q.token, 'access');
      if (f) db.prepare('UPDATE oauth_families SET revoked=1 WHERE id=?').run(f.id);
    })();
    res.writeHead(200);
    res.end();
  }

  return { OAUTH_PATHS, metadataUrl, accessPrincipal, handle };
}

module.exports = { createOAuthHandler };
