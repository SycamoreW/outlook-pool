'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const http = require('node:http');
const crypto = require('node:crypto');
const express = require('express');
const Database = require('better-sqlite3');
const { Client } = require('@modelcontextprotocol/sdk/client/index.js');
const { StreamableHTTPClientTransport } = require('@modelcontextprotocol/sdk/client/streamableHttp.js');
const { createOutlookMcp } = require('../mcp');

const sha256Hex = s => crypto.createHash('sha256').update(s).digest('hex');

function makeTokenDb(filePath) {
  const d = new Database(filePath);
  d.exec(`
    CREATE TABLE tokens (
      id TEXT PRIMARY KEY,
      digest TEXT UNIQUE NOT NULL,
      client TEXT NOT NULL,
      mailbox TEXT NOT NULL,
      scopes TEXT NOT NULL,
      expires INTEGER NOT NULL,
      revoked INTEGER NOT NULL DEFAULT 0
    );
  `);
  function mint(client, mailbox, scopes, expires = 0) {
    const id = crypto.randomUUID();
    const token = crypto.randomBytes(32).toString('base64url');
    d.prepare('INSERT INTO tokens(id, digest, client, mailbox, scopes, expires, revoked) VALUES(?,?,?,?,?,?,0)')
      .run(id, sha256Hex(token), client, mailbox.toLowerCase(), JSON.stringify(scopes), expires);
    return { id, token };
  }
  function revoke(id) {
    d.prepare('UPDATE tokens SET revoked=1 WHERE id=?').run(id);
  }
  return { db: d, mint, revoke };
}

function makePoolDb() {
  const d = new Database(':memory:');
  d.exec(`
    CREATE TABLE accounts (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      email TEXT UNIQUE NOT NULL,
      password TEXT,
      client_id TEXT NOT NULL,
      refresh_token TEXT NOT NULL,
      status TEXT DEFAULT 'ok',
      last_error TEXT,
      last_check INTEGER,
      last_mail_at INTEGER,
      last_mail_sync INTEGER,
      tag TEXT DEFAULT ''
    );
  `);
  const ins = d.prepare('INSERT INTO accounts (email, password, client_id, refresh_token, status, last_mail_at, tag) VALUES (?,?,?,?,?,?,?)');
  ins.run('alice@outlook.com', 'p1', 'cid-1', 'rt-alice', 'ok', 1796900000, '全新');
  ins.run('bob@hotmail.com', 'p2', 'cid-1', 'rt-bob', 'ok', null, '旧');
  return d;
}

function createFakeGraph() {
  const stores = {
    'rt-alice': {
      messages: new Map([
        [
          'msg-1',
          {
            id: 'msg-1',
            '@odata.etag': 'W/"v1"',
            internetMessageId: '<m1@example.test>',
            subject: 'Your verification code',
            from: { emailAddress: { name: 'GitHub', address: 'noreply@github.com' } },
            toRecipients: [{ emailAddress: { name: 'Alice', address: 'alice@outlook.com' } }],
            ccRecipients: [],
            replyTo: [{ emailAddress: { name: 'Support', address: 'support@github.com' } }],
            receivedDateTime: new Date().toISOString(),
            isRead: false,
            isDraft: false,
            hasAttachments: true,
            categories: [],
            flag: { flagStatus: 'notFlagged' },
            bodyPreview: 'Your code is 618492',
            body: {
              contentType: 'html',
              content: '<p>Hello! Your verification code is <b>618492</b>.</p><a href="https://example.test/verify?token=abc123">Verify account</a>',
            },
            folder: 'inbox',
          },
        ],
      ]),
      sentCalls: [],
    },
    'rt-bob': {
      messages: new Map([
        [
          'bob-1',
          {
            id: 'bob-1',
            '@odata.etag': 'W/"b1"',
            subject: 'Private Bob Mail',
            from: { emailAddress: { name: 'Bank', address: 'alert@bank.test' } },
            toRecipients: [{ emailAddress: { name: 'Bob', address: 'bob@hotmail.com' } }],
            ccRecipients: [],
            replyTo: [],
            receivedDateTime: new Date().toISOString(),
            isRead: false,
            isDraft: false,
            hasAttachments: false,
            bodyPreview: 'Secret',
            body: { contentType: 'text', content: 'Bob secret body' },
            folder: 'inbox',
          },
        ],
      ]),
      sentCalls: [],
    },
  };

  let draftSeq = 1;
  async function fetchImpl(urlStr, opts = {}) {
    const u = new URL(urlStr);
    const method = (opts.method || 'GET').toUpperCase();
    if (u.hostname === 'login.microsoftonline.com') {
      const params = new URLSearchParams(opts.body);
      const rt = params.get('refresh_token');
      if (!stores[rt]) {
        return new Response(JSON.stringify({ error: 'invalid_grant' }), { status: 400 });
      }
      return new Response(
        JSON.stringify({
          access_token: `at:${rt}`,
          scope: 'https://graph.microsoft.com/Mail.ReadWrite https://graph.microsoft.com/Mail.Send',
        }),
        { status: 200 }
      );
    }

    const auth = opts.headers?.Authorization || '';
    const rt = auth.replace(/^Bearer at:/, '');
    const box = stores[rt];
    if (!box) return new Response(JSON.stringify({ error: { message: 'Unauthorized' } }), { status: 401 });

    const p = u.pathname.replace(/^\/v1\.0\/me/, '');
    const body = opts.body ? JSON.parse(opts.body) : null;

    let m;
    if ((m = /^\/mailFolders\/([^/]+)\/messages$/i.exec(p)) && method === 'GET') {
      const folder = decodeURIComponent(m[1]).toLowerCase();
      const value = [...box.messages.values()].filter(x => x.folder === folder);
      return new Response(JSON.stringify({ value }), { status: 200 });
    }
    if (p === '/messages' && method === 'POST') {
      const id = `draft-${draftSeq++}`;
      const rec = {
        id,
        '@odata.etag': 'W/"d1"',
        subject: body.subject || '',
        from: { emailAddress: { name: 'Alice', address: 'alice@outlook.com' } },
        toRecipients: body.toRecipients || [],
        ccRecipients: body.ccRecipients || [],
        replyTo: [],
        receivedDateTime: new Date().toISOString(),
        lastModifiedDateTime: new Date().toISOString(),
        isRead: true,
        isDraft: true,
        hasAttachments: false,
        bodyPreview: (body.body?.content || '').slice(0, 120),
        body: body.body || { contentType: 'Text', content: '' },
        folder: 'drafts',
      };
      box.messages.set(id, rec);
      return new Response(JSON.stringify(rec), { status: 201 });
    }
    if ((m = /^\/messages\/([^/]+)\/createReply$/i.exec(p)) && method === 'POST') {
      const orig = box.messages.get(decodeURIComponent(m[1]));
      if (!orig) return new Response(JSON.stringify({ error: { message: 'ErrorItemNotFound' } }), { status: 404 });
      const id = `draft-${draftSeq++}`;
      const rec = {
        id,
        '@odata.etag': 'W/"d1"',
        subject: `Re: ${orig.subject}`,
        toRecipients: orig.replyTo.length ? orig.replyTo : [orig.from],
        ccRecipients: [],
        replyTo: [],
        receivedDateTime: new Date().toISOString(),
        lastModifiedDateTime: new Date().toISOString(),
        isRead: true,
        isDraft: true,
        hasAttachments: false,
        bodyPreview: '',
        body: { contentType: 'Text', content: '' },
        folder: 'drafts',
      };
      box.messages.set(id, rec);
      return new Response(JSON.stringify(rec), { status: 201 });
    }
    if ((m = /^\/messages\/([^/]+)\/attachments$/i.exec(p)) && method === 'GET') {
      return new Response(
        JSON.stringify({ value: [{ id: 'att-1', name: 'hello.txt', contentType: 'text/plain', size: 5, isInline: false }] }),
        { status: 200 }
      );
    }
    if ((m = /^\/messages\/([^/]+)\/attachments\/([^/]+)$/i.exec(p)) && method === 'GET') {
      return new Response(
        JSON.stringify({ id: 'att-1', name: 'hello.txt', contentType: 'text/plain', contentBytes: Buffer.from('hello').toString('base64') }),
        { status: 200 }
      );
    }
    if ((m = /^\/messages\/([^/]+)\/send$/i.exec(p)) && method === 'POST') {
      const id = decodeURIComponent(m[1]);
      const rec = box.messages.get(id);
      if (!rec) return new Response(JSON.stringify({ error: { message: 'ErrorItemNotFound' } }), { status: 404 });
      rec.isDraft = false;
      rec.folder = 'sentitems';
      box.sentCalls.push({ kind: 'send_draft', id });
      return new Response(null, { status: 202 });
    }
    if ((m = /^\/messages\/([^/]+)\/forward$/i.exec(p)) && method === 'POST') {
      box.sentCalls.push({ kind: 'forward', id: decodeURIComponent(m[1]), body });
      return new Response(null, { status: 202 });
    }
    if ((m = /^\/messages\/([^/]+)\/move$/i.exec(p)) && method === 'POST') {
      const id = decodeURIComponent(m[1]);
      const rec = box.messages.get(id);
      if (!rec) return new Response(JSON.stringify({ error: { message: 'ErrorItemNotFound' } }), { status: 404 });
      rec.folder = 'deleteditems';
      return new Response(JSON.stringify(rec), { status: 201 });
    }
    if (p === '/sendMail' && method === 'POST') {
      box.sentCalls.push({ kind: 'sendMail', body });
      return new Response(null, { status: 202 });
    }
    if ((m = /^\/messages\/([^/]+)$/i.exec(p))) {
      const id = decodeURIComponent(m[1]);
      const rec = box.messages.get(id);
      if (!rec) return new Response(JSON.stringify({ error: { message: 'ErrorItemNotFound' } }), { status: 404 });
      if (method === 'GET') return new Response(JSON.stringify(rec), { status: 200 });
      if (method === 'PATCH') {
        if (body.subject !== undefined) rec.subject = body.subject;
        if (body.body !== undefined) {
          rec.body = body.body;
          rec.bodyPreview = (body.body.content || '').slice(0, 120);
        }
        if (body.toRecipients !== undefined) rec.toRecipients = body.toRecipients;
        if (body.ccRecipients !== undefined) rec.ccRecipients = body.ccRecipients;
        if (body.isRead !== undefined) rec.isRead = body.isRead;
        if (body.flag !== undefined) rec.flag = body.flag;
        if (body.categories !== undefined) rec.categories = body.categories;
        rec['@odata.etag'] = 'W/"d2"';
        rec.lastModifiedDateTime = new Date().toISOString();
        return new Response(JSON.stringify(rec), { status: 200 });
      }
    }
    return new Response(JSON.stringify({ error: { message: `Unhandled ${method} ${p}` } }), { status: 500 });
  }

  return { fetchImpl, stores };
}

test('Outlook MCP: shared token auth, mailbox scoping, full 17-tool workflow, idempotency, and OAuth PKCE', async t => {
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'outlook-mcp-test-'));
  const origin = 'https://mail.example.invalid';
  process.env.MCP_ORIGIN = origin;
  process.env.MCP_ENABLED = '1';

  const tokenStore = makeTokenDb(path.join(tmp, 'mail.sqlite'));
  const poolDb = makePoolDb();
  const fakeGraph = createFakeGraph();

  const mcp = createOutlookMcp({
    poolDb,
    mailSqlitePath: path.join(tmp, 'mail.sqlite'),
    localStatePath: path.join(tmp, 'outlook-mcp.db'),
    fetchImpl: fakeGraph.fetchImpl,
  });

  const app = express();
  app.use(mcp.middleware());
  app.use(express.json());

  const srv = http.createServer(app);
  await new Promise(r => srv.listen(0, '127.0.0.1', r));
  const baseUrl = `http://127.0.0.1:${srv.address().port}`;
  const mcpUrl = new URL(`${baseUrl}/outlook/mcp`);
  const clients = [];

  t.after(async () => {
    await Promise.all(clients.map(c => c.close().catch(() => {})));
    srv.closeAllConnections();
    await new Promise(r => srv.close(r));
    mcp.close();
    tokenStore.db.close();
    poolDb.close();
    fs.rmSync(tmp, { recursive: true, force: true });
  });

  const adminCred = tokenStore.mint('service-agent', '*', ['mail.search', 'mail.read', 'draft.write', 'mail.admin'], 0);
  const aliceCred = tokenStore.mint('alice-agent', 'alice@outlook.com', ['mail.search', 'mail.read', 'draft.write'], Date.now() + 60000);
  const readCred = tokenStore.mint('reader', 'alice@outlook.com', ['mail.search', 'mail.read'], Date.now() + 60000);

  async function connect(tokenStr) {
    const c = new Client({ name: 'test-client', version: '1.0.0' });
    await c.connect(
      new StreamableHTTPClientTransport(mcpUrl, {
        requestInit: { headers: { Authorization: `Bearer ${tokenStr}` } },
      })
    );
    clients.push(c);
    return c;
  }

  async function callOk(c, name, args = {}) {
    const r = await c.callTool({ name, arguments: args });
    assert.ok(!r.isError, r.content?.[0]?.text);
    return JSON.parse(r.content[0].text);
  }

  async function callErr(c, name, args = {}) {
    const r = await c.callTool({ name, arguments: args });
    assert.equal(r.isError, true);
    return JSON.parse(r.content[0].text);
  }

  // 1. Transport security checks
  assert.equal((await fetch(mcpUrl, { headers: { cookie: 'session=abc' } })).status, 401);
  assert.equal((await fetch(mcpUrl, { headers: { Authorization: `Bearer ${adminCred.token}`, origin: 'https://evil.invalid' } })).status, 403);
  assert.equal((await fetch(`${mcpUrl}?extra=1`, { headers: { Authorization: `Bearer ${adminCred.token}` } })).status, 404);

  // 2. Tool visibility per scope
  const adminClient = await connect(adminCred.token);
  const aliceClient = await connect(aliceCred.token);
  const readClient = await connect(readCred.token);

  const adminTools = (await adminClient.listTools()).tools.map(x => x.name).sort();
  assert.equal(adminTools.length, 17);
  assert.ok(adminTools.includes('send_mail') && adminTools.includes('pick_random_mailbox'));

  const aliceTools = (await aliceClient.listTools()).tools.map(x => x.name).sort();
  assert.deepEqual(aliceTools, [
    'create_draft',
    'get_verification_code',
    'list_drafts',
    'list_mailboxes',
    'read_draft',
    'read_mail',
    'search_mail',
    'update_draft',
    'wait_verification_code',
  ]);
  assert.equal((await readClient.listTools()).tools.length, 5);

  // 3. Mailbox listing, search, read, code extraction, and isolation
  const boxes = await callOk(adminClient, 'list_mailboxes', { has_mail: true });
  assert.equal(boxes.total, 1);
  assert.equal(boxes.mailboxes[0].email, 'alice@outlook.com');

  const aliceBoxes = await callOk(aliceClient, 'list_mailboxes', {});
  assert.equal(aliceBoxes.total, 1);
  assert.equal(aliceBoxes.mailboxes[0].email, 'alice@outlook.com');
  assert.equal((await callErr(aliceClient, 'search_mail', { email: 'bob@hotmail.com' })).error, 'not_authorized');

  const rand = await callOk(adminClient, 'pick_random_mailbox', { tag: '旧' });
  assert.equal(rand.email, 'bob@hotmail.com');

  const found = await callOk(aliceClient, 'search_mail', { query: 'from:github is:unread' });
  assert.equal(found.messages.length, 1);
  assert.equal(found.messages[0].message_id, 'msg-1');

  const full = await callOk(aliceClient, 'read_mail', { message_id: 'msg-1' });
  assert.equal(full.code, '618492');
  assert.deepEqual(full.magic_links, ['https://example.test/verify?token=abc123']);
  assert.equal(full.attachments.length, 1);

  const otp = await callOk(aliceClient, 'get_verification_code', { sender: 'github' });
  assert.equal(otp.found, true);
  assert.equal(otp.code, '618492');

  // 4. Draft create (idempotent), read, update, conflict, send
  const d1 = await callOk(aliceClient, 'create_draft', {
    request_id: 'req-draft-1',
    subject: 'Draft Subject',
    body: 'First body',
  });
  const d1Replay = await callOk(aliceClient, 'create_draft', {
    request_id: 'req-draft-1',
    subject: 'Draft Subject',
    body: 'First body',
  });
  assert.equal(d1.draft_id, d1Replay.draft_id);
  assert.equal(d1Replay.reused_existing, true);
  assert.equal(
    (await callErr(aliceClient, 'create_draft', { request_id: 'req-draft-1', subject: 'Different', body: 'First body' })).error,
    'request_conflict'
  );

  const dUpdated = await callOk(aliceClient, 'update_draft', {
    draft_id: d1.draft_id,
    body: 'Second body',
    expected_change_key: d1.change_key,
  });
  assert.equal(dUpdated.body, 'Second body');
  assert.equal(
    (await callErr(aliceClient, 'update_draft', { draft_id: d1.draft_id, body: 'Stale', expected_change_key: 'W/"stale"' })).error,
    'revision_conflict'
  );

  const dRead = await callOk(aliceClient, 'read_draft', { draft_id: d1.draft_id });
  assert.equal(dRead.body, 'Second body');

  // 5. Admin operations + send idempotency
  const att = await callOk(adminClient, 'get_attachment', {
    email: 'alice@outlook.com',
    message_id: 'msg-1',
    attachment_id: 'att-1',
  });
  assert.equal(Buffer.from(att.base64, 'base64').toString('utf8'), 'hello');

  const flagged = await callOk(adminClient, 'set_mail_flags', {
    email: 'alice@outlook.com',
    message_id: 'msg-1',
    read: true,
    starred: true,
    tags: ['VIP'],
  });
  assert.equal(flagged.is_read, true);
  assert.equal(flagged.starred, true);

  const sentDraft = await callOk(adminClient, 'send_draft', {
    email: 'alice@outlook.com',
    draft_id: d1.draft_id,
    confirm_send: true,
    request_id: 'send-d-1',
  });
  assert.equal(sentDraft.sent, true);

  const s1 = await callOk(adminClient, 'send_mail', {
    email: 'alice@outlook.com',
    to: ['friend@example.test'],
    subject: 'Hi',
    text: 'Hello there',
    confirm_send: true,
    request_id: 'send-m-1',
  });
  const s1Replay = await callOk(adminClient, 'send_mail', {
    email: 'alice@outlook.com',
    to: ['friend@example.test'],
    subject: 'Hi',
    text: 'Hello there',
    confirm_send: true,
    request_id: 'send-m-1',
  });
  assert.equal(s1.sent, true);
  assert.equal(s1Replay.replayed_receipt, true);
  assert.equal(fakeGraph.stores['rt-alice'].sentCalls.filter(x => x.kind === 'sendMail').length, 1);

  await callOk(adminClient, 'reply_mail', {
    email: 'alice@outlook.com',
    message_id: 'msg-1',
    text: 'Thanks!',
    confirm_send: true,
    request_id: 'reply-1',
  });
  await callOk(adminClient, 'forward_mail', {
    email: 'alice@outlook.com',
    message_id: 'msg-1',
    to: ['audit@example.test'],
    comment: 'FYI',
    confirm_send: true,
    request_id: 'fwd-1',
  });
  const del = await callOk(adminClient, 'delete_mail', {
    email: 'alice@outlook.com',
    message_id: 'msg-1',
    confirm_delete: true,
  });
  assert.equal(del.deleted, true);

  // 6. OAuth PKCE S256 flow using the same static Bearer token
  const prm = await (await fetch(`${baseUrl}/.well-known/oauth-protected-resource/outlook/mcp`)).json();
  assert.equal(prm.resource, `${origin}/outlook/mcp`);
  assert.deepEqual(prm.authorization_servers, [`${origin}/outlook`]);

  const asm = await (await fetch(`${baseUrl}/.well-known/oauth-authorization-server/outlook`)).json();
  assert.equal(asm.issuer, `${origin}/outlook`);
  assert.equal(asm.authorization_endpoint, `${origin}/outlook/oauth/authorize`);

  const verifier = crypto.randomBytes(32).toString('base64url');
  const challenge = crypto.createHash('sha256').update(verifier).digest('base64url');
  const state = crypto.randomBytes(16).toString('hex');
  const callback = 'https://chatgpt.com/connector_platform_oauth_redirect';
  const authRes = await fetch(
    `${baseUrl}/outlook/oauth/authorize?` +
      new URLSearchParams({
        client_id: 'wutong-chatgpt',
        response_type: 'code',
        redirect_uri: callback,
        resource: `${origin}/outlook/mcp`,
        code_challenge: challenge,
        code_challenge_method: 'S256',
        state,
        scope: 'mail.admin mail.search mail.read offline_access',
      })
  );
  assert.equal(authRes.status, 200);
  const cookie = authRes.headers.get('set-cookie').split(';')[0];
  const html = await authRes.text();
  const reqId = html.match(/name="request_id" value="([\w-]+)"/)[1];

  const consentRes = await fetch(`${baseUrl}/outlook/oauth/authorize`, {
    method: 'POST',
    redirect: 'manual',
    headers: { origin, cookie },
    body: new URLSearchParams({
      request_id: reqId,
      bearer: adminCred.token,
      consent: 'yes',
      decision: 'allow',
    }),
  });
  assert.equal(consentRes.status, 303);
  const redir = new URL(consentRes.headers.get('location'));
  assert.equal(redir.searchParams.get('iss'), `${origin}/outlook`);
  const code = redir.searchParams.get('code');
  assert.ok(code);

  const tokRes = await (
    await fetch(`${baseUrl}/outlook/oauth/token`, {
      method: 'POST',
      body: new URLSearchParams({
        client_id: 'wutong-chatgpt',
        grant_type: 'authorization_code',
        code,
        code_verifier: verifier,
        redirect_uri: callback,
        resource: `${origin}/outlook/mcp`,
      }),
    })
  ).json();
  assert.ok(tokRes.access_token.startsWith('oa_'));

  const oauthClient = await connect(tokRes.access_token);
  assert.equal((await oauthClient.listTools()).tools.length, 17);

  // Revoking parent token immediately revokes both static and OAuth access
  tokenStore.revoke(adminCred.id);
  assert.equal((await fetch(mcpUrl, { headers: { Authorization: `Bearer ${adminCred.token}` } })).status, 401);
  assert.equal((await fetch(mcpUrl, { headers: { Authorization: `Bearer ${tokRes.access_token}` } })).status, 401);
});
