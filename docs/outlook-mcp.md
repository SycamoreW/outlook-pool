# Outlook Pool MCP (`wutong-outlook`)

- **MCP Endpoint**: `https://mail.example.com/outlook/mcp` (`Streamable HTTP`)
- **Shared Token Store**: Reads `tokens` from `/opt/smtp-catcher/data/mcp/mail.sqlite` (read-only). Uses the exact same static Bearer tokens as `wutong-mail` (`"$HOME/mail-mcp-tokens"/service-agent.token`, or mailbox-scoped tokens minted with `node /opt/smtp-catcher/scripts/mcp-token.js`). Revoking or expiring a token immediately revokes Outlook MCP access as well.
- **ChatGPT / OAuth PKCE S256**:
  - Protected Resource Metadata: `https://mail.example.com/.well-known/oauth-protected-resource/outlook/mcp`
  - Authorization Server Metadata: `https://mail.example.com/.well-known/oauth-authorization-server/outlook`
  - Consent Endpoint: `https://mail.example.com/outlook/oauth/authorize`
  - Client ID: `wutong-chatgpt` (public client, empty Client Secret)

## Tools (17 total for `mailbox='*'` + `mail.admin`)

- **Pool & Search (`mail.search`)**: `list_mailboxes`, `pick_random_mailbox` (`*` only), `search_mail`
- **Read & Verification (`mail.read`)**: `read_mail`, `get_verification_code`, `wait_verification_code`
- **Drafts (`draft.write`)**: `create_draft`, `read_draft`, `update_draft`, `list_drafts`
- **Full Operations (`mail.admin` + `*`)**: `get_attachment`, `set_mail_flags`, `delete_mail` (`confirm_delete: true`), `send_draft`, `send_mail`, `reply_mail`, `forward_mail` (`confirm_send: true` + `request_id`)

## Tests

```bash
cd /opt/outlook-pool
node --test test/core.test.js test/mcp.test.js
```
