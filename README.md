# outlook-attach

Download Outlook attachments and forward mail from the command line, via the
Microsoft Graph API. Python 3 standard library only — no dependencies.

Built to fill a gap: some Outlook connectors/tools can read mail and see the
`has_attachments` flag but cannot download attachments or forward messages.
This tool does both, and works standalone or next to such a connector
(the connector finds the message id, this tool fetches the files).

## Usage

```bash
outlook-attach login                      # device-code login (prints URL + code)
outlook-attach accounts                   # list logged-in mailboxes
outlook-attach search "hotel folio"       # find messages (shows ids + attachment flag)
outlook-attach list-attachments <message-id>
outlook-attach download <message-id> [--out DIR] [--all] [--attachment-id ID]
outlook-attach forward <message-id> --to someone@example.com [--comment "FYI"]
```

Global flags: `--account <email>` (when several mailboxes are logged in),
`--json` (machine-readable output, handy for agents/scripts).

Notes:

- `download` skips inline images by default; `--all` includes them.
- File attachments stream via Graph `/$value`, so large files work.
  Attached items (e.g. a forwarded message as itemAttachment) are saved as JSON.
- Filenames are sanitized; existing files are not overwritten unless `--overwrite`.
- 429 responses are retried honoring `Retry-After`.
- Tokens are cached at `~/.config/outlook-attach/tokens.json` (mode 0600),
  keyed by account, with refresh-token rotation. Override the directory with
  `OUTLOOK_ATTACH_HOME`. Delete the file to log out.

## Authentication and client id

Login uses the OAuth 2.0 device-code flow against
`login.microsoftonline.com/common`, so both personal Microsoft accounts and
work/school accounts work. Scopes: `Mail.ReadWrite`, `Mail.Send`,
`offline_access`, `User.Read`. No password ever touches this tool.

Out of the box it uses the `outlook-attach` app registered in Microsoft
Entra ID (client id `a4bf8a0d-830c-4e7a-8620-5bfc11e5db9e`, multi-tenant +
personal Microsoft accounts, public client flows enabled). Note: the
publisher is not yet verified, so some work/school tenants may block user
consent; personal accounts are unaffected. You can also register your own
Azure app and point the tool at it (below).

### Register your own Azure app (optional)

1. Go to [portal.azure.com](https://portal.azure.com) → **Microsoft Entra ID**
   → **App registrations** → **New registration**.
2. Name it anything (e.g. `outlook-attach`). Supported account types:
   **Accounts in any organizational directory and personal Microsoft accounts**.
3. Register, then copy the **Application (client) ID**.
4. **Authentication** → enable **Allow public client flows** → Save.
5. **API permissions** → **Add a permission** → **Microsoft Graph** →
   **Delegated permissions** → add `Mail.ReadWrite`, `Mail.Send`, `User.Read`
   (`offline_access` is granted with the sign-in). No admin consent needed for
   personal accounts; work/school tenants may require it.
6. Point the tool at your app:

   ```bash
   export OUTLOOK_ATTACH_CLIENT_ID=<your-client-id>
   # or persist it:
   mkdir -p ~/.config/outlook-attach
   echo '{"client_id": "<your-client-id>"}' > ~/.config/outlook-attach/config.json
   ```

   Then run `outlook-attach login` again.

## Security notes

- The token cache contains refresh tokens — treat it like a password.
  It is written with `0600` permissions; keep it out of backups/shares.
- Only log in on machines you control. Revoke access anytime at
  [account.microsoft.com](https://account.microsoft.com) → Privacy → Apps
  (personal) or your tenant's enterprise applications page (work/school).
- This tool acts with your mailbox permissions. Review `--to` addresses
  before forwarding.

## Development

```bash
python3 -m unittest discover -s tests -v
```

Tests mock the Graph HTTP layer; no network or account needed.

## License

MIT
