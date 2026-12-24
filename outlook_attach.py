#!/usr/bin/env python3
"""outlook-attach: download Outlook attachments and forward mail via Microsoft Graph.

Stdlib only. OAuth device-code flow; token cache at ~/.config/outlook-attach/tokens.json (0600).
Client id: env OUTLOOK_ATTACH_CLIENT_ID, else config file, else a public Microsoft
first-party client id (validation only — register your own Azure app for production, see README).
"""
import argparse, base64, json, os, sys, time, urllib.parse, urllib.request, urllib.error
from pathlib import Path

DEFAULT_CLIENT_ID = "14d82eec-204b-4c2f-b7e8-296a70dab67e"  # Microsoft Graph Command Line Tools (public)
TENANT = os.environ.get("OUTLOOK_ATTACH_TENANT", "common")
SCOPES = "https://graph.microsoft.com/Mail.ReadWrite https://graph.microsoft.com/Mail.Send offline_access User.Read"
GRAPH = "https://graph.microsoft.com/v1.0"
CONFIG_DIR = Path(os.environ.get("OUTLOOK_ATTACH_HOME", Path.home() / ".config" / "outlook-attach"))
TOKEN_FILE = CONFIG_DIR / "tokens.json"

def client_id():
    if os.environ.get("OUTLOOK_ATTACH_CLIENT_ID"):
        return os.environ["OUTLOOK_ATTACH_CLIENT_ID"]
    cfg = CONFIG_DIR / "config.json"
    if cfg.exists():
        try:
            return json.loads(cfg.read_text()).get("client_id") or DEFAULT_CLIENT_ID
        except Exception:
            pass
    return DEFAULT_CLIENT_ID

def http(method, url, data=None, headers=None, raw=False):
    body = None
    hdrs = dict(headers or {})
    if data is not None:
        if isinstance(data, dict) and hdrs.get("Content-Type") == "application/x-www-form-urlencoded":
            body = urllib.parse.urlencode(data).encode()
        elif isinstance(data, (dict, list)):
            body = json.dumps(data).encode(); hdrs.setdefault("Content-Type", "application/json")
        else:
            body = data
    req = urllib.request.Request(url, data=body, headers=hdrs, method=method)
    for attempt in range(4):
        try:
            with urllib.request.urlopen(req, timeout=60) as r:
                payload = r.read()
                return payload if raw else json.loads(payload or b"{}")
        except urllib.error.HTTPError as e:
            payload = e.read()
            if e.code == 429 and attempt < 3:
                time.sleep(int(e.headers.get("Retry-After", "5"))); continue
            try:
                err = json.loads(payload)
            except Exception:
                err = {"error": payload.decode("utf-8", "replace")[:500]}
            raise GraphError(e.code, err) from None

class GraphError(Exception):
    def __init__(self, status, err):
        self.status, self.err = status, err
        msg = err.get("error_description") or (err.get("error") or {}).get("message") if isinstance(err.get("error"), dict) else err.get("error")
        super().__init__(f"HTTP {status}: {msg or err}")

# ---- token cache ----
def load_tokens():
    if TOKEN_FILE.exists():
        try: return json.loads(TOKEN_FILE.read_text())
        except Exception: return {}
    return {}

def save_tokens(tokens):
    CONFIG_DIR.mkdir(parents=True, exist_ok=True)
    tmp = TOKEN_FILE.with_suffix(".tmp")
    tmp.write_text(json.dumps(tokens, indent=2))
    os.chmod(tmp, 0o600); tmp.replace(TOKEN_FILE); os.chmod(TOKEN_FILE, 0o600)

def store_token(email, tok):
    tokens = load_tokens()
    tokens[email] = {"access_token": tok["access_token"], "refresh_token": tok.get("refresh_token"),
                     "expires_at": time.time() + int(tok.get("expires_in", 3600)) - 60,
                     "client_id": client_id()}
    save_tokens(tokens)

def token_url():
    return f"https://login.microsoftonline.com/{TENANT}/oauth2/v2.0/token"

def refresh(email, entry):
    tok = http("POST", token_url(), data={
        "client_id": entry.get("client_id") or client_id(), "grant_type": "refresh_token",
        "refresh_token": entry["refresh_token"], "scope": SCOPES},
        headers={"Content-Type": "application/x-www-form-urlencoded"})
    store_token(email, tok)  # rotation: always persist the newest refresh token
    return tok["access_token"]

def access_token(account=None):
    tokens = load_tokens()
    if not tokens:
        sys.exit("No account logged in. Run: outlook-attach login")
    if account:
        email = next((k for k in tokens if k.lower() == account.lower()), None)
        if not email: sys.exit(f"Account not found: {account} (have: {', '.join(tokens)})")
    elif len(tokens) == 1:
        email = next(iter(tokens))
    else:
        sys.exit(f"Multiple accounts, pass --account: {', '.join(tokens)}")
    entry = tokens[email]
    if time.time() < entry.get("expires_at", 0):
        return email, entry["access_token"]
    if not entry.get("refresh_token"):
        sys.exit(f"Token expired and no refresh token for {email}. Run: outlook-attach login")
    return email, refresh(email, entry)

def graph(method, path, token, data=None, raw=False):
    url = path if path.startswith("http") else GRAPH + path
    return http(method, url, data=data, headers={"Authorization": f"Bearer {token}"}, raw=raw)

# ---- commands ----
def cmd_login(args):
    cid = client_id()
    dc = http("POST", f"https://login.microsoftonline.com/{TENANT}/oauth2/v2.0/devicecode",
              data={"client_id": cid, "scope": SCOPES},
              headers={"Content-Type": "application/x-www-form-urlencoded"})
    print(dc.get("message") or f"Open {dc['verification_uri']} and enter code {dc['user_code']}")
    if args.json:
        print(json.dumps({"verification_uri": dc["verification_uri"], "user_code": dc["user_code"],
                          "expires_in": dc.get("expires_in")}))
    interval = int(dc.get("interval", 5)); deadline = time.time() + int(dc.get("expires_in", 900))
    while time.time() < deadline:
        time.sleep(interval)
        try:
            tok = http("POST", token_url(), data={
                "client_id": cid, "grant_type": "urn:ietf:params:oauth:grant-type:device_code",
                "device_code": dc["device_code"]},
                headers={"Content-Type": "application/x-www-form-urlencoded"})
            break
        except GraphError as e:
            code = e.err.get("error")
            if code == "authorization_pending": continue
            if code == "slow_down": interval += 5; continue
            raise
    else:
        sys.exit("Device code expired before authorization completed.")
    me = graph("GET", "/me?$select=mail,userPrincipalName,displayName", tok["access_token"])
    email = me.get("mail") or me.get("userPrincipalName")
    store_token(email, tok)
    print(f"Logged in as {email}" + (f" ({me.get('displayName')})" if me.get("displayName") else ""))
    if cid == DEFAULT_CLIENT_ID:
        print("Note: using public validation client id. Register your own Azure app for production (see README).")

def cmd_accounts(args):
    tokens = load_tokens()
    out = [{"email": k, "expires_at": v.get("expires_at")} for k, v in tokens.items()]
    print(json.dumps(out, indent=2) if args.json else ("\n".join(k for k in tokens) or "No accounts. Run: outlook-attach login"))

def attachments(token, message_id):
    mid = urllib.parse.quote(message_id, safe="")
    items, url = [], f"/me/messages/{mid}/attachments?$select=id,name,contentType,size,isInline,@odata.type"
    while url:
        page = graph("GET", url, token)
        items += page.get("value", [])
        url = page.get("@odata.nextLink")
    return items

def cmd_list(args):
    _, token = access_token(args.account)
    items = attachments(token, args.message_id)
    if args.json:
        print(json.dumps(items, indent=2)); return
    if not items: print("No attachments."); return
    for a in items:
        print(f"{a['id']}\n  {a.get('name')}  {a.get('contentType')}  {a.get('size')} bytes"
              f"{'  (inline)' if a.get('isInline') else ''}  {a.get('@odata.type','')}")

def safe_name(name, fallback):
    name = Path(name or fallback).name.strip() or fallback
    return "".join(c if c not in '/\\:*?"<>|' else "_" for c in name)

def cmd_download(args):
    _, token = access_token(args.account)
    items = attachments(token, args.message_id)
    if args.attachment_id:
        items = [a for a in items if a["id"] == args.attachment_id]
        if not items: sys.exit(f"Attachment id not found: {args.attachment_id}")
    elif not args.all:
        items = [a for a in items if not a.get("isInline")] or items
    outdir = Path(args.out or "."); outdir.mkdir(parents=True, exist_ok=True)
    mid = urllib.parse.quote(args.message_id, safe="")
    results = []
    for a in items:
        aid = urllib.parse.quote(a["id"], safe="")
        if a.get("@odata.type", "").endswith("itemAttachment"):
            data = graph("GET", f"/me/messages/{mid}/attachments/{aid}?$expand=microsoft.graph.itemattachment/item", token)
            payload = json.dumps(data.get("item", data), indent=2).encode()
            name = safe_name(a.get("name"), "attached-item") + ".json"
        else:
            # /$value streams raw bytes; works for large files where contentBytes is omitted.
            payload = graph("GET", f"/me/messages/{mid}/attachments/{aid}/$value", token, raw=True)
            name = safe_name(a.get("name"), a["id"])
        dest = outdir / name
        n = 1
        while dest.exists() and not args.overwrite:
            dest = outdir / f"{Path(name).stem}-{n}{Path(name).suffix}"; n += 1
        dest.write_bytes(payload)
        results.append({"name": a.get("name"), "path": str(dest), "bytes": len(payload)})
        print(f"{dest}  ({len(payload)} bytes)")
    if args.json: print(json.dumps(results, indent=2))

def cmd_forward(args):
    _, token = access_token(args.account)
    mid = urllib.parse.quote(args.message_id, safe="")
    body = {"comment": args.comment or "",
            "toRecipients": [{"emailAddress": {"address": t}} for t in args.to]}
    graph("POST", f"/me/messages/{mid}/forward", token, data=body)
    print(f"Forwarded to {', '.join(args.to)}")

def cmd_search(args):
    _, token = access_token(args.account)
    q = urllib.parse.quote(f'"{args.query}"')
    page = graph("GET", f"/me/messages?$search={q}&$top={args.top}"
                        "&$select=id,subject,from,receivedDateTime,hasAttachments", token)
    items = page.get("value", [])
    if args.json:
        print(json.dumps(items, indent=2)); return
    for m in items:
        frm = ((m.get("from") or {}).get("emailAddress") or {}).get("address", "")
        print(f"{m.get('receivedDateTime','')[:10]}  {frm}  {m.get('subject','')}"
              f"{'  [attachments]' if m.get('hasAttachments') else ''}\n  {m['id']}")

def main(argv=None):
    p = argparse.ArgumentParser(prog="outlook-attach", description=__doc__)
    p.add_argument("--account", help="mailbox email (when multiple logged in)")
    p.add_argument("--json", action="store_true", help="JSON output")
    sub = p.add_subparsers(dest="cmd", required=True)
    sub.add_parser("login", help="device-code login")
    sub.add_parser("accounts", help="list logged-in accounts")
    s = sub.add_parser("list-attachments"); s.add_argument("message_id")
    s = sub.add_parser("download"); s.add_argument("message_id")
    s.add_argument("--attachment-id"); s.add_argument("--all", action="store_true", help="include inline")
    s.add_argument("--out", help="output directory"); s.add_argument("--overwrite", action="store_true")
    s = sub.add_parser("forward"); s.add_argument("message_id")
    s.add_argument("--to", action="append", required=True); s.add_argument("--comment", default="")
    s = sub.add_parser("search"); s.add_argument("query"); s.add_argument("--top", type=int, default=10)
    args = p.parse_args(argv)
    try:
        {"login": cmd_login, "accounts": cmd_accounts, "list-attachments": cmd_list,
         "download": cmd_download, "forward": cmd_forward, "search": cmd_search}[args.cmd](args)
    except GraphError as e:
        sys.exit(f"Error: {e}")

if __name__ == "__main__":
    main()
