import base64, json, os, sys, tempfile, unittest
from pathlib import Path
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).parent.parent))
os.environ["OUTLOOK_ATTACH_HOME"] = tempfile.mkdtemp()
import outlook_attach as oa

ATT = [{"id": "A1", "name": "folio.pdf", "contentType": "application/pdf", "size": 5,
        "isInline": False, "@odata.type": "#microsoft.graph.fileAttachment"},
       {"id": "A2", "name": "logo.png", "contentType": "image/png", "size": 3,
        "isInline": True, "@odata.type": "#microsoft.graph.fileAttachment"}]

class FakeHTTP:
    def __init__(self): self.calls = []
    def __call__(self, method, url, data=None, headers=None, raw=False):
        self.calls.append((method, url, data))
        if url.endswith("/attachments?$select=id,name,contentType,size,isInline,@odata.type"):
            return {"value": ATT}
        if url.endswith("/attachments/A1/$value"):
            return b"%PDF!"
        if url.endswith("/forward"):
            assert data["toRecipients"][0]["emailAddress"]["address"] == "x@example.com"
            return {}
        if "oauth2/v2.0/token" in url and data.get("grant_type") == "refresh_token":
            return {"access_token": "new-at", "refresh_token": "new-rt", "expires_in": 3600}
        raise AssertionError(f"unexpected {method} {url}")

class Args: pass

class TestTool(unittest.TestCase):
    def setUp(self):
        self.fake = FakeHTTP()
        self.p = patch.object(oa, "http", self.fake); self.p.start()
        oa.save_tokens({"me@example.com": {"access_token": "at", "refresh_token": "rt",
                                           "expires_at": 9999999999, "client_id": "cid"}})
    def tearDown(self): self.p.stop()

    def test_list_and_download_skips_inline(self):
        a = Args(); a.account = None; a.message_id = "MSG1"; a.attachment_id = None
        a.all = False; a.json = False; a.overwrite = True
        with tempfile.TemporaryDirectory() as d:
            a.out = d; oa.cmd_download(a)
            self.assertEqual((Path(d) / "folio.pdf").read_bytes(), b"%PDF!")
            self.assertFalse((Path(d) / "logo.png").exists())

    def test_forward(self):
        a = Args(); a.account = None; a.message_id = "MSG1"; a.to = ["x@example.com"]; a.comment = "hi"
        oa.cmd_forward(a)
        self.assertTrue(any(u.endswith("/forward") for _, u, _ in self.fake.calls))

    def test_refresh_rotates_token(self):
        oa.save_tokens({"me@example.com": {"access_token": "old", "refresh_token": "rt",
                                           "expires_at": 0, "client_id": "cid"}})
        email, tok = oa.access_token()
        self.assertEqual(tok, "new-at")
        self.assertEqual(oa.load_tokens()["me@example.com"]["refresh_token"], "new-rt")
        self.assertEqual(oa.TOKEN_FILE.stat().st_mode & 0o777, 0o600)

    def test_safe_name(self):
        self.assertEqual(oa.safe_name("../../etc/passwd", "x"), "passwd")
        self.assertEqual(oa.safe_name(None, "fallback"), "fallback")

if __name__ == "__main__":
    unittest.main()
