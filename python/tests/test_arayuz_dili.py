"""İngilizce arayüz: dil dosyaları sunulur, giriş yönlendirmesi dil seçimini korur."""

import http.client
import sys
import tempfile
import threading
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import app as A  # noqa: E402


class ArayuzDiliTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.TemporaryDirectory()
        cls.app = A.Application(state_dir=Path(cls.tmp.name))
        cls.server = A.Server(("127.0.0.1", 0), cls.app)
        cls.thread = threading.Thread(target=cls.server.serve_forever, kwargs={"poll_interval": 0.05}, daemon=True)
        cls.thread.start()

    @classmethod
    def tearDownClass(cls):
        cls.server.shutdown()
        cls.server.server_close()
        cls.app.executor.shutdown(wait=True)
        cls.tmp.cleanup()

    def get(self, path, cookie=None):
        host, port = self.server.server_address[:2]
        c = http.client.HTTPConnection(host, port, timeout=10)
        c.request("GET", path, headers={"Cookie": cookie} if cookie else {})
        r = c.getresponse()
        body = r.read()
        c.close()
        return r, body

    def test_giris_yonlendirmesi_dili_korur(self):
        r, _ = self.get("/?token=" + self.app.token + "&lang=en")
        self.assertEqual(r.status, 302)
        self.assertEqual(r.getheader("Location"), "/?lang=en")
        r, _ = self.get("/?token=" + self.app.token + "&lang=xx")
        self.assertEqual(r.getheader("Location"), "/")

    def test_dil_dosyalari_sunulur(self):
        cookie = "butce_session=" + self.app.token
        for path in ("/i18n.js", "/i18n-en.js", "/ilk.js"):
            r, body = self.get(path, cookie)
            self.assertEqual(r.status, 200, path)
            self.assertTrue(r.getheader("Content-Type").startswith("text/javascript"), path)
            self.assertGreater(len(body), 1000, path)
        r, body = self.get("/", cookie)
        self.assertIn(b'src="/i18n.js"', body)
        # Anahtarsız istek dil dosyasını da alamaz
        r, _ = self.get("/i18n.js")
        self.assertEqual(r.status, 403)


if __name__ == "__main__":
    unittest.main()
