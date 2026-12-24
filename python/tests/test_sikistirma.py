"""Metin yanıtları isteyene sıkıştırılmış gider; içerik aynı kalır, istemeyene ve küçük yanıta dokunulmaz."""
import gzip
import json
import tempfile
import threading
import unittest
from http.client import HTTPConnection
from pathlib import Path

import app as A


class Sikistirma(unittest.TestCase):
    def test_ayni_icerik(self):
        with tempfile.TemporaryDirectory() as tmp:
            uygulama = A.Application(state_dir=Path(tmp))
            sunucu = A.Server(("127.0.0.1", 0), uygulama)
            threading.Thread(target=sunucu.serve_forever, daemon=True).start()

            def al(yol, kodlama=None):
                c = HTTPConnection("127.0.0.1", sunucu.server_port, timeout=20)
                b = {"Cookie": "butce_session=" + uygulama.token}
                if kodlama:
                    b["Accept-Encoding"] = kodlama
                c.request("GET", yol, headers=b)
                y = c.getresponse()
                veri = y.read()
                self.assertEqual(int(y.getheader("Content-Length")), len(veri))
                return y.getheader("Content-Encoding"), veri

            try:
                for yol in ("/", "/i18n-en.js", "/style.css", "/api/meta"):
                    duz, sikisik = al(yol), al(yol, "gzip, deflate, br")
                    self.assertEqual((duz[0], sikisik[0]), (None, "gzip"), yol)
                    self.assertEqual(gzip.decompress(sikisik[1]), duz[1], yol)
                    self.assertLess(len(sikisik[1]), len(duz[1]) / 2, yol)
                self.assertEqual(al("/api/job", "gzip"), (None, json.dumps({"state": "idle"}).encode()))
            finally:
                sunucu.shutdown()
                sunucu.server_close()
                uygulama.executor.shutdown()


if __name__ == "__main__":
    unittest.main()
