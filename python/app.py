"""Single-user, loopback-only dashboard. No network services or Excel automation.

Tek dış bağlantı guncelleme.py: kullanıcı izin verirse haftada bir son sürümün numarası okunur."""

from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from http.cookies import SimpleCookie
from urllib.parse import urlsplit, parse_qs, quote
from pathlib import Path
from decimal import Decimal
from concurrent.futures import ThreadPoolExecutor
import argparse, gzip, json, secrets, threading, sqlite3, traceback, subprocess, sys, os, webbrowser, time
from datetime import datetime
from model import Dataset
from notes import Notes
import jobs, butce
import configuration
import guncelleme
import workspace
import kalem
import onizleme
import tanitma

BASE = Path(__file__).resolve().parent
MAX_BODY = 2 * 1024 * 1024


def serial(value):
    if isinstance(value, Decimal):
        return float(value)
    if isinstance(value, Path):
        return str(value)
    raise TypeError(type(value).__name__)



def geri_bildirim_ayari(html: bytes) -> bytes:
    """Kurum ayarı: Baslat.bat yanındaki geri-bildirim.json ({"adres": "..."} ya da {"kapali": true}) sayfadaki
    geri bildirim düğmesine işlenir. Dosya yoksa geri bildirim geliştiriciye gider. Hiçbir veri gönderilmez."""
    try:
        ayar = json.loads((BASE / "geri-bildirim.json").read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return html
    if not isinstance(ayar, dict):
        return html
    ek = ""
    if ayar.get("kapali") is True:
        ek = " data-kapali"
    elif isinstance(ayar.get("adres"), str) and ayar["adres"].strip():
        from html import escape
        ek = ' data-adres="' + escape(ayar["adres"].strip(), quote=True) + '"'
    return html.replace(b'<meta name="geri-bildirim" ', ('<meta name="geri-bildirim"' + ek + " ").encode("utf-8"), 1)

# Paketteki örnek set iki dilde (tools/ornek_en.py): İngilizce arayüz İngilizce örneği açar.
SAMPLES = {"tr": BASE / "ornek" / "Ayarlar.xlsx", "en": BASE / "ornek_en" / "Settings.xlsx"}


def sample(lang):
    return SAMPLES["en"] if lang == "en" and SAMPLES["en"].is_file() else SAMPLES["tr"]


class Application:
    def __init__(self, settings=None, closing=None, state_dir=None):
        self.state_dir = Path(state_dir or BASE / "kullanici")
        self.state_dir.mkdir(parents=True, exist_ok=True)
        self.notes = Notes(self.state_dir / "kayitlar.sqlite3")
        with self.notes.connect() as c:
            c.execute("CREATE TABLE IF NOT EXISTS preferences (key TEXT PRIMARY KEY,value TEXT)")
        saved = self.preference("startup", {})
        explicit = settings is not None
        default = sample(os.environ.get("BUTCE_DIL"))
        settings = Path(settings or saved.get("settings") or default)
        if not settings.is_file():
            settings = default
        # Hatırlanan ayar dosyası bozuksa (ör. geçersiz önemlilik oranı) uygulama hiç açılmıyor,
        # kullanıcı da arayüzden düzeltemiyordu (7 Aralık 2026 Windows canlı kontrolü). Örnek
        # ayarlarla açılır, ne olduğu ekranın üstünde yazar; Kaynaklar'dan düzeltilip yeniden seçilir.
        self.startup_notice = None
        try:
            self._open(settings, closing, saved)
        except Exception as error:
            if explicit or settings.resolve() == default.resolve():
                raise
            self.startup_notice = (
                f"Son kullanılan ayar dosyası açılamadı ({settings}): {error} "
                "Uygulama örnek ayarlarla açıldı. Dosyayı düzeltip Kaynaklar'dan yeniden seçin."
            )
            self._open(default, None, {})
        self.executor = ThreadPoolExecutor(max_workers=1)
        self.lock = threading.Lock()
        self.kayit_kilidi = threading.Lock()  # oku-değiştir-yaz kayıtları (görünüm, açıklama) sırayla; iş kilidinden ayrı
        self.job = None
        self.stage_listener = None  # tarayıcı demosu: adım metni iş bitmeden ekrana gider
        self.workspace = workspace.Workspace(self)
        self.downloads = {}
        self.token = secrets.token_urlsafe(32)

    def _open(self, settings, closing, saved):
        if closing is None:
            if saved.get("settings") == str(settings.resolve()) and saved.get("closing"):
                closing = tuple(saved["closing"])
            else:
                cfg = butce.read_settings(settings)
                folder = settings.parent / cfg["maliyet_klasoru"]
                periods = []
                for path in folder.glob("*.xlsx"):
                    if path.name.startswith("~$"):
                        continue
                    try:
                        periods.append(butce.filename_period(path))
                    except ValueError:
                        pass
                if not periods:
                    raise ValueError("Kaynak adlarında yıl/ay bulunamadı.")
                closing = max(periods)
        self.data = Dataset(settings, closing)

    def match_sample(self, lang):
        """Açık ayar dosyası paketteki örnekse, arayüz diline ait örneğe geçilir; kullanıcının dosyasına dokunulmaz."""
        target = sample(lang).resolve()
        with self.lock:
            busy = (self.job or {}).get("state") in ("queued", "running")
            current = Path(self.data.settings).resolve()
            if busy or lang not in SAMPLES or current == target or current not in {p.resolve() for p in SAMPLES.values()}:
                return
            self._open(target, None, {})

    def scan_sources(self, args):
        """Yeni şirket için klasörü tarar. sample=True paketteki ikinci örnek şirketi kullanır."""
        if args.get("sample"):
            second = sample(args.get("lang")).parent
            folder = next(p for p in (second / "second_company", second / "ikinci_sirket") if p.is_dir())
            target = self.state_dir / folder.name
        else:
            folder = str(args.get("folder") or "").strip()
            target = Path(folder).expanduser().parent
        result = tanitma.scan(folder, args.get("extra") or [])
        name = "Settings" if args.get("lang") == "en" else "Ayarlar"
        path, i = target / f"{name}.xlsx", 2
        while path.exists():
            path, i = target / f"{name}_{i}.xlsx", i + 1
        return tanitma.blank(result, path.resolve())

    def preference(self, key, default=None):
        with self.notes.connect() as c:
            row = c.execute("SELECT value FROM preferences WHERE key=?", (key,)).fetchone()
        if row:
            try:
                return json.loads(row[0])
            except ValueError:
                pass
        return default

    def save_preference(self, key, value):
        with self.notes.connect() as c:
            c.execute(
                "INSERT OR REPLACE INTO preferences VALUES (?,?)",
                (key, json.dumps(value, ensure_ascii=False)),
            )

    def meta(self):
        meta = self.data.meta()
        meta["startupNotice"] = self.startup_notice
        meta["savedFilters"] = self.saved_filters(meta["options"])
        try:
            meta["configuration"] = configuration.preview(self.data.settings, self.data.closing)
        except Exception as error:
            cfg = self.data.config
            meta["configuration"] = {
                "settings": str(self.data.settings),
                "fingerprint": None,
                "locations": {
                    key: str((self.data.root / cfg[code]).resolve()) if cfg[code] else ""
                    for key, code in configuration.KEYS.items()
                },
                "fixed": sorted(set(configuration.KEYS) - configuration.separate_keys(cfg)),
                "mappings": meta["mappings"],
                "error": str(error),
            }
        meta["mappingReview"] = self.workspace.review()
        meta["output"] = self.preference("output", str(BASE / "ciktilar"))
        return meta

    def saved_filters(self, options):
        return configuration.reconcile_selection(
            self.preference("filters", None),
            self.preference("filterOptions", options),
            options,
        )

    def opening_query(self):
        """Açılış seçimi ve sonucu: kayıtlı seçim hesaplanabiliyorsa o, değilse varsayılan (boş seçim; web/app.js init ile
        aynı kural). Arayüz bunu meta'yı beklemeden ister (web/ilk.js); seçim sonuçla birlikte döner."""
        saved = self.saved_filters(self.data.meta()["options"])
        if saved:
            try:
                return saved, self.query(saved)
            except Exception:
                pass
        return None, self.query({})

    def query(self, state):
        data = self.data
        result = data.query(state)
        notes = (
            self.notes.list(data, result["selection"]["months"])
            if result["selection"]["years"] == [data.budget_year]
            else {}
        )
        for row in result["priority"]["rows"]:
            row.update(notes.get((row["department"], row["code"]), {"note": "", "stale": False}))
        result["otherNotes"] = (
            self.notes.elsewhere(data, result["selection"]["months"])
            if result["selection"]["years"] == [data.budget_year]
            else []
        )
        result["noteCount"] = sum(bool(n["note"] or n.get("staleNote")) for n in notes.values())
        # Tutarı değiştiği için yeniden doğrulanması gereken açıklamalar, kalem aşım listesinde olmasa da bildirilir.
        result["staleNotes"] = [
            {"department": n, "code": code, "item": data.catalog[code][0]}
            for (n, code), r in notes.items()
            if r.get("stale") and (r.get("staleNote") or r["note"]) and n in result["selection"]["departments"]
        ]
        return result

    def load_result(self, message):
        """Kaynak yenileme sonucu: kaç bölüm okundu, hangileri eksik, incelenecek kaç konu var."""
        data = self.data
        read = {s["department"] for s in data.sources}
        missing = [n for n in data.departments if n not in read]
        details = [f"{len(read)}/{len(data.departments)} bölüm okundu."]
        if missing:
            details.append("Kapanış kaynağı eksik bölüm: " + ", ".join(missing))
        unread = [f"{w[2]}: {w[3]}" for w in data.warnings if w[2] and not w[1] and str(w[3]).startswith("Dosya okunamadı")]
        return {
            "message": message,
            "details": details + unread,
            "issues": len(workspace.quality(data, {})["issues"]),
            "meta": self.meta(),
        }

    def start_job(self, kind, args):
        with self.lock:
            if self.job and self.job["state"] == "running":
                raise ValueError("Bir işlem devam ediyor; tamamlanmasını bekleyin.")
            job = {
                "id": secrets.token_hex(8),
                "state": "running",
                "kind": kind,
                "started": datetime.now().isoformat(timespec="seconds"),
                "stage": "Sırada",
                "cancelRequested": False,
                "cancellable": True,
            }
            self.job = job

        def checkpoint(message):
            with self.lock:
                job["stage"] = message
                cancelled = job["cancelRequested"]
            if getattr(self, "stage_listener", None):
                self.stage_listener(message)
            if cancelled:
                raise workspace.Cancelled("İşlem güvenli adım sınırında durduruldu; önceki raporlar korundu.")

        def work():
            run_id = None
            try:
                checkpoint("İşlem hazırlanıyor")
                if kind == "load":
                    closing = args["closing"]
                    if (
                        not isinstance(closing, list)
                        or len(closing) != 2
                        or any(type(v) is not int for v in closing)
                    ):
                        raise ValueError("Kapanış yılı ve ayı tam sayı olmalı.")
                    candidate = Dataset(args["settings"], closing, progress=checkpoint)
                    checkpoint("Kaynaklar doğrulandı")
                    self.data = candidate
                    self.startup_notice = None
                    self.save_preference(
                        "startup", {"settings": str(candidate.settings), "closing": list(candidate.closing)}
                    )
                    self.save_preference("filters", None)
                    result = self.load_result("Kaynaklar yenilendi.")
                elif kind == "configure":
                    candidate, backup = configuration.update_locations(
                        args["settings"],
                        args["expectedSettings"],
                        args["fingerprint"],
                        args["locations"],
                        args["closing"],
                        Dataset,
                    )
                    self.data = candidate
                    self.startup_notice = None
                    self.save_preference(
                        "startup", {"settings": str(candidate.settings), "closing": list(candidate.closing)}
                    )
                    self.save_preference("filters", None)
                    result = {
                        **self.load_result(
                            "Kaynak yolları ayar Excel’ine kaydedildi ve tüm eşleştirmeler yeniden okundu."
                        ),
                        "backup": backup,
                    }
                elif kind == "define":
                    checkpoint("Tanımlar doğrulanıyor")
                    candidate, backup = tanitma.save(args, lambda p, c: Dataset(p, c, progress=checkpoint))
                    self.data = candidate
                    self.startup_notice = None
                    self.save_preference(
                        "startup", {"settings": str(candidate.settings), "closing": list(candidate.closing)}
                    )
                    self.save_preference("filters", None)
                    result = {"message": "Tanımlar kaydedildi.", "backup": backup,
                              "settings": str(candidate.settings), "meta": self.meta()}
                elif kind == "layout":
                    checkpoint("Tablo düzeni doğrulanıyor")
                    candidate, backup = configuration.update_layout(
                        self.data.settings,
                        args["fingerprint"],
                        args["parameters"],
                        list(self.data.closing),
                        lambda p, c: Dataset(p, c, progress=checkpoint),
                    )
                    self.data = candidate
                    self.startup_notice = None
                    result = {
                        "message": "Tablo düzeni doğrulandı ve kaydedildi.",
                        "backup": backup,
                        "meta": self.meta(),
                    }
                elif kind in ("report", "replay"):
                    if kind == "replay":
                        snapshot, previous = self.workspace.replay_settings(args["id"])
                        original = previous["args"]
                        months = original["months"]
                        year = original["year"]
                        lang = original.get("lang", "tr")
                        candidate = Dataset(snapshot, previous["closing"], progress=checkpoint)
                        candidate.identity = previous["dataset"]
                    else:
                        months = args["months"]
                        year = args["year"]
                        lang = args.get("lang", "tr")
                        checkpoint("Güncel kaynaklar okunuyor")
                        candidate = Dataset(self.data.settings, self.data.closing, progress=checkpoint)
                    if (
                        type(year) is not int
                        or not isinstance(months, list)
                        or not months
                        or any(type(m) is not int or not 1 <= m <= 12 for m in months)
                    ):
                        raise ValueError("Rapor yılı ve ayları geçersiz.")
                    if lang not in ("tr", "en"):
                        raise ValueError("Rapor dili geçersiz.")
                    # Read sources again so monthly revisions are reflected in the exported reports.
                    frozen_notes = (
                        {
                            (r["department"], r["code"]): {
                                k: v for k, v in r.items() if k not in ("department", "code")
                            }
                            for r in previous.get("notes", [])
                        }
                        if kind == "replay"
                        else self.notes.list(candidate, sorted(set(months)))
                    )
                    run_id, snapshot = self.workspace.capture(
                        candidate,
                        kind,
                        {"year": year, "months": sorted(set(months)), "output": args["output"], "lang": lang},
                        checkpoint,
                        notes=frozen_notes,
                    )
                    frozen = Dataset(snapshot, candidate.closing, progress=checkpoint)
                    frozen.identity = candidate.identity
                    result = jobs.report(
                        frozen, year, sorted(set(months)), args["output"], frozen_notes, checkpoint=checkpoint, lang=lang
                    )
                    result["runId"] = run_id
                    self.workspace.finish(run_id, "done", result)
                    if kind == "report":
                        self.data = candidate
                        self.startup_notice = None
                    self.save_preference("output", args["output"])
                    scope = {"filters": {"year": [year], "month": sorted(set(months))}}
                    result["message"] = f"{len(result['files'])} rapor oluşturuldu."
                    result["issues"] = len(workspace.quality(candidate, scope)["issues"])
                    result["meta"] = self.meta()
                elif kind == "import":
                    months = self.data.selection(args["state"])[2]
                    if self.data.selection(args["state"])[1] != [self.data.budget_year]:
                        raise ValueError("Açıklamalar için bütçe yılını tek başına seçin.")
                    summary = {}
                    count = self.notes.import_files(
                        self.data, months, args["paths"], overwrite=args.get("overwrite") is True, report=summary
                    )
                    result = {"message": f"{count} bölüm–gider açıklaması yüklendi.", **summary}
                elif kind == "merge":
                    result = jobs.merge(args["general"], args["managers"], args["output"])
                else:
                    raise ValueError("Bilinmeyen işlem.")
                for path in result.get("files", []):
                    key = secrets.token_urlsafe(16)
                    self.downloads[key] = Path(path)
                    result.setdefault("downloads", []).append(
                        {"name": Path(path).name, "url": "/download/" + key}
                    )
                with self.lock:
                    job.update(state="done", result=result)
            except Exception as e:
                status = "cancelled" if isinstance(e, workspace.Cancelled) else "error"
                if run_id:
                    self.workspace.finish(run_id, status, {"error": str(e)})
                with self.lock:
                    job.update(state=status, error=str(e))
                with (self.state_dir / "hatalar.log").open("a", encoding="utf-8") as f:
                    f.write(datetime.now().isoformat() + "\n" + traceback.format_exc() + "\n")

        self.executor.submit(work)
        return dict(job)


def ilk_ekran_ozeti(result):
    """Açılışın ilk ekranı (Genel durum) için hafif sorgu sonucu: öncelik listesinin ilk 3 satırı ve toplam sayısı, doğrulama
    tablosu yok (~110 KB yerine ~30 KB). Arayüz tam sonucu hemen arkadan ister (web/app.js refresh). Telefonda yavaş ağda
    ilk panel tam sonucu bekleyince ~3,1 sn sonra çiziliyordu (ortak ekran testi, kayma; 21 Aralık 2026)."""
    priority = result["priority"]
    return {**result, "priority": {**priority, "rows": priority["rows"][:3], "toplam": len(priority["rows"])}, "audit": None, "ozet": True}


class Server(ThreadingHTTPServer):
    daemon_threads = True
    allow_reuse_address = False

    def __init__(self, address, application):
        self.application = application
        super().__init__(address, Handler)
        self.origin = f"http://127.0.0.1:{self.server_port}"


class Handler(BaseHTTPRequestHandler):
    server_version = "ButceYerel/1.0"

    def log_message(self, *args):
        pass

    def send(self, code, body=b"", kind="application/json; charset=utf-8", headers=None):
        if isinstance(body, (dict, list)):
            body = json.dumps(body, ensure_ascii=False, default=serial, allow_nan=False).encode()
        if isinstance(body, str):
            body = body.encode("utf-8")
        # Metin yanıtları sıkıştırılır: İngilizce açılış ~75 KB sözlük yüzünden ekran testinin 2500 ms sınırında gidip
        # geliyordu (24 Aralık 2026). Excel dosyaları zaten sıkışık, dokunulmaz.
        sikis = len(body) > 2048 and kind.startswith(("text/", "application/json")) and "gzip" in self.headers.get("Accept-Encoding", "")
        if sikis:
            body = gzip.compress(body, 5)
        self.send_response(code)
        self.send_header("Content-Type", kind)
        if sikis:
            self.send_header("Content-Encoding", "gzip")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("Referrer-Policy", "no-referrer")
        self.send_header(
            "Content-Security-Policy",
            "default-src 'self'; script-src 'self'; style-src 'self' 'unsafe-inline'; img-src 'self' data:; connect-src 'self'; object-src 'none'; base-uri 'none'; frame-ancestors 'none'",
        )
        for k, v in (headers or {}).items():
            self.send_header(k, v)
        self.end_headers()
        try:
            self.wfile.write(body)
        except (BrokenPipeError, ConnectionResetError):
            pass

    def authorized(self):
        expected = urlsplit(self.server.origin).netloc
        if self.headers.get("Host") != expected:
            return False
        cookie = SimpleCookie()
        try:
            cookie.load(self.headers.get("Cookie", ""))
        except Exception:
            return False
        session = cookie.get("butce_session")
        return bool(session and secrets.compare_digest(session.value, self.server.application.token))

    def do_GET(self):
        path = urlsplit(self.path)
        app = self.server.application
        if path.path == "/" and self.headers.get("Host") == urlsplit(self.server.origin).netloc:
            token = parse_qs(path.query).get("token", [""])[0]
            if token and secrets.compare_digest(token, app.token):
                # Anahtar adresten silinir; dil seçimi (?lang=en) korunur
                lang = parse_qs(path.query).get("lang", [""])[0]
                return self.send(
                    302,
                    b"",
                    headers={
                        "Location": "/?lang=" + lang if lang in ("tr", "en") else "/",
                        "Set-Cookie": "butce_session=" + app.token + "; HttpOnly; SameSite=Strict; Path=/",
                    },
                )
        if not self.authorized():
            return self.send(403, {"error": "Yerel uygulamayı Baslat.bat ile açın."})
        try:
            static = {"/": "index.html", "/app.js": "app.js", "/dosyalar.js": "dosyalar.js", "/tanimlar.js": "tanimlar.js", "/style.css": "style.css", "/i18n.js": "i18n.js", "/i18n-en.js": "i18n-en.js", "/ilk.js": "ilk.js", "/geri-bildirim.js": "geri-bildirim.js", "/guncelleme.js": "guncelleme.js"}
            if path.path in static:
                name = static[path.path]
                kind = {"html": "text/html; charset=utf-8", "js": "text/javascript; charset=utf-8", "css": "text/css; charset=utf-8"}[name.rsplit(".", 1)[1]]
                body = (BASE / "web" / name).read_bytes()
                if name == "index.html":
                    body = geri_bildirim_ayari(body)
                return self.send(200, body, kind)
            if path.path == "/api/meta":
                app.match_sample(parse_qs(path.query).get("lang", [""])[0])
                return self.send(200, app.meta())
            if path.path == "/favicon.ico":
                return self.send(204, b"", "image/x-icon")
            if path.path == "/api/job":
                return self.send(200, app.job or {"state": "idle"})
            if path.path.startswith("/download/"):
                file = app.downloads.get(path.path[len("/download/") :])
                if not file or not file.is_file():
                    return self.send(404, {"error": "Dosya bulunamadı."})
                return self.send(
                    200,
                    file.read_bytes(),
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    {"Content-Disposition": "attachment; filename*=UTF-8''" + quote(file.name)},
                )
            return self.send(404, {"error": "Sayfa bulunamadı."})
        except Exception as e:
            self.send(400, {"error": str(e)})

    def do_POST(self):
        if not self.authorized():
            return self.send(403, {"error": "Yetkisiz yerel istek."})
        if self.headers.get("Origin") not in (None, self.server.origin):
            return self.send(403, {"error": "Kaynak adresi geçersiz."})
        try:
            size = int(self.headers.get("Content-Length", "0"))
            if not 0 < size <= MAX_BODY:
                return self.send(413, {"error": "İstek boyutu geçersiz."})
            if self.headers.get("Content-Type", "").split(";")[0] != "application/json":
                return self.send(415, {"error": "JSON isteği gerekli."})
            args = json.loads(self.rfile.read(size))
            path = urlsplit(self.path).path
            app = self.server.application
            if not isinstance(args, dict):
                raise ValueError("İstek nesne olmalı.")
            if path == "/api/query":
                app.match_sample(parse_qs(urlsplit(self.path).query).get("lang", [""])[0])
                ozet = args.pop("ozet", None) is True
                if args.pop("acilis", None) is True:
                    secim, result = app.opening_query()
                    result = {**result, "acilisSecimi": secim}
                else:
                    result = app.query(args)
                return self.send(200, ilk_ekran_ozeti(result) if ozet else result)
            if path == "/api/save-selection":
                app.data.selection(args)
                options = app.data.meta()["options"]
                app.save_preference("filters", configuration.reconcile_selection(args, options, options))
                app.save_preference("filterOptions", options)
                return self.send(200, {"ok": True})
            if path == "/api/workspace":
                return self.send(
                    200,
                    {
                        "quality": workspace.quality(app.data, args.get("state", {})),
                        "review": app.workspace.review(),
                        "history": app.workspace.history(),
                        "views": app.preference("views:" + app.data.identity, {}),
                        "currentJob": (
                            {k: app.job.get(k) for k in ("state", "stage", "cancelRequested")}
                            if app.job
                            else None
                        ),
                    },
                )
            if path == "/api/trace":
                return self.send(
                    200,
                    workspace.trace(
                        app.data, args.get("state", {}), args.get("department"), args.get("code")
                    ),
                )
            if path == "/api/line-detail":
                state = args.get("state", {})
                names, years, months = app.data.selection(state)
                notes = app.notes.list(app.data, months) if years == [app.data.budget_year] and months else {}
                return self.send(
                    200,
                    kalem.detail(app.data, state, args.get("code"), args.get("department") or None, notes),
                )
            if path == "/api/mapping-accept":
                return self.send(200, app.workspace.accept(args))
            if path == "/api/layout-preview":
                return self.send(200, configuration.layout_preview(app.data.settings, args.get("department")))
            if path == "/api/views":
                name = args.get("name", "").strip()
                if not name or len(name) > 80:
                    raise ValueError("Görünüm adı 1–80 karakter olmalı.")
                view = None
                if not args.get("delete"):
                    app.data.selection(args["state"])
                    view = {"state": args["state"], "options": app.data.meta()["options"]}
                with app.kayit_kilidi:  # aynı anda kaydedilen görünümler birbirini ezmesin
                    views = app.preference("views:" + app.data.identity, {})
                    if view is None:
                        views.pop(name, None)
                    else:
                        views[name] = view
                    app.save_preference("views:" + app.data.identity, views)
                return self.send(200, {"ok": True})
            if path == "/api/cancel":
                with app.lock:
                    if app.job and app.job["state"] == "running":
                        app.job["cancelRequested"] = True
                return self.send(
                    200, {"message": "Durdurma istendi; mevcut dosya işleminin bitmesi bekleniyor."}
                )
            if path == "/api/define-state":
                return self.send(200, tanitma.state(app.data))
            if path == "/api/define-scan":
                return self.send(200, app.scan_sources(args))
            if path == "/api/define-check":
                return self.send(200, tanitma.check(args, Dataset))
            if path == "/api/files":
                return self.send(200, onizleme.catalog(app.data))
            if path == "/api/file-preview":
                return self.send(200, onizleme.preview(app.data, args.get("id"), args.get("sheet")))
            if path == "/api/file-open":
                _, file, _ = onizleme.resolve(app.data, args.get("id"))
                if onizleme.can_open():
                    onizleme.open_in_excel(file)
                    return self.send(200, {"opened": file.name})
                key = secrets.token_urlsafe(16)
                app.downloads[key] = file
                return self.send(200, {"download": "/download/" + key, "name": file.name})
            if path == "/api/settings-preview":
                return self.send(200, configuration.preview(args["settings"]))
            if path == "/api/job":
                return self.send(202, app.start_job(args["kind"], args.get("args", {})))
            if path in ("/api/comment-review", "/api/comment-carry", "/api/comment-apply"):
                if app.job and app.job["state"] == "running":
                    raise ValueError("Devam eden işlem tamamlandıktan sonra açıklamaları düzenleyin.")
                names, years, months = app.data.selection(args.get("state", {}))
                if years != [app.data.budget_year] or not months:
                    raise ValueError(
                        "Açıklama incelemesi için bütçe yılını tek başına ve en az bir ay seçin."
                    )
                if path == "/api/comment-carry":
                    registry = app.preference("mapping:" + app.data.identity, {})
                    ids = registry.get("ids", {})
                    active = {ids[n]: n for n in app.data.departments if n in ids}
                    aliases = {n: active[uid] for n, uid in ids.items() if uid in active}
                    result = app.notes.review.carry(
                        app.data, months, args.get("paths"), aliases, departments=names
                    )
                    return self.send(200, result)
                if path == "/api/comment-apply":
                    if any(r.get("department") not in names for r in args.get("entries", [])):
                        raise ValueError("Seçim kapsamı dışındaki açıklama değiştirilemez.")
                    return self.send(200, app.notes.review.apply(app.data, months, args["entries"]))
                return self.send(
                    200,
                    {
                        "rows": [
                            r for r in app.notes.review.rows(app.data, months) if r["department"] in names
                        ],
                        "closing": list(app.data.closing),
                        "months": months,
                    },
                )
            if path == "/api/note":
                names, years, months = app.data.selection(args["state"])
                if years != [app.data.budget_year] or args["department"] not in names:
                    raise ValueError("Bütçe yılını tek başına ve ilgili bölümü seçin.")
                with app.kayit_kilidi:
                    app.notes.unchanged(app.data, months, args)
                    count = app.notes.save(app.data, months, [args])
                return self.send(200, {"count": count})
            if path == "/api/pick":
                mode = args.get("mode", "file")
                if mode not in ("file", "files", "folder"):
                    raise ValueError("Geçersiz dosya seçimi.")
                title = " ".join(str(args.get("title") or "").split())[:80]
                result = subprocess.run(
                    [sys.executable, str(BASE / "dialog.py"), mode, title],
                    capture_output=True,
                    text=True,
                    encoding="utf-8",
                    timeout=600,
                )
                if result.returncode:
                    raise ValueError(
                        "Dosya penceresi açılamadı; yolu Kaynaklar bölümüne elle yazabilirsiniz."
                    )
                return self.send(200, {"value": json.loads(result.stdout)})
            if path == "/api/update":
                return self.send(200, guncelleme.islem(app, args.get("eylem")))
            if path == "/api/shutdown":
                self.send(200, {"ok": True})
                threading.Thread(target=self.server.shutdown, daemon=True).start()
                return
            return self.send(404, {"error": "İşlem bulunamadı."})
        except Exception as e:
            self.send(400, {"error": str(e)})


def main():
    parser = argparse.ArgumentParser(description="Yerel Python Bütçe Dashboard")
    parser.add_argument("--settings", type=Path)
    parser.add_argument("--closing", help="YYYY-AA")
    parser.add_argument("--no-browser", action="store_true")
    parser.add_argument("--port", type=int, default=0)
    parser.add_argument("--state-dir", type=Path)
    args = parser.parse_args()
    app = Application(args.settings, butce.period(args.closing) if args.closing else None, args.state_dir)
    server = Server(("127.0.0.1", args.port), app)
    url = server.origin + "/?token=" + app.token
    print(
        "Dashboard bu bilgisayarda açıldı. Kapatmak için uygulamadaki Kapat düğmesini kullanın.", flush=True
    )
    if args.no_browser:
        print(url, flush=True)
    else:
        webbrowser.open(url, new=1)
    try:
        server.serve_forever(poll_interval=0.25)
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()
        app.executor.shutdown(wait=True)


if __name__ == "__main__":
    main()
