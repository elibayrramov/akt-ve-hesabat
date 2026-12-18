"""Akt və Hesab: lokal veb tətbiq. İşə salmaq: start.bat və ya `python server.py`."""
import calendar
import hmac
import io
import json
import os
import re
import shutil
import sys
import threading
import time
import uuid
import webbrowser
import zipfile
from collections import Counter
from pathlib import Path
from urllib.parse import urlsplit

from flask import Flask, Response, abort, jsonify, request, send_file, send_from_directory
from PIL import Image

import docs
import merge_docx
import pdf
import report
import sign_docx

PORT = 5050
# Server rejimi (Docker): AKT_HOST=0.0.0.0. Parol istəyə bağlıdır, yazılıbsa giriş tələb olunur
PASSWORD = os.environ.get("AKT_PASSWORD", "")
USER = os.environ.get("AKT_USER", "akt")
HOST = os.environ.get("AKT_HOST", "127.0.0.1")
LOCAL = HOST in ("127.0.0.1", "localhost")
BASE = Path(__file__).resolve().parent
DATA = Path(os.environ.get("AKT_DATA", BASE / "data"))
STAMP_DIR = DATA / "stamps"
JOB_DIR = DATA / "jobs"
SETTINGS = DATA / "settings.json"
KEEP_DAYS = 30
LABELS = {"akt": "Akt", "hesab": "Hesab"}

app = Flask(__name__, static_folder="static")
app.json.ensure_ascii = False
app.config["MAX_CONTENT_LENGTH"] = 500 * 1024 * 1024
jobs = {}
lock = threading.RLock()
word_lock = threading.Lock()  # eyni anda bir Word işi


class Bad(Exception):
    pass


@app.errorhandler(Bad)
def bad(exc):
    return jsonify(error=str(exc)), 400


@app.before_request
def guard():
    """İmza və möhürləri qoruyur: lokalda yalnız bu kompüter, serverdə parol (yazılıbsa)."""
    if request.path == "/healthz":
        return None
    origin = request.headers.get("Origin")
    if origin and urlsplit(origin).netloc != request.host:
        abort(403)  # başqa saytdan göndərilən sorğu
    if not PASSWORD:
        if LOCAL and urlsplit("//" + request.host).hostname not in ("127.0.0.1", "localhost"):
            abort(403)
        return None
    auth = request.authorization
    given = (auth.username or "", auth.password or "") if auth and auth.type == "basic" else ("", "")
    # İkisi də həmişə yoxlanır ki, cavab vaxtı ipucu verməsin
    ok = [hmac.compare_digest(a.encode(), b.encode()) for a, b in zip(given, (USER, PASSWORD))]
    if not all(ok):
        if auth:
            time.sleep(1)  # parolu tez-tez sınamağı yavaşladır
        return Response("Giriş tələb olunur", 401, {"WWW-Authenticate": 'Basic realm="Akt", charset="UTF-8"'})
    return None


@app.after_request
def private(response):
    response.headers.setdefault("X-Content-Type-Options", "nosniff")
    response.headers.setdefault("X-Frame-Options", "DENY")
    return response


@app.get("/healthz")
def healthz():
    return "ok"


def settings():
    try:
        return json.loads(SETTINGS.read_text("utf-8"))
    except (OSError, ValueError):
        return {}


def stamp_images():
    return {k: STAMP_DIR / f"{k}.png" for k in pdf.STAMPS if (STAMP_DIR / f"{k}.png").is_file()}


def stamp_list():
    have = stamp_images()
    return [{"key": k, "label": v, "version": str(have[k].stat().st_mtime_ns) if k in have else None}
            for k, v in pdf.STAMPS.items()]


def get_job(job_id):
    job = jobs.get(job_id)
    if not job:
        raise Bad("Bu iş artıq yaddaşda yoxdur. Səhifəni yeniləyib faylları təkrar yükləyin.")
    return job


def public(job):
    with lock:
        return {"id": job["id"], "rows": docs.pair(list(job["docs"].values()), job["links"], job["solo"]), "run": job["run"]}


@app.get("/")
def index():
    return send_from_directory(app.static_folder, "index.html", max_age=0)


@app.get("/api/config")
def config():
    return jsonify(months=docs.MONTHS, stamps=stamp_list(), last_number=settings().get("last_number"))


# ---------- imza və möhür ----------
@app.get("/api/stamps/<key>")
def get_stamp(key):
    if key not in pdf.STAMPS:
        abort(404)
    return send_from_directory(STAMP_DIR, f"{key}.png")


@app.post("/api/stamps/<key>")
def put_stamp(key):
    if key not in pdf.STAMPS:
        abort(404)
    f = request.files.get("file")
    if not f:
        raise Bad("Şəkil seçilməyib.")
    try:
        img = Image.open(f.stream).convert("RGBA")
    except Exception:
        raise Bad("Bu fayl şəkil kimi açılmadı. PNG seçin.")
    warning = None
    if img.getextrema()[3][0] == 255:
        warning = "Şəklin fonu şəffaf deyil və mətnin üstünü örtəcək. Fonu silinmiş PNG yükləyin."
    img.thumbnail((1400, 1400))
    STAMP_DIR.mkdir(parents=True, exist_ok=True)
    img.save(STAMP_DIR / f"{key}.png")
    return jsonify(stamps=stamp_list(), warning=warning)


# ---------- fayllar ----------
@app.post("/api/jobs")
def create_job():
    job_id = uuid.uuid4().hex
    (JOB_DIR / job_id / "in").mkdir(parents=True)
    jobs[job_id] = {"id": job_id, "docs": {}, "run": None, "links": {}, "solo": set()}
    return jsonify(public(jobs[job_id]))


def ensure_idle(job):
    if job["run"] and job["run"]["state"] == "running":
        raise Bad("Sənədlər hazırlanır. Bitməsini gözləyin.")


@app.post("/api/jobs/<job_id>/files")
def add_files(job_id):
    job = get_job(job_id)
    ensure_idle(job)
    fallback = "hesab" if request.form.get("kind") == "hesab" else "akt"
    errors = []
    for f in request.files.getlist("files"):
        name = re.split(r"[\\/]", f.filename or "")[-1]
        if not name or name.startswith("~$"):
            continue
        if not name.lower().endswith(".docx"):
            errors.append(f"{name}: yalnız .docx qəbul olunur")
            continue
        doc_id = uuid.uuid4().hex
        path = JOB_DIR / job_id / "in" / f"{doc_id}.docx"
        f.save(path)
        try:
            info = docs.analyze(path, name, fallback)
        except docs.DocError as exc:
            errors.append(f"{name}: {exc}")
            continue
        with lock:
            # Eyni adlı fayl təkrar yüklənibsə, yenisi köhnəni əvəz edir
            for old in [k for k, d in job["docs"].items()
                        if d["name"] == name and d["kind"] == info["kind"]]:
                del job["docs"][old]
                replace_id(job, old, doc_id)
            job["docs"][doc_id] = {"id": doc_id, **info}
    return jsonify(**public(job), errors=errors)


def replace_id(job, old, new):
    """Fayl yenidən yüklənəndə əl ilə seçilmiş uyğunluq itməsin."""
    job["links"] = {new if a == old else a: new if h == old else h for a, h in job["links"].items()}
    if old in job["solo"]:
        job["solo"].remove(old)
        job["solo"].add(new)


@app.post("/api/jobs/<job_id>/match")
def match_files(job_id):
    """Aktı seçilmiş hesabla birləşdirir, ayırır və ya hamısını avtomatikə qaytarır."""
    job = get_job(job_id)
    body = request.get_json()
    with lock:
        ensure_idle(job)
        if body.get("reset"):
            job["links"], job["solo"] = {}, set()
        else:
            akt, hesab = body.get("akt"), body.get("hesab") or None
            kinds = {k: d["kind"] for k, d in job["docs"].items()}
            if kinds.get(akt) != "akt" or (hesab and kinds.get(hesab) != "hesab"):
                raise Bad("Siyahı dəyişib. Səhifəni yeniləyin.")
            docs.rematch(list(job["docs"].values()), job["links"], job["solo"], akt, hesab)
    return jsonify(public(job))


@app.post("/api/jobs/<job_id>/remove")
def remove_files(job_id):
    job = get_job(job_id)
    ensure_idle(job)
    with lock:
        for doc_id in request.get_json().get("ids", []):
            job["docs"].pop(doc_id, None)
    return jsonify(public(job))


# ---------- hazırlama ----------
def as_int(value, low, high, message):
    if isinstance(value, bool) or not isinstance(value, int) or not low <= value <= high:
        raise Bad(message)
    return value


def read_period(source):
    """(ay, il, hesabın günü)"""
    year = as_int(source.get("year"), 2000, 2099, "İl 2000 ilə 2099 arasında olmalıdır.")
    month = as_int(source.get("month"), 1, 12, "Ay seçilməyib.")
    last = calendar.monthrange(year, month)[1]
    day = as_int(source.get("day"), 1, last,
                 f"{docs.MONTHS[month - 1]} {year} üçün gün 1 ilə {last} arasında olmalıdır.")
    return month, year, day


@app.get("/api/jobs/<job_id>")
def job_state(job_id):
    return jsonify(public(get_job(job_id)))


@app.post("/api/jobs/<job_id>/run")
def start_run(job_id):
    job = get_job(job_id)
    body = request.get_json()
    common = read_period(body)
    month, year, _ = common
    chosen = set(body.get("stamps", pdf.STAMPS)) & set(pdf.STAMPS)
    groups, used = {}, set()
    with lock:
        ensure_idle(job)
        for row in body.get("rows", []):
            number = as_int(row.get("number"), 1, 99999999, "Bəzi sənədlərin yeni nömrəsi yoxdur.")
            if number in groups:
                raise Bad(f"{number} nömrəsi iki sətirdə var. Eyni cütdürsə, onları uyğunlaşdırın.")
            # Sətrin öz tarixi ola bilər, yoxdursa ümumi tarix götürülür
            group = {}
            groups[number] = (group, read_period(row) if row.get("month") else common)
            for doc_id in row.get("ids", []):
                d = job["docs"].get(doc_id)
                if not d:
                    raise Bad("Siyahı dəyişib. Səhifəni yeniləyin.")
                if d["kind"] in group or doc_id in used:
                    raise Bad("Bir sətirdə yalnız bir akt və bir hesab ola bilər.")
                used.add(doc_id)
                group[d["kind"]] = d
            if not group:
                raise Bad("Siyahı dəyişib. Səhifəni yeniləyin.")
        if not groups:
            raise Bad("Hazırlanacaq sənəd yoxdur.")
        job["run"] = {"id": uuid.uuid4().hex, "state": "running", "done": 0, "error": None,
                      "total": sum(len(g) for g, _ in groups.values()), "current": "Hazırlıq",
                      "month": month, "year": year, "results": []}
    threading.Thread(target=work, args=(job, groups, chosen), daemon=True).start()
    return jsonify(public(job))


def safe(name):
    return re.sub(r"\s+", " ", re.sub(r'[<>:"/\\|?*\x00-\x1f]', " ", name)).strip(" .")[:150]


def labels(keys):
    return ", ".join(v for k, v in pdf.STAMPS.items() if k in keys)


def not_stamped(label, keys, why):
    """Məsələn: Aktda vurulmadı: A. Abbasov, R. Quliyev (imza şəkli yüklənməyib)"""
    what = "möhür" if keys == {"seal"} else "imza və möhür" if "seal" in keys else "imza"
    return f"{label}da vurulmadı: {labels(keys)} ({what} {why})"


def build_document(word, number, d, tmp, out, images, month, year, day, chosen):
    """Bir sənəd: yenilə, PDF-ə çevir, imzala. (fayl yolları, xəbərdarlıqlar, jurnal)"""
    kind, label = d["kind"], LABELS[d["kind"]]
    folder = out / "Word" / ("Aktlar" if kind == "akt" else "Hesablar")
    folder.mkdir(parents=True, exist_ok=True)
    docx_path = folder / f"{safe(docs.new_filename(d['name'], kind, number))}.docx"
    raw, signed = tmp / f"{number}-{kind}.pdf", tmp / f"{number}-{kind}-s.pdf"
    log = docs.update(tmp.parent / "in" / f"{d['id']}.docx", docx_path, kind, number, month, year, day)
    word.convert(docx_path, raw)
    placed, missing = pdf.stamp(raw, signed, kind, images)
    applied = Counter(p["key"] for p in placed)
    unavailable = missing & chosen  # istifadəçinin söndürdüyü imza bura düşmür
    warnings = [f"{label}: {p}" for p in d["problems"] if not p.startswith("Fayl adında")]
    unplaced = (set(d["signers"]) & chosen) - set(applied) - unavailable
    if unavailable:
        warnings.append(not_stamped(label, unavailable, "şəkli yüklənməyib"))
    if unplaced:
        warnings.append(not_stamped(label, unplaced, "yeri sənəddə tapılmadı"))
    skipped = (set(d["signers"]) | {"seal"}) - chosen
    if skipped:
        warnings.append(not_stamped(label, skipped, "söndürülüb"))
    log.update(kind=kind, source=d["name"], output=docx_path.name, error=None,
               stamps=[{"label": v, "count": applied[k], "seal": k == "seal"}
                       for k, v in pdf.STAMPS.items() if k in applied],
               skipped=[{"label": v, "why": "söndürülüb" if k in skipped else
                         "şəkli yüklənməyib" if k in unavailable else "yeri tapılmadı"}
                        for k, v in pdf.STAMPS.items() if k in skipped | unavailable | unplaced])
    return {"docx": docx_path, "signed": signed, "kind": kind, "placed": placed}, warnings, report.with_counts(log)


def merge_word(word, parts, dst, tmp, images):
    """İmzalı birləşmiş .docx yaradır. Problem varsa xəbərdarlıq mətni qaytarır."""
    try:
        signed = []
        for p in parts:
            signed.append(tmp / f"signed-{p['kind']}.docx")
            sign_docx.sign(p["docx"], signed[-1], p["kind"], p["placed"], images)
        if len(signed) == 1:
            shutil.copyfile(signed[0], dst)
        else:
            merge_docx.merge(*signed, dst)
        check = tmp / "merged-check.pdf"
        word.convert(dst, check)
    except Exception as exc:
        app.logger.exception("merge %s", dst.name)
        dst.unlink(missing_ok=True)
        return f"Birləşmiş Word hazırlanmadı ({exc})"
    if not pdf.same_layout(check, [p["signed"] for p in parts]):
        return "Birləşmiş Word-ün düzülüşü PDF-dən fərqlidir, açıb yoxlayın"
    return None


def build_group(word, number, group, tmp, out, images, run, when):
    warnings, parts, logs, failed = [], [], [], False
    for kind, label in LABELS.items():
        d = group.get(kind)
        if not d:
            warnings.append(f"{label} yoxdur")
            continue
        run["current"] = f"{number} nömrəli {label.lower()}"
        try:
            part, notes, log = build_document(word, number, d, tmp, out, images, *when)
            parts.append(part)
            logs.append(log)
            warnings += notes
        except docs.DocError as exc:
            failed = True
            warnings.append(f"{label}: {exc}")
            logs.append(report.failed(kind, d["name"], exc))
        except Exception as exc:
            app.logger.exception("%s", d["name"])
            failed = True
            warnings.append(f"{label}: hazırlanmadı ({exc})")
            logs.append(report.failed(kind, d["name"], exc))
        finally:
            run["done"] += 1
    company = (group.get("akt") or group["hesab"])["company"]
    if docs.differ(group.get("akt"), group.get("hesab")):
        warnings.insert(0, f"Şirkət adları fərqlidir: {group['akt']['company']} / {group['hesab']['company']}")
    result = {"number": number, "company": company, "warnings": warnings, "failed": failed,
              "file": None, "word": None, "logs": logs}
    # Yarısı alınmayan cütü tam sənəd kimi vermirik
    if not failed:
        folder = out / "PDF"
        folder.mkdir(parents=True, exist_ok=True)
        name = safe(f"{number} {company}")
        pdf.merge([p["signed"] for p in parts], folder / f"{name}.pdf")  # əvvəl akt, sonra hesab
        result["file"] = f"{name}.pdf"
        folder = out / "DOCX"
        folder.mkdir(exist_ok=True)
        problem = merge_word(word, parts, folder / f"{name}.docx", tmp, images)
        if problem:
            warnings.append(problem)
        if (folder / f"{name}.docx").is_file():
            result["word"] = f"{name}.docx"
    return result


def work(job, groups, chosen):
    run = job["run"]
    root = JOB_DIR / job["id"]
    tmp, out = root / f"tmp-{run['id']}", root / f"out-{run['id']}"
    try:
        tmp.mkdir()
        out.mkdir()
        images = {k: v for k, v in stamp_images().items() if k in chosen}
        with word_lock, pdf.converter() as word:
            for number, (group, period) in sorted(groups.items(), key=lambda item: item[0]):
                run["results"].append(
                    build_group(word, number, group, tmp, out, images, run,
                                (*period, chosen)))
        ready = [r["number"] for r in run["results"] if r["file"]]
        if ready:
            SETTINGS.write_text(json.dumps({**settings(), "last_number": max(ready)}), "utf-8")
        run["state"] = "done"
    except Exception as exc:
        app.logger.exception("run")
        run["error"] = f"PDF hazırlayan proqram işə düşmədi və ya dayandı: {exc}"
        run["state"] = "error"
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def finished(job_id):
    job = get_job(job_id)
    if not job["run"] or job["run"]["state"] == "running":
        raise Bad("Sənədlər hələ hazır deyil.")
    return JOB_DIR / job_id / f"out-{job['run']['id']}", job["run"]


@app.get("/api/jobs/<job_id>/pdf/<path:name>")
def get_pdf(job_id, name):
    return send_from_directory(finished(job_id)[0] / "PDF", name, mimetype="application/pdf",
                               as_attachment="download" in request.args, max_age=0)


@app.get("/api/jobs/<job_id>/docx/<path:name>")
def get_docx(job_id, name):
    return send_from_directory(finished(job_id)[0] / "DOCX", name, as_attachment=True, max_age=0)


@app.get("/api/jobs/<job_id>/log")
def get_log(job_id):
    run = finished(job_id)[1]
    return send_file(report.workbook(run), as_attachment=True, max_age=0,
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     download_name=f"Jurnal {docs.MONTHS[run['month'] - 1]} {run['year']}.xlsx")


@app.get("/api/jobs/<job_id>/download/<any(pdf, docx):kind>")
def download(job_id, kind):
    """Birləşmiş PDF və ya Word faylları: bir dənədirsə özü, çoxdursa ZIP."""
    out, run = finished(job_id)
    files = sorted((out / kind.upper()).glob(f"*.{kind}"))
    if not files:
        raise Bad("Endiriləcək fayl yoxdur.")
    if len(files) == 1:
        return send_file(files[0], as_attachment=True, max_age=0)
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for p in files:
            z.write(p, p.name)
    buf.seek(0)
    return send_file(buf, mimetype="application/zip", as_attachment=True,
                     download_name=f"Akt və hesab {docs.MONTHS[run['month'] - 1]} {run['year']} {kind.upper()}.zip")


def main():
    if not LOCAL and not PASSWORD:
        print("DİQQƏT: parol yoxdur. Ünvana çatan hər kəs imza və möhürlərdən istifadə edə bilər.", flush=True)
    JOB_DIR.mkdir(parents=True, exist_ok=True)
    for old in JOB_DIR.iterdir():
        if old.is_dir() and time.time() - old.stat().st_mtime > KEEP_DAYS * 86400:
            shutil.rmtree(old, ignore_errors=True)
    if not LOCAL:
        from waitress import serve
        # İşlər yaddaşda saxlanılır, ona görə bir proses, çox axın
        return serve(app, host=HOST, port=PORT, threads=8, max_request_body_size=app.config["MAX_CONTENT_LENGTH"])
    if "--no-browser" not in sys.argv:
        threading.Timer(1, webbrowser.open, [f"http://127.0.0.1:{PORT}"]).start()
    app.run("127.0.0.1", PORT, threaded=True)


if __name__ == "__main__":
    main()
