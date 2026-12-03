import argparse
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import json
import os
import queue
import re
import secrets
import shutil
import sys
import threading
import time
import urllib.parse

from converter import convert_pdf_to_docx, get_available_ocr_languages

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
JOBS_DIR = os.path.join(BASE_DIR, "jobs")
STATIC_DIR = os.path.join(BASE_DIR, "static")

CHUNK_SIZE = 2 * 1024 * 1024  # 2 MiB
MAX_CHUNK_BYTES = 16 * 1024 * 1024  # 16 MiB
STREAM_BUF_SIZE = 1024 * 1024  # 1 MiB
CLEANUP_INTERVAL_SEC = 600  # 10 minutes
MIN_FREE_PAD_BYTES = 1024 * 1024 * 1024  # 1 GiB

JOB_ID_RE = re.compile(r"^[A-Za-z0-9_-]{10,40}$")
VALID_DPIS = {150, 220, 300}
VALID_OCR_MODES = {"auto", "off", "force"}
DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"

STATIC_WHITELIST = {
    "index.html": "text/html; charset=utf-8",
}


class AppState:
    def __init__(self, jobs_dir: str, retention_hours: float):
        self.jobs_dir = jobs_dir
        self.retention_seconds = retention_hours * 3600.0
        self.lock = threading.Lock()
        self.jobs = {}
        self.queue_order = []
        self.job_queue = queue.Queue()
        self.ocr_languages = []


APP: AppState | None = None


def _ascii_filename_stem(filename: str) -> str:
    stem = os.path.splitext(os.path.basename(filename))[0]
    cleaned = re.sub(r"[^A-Za-z0-9._ -]+", "_", stem).strip(" .")
    return cleaned[:100] if cleaned else "converted"


def _utf8_filename_stem(filename: str) -> str:
    stem = os.path.splitext(os.path.basename(filename))[0]
    cleaned = re.sub(r'[\r\n\x00/\\"]+', "_", stem).strip()
    return cleaned if cleaned else "converted"


def _remove_job_dir(job_dir: str):
    try:
        if os.path.isdir(job_dir):
            shutil.rmtree(job_dir, ignore_errors=True)
    except Exception:
        pass


def _delete_job(job_id: str):
    assert APP is not None
    with APP.lock:
        job = APP.jobs.pop(job_id, None)
        if job_id in APP.queue_order:
            APP.queue_order.remove(job_id)
    if job is not None:
        _remove_job_dir(job["dir"])
    else:
        _remove_job_dir(os.path.join(APP.jobs_dir, job_id))


def _worker_loop():
    assert APP is not None
    while True:
        job_id = APP.job_queue.get()
        try:
            with APP.lock:
                job = APP.jobs.get(job_id)
                if job is None:
                    if job_id in APP.queue_order:
                        APP.queue_order.remove(job_id)
                    continue
                if job_id in APP.queue_order:
                    APP.queue_order.remove(job_id)
                if job["state"] == "cancelled" or job["cancel_event"].is_set():
                    job["state"] = "cancelled"
                    job["message"] = "Cancelled"
                    job["last_activity"] = time.time()
                    continue
                job["state"] = "running"
                job["progress"] = 0.0
                job["message"] = "Starting conversion..."
                job["last_activity"] = time.time()
                pdf_path = job["pdf_path"]
                docx_path = job["docx_path"]
                dpi = job["dpi"]
                ocr_mode = job["ocr"]
                ocr_lang = job["lang"]
                cancel_event = job["cancel_event"]

            def progress_cb(cur: int, tot: int, msg: str):
                pct = ((cur - 1) / max(1, tot)) * 100.0
                pct = max(0.0, min(100.0, pct))
                with APP.lock:
                    j = APP.jobs.get(job_id)
                    if j is not None:
                        j["progress"] = round(pct, 1)
                        j["message"] = msg
                        j["last_activity"] = time.time()

            res = convert_pdf_to_docx(
                pdf_path=pdf_path,
                docx_path=docx_path,
                dpi=dpi,
                ocr_mode=ocr_mode,
                ocr_lang=ocr_lang,
                progress_callback=progress_cb,
                cancel_event=cancel_event,
            )

            with APP.lock:
                j = APP.jobs.get(job_id)
                if j is not None:
                    j["state"] = "done"
                    j["progress"] = 100.0
                    j["message"] = "Completed"
                    j["result"] = res
                    j["last_activity"] = time.time()
        except Exception as exc:
            with APP.lock:
                j = APP.jobs.get(job_id)
                if j is not None:
                    if j["cancel_event"].is_set():
                        j["state"] = "cancelled"
                        j["message"] = "Cancelled"
                    else:
                        j["state"] = "error"
                        j["error"] = str(exc)
                        j["message"] = f"Error: {exc}"
                    j["last_activity"] = time.time()
        finally:
            APP.job_queue.task_done()


def _cleanup_loop():
    assert APP is not None
    while True:
        time.sleep(CLEANUP_INTERVAL_SEC)
        try:
            now = time.time()
            to_delete = []
            with APP.lock:
                for job_id, job in list(APP.jobs.items()):
                    if job["state"] in ("running", "queued"):
                        continue
                    if now - job["last_activity"] > APP.retention_seconds:
                        to_delete.append((job_id, job["dir"]))
                        APP.jobs.pop(job_id, None)
                        if job_id in APP.queue_order:
                            APP.queue_order.remove(job_id)
            for _, jdir in to_delete:
                _remove_job_dir(jdir)
        except Exception:
            pass


class PdfToDocxHandler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"

    def log_message(self, format, *args):
        ts = time.strftime("%H:%M:%S")
        msg = format % args
        sys.stdout.write(f"[{ts}] {self.address_string()} {msg}\n")
        sys.stdout.flush()

    def _send_json(self, status: int, payload: dict):
        body = json.dumps(payload).encode("utf-8")
        try:
            self.send_response(status)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            self.wfile.write(body)
        except (BrokenPipeError, ConnectionResetError, ConnectionAbortedError, OSError):
            pass

    def _send_error_json(self, status: int, message: str, extra: dict | None = None, close_conn: bool = False):
        if close_conn:
            self.close_connection = True
        data = {"error": message}
        if extra:
            data.update(extra)
        self._send_json(status, data)

    def _read_json_body(self, max_bytes: int = 65536):
        raw_len = self.headers.get("Content-Length")
        if raw_len is None:
            return None, (400, "Missing Content-Length")
        try:
            length = int(raw_len)
        except ValueError:
            return None, (400, "Invalid Content-Length")
        if length < 0 or length > max_bytes:
            self.close_connection = True
            return None, (413 if length > max_bytes else 400, "Invalid body size")
        raw = self.rfile.read(length) if length > 0 else b""
        try:
            data = json.loads(raw.decode("utf-8"))
        except Exception:
            return None, (400, "Invalid JSON body")
        if not isinstance(data, dict):
            return None, (400, "JSON body must be an object")
        return data, None

    def _drain_rfile(self, nbytes: int):
        rem = nbytes
        while rem > 0:
            chunk = self.rfile.read(min(rem, STREAM_BUF_SIZE))
            if not chunk:
                break
            rem -= len(chunk)

    def _serve_static(self, filename: str):
        mime = STATIC_WHITELIST.get(filename)
        if not mime:
            self._send_error_json(404, "Not found")
            return
        path = os.path.join(STATIC_DIR, filename)
        if not os.path.isfile(path):
            self._send_error_json(404, "Not found")
            return
        try:
            with open(path, "rb") as f:
                data = f.read()
            self.send_response(200)
            self.send_header("Content-Type", mime)
            self.send_header("Content-Length", str(len(data)))
            self.send_header("Cache-Control", "no-cache")
            self.end_headers()
            self.wfile.write(data)
        except (BrokenPipeError, ConnectionResetError, ConnectionAbortedError, OSError):
            pass

    def _parse_path(self):
        parsed = urllib.parse.urlsplit(self.path)
        return parsed.path, urllib.parse.parse_qs(parsed.query, keep_blank_values=True)

    def _validate_job_id(self, job_id: str) -> bool:
        return bool(JOB_ID_RE.match(job_id))

    def do_GET(self):
        assert APP is not None
        path, _ = self._parse_path()

        if path == "/":
            self._serve_static("index.html")
            return

        if path.startswith("/static/"):
            fname = path[len("/static/"):]
            self._serve_static(fname)
            return

        if path == "/api/config":
            self._send_json(
                200,
                {
                    "ocr_languages": list(APP.ocr_languages),
                    "chunk_size": CHUNK_SIZE,
                },
            )
            return

        if path.startswith("/api/jobs/"):
            rest = path[len("/api/jobs/"):]
            if rest.endswith("/download"):
                job_id = rest[:-len("/download")]
                if not self._validate_job_id(job_id):
                    self._send_error_json(404, "Job not found")
                    return
                self._handle_download(job_id)
                return
            if "/" not in rest:
                job_id = rest
                if not self._validate_job_id(job_id):
                    self._send_error_json(404, "Job not found")
                    return
                self._handle_job_status(job_id)
                return

        self._send_error_json(404, "Not found")

    def do_POST(self):
        assert APP is not None
        path, _ = self._parse_path()

        if path == "/api/uploads":
            self._handle_create_upload()
            return

        if path.startswith("/api/jobs/"):
            rest = path[len("/api/jobs/"):]
            if rest.endswith("/start"):
                job_id = rest[:-len("/start")]
                if not self._validate_job_id(job_id):
                    self._send_error_json(404, "Job not found", close_conn=True)
                    return
                self._handle_start_job(job_id)
                return
            if rest.endswith("/cancel"):
                job_id = rest[:-len("/cancel")]
                if not self._validate_job_id(job_id):
                    self._send_error_json(404, "Job not found", close_conn=True)
                    return
                self._handle_cancel_job(job_id)
                return

        if path.startswith("/api/uploads/") or path == "/api/config" or path == "/":
            self._send_error_json(405, "Method not allowed", close_conn=True)
            return

        self._send_error_json(404, "Not found", close_conn=True)

    def do_PUT(self):
        assert APP is not None
        path, query = self._parse_path()

        if path.startswith("/api/uploads/"):
            job_id = path[len("/api/uploads/"):]
            if "/" in job_id or not self._validate_job_id(job_id):
                self._send_error_json(404, "Job not found", close_conn=True)
                return
            self._handle_upload_chunk(job_id, query)
            return

        self._send_error_json(404, "Not found", close_conn=True)

    def do_DELETE(self):
        self._send_error_json(405, "Method not allowed", close_conn=True)

    def do_HEAD(self):
        self._send_error_json(405, "Method not allowed")

    def _handle_create_upload(self):
        assert APP is not None
        data, err = self._read_json_body()
        if err:
            self._send_error_json(err[0], err[1])
            return

        filename = data.get("filename")
        size = data.get("size")
        if not isinstance(filename, str) or not filename.strip():
            self._send_error_json(400, "Invalid filename")
            return
        base_name = os.path.basename(filename.strip())
        if not base_name.lower().endswith(".pdf"):
            self._send_error_json(400, "File must be a .pdf")
            return
        if not isinstance(size, int) or isinstance(size, bool) or size < 1:
            self._send_error_json(400, "Invalid size")
            return

        try:
            free_bytes = shutil.disk_usage(APP.jobs_dir).free
        except OSError:
            free_bytes = 0
        required_bytes = size * 3 + MIN_FREE_PAD_BYTES
        if free_bytes < required_bytes:
            self._send_error_json(507, "Not enough disk space on server")
            return

        job_id = secrets.token_urlsafe(16)
        job_dir = os.path.join(APP.jobs_dir, job_id)
        os.makedirs(job_dir, exist_ok=True)
        pdf_path = os.path.join(job_dir, "input.pdf")
        docx_path = os.path.join(job_dir, "output.docx")
        with open(pdf_path, "wb"):
            pass

        now = time.time()
        with APP.lock:
            APP.jobs[job_id] = {
                "id": job_id,
                "filename": base_name,
                "size": size,
                "received": 0,
                "state": "uploading",
                "progress": 0.0,
                "message": "Uploading...",
                "result": None,
                "error": None,
                "dpi": 300,
                "ocr": "auto",
                "lang": "auto",
                "dir": job_dir,
                "pdf_path": pdf_path,
                "docx_path": docx_path,
                "cancel_event": threading.Event(),
                "io_lock": threading.Lock(),
                "created_at": now,
                "last_activity": now,
            }

        self._send_json(200, {"id": job_id})

    def _handle_upload_chunk(self, job_id: str, query: dict):
        assert APP is not None
        raw_len = self.headers.get("Content-Length")
        if raw_len is None:
            self._send_error_json(400, "Missing Content-Length", close_conn=True)
            return
        try:
            content_length = int(raw_len)
        except ValueError:
            self._send_error_json(400, "Invalid Content-Length", close_conn=True)
            return
        if content_length < 0:
            self._send_error_json(400, "Invalid Content-Length", close_conn=True)
            return
        if content_length > MAX_CHUNK_BYTES:
            self._send_error_json(413, "Chunk exceeds 16 MiB limit", close_conn=True)
            return

        offset_vals = query.get("offset")
        if not offset_vals or len(offset_vals) != 1:
            self._drain_rfile(content_length)
            self._send_error_json(400, "Missing offset parameter")
            return
        try:
            offset = int(offset_vals[0])
        except ValueError:
            self._drain_rfile(content_length)
            self._send_error_json(400, "Invalid offset parameter")
            return
        if offset < 0:
            self._drain_rfile(content_length)
            self._send_error_json(400, "Negative offset")
            return

        with APP.lock:
            job = APP.jobs.get(job_id)
            if job is None:
                self._drain_rfile(content_length)
                self._send_error_json(404, "Job not found")
                return
            job["last_activity"] = time.time()
            io_lock = job["io_lock"]

        with io_lock:
            with APP.lock:
                job = APP.jobs.get(job_id)
                if job is None:
                    self._drain_rfile(content_length)
                    self._send_error_json(404, "Job not found")
                    return
                if job["state"] != "uploading":
                    self._drain_rfile(content_length)
                    self._send_error_json(409, f"Job is in state {job['state']}", extra={"received": job["received"]})
                    return
                cur = job["received"]
                total_size = job["size"]
                pdf_path = job["pdf_path"]

            if offset != cur:
                self._drain_rfile(content_length)
                self._send_error_json(409, "Offset mismatch", extra={"received": cur})
                return

            if cur + content_length > total_size:
                self._drain_rfile(content_length)
                self._send_error_json(400, "Chunk exceeds declared file size")
                return

            remaining = content_length
            written = 0
            try:
                with open(pdf_path, "ab") as f:
                    while remaining > 0:
                        to_read = min(remaining, STREAM_BUF_SIZE)
                        chunk = self.rfile.read(to_read)
                        if not chunk:
                            raise ConnectionResetError("Client closed connection mid-chunk")
                        f.write(chunk)
                        written += len(chunk)
                        remaining -= len(chunk)
            except (BrokenPipeError, ConnectionResetError, ConnectionAbortedError, OSError):
                actual_size = os.path.getsize(pdf_path) if os.path.isfile(pdf_path) else cur
                with APP.lock:
                    j = APP.jobs.get(job_id)
                    if j is not None:
                        j["received"] = actual_size
                        j["last_activity"] = time.time()
                return

            new_received = cur + written
            with APP.lock:
                j = APP.jobs.get(job_id)
                if j is not None:
                    j["received"] = new_received
                    j["last_activity"] = time.time()

            self._send_json(200, {"received": new_received})

    def _handle_start_job(self, job_id: str):
        assert APP is not None
        data, err = self._read_json_body()
        if err:
            self._send_error_json(err[0], err[1])
            return

        dpi = data.get("dpi", 300)
        ocr = data.get("ocr", "auto")
        lang = data.get("lang", "auto")

        if not isinstance(dpi, int) or isinstance(dpi, bool) or dpi not in VALID_DPIS:
            self._send_error_json(400, "Invalid dpi; expected 150, 220, or 300")
            return
        if not isinstance(ocr, str) or ocr not in VALID_OCR_MODES:
            self._send_error_json(400, "Invalid ocr mode; expected auto, off, or force")
            return
        if not isinstance(lang, str) or (lang != "auto" and lang not in APP.ocr_languages):
            self._send_error_json(400, "Invalid ocr lang")
            return

        with APP.lock:
            job = APP.jobs.get(job_id)
            if job is None:
                self._send_error_json(404, "Job not found")
                return
            job["last_activity"] = time.time()
            if job["state"] != "uploading":
                self._send_error_json(409, f"Job is already in state {job['state']}")
                return
            received = job["received"]
            size = job["size"]
            pdf_path = job["pdf_path"]

        if received != size or not os.path.isfile(pdf_path) or os.path.getsize(pdf_path) != size:
            _delete_job(job_id)
            self._send_error_json(400, "Upload incomplete")
            return

        try:
            with open(pdf_path, "rb") as f:
                header = f.read(1024)
        except OSError:
            _delete_job(job_id)
            self._send_error_json(400, "Failed to read uploaded file")
            return

        if b"%PDF" not in header:
            _delete_job(job_id)
            self._send_error_json(400, "Uploaded file is not a valid PDF")
            return

        with APP.lock:
            job = APP.jobs.get(job_id)
            if job is None:
                self._send_error_json(404, "Job not found")
                return
            if job["state"] != "uploading":
                self._send_error_json(409, f"Job is already in state {job['state']}")
                return
            job["dpi"] = dpi
            job["ocr"] = ocr
            job["lang"] = lang
            job["state"] = "queued"
            job["progress"] = 0.0
            job["message"] = "Queued..."
            job["last_activity"] = time.time()
            APP.queue_order.append(job_id)

        APP.job_queue.put(job_id)
        self._send_json(200, {"id": job_id, "state": "queued"})

    def _handle_job_status(self, job_id: str):
        assert APP is not None
        with APP.lock:
            job = APP.jobs.get(job_id)
            if job is None:
                self._send_error_json(404, "Job not found")
                return
            job["last_activity"] = time.time()
            qpos = None
            if job["state"] == "queued" and job_id in APP.queue_order:
                qpos = APP.queue_order.index(job_id) + 1
            payload = {
                "state": job["state"],
                "received": job["received"],
                "size": job["size"],
                "progress": job["progress"],
                "message": job["message"],
                "queue_position": qpos,
                "result": job["result"],
                "error": job["error"],
            }
        self._send_json(200, payload)

    def _handle_cancel_job(self, job_id: str):
        assert APP is not None
        with APP.lock:
            job = APP.jobs.get(job_id)
            if job is None:
                self._send_error_json(404, "Job not found")
                return
            job["last_activity"] = time.time()
            state = job["state"]
            if state in ("uploading", "queued"):
                job["cancel_event"].set()
                job["state"] = "cancelled"
                job["message"] = "Cancelled"
                if job_id in APP.queue_order:
                    APP.queue_order.remove(job_id)
                new_state = "cancelled"
            elif state == "running":
                job["cancel_event"].set()
                new_state = "running"
            else:
                new_state = state
        self._send_json(200, {"state": new_state})

    def _handle_download(self, job_id: str):
        assert APP is not None
        with APP.lock:
            job = APP.jobs.get(job_id)
            if job is None:
                self._send_error_json(404, "Job not found")
                return
            job["last_activity"] = time.time()
            state = job["state"]
            docx_path = job["docx_path"]
            filename = job["filename"]

        if state != "done" or not os.path.isfile(docx_path):
            self._send_error_json(409, "Conversion is not complete")
            return

        file_size = os.path.getsize(docx_path)
        ascii_stem = _ascii_filename_stem(filename)
        utf8_stem = _utf8_filename_stem(filename)
        encoded_name = urllib.parse.quote(f"{utf8_stem}.docx", safe="")
        disp = f'attachment; filename="{ascii_stem}.docx"; filename*=UTF-8\'\'{encoded_name}'

        try:
            self.send_response(200)
            self.send_header("Content-Type", DOCX_MIME)
            self.send_header("Content-Length", str(file_size))
            self.send_header("Content-Disposition", disp)
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            with open(docx_path, "rb") as f:
                while True:
                    chunk = f.read(STREAM_BUF_SIZE)
                    if not chunk:
                        break
                    self.wfile.write(chunk)
        except (BrokenPipeError, ConnectionResetError, ConnectionAbortedError, OSError):
            pass


class ReusableThreadingHTTPServer(ThreadingHTTPServer):
    daemon_threads = True
    allow_reuse_address = True


def main():
    global APP
    parser = argparse.ArgumentParser(description="PDF to Editable DOCX Web Server")
    parser.add_argument("--host", default="127.0.0.1", help="Bind host (default: 127.0.0.1)")
    parser.add_argument("--port", type=int, default=8765, help="Bind port (default: 8765)")
    parser.add_argument("--retention-hours", type=float, default=6.0, help="Hours to keep idle jobs (default: 6)")
    args = parser.parse_args()

    if os.path.isdir(JOBS_DIR):
        shutil.rmtree(JOBS_DIR, ignore_errors=True)
    os.makedirs(JOBS_DIR, exist_ok=True)

    APP = AppState(jobs_dir=JOBS_DIR, retention_hours=args.retention_hours)
    try:
        APP.ocr_languages = get_available_ocr_languages()
    except Exception:
        APP.ocr_languages = []

    worker = threading.Thread(target=_worker_loop, name="conversion-worker", daemon=True)
    worker.start()

    cleaner = threading.Thread(target=_cleanup_loop, name="job-cleanup", daemon=True)
    cleaner.start()

    server = ReusableThreadingHTTPServer((args.host, args.port), PdfToDocxHandler)
    sys.stdout.write(
        f"PDFtoDOCX web server listening on http://{args.host}:{args.port} "
        f"(OCR languages: {APP.ocr_languages or ['none']})\n"
    )
    sys.stdout.flush()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()


if __name__ == "__main__":
    main()
