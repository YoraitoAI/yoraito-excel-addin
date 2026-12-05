"""Hosted Yoraito Model Diff add-in for Excel.

The task pane and the comparison service run on one public HTTPS origin. Files
are uploaded for the duration of one request, compared in a private temporary
directory, and deleted before the response is finished. Nothing is stored.
"""

from __future__ import annotations

import json
import logging
import re
import secrets
import shutil
import tempfile
import threading
import time
from collections import defaultdict, deque
from contextlib import contextmanager
from pathlib import Path
from urllib.parse import urlparse

from fastapi import FastAPI, File, Form, HTTPException, Request, UploadFile
from fastapi.exceptions import RequestValidationError
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse, Response
from fastapi.staticfiles import StaticFiles
from starlette.background import BackgroundTask

from yoraito_model_diff.errors import (
    FeatureUnavailable,
    FileTooLarge,
    ModelDiffError,
    UnsupportedFile,
    internal_error_message,
    new_reference,
)
from yoraito_model_diff.log import configure_logging
from yoraito_model_diff.redline import write_redline
from yoraito_model_diff.report import (
    generate_console,
    generate_html,
    generate_markdown,
)
from yoraito_model_diff.result import compare_paths
from yoraito_model_diff.schema import DiffReport

from app.config import MANIFEST_TEMPLATE, SAMPLES_DIR, WEB_DIR, settings

configure_logging()
logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(name)s: %(message)s")
log = logging.getLogger("yoraito_excel_addin")

app = FastAPI(
    title=settings.product_name,
    version=settings.version,
    docs_url=None,
    redoc_url=None,
    openapi_url=None,
)

XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
ALLOWED_SUFFIXES = {".xlsx", ".xlsm", ".csv"}
EXPORT_FORMATS = {"html", "xlsx", "json", "markdown", "console", "pdf"}

# One comparison can use a lot of memory. Keep the box responsive and make the
# third simultaneous request wait briefly rather than fail instantly.
_SLOTS = threading.BoundedSemaphore(settings.max_concurrency)


class RateLimiter:
    """Small in-memory limiter. It is per process, which is enough for one service."""

    def __init__(self, limit: int, window_seconds: int = 3600):
        self.limit = limit
        self.window = window_seconds
        self._hits: dict[str, deque[float]] = defaultdict(deque)
        self._lock = threading.Lock()

    def allow(self, key: str) -> bool:
        now = time.monotonic()
        with self._lock:
            queue = self._hits[key]
            while queue and now - queue[0] > self.window:
                queue.popleft()
            if len(queue) >= self.limit:
                return False
            queue.append(now)
            if len(self._hits) > 10_000:
                for stale in [k for k, q in self._hits.items() if not q]:
                    del self._hits[stale]
            return True


_LIMITER = RateLimiter(settings.rate_limit_per_hour)


# ---------------------------------------------------------------------------
# Security headers and cross-site write protection
# ---------------------------------------------------------------------------

def _origin_allowed(request: Request, origin: str) -> bool:
    if not origin or origin == "null":
        return False
    allowed = set()
    if settings.public_base_url:
        allowed.add(settings.public_base_url)
    host = request.headers.get("host", "")
    if host:
        allowed.add(f"https://{host}")
        allowed.add(f"http://{host}")
    allowed.add(str(request.base_url).rstrip("/"))
    if origin.rstrip("/") in allowed:
        return True
    parsed = urlparse(origin)
    return parsed.hostname in {"localhost", "127.0.0.1", "::1"}


@app.middleware("http")
async def security_headers(request: Request, call_next):
    if request.method not in ("GET", "HEAD", "OPTIONS"):
        origin = request.headers.get("origin", "")
        if origin and not _origin_allowed(request, origin):
            return JSONResponse(status_code=403, content={"detail": "Cross-origin requests are not allowed."})
        if request.headers.get("sec-fetch-site") == "cross-site":
            return JSONResponse(status_code=403, content={"detail": "Cross-site requests are not allowed."})

    response = await call_next(request)
    response.headers["X-Content-Type-Options"] = "nosniff"
    response.headers["Referrer-Policy"] = "no-referrer"
    response.headers["Permissions-Policy"] = "camera=(), microphone=(), geolocation=()"
    if request.url.path.startswith("/api/") or request.url.path.endswith(".html"):
        response.headers.setdefault("Cache-Control", "no-store")
    if request.url.path.endswith(".html") or request.url.path in {"/", "/privacy", "/support"}:
        # Office.js is loaded from Microsoft's CDN. The pane itself has no inline
        # script; 'unsafe-inline' is kept for Office webviews that inject a small
        # bootstrap. No third-party content is rendered into the pane.
        response.headers["Content-Security-Policy"] = (
            "default-src 'self'; "
            "script-src 'self' https://appsforoffice.microsoft.com 'unsafe-inline'; "
            "style-src 'self' 'unsafe-inline'; "
            "img-src 'self' data:; "
            "connect-src 'self' https://appsforoffice.microsoft.com; "
            "font-src 'self'; "
            "frame-src 'self' blob: https://*.oaspapps.com https://appsforoffice.microsoft.com; "
            "object-src 'none'; "
            "base-uri 'none'; "
            "form-action 'self'"
        )
    if request.url.scheme == "https" and "localhost" not in request.headers.get("host", ""):
        response.headers["Strict-Transport-Security"] = "max-age=31536000; includeSubDomains"
    return response


@app.exception_handler(ModelDiffError)
async def model_diff_error_handler(request: Request, exc: ModelDiffError):
    return JSONResponse(
        status_code=getattr(exc, "http_status", 400),
        content={"detail": exc.message, "code": getattr(exc, "code", "error")},
    )


@app.exception_handler(RequestValidationError)
async def validation_error_handler(request: Request, exc: RequestValidationError):
    return JSONResponse(
        status_code=400,
        content={"detail": "Choose two workbooks to compare.", "code": "invalid_request"},
    )


@app.exception_handler(Exception)
async def unexpected_error_handler(request: Request, exc: Exception):
    ref = new_reference()
    log.error("internal_error ref=%s path=%s", ref, request.url.path, exc_info=True)
    return JSONResponse(
        status_code=500,
        content={"detail": internal_error_message(ref), "code": "internal_error", "ref": ref},
    )


# ---------------------------------------------------------------------------
# Static pages and assets
# ---------------------------------------------------------------------------

app.mount("/assets", StaticFiles(directory=str(WEB_DIR / "assets")), name="assets")
app.mount("/samples", StaticFiles(directory=str(SAMPLES_DIR)), name="samples")


@app.get("/style.css")
def stylesheet():
    return FileResponse(str(WEB_DIR / "style.css"), media_type="text/css; charset=utf-8",
                        headers={"Cache-Control": "public, max-age=60"})


@app.get("/app.js")
def taskpane_script():
    return FileResponse(str(WEB_DIR / "app.js"), media_type="text/javascript; charset=utf-8",
                        headers={"Cache-Control": "public, max-age=60"})


@app.get("/commands.js")
def commands_script():
    return FileResponse(str(WEB_DIR / "commands.js"), media_type="text/javascript; charset=utf-8",
                        headers={"Cache-Control": "public, max-age=60"})


def _page(name: str) -> HTMLResponse:
    path = WEB_DIR / name
    if not path.is_file():
        raise HTTPException(status_code=500, detail="The page is not available.")
    return HTMLResponse(content=path.read_text(encoding="utf-8"), headers={"Cache-Control": "no-store"})


@app.get("/", response_class=HTMLResponse)
def index():
    return _page("landing.html")


@app.get("/taskpane.html", response_class=HTMLResponse)
def taskpane():
    return _page("taskpane.html")


@app.get("/commands.html", response_class=HTMLResponse)
def commands():
    return _page("commands.html")


@app.get("/privacy", response_class=HTMLResponse)
def privacy():
    return _page("privacy.html")


@app.get("/support", response_class=HTMLResponse)
def support():
    return _page("support.html")


@app.get("/favicon.ico")
def favicon():
    return FileResponse(str(WEB_DIR / "assets" / "icon-32.png"), media_type="image/png")


@app.get("/robots.txt")
def robots():
    return Response(content="User-agent: *\nAllow: /\nDisallow: /api/\n", media_type="text/plain")


# ---------------------------------------------------------------------------
# Manifest
# ---------------------------------------------------------------------------

def _base_url(request: Request) -> str:
    if settings.public_base_url:
        return settings.public_base_url
    base = str(request.base_url).rstrip("/")
    if base.startswith("http://") and "localhost" not in base and "127.0.0.1" not in base:
        base = "https://" + base[len("http://"):]
    return base


@app.get("/manifest.xml")
def manifest(request: Request):
    base = _base_url(request)
    host = urlparse(base).netloc
    if not MANIFEST_TEMPLATE.is_file():
        raise HTTPException(status_code=500, detail="The manifest is not available.")
    xml = MANIFEST_TEMPLATE.read_text(encoding="utf-8")
    xml = xml.replace("__BASE_URL__", base).replace("__BASE_HOST__", host)
    return Response(
        content=xml,
        media_type="application/xml; charset=utf-8",
        headers={
            "Content-Disposition": 'attachment; filename="yoraito-excel-manifest.xml"',
            "Cache-Control": "no-store",
        },
    )


# ---------------------------------------------------------------------------
# Comparison API
# ---------------------------------------------------------------------------

@contextmanager
def _workdir():
    folder = Path(tempfile.mkdtemp(prefix="yoraito-excel-"))
    try:
        yield folder
    finally:
        shutil.rmtree(folder, ignore_errors=True)


def _client_ip(request: Request) -> str:
    for header in ("cf-connecting-ip", "x-real-ip", "x-forwarded-for"):
        value = request.headers.get(header, "")
        if value:
            return value.split(",")[0].strip()
    return request.client.host if request.client else "unknown"


def _guard(request: Request) -> None:
    if not _LIMITER.allow(_client_ip(request)):
        raise HTTPException(
            status_code=429,
            detail="Too many comparisons from this network. Wait a few minutes and try again.",
            headers={"Retry-After": "300"},
        )
    length = request.headers.get("content-length", "")
    if length:
        try:
            if int(length) > settings.max_request_bytes:
                raise HTTPException(
                    status_code=413,
                    detail=f"The upload is larger than {settings.max_request_mb} MB. Compare smaller workbooks.",
                )
        except ValueError:
            pass


def _display_name(filename: str | None) -> str:
    name = re.split(r"[\\/]", filename or "")[-1].strip()
    return name[:120] or "workbook.xlsx"


def _suffix(filename: str | None) -> str:
    suffix = Path(_display_name(filename)).suffix.lower()
    if suffix == ".xls":
        raise UnsupportedFile(
            "Legacy .xls files are not supported. Open the file in Excel and save it as .xlsx, then try again."
        )
    if suffix not in ALLOWED_SUFFIXES:
        raise UnsupportedFile("Use an .xlsx, .xlsm or .csv workbook.")
    return ".xlsx" if suffix == ".xlsm" else suffix


def _save_upload(upload: UploadFile, stem: Path) -> tuple[Path, int]:
    suffix = _suffix(upload.filename)
    dest = stem.with_suffix(suffix)
    written = 0
    with dest.open("wb") as out:
        while chunk := upload.file.read(1024 * 1024):
            written += len(chunk)
            if written > settings.max_file_bytes:
                raise FileTooLarge(
                    f"'{_display_name(upload.filename)}' is larger than {settings.max_file_mb} MB. "
                    "Compare a smaller workbook."
                )
            out.write(chunk)
    if written == 0:
        raise UnsupportedFile(f"'{_display_name(upload.filename)}' is empty.")
    return dest, written


def _compare_uploads(file_a: UploadFile, file_b: UploadFile, workdir: Path) -> tuple[DiffReport, int, int, int]:
    started = time.perf_counter()
    path_a, size_a = _save_upload(file_a, workdir / "before")
    path_b, size_b = _save_upload(file_b, workdir / "after")
    if size_a + size_b > settings.max_request_bytes:
        raise FileTooLarge(f"The two files together are larger than {settings.max_request_mb} MB.")
    report = compare_paths(
        path_a,
        path_b,
        name_a=_display_name(file_a.filename),
        name_b=_display_name(file_b.filename),
        with_impact=True,
    )
    return report, size_a, size_b, int((time.perf_counter() - started) * 1000)


def _change_view(change) -> dict:
    return {
        "id": change.id,
        "sheet": change.sheet,
        "cell": change.cell,
        "row": change.row,
        "col": change.col,
        "type": change.type,
        "reason": change.reason,
        "severity": change.severity,
        "impact_count": change.impact_count,
        "old_value": change.old_value,
        "new_value": change.new_value,
        "old_formula": change.old_formula,
        "new_formula": change.new_formula,
    }


def _summary_payload(report: DiffReport, comparison_id: str, duration_ms: int, max_changes: int) -> dict:
    changes = report.changes[:max_changes]
    return {
        "ok": True,
        "comparison_id": comparison_id,
        "engine_version": report.engine_version,
        "duration_ms": duration_ms,
        "files": report.files.model_dump(mode="json"),
        "summary": report.summary.model_dump(mode="json"),
        "sheets": report.sheets.model_dump(mode="json"),
        "structure": [item.model_dump(mode="json") for item in report.structure],
        "checks": [check.model_dump(mode="json") for check in report.checks],
        "warnings": list(report.warnings),
        "changes": [_change_view(change) for change in changes],
        "change_total": len(report.changes),
        "changes_returned": len(changes),
        "truncated": len(report.changes) > len(changes),
        "limits": {"max_file_mb": settings.max_file_mb, "max_changes": settings.max_changes},
    }


@app.get("/api/health")
def health():
    import yoraito_model_diff

    return {
        "ok": True,
        "status": "ok",
        "tool": settings.tool_id,
        "version": settings.version,
        "engine": getattr(yoraito_model_diff, "__version__", "unknown"),
    }


@app.post("/api/diff")
def api_diff(
    request: Request,
    file_a: UploadFile = File(...),
    file_b: UploadFile = File(...),
    max_changes: int = Form(200),
):
    _guard(request)
    comparison_id = secrets.token_hex(8)
    if not _SLOTS.acquire(timeout=30):
        raise HTTPException(status_code=503, detail="The comparison service is busy. Try again in a minute.")
    started = time.perf_counter()
    try:
        with _workdir() as workdir:
            report, size_a, size_b, compare_ms = _compare_uploads(file_a, file_b, workdir)
            payload = _summary_payload(
                report,
                comparison_id,
                compare_ms,
                max(1, min(int(max_changes), settings.max_changes)),
            )
        log.info(
            "compare_ok id=%s changes=%d cells=%d+%d ms=%d total_ms=%d",
            comparison_id,
            payload["change_total"],
            size_a,
            size_b,
            compare_ms,
            int((time.perf_counter() - started) * 1000),
        )
        return JSONResponse(content=payload, headers={"Cache-Control": "no-store"})
    except ModelDiffError:
        raise
    except Exception:
        log.error("compare_failed id=%s", comparison_id, exc_info=True)
        raise
    finally:
        _SLOTS.release()


@app.post("/api/export/{fmt}")
def api_export(
    fmt: str,
    request: Request,
    file_a: UploadFile = File(...),
    file_b: UploadFile = File(...),
):
    _guard(request)
    if fmt not in EXPORT_FORMATS:
        raise HTTPException(status_code=404, detail=f"Unknown report format: {fmt}")

    comparison_id = secrets.token_hex(8)
    if not _SLOTS.acquire(timeout=30):
        raise HTTPException(status_code=503, detail="The comparison service is busy. Try again in a minute.")
    try:
        if fmt in ("xlsx", "pdf"):
            workdir = Path(tempfile.mkdtemp(prefix="yoraito-excel-export-"))
            try:
                report, _size_a, _size_b, _ms = _compare_uploads(file_a, file_b, workdir)
                if fmt == "xlsx":
                    out = workdir / "yoraito-changes.xlsx"
                    write_redline(
                        workdir / ("before" + _suffix(file_a.filename)),
                        workdir / ("after" + _suffix(file_b.filename)),
                        out,
                        name_a=_display_name(file_a.filename),
                        name_b=_display_name(file_b.filename),
                    )
                    log.info("export_ok id=%s format=xlsx", comparison_id)
                    return FileResponse(
                        str(out),
                        media_type=XLSX_MIME,
                        filename="yoraito-changes.xlsx",
                        background=BackgroundTask(shutil.rmtree, workdir, ignore_errors=True),
                    )
                from yoraito_model_diff.report import generate_pdf

                out = workdir / "yoraito-comparison.pdf"
                generate_pdf(report, str(out))
                log.info("export_ok id=%s format=pdf", comparison_id)
                return FileResponse(
                    str(out),
                    media_type="application/pdf",
                    filename="yoraito-comparison.pdf",
                    background=BackgroundTask(shutil.rmtree, workdir, ignore_errors=True),
                )
            except BaseException:
                shutil.rmtree(workdir, ignore_errors=True)
                raise

        with _workdir() as workdir:
            report, _size_a, _size_b, _ms = _compare_uploads(file_a, file_b, workdir)
            if fmt == "html":
                content, media_type, filename = generate_html(report), "text/html; charset=utf-8", "yoraito-comparison.html"
            elif fmt == "json":
                payload = report.model_dump(mode="json", exclude={"impact"})
                payload["warnings"] = list(payload.get("warnings", [])) + [
                    "Impact chains are omitted from this JSON export to keep it small. "
                    "Open the HTML report for the review view."
                ]
                content = json.dumps(payload, indent=2, ensure_ascii=False)
                media_type, filename = "application/json", "yoraito-comparison.json"
            elif fmt == "markdown":
                content, media_type, filename = generate_markdown(report), "text/markdown; charset=utf-8", "yoraito-comparison.md"
            else:
                content, media_type, filename = generate_console(report), "text/plain; charset=utf-8", "yoraito-comparison.txt"
        log.info("export_ok id=%s format=%s", comparison_id, fmt)
        return Response(
            content=content,
            media_type=media_type,
            headers={
                "Content-Disposition": f'attachment; filename="{filename}"',
                "Cache-Control": "no-store",
            },
        )
    except FeatureUnavailable as exc:
        raise HTTPException(status_code=501, detail=exc.message)
    except ModelDiffError:
        raise
    except Exception:
        log.error("export_failed id=%s format=%s", comparison_id, fmt, exc_info=True)
        raise
    finally:
        _SLOTS.release()
