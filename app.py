"""Flask web interface for converting CSV files to XLSX."""

from __future__ import annotations

import os
import re
import shutil
import tempfile
import time
from pathlib import Path

from flask import (
    Flask,
    current_app,
    jsonify,
    render_template,
    request,
    send_file,
)

from converter import ConversionError, convert_csv_to_xlsx

XLSX_MIME_TYPE = (
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
)

MAX_UPLOAD_BYTES = int(
    os.environ.get("CSV2XLSX_MAX_UPLOAD_BYTES", 50 * 1024 * 1024)
)
# Multipart form overhead is small, so give the request a little headroom and
# enforce the exact file-size limit while copying the uploaded stream.
REQUEST_OVERHEAD_BYTES = 2 * 1024 * 1024
DEFAULT_TEMP_ROOT = Path(tempfile.gettempdir()) / "csv2xlsx"
TEMP_ROOT = Path(os.environ.get("CSV2XLSX_TEMP_DIR", DEFAULT_TEMP_ROOT))
STALE_JOB_SECONDS = int(
    os.environ.get("CSV2XLSX_STALE_JOB_SECONDS", 6 * 60 * 60)
)

app = Flask(__name__)
app.config.from_mapping(
    MAX_UPLOAD_BYTES=MAX_UPLOAD_BYTES,
    MAX_CONTENT_LENGTH=MAX_UPLOAD_BYTES + REQUEST_OVERHEAD_BYTES,
    TEMP_ROOT=str(TEMP_ROOT),
    STALE_JOB_SECONDS=STALE_JOB_SECONDS,
)

_UNSAFE_FILENAME_CHARS = re.compile(r'[\x00-\x1f\x7f<>:"/\\|?*]')


class UploadTooLarge(Exception):
    """Raised when the uploaded file exceeds the configured limit."""


@app.after_request
def add_security_headers(response):
    response.headers.setdefault("X-Content-Type-Options", "nosniff")
    response.headers.setdefault("X-Frame-Options", "DENY")
    response.headers.setdefault("Referrer-Policy", "no-referrer")
    return response


@app.get("/")
def index():
    max_upload_bytes = int(current_app.config["MAX_UPLOAD_BYTES"])
    return render_template(
        "index.html",
        max_upload_bytes=max_upload_bytes,
        max_upload_mb=_format_megabytes(max_upload_bytes),
    )


@app.get("/healthz")
def healthz():
    return jsonify({"status": "ok"})


@app.post("/convert")
def convert():
    upload = request.files.get("file")
    if upload is None or not upload.filename:
        return _error("Choose a CSV file to convert.", 400)

    original_name = _clean_upload_name(upload.filename)
    if not original_name.lower().endswith(".csv"):
        return _error("Only .csv files are supported.", 400)

    max_upload_bytes = int(current_app.config["MAX_UPLOAD_BYTES"])
    temp_root = Path(current_app.config["TEMP_ROOT"])
    try:
        temp_root.mkdir(parents=True, exist_ok=True)
        _cleanup_stale_jobs(
            temp_root,
            max_age_seconds=int(current_app.config["STALE_JOB_SECONDS"]),
        )
        job_dir = Path(tempfile.mkdtemp(prefix="job-", dir=temp_root))
    except OSError:
        current_app.logger.exception("Could not create a temporary job directory")
        return _error(
            "The server could not create a temporary file. Please try again.",
            500,
        )

    input_path = job_dir / "input.csv"
    output_path = job_dir / "output.xlsx"

    try:
        size = _copy_upload(upload.stream, input_path, max_upload_bytes)
        if size == 0:
            raise ConversionError("The uploaded CSV is empty.")

        stats = convert_csv_to_xlsx(
            input_path,
            output_path,
            first_row_as_header=_form_bool(
                request.form.getlist("first_row_as_header"),
                default=True,
            ),
        )

        # The original upload is no longer needed once conversion succeeds.
        input_path.unlink(missing_ok=True)

        response = send_file(
            output_path,
            as_attachment=True,
            download_name=_download_name(original_name),
            mimetype=XLSX_MIME_TYPE,
            max_age=0,
        )
        # send_file enables direct_passthrough, which bypasses the
        # ClosingIterator that runs call_on_close callbacks. Disabling it
        # ensures the temporary job directory is removed after the response
        # has been streamed (or the client disconnects).
        response.direct_passthrough = False
        response.headers["Cache-Control"] = "no-store, max-age=0"
        response.headers["X-Conversion-Rows"] = str(stats.data_rows)
        response.headers["X-Conversion-Sheets"] = str(stats.sheets)
        response.headers["X-Long-Numbers-Text"] = str(
            stats.long_numbers_preserved
        )
        response.call_on_close(
            lambda: shutil.rmtree(job_dir, ignore_errors=True)
        )
        return response

    except UploadTooLarge:
        shutil.rmtree(job_dir, ignore_errors=True)
        return _error(_too_large_message(max_upload_bytes), 413)

    except ConversionError as exc:
        shutil.rmtree(job_dir, ignore_errors=True)
        current_app.logger.info("CSV conversion rejected: %s", exc)
        return _error(str(exc), 422)

    except Exception:
        shutil.rmtree(job_dir, ignore_errors=True)
        current_app.logger.exception(
            "Unexpected error while converting %s", original_name
        )
        return _error(
            "Conversion failed unexpectedly. Please try again.",
            500,
        )


@app.errorhandler(413)
def request_too_large(error):
    max_upload_bytes = int(current_app.config["MAX_UPLOAD_BYTES"])
    return _error(_too_large_message(max_upload_bytes), 413)


def _copy_upload(stream, destination: Path, max_bytes: int) -> int:
    """Copy an uploaded stream to disk while enforcing the exact size limit."""

    total = 0
    with destination.open("wb") as output:
        while True:
            chunk = stream.read(1024 * 1024)
            if not chunk:
                break
            total += len(chunk)
            if total > max_bytes:
                raise UploadTooLarge
            output.write(chunk)
    return total


def _clean_upload_name(raw_name: str) -> str:
    name = (raw_name or "").replace("\\", "/").rsplit("/", 1)[-1].strip()
    name = _UNSAFE_FILENAME_CHARS.sub("_", name)
    if len(name) > 200:
        stem, extension = os.path.splitext(name)
        name = stem[: 200 - len(extension)] + extension
    return name or "upload.csv"


def _download_name(original_name: str) -> str:
    stem = original_name[:-4]
    return f"{stem or 'converted'}.xlsx"


def _form_bool(values: list[str], *, default: bool = True) -> bool:
    if not values:
        return default
    return any(
        value.strip().lower() in {"1", "true", "on", "yes"}
        for value in values
    )


def _format_megabytes(byte_count: int) -> str:
    megabytes = byte_count / (1024 * 1024)
    if megabytes.is_integer():
        return str(int(megabytes))
    return f"{megabytes:.1f}"


def _too_large_message(max_upload_bytes: int) -> str:
    return (
        "The file is too large. The maximum upload size is "
        f"{_format_megabytes(max_upload_bytes)} MB."
    )


def _error(message: str, status: int):
    return jsonify({"error": message}), status


def _cleanup_stale_jobs(temp_root: Path, *, max_age_seconds: int) -> None:
    """Remove abandoned job directories left behind by earlier requests."""

    now = time.time()
    try:
        entries = list(temp_root.iterdir())
    except OSError:
        return

    for entry in entries:
        if not entry.is_dir():
            continue
        try:
            age = now - entry.stat().st_mtime
        except OSError:
            continue
        if age > max_age_seconds:
            shutil.rmtree(entry, ignore_errors=True)


if __name__ == "__main__":
    app.run(
        host="127.0.0.1",
        port=int(os.environ.get("PORT", "5000")),
        debug=False,
    )
