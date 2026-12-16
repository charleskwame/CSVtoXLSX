from __future__ import annotations

import io
from pathlib import Path

import pytest
from openpyxl import load_workbook

import app as app_module
from app import XLSX_MIME_TYPE, app


@pytest.fixture()
def client(tmp_path, monkeypatch):
    jobs_dir = tmp_path / "jobs"
    monkeypatch.setitem(app.config, "TESTING", True)
    monkeypatch.setitem(app.config, "TEMP_ROOT", str(jobs_dir))
    monkeypatch.setitem(app.config, "MAX_UPLOAD_BYTES", 1024 * 1024)
    monkeypatch.setitem(app.config, "MAX_CONTENT_LENGTH", 2 * 1024 * 1024)
    monkeypatch.setitem(app.config, "STALE_JOB_SECONDS", 3600)

    with app.test_client() as test_client:
        yield test_client, jobs_dir


def _upload(filename: str, content: bytes, **form_fields):
    data = {"file": (io.BytesIO(content), filename)}
    data.update(form_fields)
    return {"data": data, "content_type": "multipart/form-data"}


def test_index_renders_upload_interface(client):
    test_client, _jobs_dir = client

    response = test_client.get("/")

    assert response.status_code == 200
    html = response.get_data(as_text=True)
    assert "CSV" in html
    assert "XLSX" in html
    assert "data-max-upload-bytes" in html
    assert "Max 1 MB" in html


def test_healthz(client):
    test_client, _jobs_dir = client

    response = test_client.get("/healthz")

    assert response.status_code == 200
    assert response.get_json() == {"status": "ok"}


def test_convert_returns_xlsx_and_cleans_up_temporary_files(client):
    test_client, jobs_dir = client
    csv_bytes = (
        b"id,name\n"
        b"12345678901234567890,Alice\n"
        b"42,Bob\n"
    )

    response = test_client.post("/convert", **_upload("leads.csv", csv_bytes))

    assert response.status_code == 200
    assert response.mimetype == XLSX_MIME_TYPE
    assert "leads.xlsx" in response.headers["Content-Disposition"]
    assert response.headers["Cache-Control"] == "no-store, max-age=0"
    assert response.headers["X-Conversion-Rows"] == "2"
    assert response.headers["X-Conversion-Sheets"] == "1"
    assert response.headers["X-Long-Numbers-Text"] == "1"

    workbook_bytes = response.data
    response.close()

    workbook = load_workbook(io.BytesIO(workbook_bytes))
    try:
        sheet = workbook["Data"]
        assert sheet["A1"].value == "id"
        assert sheet["A2"].value == "12345678901234567890"
        assert sheet["A2"].data_type == "s"
        assert sheet["A3"].value == 42
        assert sheet["A3"].data_type == "n"
        assert sheet["B2"].value == "Alice"
    finally:
        workbook.close()

    # The job directory should be removed when the download response closes.
    assert not jobs_dir.exists() or not any(jobs_dir.iterdir())


def test_unchecked_header_option_is_respected(client):
    test_client, _jobs_dir = client
    csv_bytes = b"1,first\n2,second\n"

    response = test_client.post(
        "/convert",
        **_upload("data.csv", csv_bytes, first_row_as_header="0"),
    )

    assert response.status_code == 200
    workbook = load_workbook(io.BytesIO(response.data), read_only=True, data_only=True)
    response.close()
    try:
        rows = [list(row) for row in workbook["Data"].iter_rows(values_only=True)]
    finally:
        workbook.close()

    assert rows == [[1, "first"], [2, "second"]]


def test_rejects_non_csv_files(client):
    test_client, _jobs_dir = client

    response = test_client.post(
        "/convert",
        **_upload("notes.txt", b"id,name\n1,Alice\n"),
    )

    assert response.status_code == 400
    assert response.get_json()["error"] == "Only .csv files are supported."


def test_rejects_missing_file(client):
    test_client, _jobs_dir = client

    response = test_client.post("/convert", data={}, content_type="multipart/form-data")

    assert response.status_code == 400
    assert "Choose a CSV file" in response.get_json()["error"]


def test_rejects_empty_file(client):
    test_client, _jobs_dir = client

    response = test_client.post("/convert", **_upload("empty.csv", b""))

    assert response.status_code == 422
    assert "empty" in response.get_json()["error"].lower()


def test_rejects_file_over_exact_upload_limit(client, monkeypatch):
    test_client, _jobs_dir = client
    monkeypatch.setitem(app_module.app.config, "MAX_UPLOAD_BYTES", 10)

    response = test_client.post(
        "/convert",
        **_upload("big.csv", b"id,name\n1,Alice\n"),
    )

    assert response.status_code == 413
    assert "too large" in response.get_json()["error"].lower()


def test_rejects_request_over_content_length_limit(client, monkeypatch):
    test_client, _jobs_dir = client
    monkeypatch.setitem(app_module.app.config, "MAX_UPLOAD_BYTES", 10)
    monkeypatch.setitem(app_module.app.config, "MAX_CONTENT_LENGTH", 100)

    response = test_client.post(
        "/convert",
        **_upload("big.csv", b"x" * 500),
    )

    assert response.status_code == 413
    assert "too large" in response.get_json()["error"].lower()


def test_conversion_error_returns_422_and_cleans_up(client):
    test_client, jobs_dir = client
    csv_bytes = b"value\n" + (b"x" * 32_768) + b"\n"

    response = test_client.post("/convert", **_upload("long-cell.csv", csv_bytes))

    assert response.status_code == 422
    assert "32,767" in response.get_json()["error"]
    assert not jobs_dir.exists() or not any(jobs_dir.iterdir())


def test_removes_stale_job_directories(client):
    test_client, jobs_dir = client
    jobs_dir.mkdir(parents=True)
    stale_dir = jobs_dir / "job-stale"
    stale_dir.mkdir()
    (stale_dir / "old.csv").write_bytes(b"old")
    old_time = 1_000_000_000
    import os

    os.utime(stale_dir, (old_time, old_time))

    response = test_client.post(
        "/convert",
        **_upload("fresh.csv", b"id,name\n1,Alice\n"),
    )

    assert response.status_code == 200
    response.close()
    assert not stale_dir.exists()
    assert not jobs_dir.exists() or not any(jobs_dir.iterdir())
