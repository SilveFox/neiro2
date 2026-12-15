# -*- coding: utf-8 -*-
"""FastAPI web shell for report → JSON → calc → Excel pipeline."""
from __future__ import annotations

import json
import logging
import time
from contextlib import asynccontextmanager
from datetime import date
from pathlib import Path
from typing import Any

from fastapi import BackgroundTasks, FastAPI, File, HTTPException, Query, Request, UploadFile
from fastapi.responses import FileResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel, Field

from core import config
from core.app_journal import begin_request, end_request, finish_request, list_entries, record
from core.excel_writer import append_calc_to_workbook, ensure_working_workbook, get_written_log
from core.model_settings import get_active_model, model_settings_payload, set_active_model
from core.parser import ParseError, parse_report_text, parse_report_text_rules, validate_report
from core.report_db import (
    create_site,
    delete_site,
    list_reports,
    list_sites,
    load_reports_for_excel,
    query_db_rows,
    save_report,
    delete_report,
    delete_report_job,
    update_report_header,
    update_report_job,
)
from core.pricing import (
    PriceList,
    calculate_report,
    link_synonym_to_official,
    load_aliases_document,
    save_aliases_document,
    save_price_items,
)
from core.security import PARSE_RATE_LIMITER, ensure_workbook_path_allowed
from core.workbook_factory import (
    WorkbookExistsError,
    activate_workbook_name,
    activate_year_month,
    create_month_workbook,
    delete_month_workbook,
    export_db_reports_excel,
    export_workbook_period,
    get_active_meta,
    list_month_workbooks,
    resolve_workbook_name,
    set_active_workbook,
    year_month_from_path,
)

log = logging.getLogger("montazhpro.api")


@asynccontextmanager
async def _lifespan(_app: FastAPI):
    host = str(getattr(config, "UVICORN_HOST", "127.0.0.1") or "127.0.0.1")
    port = int(getattr(config, "UVICORN_PORT", 8000) or 8000)
    record("startup", f"Запуск на {host}:{port}")
    yield
    record("stop", "Остановка приложения")


app = FastAPI(title="МонтажПро", version="1.0.0", lifespan=_lifespan)


@app.middleware("http")
async def journal_middleware(request: Request, call_next):
    tokens = begin_request()
    started = time.perf_counter()
    status: int | None = None
    error = ""
    try:
        response = await call_next(request)
        status = response.status_code
        return response
    except Exception as exc:
        status = 500
        error = str(exc) or exc.__class__.__name__
        raise
    finally:
        elapsed_ms = int((time.perf_counter() - started) * 1000)
        try:
            finish_request(
                method=request.method,
                path=request.url.path,
                status=status,
                duration_ms=elapsed_ms,
                client=request.client.host if request.client else "",
                error=error,
            )
        finally:
            end_request(tokens)

STATIC = config.STATIC_DIR
STATIC.mkdir(parents=True, exist_ok=True)
app.mount("/static", StaticFiles(directory=str(STATIC)), name="static")


def _client_error(exc: BaseException) -> str:
    """Public error text without stack traces."""
    return str(exc) or exc.__class__.__name__


def _check_parse_rate(request: Request) -> None:
    host = request.client.host if request.client else "unknown"
    if not PARSE_RATE_LIMITER.allow(host):
        raise HTTPException(
            status_code=429,
            detail="Слишком много запросов разбора. Подождите около минуты.",
        )


class ParseRequest(BaseModel):
    report_text: str = Field(..., min_length=1)
    extra_prompt: str = ""
    report_date: str | None = None
    use_ai: bool = True


class ExcelRequest(BaseModel):
    report: dict[str, Any]
    skip_duplicates: bool = True
    report_date: str | None = None


class NewMonthRequest(BaseModel):
    year: int
    month: int
    activate: bool = True
    title: str | None = Field(default=None, max_length=80)


class ActivateRequest(BaseModel):
    year_month: str | None = None
    path: str | None = None
    name: str | None = None


class PriceSaveRequest(BaseModel):
    items: list[dict[str, Any]]


class AliasesSaveRequest(BaseModel):
    aliases: list[dict[str, Any]]
    readme: list[str] | None = None


class AliasLinkRequest(BaseModel):
    synonym: str = Field(..., min_length=1, max_length=400)
    official: str = Field(..., min_length=1, max_length=400)


class EmployeesSaveRequest(BaseModel):
    employees: list[str]


class ModelSaveRequest(BaseModel):
    model: str = Field(..., min_length=1, max_length=120)


class SaveReportDbRequest(BaseModel):
    report: dict[str, Any]
    calculation: dict[str, Any] | None = None
    source_text: str | None = None
    report_date: str | None = None
    site_id: int | None = None


class SiteCreateRequest(BaseModel):
    name: str = Field(..., min_length=1, max_length=80)


class ReportUpdateRequest(BaseModel):
    report_date: str | None = None
    site_id: int | None = None
    site_set: bool = False


class DbExportRequest(BaseModel):
    report_ids: list[int] = Field(..., min_length=1, max_length=200)


class JobUpdateRequest(BaseModel):
    worker_name: str = Field(..., min_length=1, max_length=200)
    task_name: str = Field(..., min_length=1, max_length=400)
    volume: float = Field(..., ge=0)
    unit: str = Field(default="шт", max_length=20)
    unit_price: float = Field(..., ge=0)


def _extract_upload_text(filename: str, data: bytes) -> str:
    name = (filename or "").lower()
    if name.endswith((".txt", ".csv", ".md", ".log")):
        for enc in ("utf-8", "cp1251", "latin-1"):
            try:
                return data.decode(enc)
            except UnicodeDecodeError:
                continue
        return data.decode("utf-8", errors="replace")

    if name.endswith(".xlsx"):
        import io

        import openpyxl

        wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True, read_only=True)
        lines: list[str] = []
        for ws in wb.worksheets:
            for row in ws.iter_rows(values_only=True):
                cells = [str(c).strip() for c in row if c is not None and str(c).strip()]
                if cells:
                    lines.append(" ".join(cells))
        wb.close()
        return "\n".join(lines)

    if name.endswith(".docx"):
        import io
        import zipfile
        from xml.etree import ElementTree as ET

        with zipfile.ZipFile(io.BytesIO(data)) as zf:
            xml = zf.read("word/document.xml")
        root = ET.fromstring(xml)
        ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
        paragraphs: list[str] = []
        for paragraph in root.findall(".//w:p", ns):
            parts: list[str] = []
            for node in paragraph.iter():
                tag = node.tag.rsplit("}", 1)[-1]
                if tag == "t" and node.text:
                    parts.append(node.text)
                elif tag == "tab":
                    parts.append(" ")
                elif tag == "br":
                    parts.append("\n")
            line = "".join(parts).strip()
            if line:
                paragraphs.append(line)
        return "\n".join(paragraphs)

    raise HTTPException(
        422,
        "Поддерживаются .txt, .csv, .docx, .xlsx. Для .doc вставьте текст вручную.",
    )


@app.get("/")
def index():
    index_path = STATIC / "index.html"
    if not index_path.exists():
        raise HTTPException(500, "Нет static/index.html")
    return FileResponse(
        index_path,
        headers={
            "Cache-Control": "no-store, no-cache, must-revalidate",
            "Pragma": "no-cache",
        },
    )


@app.get("/api/health")
def health():
    active = get_active_meta()
    price_count = 0
    if config.PRICE_CACHE.exists():
        try:
            price_count = len(json.loads(config.PRICE_CACHE.read_text(encoding="utf-8")))
        except Exception:
            price_count = 0
    workbook = None
    try:
        workbook = str(ensure_working_workbook())
    except FileNotFoundError:
        workbook = None
    return {
        "ok": True,
        "workbook": workbook,
        "active": active,
        "model": get_active_model(),
        "price_items": price_count,
    }


@app.get("/api/workbook/list")
def api_workbook_list():
    # Do not auto-create bare YYYY-MM.xlsx on empty dir (would duplicate titled creates).
    config.WORKBOOKS_DIR.mkdir(parents=True, exist_ok=True)
    return {
        "ok": True,
        "active": get_active_meta(),
        "items": list_month_workbooks(),
    }


@app.post("/api/workbook/new")
def api_workbook_new(body: NewMonthRequest):
    try:
        path = create_month_workbook(
            body.year,
            body.month,
            activate=body.activate,
            title=body.title,
        )
        meta = get_active_meta() if body.activate else None
        ym = f"{body.year:04d}-{body.month:02d}"
        label = (meta or {}).get("label") or ym
        return {
            "ok": True,
            "path": str(path),
            "name": path.name,
            "year_month": ym,
            "title": (meta or {}).get("title") or "",
            "active": meta,
            "message": f"Создана таблица «{label}» ({path.name})",
        }
    except WorkbookExistsError as exc:
        raise HTTPException(status_code=409, detail=str(exc)) from exc
    except ValueError as exc:
        raise HTTPException(status_code=422, detail=str(exc)) from exc
    except Exception as exc:
        log.exception("workbook/new failed")
        raise HTTPException(status_code=500, detail=_client_error(exc)) from exc


class DeleteWorkbookRequest(BaseModel):
    name: str = Field(..., min_length=1, max_length=180)


@app.post("/api/workbook/delete")
def api_workbook_delete(body: DeleteWorkbookRequest):
    try:
        return delete_month_workbook(body.name)
    except FileNotFoundError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc
    except ValueError as exc:
        raise HTTPException(status_code=422, detail=str(exc)) from exc
    except Exception as exc:
        log.exception("workbook/delete failed")
        raise HTTPException(status_code=500, detail=_client_error(exc)) from exc


@app.post("/api/workbook/activate")
def api_workbook_activate(body: ActivateRequest):
    try:
        if body.name:
            meta = activate_workbook_name(body.name)
        elif body.path:
            path = Path(body.path)
            if not path.is_absolute():
                path = (config.ROOT / path).resolve()
            path = ensure_workbook_path_allowed(path)
            meta = set_active_workbook(path, year_month_from_path(path))
        elif body.year_month:
            meta = activate_year_month(body.year_month)
        else:
            raise HTTPException(400, "Укажите name, path или year_month")
        return {"ok": True, "active": meta}
    except FileNotFoundError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc
    except ValueError as exc:
        raise HTTPException(status_code=422, detail=str(exc)) from exc


@app.post("/api/parse")
def api_parse(body: ParseRequest, request: Request):
    # Rate limit only expensive Ollama path
    if body.use_ai:
        _check_parse_rate(request)
    try:
        if body.use_ai:
            report = parse_report_text(
                body.report_text,
                extra_prompt=body.extra_prompt,
                report_date=body.report_date,
            )
        else:
            report = parse_report_text_rules(
                body.report_text,
                report_date=body.report_date,
            )
        calc = calculate_report(report)
        return {
            "ok": True,
            "report": report,
            "calculation": calc.to_dict(),
            "parse_mode": report.get("parse_mode") or ("ai" if body.use_ai else "rules"),
        }
    except ParseError as exc:
        raise HTTPException(status_code=422, detail=str(exc)) from exc
    except Exception as exc:
        log.exception("parse failed")
        raise HTTPException(status_code=500, detail=_client_error(exc)) from exc


@app.post("/api/parse-file")
async def api_parse_file(
    request: Request,
    file: UploadFile = File(...),
    report_date: str | None = None,
    extra_prompt: str = "",
):
    _check_parse_rate(request)
    data = await file.read()
    if not data:
        raise HTTPException(422, "Пустой файл")
    # Use basename only — ignore path components in client filename
    safe_name = Path(file.filename or "report.txt").name
    text = _extract_upload_text(safe_name, data).strip()
    if not text:
        raise HTTPException(422, "Не удалось извлечь текст из файла")
    try:
        report = parse_report_text(
            text,
            extra_prompt=extra_prompt or "",
            report_date=report_date or None,
        )
        calc = calculate_report(report)
        return {
            "ok": True,
            "report": report,
            "calculation": calc.to_dict(),
            "extracted_text": text,
        }
    except ParseError as exc:
        raise HTTPException(status_code=422, detail=str(exc)) from exc
    except Exception as exc:
        log.exception("parse-file failed")
        raise HTTPException(status_code=500, detail=_client_error(exc)) from exc


@app.post("/api/calculate")
def api_calculate(body: ExcelRequest):
    try:
        report = validate_report(body.report)
        if body.report.get("source_text_hash"):
            report["source_text_hash"] = body.report["source_text_hash"]
        if body.report_date:
            report["report_date"] = body.report_date
        elif body.report.get("report_date"):
            report["report_date"] = body.report["report_date"]
        calc = calculate_report(report)
        return {"ok": True, "calculation": calc.to_dict()}
    except ParseError as exc:
        raise HTTPException(status_code=422, detail=str(exc)) from exc


@app.post("/api/reports/save")
def api_reports_save(body: SaveReportDbRequest):
    try:
        report = validate_report(body.report)
        if body.report.get("source_text_hash"):
            report["source_text_hash"] = body.report["source_text_hash"]
        if body.report_date:
            report["report_date"] = body.report_date
        elif body.report.get("report_date"):
            report["report_date"] = body.report["report_date"]

        calc_dict = body.calculation
        if calc_dict is None:
            calc_dict = calculate_report(report).to_dict()

        result = save_report(
            report,
            calculation=calc_dict,
            source_text=body.source_text,
            site_id=body.site_id,
        )
        return result
    except ParseError as exc:
        raise HTTPException(status_code=422, detail=str(exc)) from exc
    except ValueError as exc:
        raise HTTPException(status_code=422, detail=str(exc)) from exc
    except Exception as exc:
        log.exception("reports/save failed")
        raise HTTPException(status_code=500, detail=_client_error(exc)) from exc


@app.get("/api/reports")
def api_reports_list(limit: int = 50):
    try:
        return {"ok": True, "items": list_reports(limit=limit)}
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc


@app.get("/api/sites")
def api_sites_list():
    try:
        payload = list_sites()
        return {"ok": True, **payload}
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc


@app.post("/api/sites")
def api_sites_create(body: SiteCreateRequest):
    try:
        return create_site(body.name)
    except ValueError as exc:
        status = 409 if "уже есть" in str(exc) else 422
        raise HTTPException(status_code=status, detail=str(exc)) from exc
    except Exception as exc:
        log.exception("sites/create failed")
        raise HTTPException(status_code=500, detail=_client_error(exc)) from exc


@app.delete("/api/sites/{site_id}")
def api_sites_delete(site_id: int):
    try:
        return delete_site(site_id)
    except ValueError as exc:
        status = 404 if "не найден" in str(exc) else 422
        raise HTTPException(status_code=status, detail=str(exc)) from exc
    except Exception as exc:
        log.exception("sites/delete failed")
        raise HTTPException(status_code=500, detail=_client_error(exc)) from exc


@app.get("/api/db/rows")
def api_db_rows(
    site_id: int | None = None,
    unassigned: bool = False,
    date_from: str | None = Query(None, alias="from"),
    date_to: str | None = Query(None, alias="to"),
    fio: str = "",
    limit: int = 1000,
):
    try:
        payload = query_db_rows(
            site_id=site_id,
            unassigned=unassigned,
            date_from=date_from,
            date_to=date_to,
            fio=fio,
            limit=limit,
        )
        return {"ok": True, **payload}
    except ValueError as exc:
        raise HTTPException(status_code=422, detail=str(exc)) from exc
    except Exception as exc:
        log.exception("db/rows failed")
        raise HTTPException(status_code=500, detail=_client_error(exc)) from exc


@app.patch("/api/reports/{report_id}")
def api_reports_update(report_id: int, body: ReportUpdateRequest):
    try:
        return update_report_header(
            report_id,
            report_date=body.report_date,
            site_id=body.site_id,
            site_set=body.site_set,
        )
    except ValueError as exc:
        status = 404 if "не найден" in str(exc) else 422
        raise HTTPException(status_code=status, detail=str(exc)) from exc
    except Exception as exc:
        log.exception("reports/update failed")
        raise HTTPException(status_code=500, detail=_client_error(exc)) from exc


@app.delete("/api/reports/{report_id}")
def api_reports_delete(report_id: int):
    try:
        return delete_report(report_id)
    except ValueError as exc:
        status = 404 if "не найден" in str(exc) else 422
        raise HTTPException(status_code=status, detail=str(exc)) from exc
    except Exception as exc:
        log.exception("reports/delete failed")
        raise HTTPException(status_code=500, detail=_client_error(exc)) from exc


@app.delete("/api/db/jobs/{job_id}")
def api_db_job_delete(job_id: int):
    try:
        return delete_report_job(job_id)
    except ValueError as exc:
        status = 404 if "не найдена" in str(exc) else 422
        raise HTTPException(status_code=status, detail=str(exc)) from exc
    except Exception as exc:
        log.exception("db/job delete failed")
        raise HTTPException(status_code=500, detail=_client_error(exc)) from exc


@app.patch("/api/db/jobs/{job_id}")
def api_db_job_update(job_id: int, body: JobUpdateRequest):
    try:
        return update_report_job(
            job_id,
            worker_name=body.worker_name,
            task_name=body.task_name,
            volume=body.volume,
            unit=body.unit,
            unit_price=body.unit_price,
        )
    except ValueError as exc:
        status = 404 if "не найдена" in str(exc) else 422
        raise HTTPException(status_code=status, detail=str(exc)) from exc
    except Exception as exc:
        log.exception("db/job update failed")
        raise HTTPException(status_code=500, detail=_client_error(exc)) from exc


@app.get("/api/reports/{report_id}")
def api_reports_get(report_id: int):
    try:
        from core.report_db import get_report_details

        details = get_report_details(report_id)
        if not details:
            raise HTTPException(404, f"Отчёт id={report_id} не найден")
        return {"ok": True, **details}
    except HTTPException:
        raise
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc)) from exc


@app.post("/api/excel")
def api_excel(body: ExcelRequest):
    try:
        report = validate_report(body.report)
        if body.report.get("source_text_hash"):
            report["source_text_hash"] = body.report["source_text_hash"]
        if body.report_date:
            report["report_date"] = body.report_date
        elif body.report.get("report_date"):
            report["report_date"] = body.report["report_date"]
        calc = calculate_report(report)
        result = append_calc_to_workbook(calc, skip_duplicates=body.skip_duplicates)
        return {"ok": result.get("ok", False), **result, "calculation": calc.to_dict()}
    except ParseError as exc:
        raise HTTPException(status_code=422, detail=str(exc)) from exc
    except Exception as exc:
        log.exception("excel write failed")
        raise HTTPException(status_code=500, detail=_client_error(exc)) from exc


def _download_workbook_path(name: str | None) -> Path:
    """Active book, or the exact file named in the request. Never a different month book."""
    try:
        if name and name.strip():
            path = resolve_workbook_name(name)
        else:
            path = ensure_working_workbook()
        return ensure_workbook_path_allowed(Path(path), require_month_name=False)
    except FileNotFoundError as exc:
        raise HTTPException(404, str(exc)) from exc
    except ValueError as exc:
        raise HTTPException(422, str(exc)) from exc


def _excel_file_response(path: Path) -> FileResponse:
    return FileResponse(
        path,
        filename=path.name,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Cache-Control": "no-store"},
    )


@app.get("/api/download-excel")
def download_excel(name: str | None = Query(None, description="Имя файла в data/workbooks")):
    return _excel_file_response(_download_workbook_path(name))


def _parse_iso_date(value: str, field: str) -> date:
    try:
        return date.fromisoformat(value[:10])
    except ValueError as exc:
        raise HTTPException(422, f"Некорректная дата «{field}»: ожидается ГГГГ-ММ-ДД") from exc


@app.get("/api/download-excel-period")
def download_excel_period(
    background_tasks: BackgroundTasks,
    date_from: str = Query(..., alias="from", description="YYYY-MM-DD"),
    date_to: str = Query(..., alias="to", description="YYYY-MM-DD"),
    name: str | None = Query(None, description="Имя файла в data/workbooks"),
):
    """
    Download the named (or active) workbook sliced to day sheets in [from, to].
    Sheets «Данные», «Расчет», «Шаблон» are omitted.
    """
    path = _download_workbook_path(name)

    d_from = _parse_iso_date(date_from, "from")
    d_to = _parse_iso_date(date_to, "to")
    try:
        export_path = export_workbook_period(path, d_from, d_to)
    except ValueError as exc:
        raise HTTPException(422, str(exc)) from exc
    except FileNotFoundError as exc:
        raise HTTPException(404, str(exc)) from exc
    except Exception as exc:
        log.exception("period export failed")
        raise HTTPException(500, _client_error(exc)) from exc

    def _cleanup(p: Path) -> None:
        try:
            p.unlink(missing_ok=True)
        except OSError:
            pass

    background_tasks.add_task(_cleanup, export_path)
    return _excel_file_response(export_path)


@app.post("/api/db/export-excel")
def api_db_export_excel(body: DbExportRequest, background_tasks: BackgroundTasks):
    """Download selected database reports as day sheets, same layout as a period file."""
    try:
        reports = load_reports_for_excel(body.report_ids)
        export_path = export_db_reports_excel(reports)
    except ValueError as exc:
        raise HTTPException(status_code=422, detail=str(exc)) from exc
    except FileNotFoundError as exc:
        raise HTTPException(status_code=404, detail=str(exc)) from exc
    except Exception as exc:
        log.exception("db excel export failed")
        raise HTTPException(status_code=500, detail=_client_error(exc)) from exc

    dates = sorted(str(item["report_date"])[:10] for item in reports)
    if dates[0] == dates[-1]:
        download_name = f"otchety_{dates[0]}.xlsx"
    else:
        download_name = f"otchety_{dates[0]}_{dates[-1]}.xlsx"

    def _cleanup(p: Path) -> None:
        try:
            p.unlink(missing_ok=True)
        except OSError:
            pass

    background_tasks.add_task(_cleanup, export_path)
    return FileResponse(
        export_path,
        filename=download_name,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Cache-Control": "no-store"},
    )


@app.get("/api/price")
def api_price_get():
    try:
        pl = PriceList.from_cache()
        return {"ok": True, "items": pl.to_cache_list()}
    except FileNotFoundError as exc:
        raise HTTPException(404, str(exc)) from exc
    except Exception as exc:
        raise HTTPException(500, str(exc)) from exc


@app.put("/api/price")
def api_price_put(body: PriceSaveRequest):
    try:
        items = save_price_items(body.items)
        return {"ok": True, "items": items, "count": len(items)}
    except ValueError as exc:
        raise HTTPException(422, str(exc)) from exc
    except Exception as exc:
        log.exception("price put failed")
        raise HTTPException(status_code=500, detail=_client_error(exc)) from exc


@app.get("/api/aliases")
def api_aliases_get():
    try:
        doc = load_aliases_document()
        return {"ok": True, **doc}
    except Exception as exc:
        raise HTTPException(500, str(exc)) from exc


@app.put("/api/aliases")
def api_aliases_put(body: AliasesSaveRequest):
    try:
        payload: dict[str, Any] = {"aliases": body.aliases}
        existing = load_aliases_document()
        if "_readme" in existing and body.readme is None:
            payload["_readme"] = existing["_readme"]
        if body.readme is not None:
            payload["_readme"] = body.readme
        saved = save_aliases_document(payload)
        return {"ok": True, **saved}
    except ValueError as exc:
        raise HTTPException(422, str(exc)) from exc
    except Exception as exc:
        log.exception("aliases put failed")
        raise HTTPException(status_code=500, detail=_client_error(exc)) from exc


@app.post("/api/aliases/link")
def api_aliases_link(body: AliasLinkRequest):
    try:
        saved = link_synonym_to_official(body.synonym, body.official)
        return {"ok": True, **saved}
    except ValueError as exc:
        raise HTTPException(422, str(exc)) from exc
    except Exception as exc:
        log.exception("aliases link failed")
        raise HTTPException(status_code=500, detail=_client_error(exc)) from exc


@app.get("/api/employees")
def api_employees_get():
    path = config.EMPLOYEES_CACHE
    if not path.exists():
        return {"ok": True, "employees": []}
    raw = json.loads(path.read_text(encoding="utf-8"))
    if isinstance(raw, list):
        employees = [str(x) for x in raw]
    elif isinstance(raw, dict) and isinstance(raw.get("employees"), list):
        employees = [str(x) for x in raw["employees"]]
    else:
        employees = []
    return {"ok": True, "employees": employees}


@app.put("/api/employees")
def api_employees_put(body: EmployeesSaveRequest):
    employees = [str(x).strip() for x in body.employees if str(x).strip()]
    config.EMPLOYEES_CACHE.write_text(
        json.dumps(employees, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    return {"ok": True, "employees": employees, "count": len(employees)}


@app.get("/api/model")
def api_model_get():
    try:
        return model_settings_payload()
    except Exception as exc:
        raise HTTPException(500, str(exc)) from exc


@app.put("/api/model")
def api_model_put(body: ModelSaveRequest):
    try:
        saved = set_active_model(body.model)
        payload = model_settings_payload()
        payload["message"] = f"Активная модель: {saved['model']}"
        return payload
    except ValueError as exc:
        raise HTTPException(422, str(exc)) from exc
    except Exception as exc:
        log.exception("model put failed")
        raise HTTPException(status_code=500, detail=_client_error(exc)) from exc


@app.get("/api/journal")
def api_journal(kind: str = "", limit: int = 300):
    try:
        return {"ok": True, "entries": list_entries(kind=kind, limit=limit)}
    except Exception as exc:
        log.exception("journal failed")
        raise HTTPException(status_code=500, detail=_client_error(exc)) from exc


@app.get("/api/excel-log")
def api_excel_log():
    try:
        ensure_working_workbook()
        return {"ok": True, **get_written_log()}
    except FileNotFoundError:
        return {"ok": True, "workbook": None, "entries": [], "message": "Нет активной таблицы"}
    except Exception as exc:
        log.exception("excel-log failed")
        raise HTTPException(status_code=500, detail=_client_error(exc)) from exc


@app.get("/api/security-status")
def api_security_status():
    """Non-secret status: bind host, rate limit, extra_prompt (auth — на прокси/сервере)."""
    return {
        "ok": True,
        "auth": "external",
        "bind_host": getattr(config, "UVICORN_HOST", "127.0.0.1"),
        "allow_extra_prompt": bool(getattr(config, "ALLOW_EXTRA_PROMPT", True)),
        "parse_rate_limit": getattr(config, "PARSE_RATE_LIMIT", 8),
        "parse_rate_window_sec": getattr(config, "PARSE_RATE_WINDOW_SEC", 60),
    }


def main():
    import uvicorn

    host = str(getattr(config, "UVICORN_HOST", "127.0.0.1") or "127.0.0.1")
    port = int(getattr(config, "UVICORN_PORT", 8000) or 8000)
    uvicorn.run("web.main:app", host=host, port=port, reload=False)


if __name__ == "__main__":
    main()
