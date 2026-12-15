# -*- coding: utf-8 -*-
"""Parse free-text reports via Ollama into workers[] JSON."""
from __future__ import annotations

import hashlib
import json
import re
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Any

import requests

from core import config
from core.prompt import build_system_prompt
from core.security import safe_worker_label, sanitize_extra_prompt

REQUIRED_JOB_KEYS = {"raw_task_name", "job_description", "service_type", "volume", "unit"}

# Units used as work volume (NOT «мм», «кг» — those are specs inside the name)
_UNIT_TOKEN = (
    r"(?:шт\.?|компл\.?|уп\.?|км|метр(?:а|ов)?|м(?![мa-zа-яё])|час(?:а|ов)?|ч(?![а-яa-zё]))"
)
# «16.03.26», «8.07», «10 . 07. 2026 год» — месяц всегда двумя цифрами, чтобы не съесть «1.5 м».
_DATE_TOKEN_RE = re.compile(
    r"\d{1,2}\s*\.\s*\d{2}(?:\s*\.\s*(?:\d{2}|\d{4}))?(?:\s*г(?:од)?)?\.?",
    flags=re.IGNORECASE,
)
_LEADING_DATE_RE = re.compile(rf"^\s*(?:{_DATE_TOKEN_RE.pattern}\s*)+", flags=re.IGNORECASE)
_NUM = r"(\d+(?:[.,]\d+)?)"

# «работа — 19 шт» / «работа-19шт.»  (НЕ диапазоны вроде «1-7», «8-15»)
_VOLUME_IN_NAME_RE = re.compile(
    rf"(?<!\d)[\s]*[-–—:]\s*{_NUM}\s*({_UNIT_TOKEN})?\s*\.?$",
    flags=re.IGNORECASE,
)
# «работа 30 м» / «работа (2 шт)»
_VOLUME_TRAILING_RE = re.compile(
    rf"[\s(]+{_NUM}\s*({_UNIT_TOKEN})\s*\)?\s*\.?$",
    flags=re.IGNORECASE,
)
# «каждые 0,4 м», «через 0,4 м» — шаг крепления в названии, не объём работы.
_INTERVAL_BEFORE_QTY_RE = re.compile(
    r"(?:кажды[ейю]|через|шаг(?:ом)?)\s*$",
    flags=re.IGNORECASE,
)


def _is_fastening_interval(name_before_qty: str) -> bool:
    return bool(_INTERVAL_BEFORE_QTY_RE.search((name_before_qty or "").strip()))


# «15 м жгутование…»
_VOLUME_LEADING_UNIT_RE = re.compile(
    rf"^\s*{_NUM}\s*({_UNIT_TOKEN})\b\s+(.+)$",
    flags=re.IGNORECASE,
)
# «3 выкладки…», «19 сварок 1-7»
_VOLUME_LEADING_COUNT_RE = re.compile(
    rf"^\s*(\d+)\s+([A-Za-zА-Яа-яЁё].+)$",
    flags=re.IGNORECASE,
)

# Non-job lines: request headers, addresses, apartment markers
_SKIP_QTY_LINE_RE = re.compile(
    r"(?:"
    r"^\d+\s+заявк"
    r"|^\s*заявк"
    r"|\bснт\b"
    r"|\bул\.?\b"
    r"|\bд\.?\s*\d"
    r"|\d+\s*бр\.?\s*$"
    r"|^\s*ремонт\s*$"
    r"|^\s*подключен\w*\s+чс\s*$"
    r")",
    flags=re.IGNORECASE,
)


@dataclass(frozen=True)
class QtyParseResult:
    """Where the quantity sits relative to the work name."""

    position: str  # "prefix" | "suffix" | "none"
    volume: float | int | None
    unit: str | None
    task_name: str
    original: str
    skipped_reason: str | None = None


def _to_number(num_s: str) -> float | int:
    s = (num_s or "").replace(",", ".").strip()
    return float(s) if "." in s else int(s)


def _norm_unit(unit: str | None) -> str | None:
    if not unit:
        return None
    u = unit.rstrip(".").lower().replace("ё", "е")
    if u.startswith("час") or u == "ч":
        return "ч"
    if u.startswith("компл"):
        return "компл"
    if u.startswith("уп"):
        return "уп"
    if u.startswith("шт"):
        return "шт"
    if u == "км":
        return "км"
    if u.startswith("метр") or u == "м":
        return "м"
    return u


def _has_explicit_job_volume(text: str) -> bool:
    """True if line has a clear work volume (… 7 шт / 15 м … / — 2 шт)."""
    t = (text or "").strip()
    if not t:
        return False
    if _VOLUME_LEADING_UNIT_RE.match(t):
        return True
    if _VOLUME_TRAILING_RE.search(t) or _VOLUME_IN_NAME_RE.search(t):
        return True
    return False


def _is_skip_qty_line(text: str) -> str | None:
    t = (text or "").strip()
    if not t:
        return "empty"
    if _SKIP_QTY_LINE_RE.search(t):
        # Адрес или «заявки» без объёма — не работа. Строка с явным объёмом
        # («… 27 метров», «Заявки по неисправности интернета 7 шт») остаётся работой.
        if _has_explicit_job_volume(t):
            if re.match(r"^(?:\d+\s+)?заявк", t, flags=re.IGNORECASE):
                if not re.search(
                    rf"{_NUM}\s*{_UNIT_TOKEN}\s*\.?$", t, flags=re.IGNORECASE
                ) and not _VOLUME_IN_NAME_RE.search(t):
                    return "header_or_address"
            return None
        return "header_or_address"
    # Pure people header: only known surnames / commas / «и»
    surnames = {s for s, _ in _employee_surnames()}
    if surnames:
        tokens = re.findall(r"[A-Za-zА-Яа-яЁё]+", t.lower().replace("ё", "е"))
        if tokens and all(tok in surnames or tok == "и" for tok in tokens):
            return "brigade_header"
    return None


def analyze_line_quantity(line: str) -> QtyParseResult:
    """
    Detect whether volume stands before or after the work name.

    Patterns:
      prefix + unit:  «15 м жгутование запаса кабеля»
      prefix count:   «3 выкладки запаса кабеля», «19 сварок 1-7»
      suffix + unit:  «Перекидка кабеля между зданиями 30 м»
      suffix dash:    «отключение—19 шт»

    Specs inside the name stay in task_name (1-7, 24/500 мм, 0.3 кг).
    """
    original = (line or "").strip()
    skip = _is_skip_qty_line(original)
    if skip:
        return QtyParseResult("none", None, None, original, original, skipped_reason=skip)

    text = original

    m = _VOLUME_LEADING_UNIT_RE.match(text)
    if m:
        return QtyParseResult(
            position="prefix",
            volume=_to_number(m.group(1)),
            unit=_norm_unit(m.group(2)),
            task_name=m.group(3).strip(" -–—:"),
            original=original,
        )

    m = _VOLUME_LEADING_COUNT_RE.match(text)
    if m:
        # Reject date-like «1.07.26 …» (leading pattern only allows integer,
        # but still skip if rest starts with a dotted date fragment already consumed)
        rest = m.group(2).strip()
        # «1 заявка…» already skipped; avoid address «49 бр» style without letters enough
        if re.match(r"^\d+[./]", original):
            return QtyParseResult("none", None, None, original, original, skipped_reason="date_like")
        return QtyParseResult(
            position="prefix",
            volume=_to_number(m.group(1)),
            unit="шт",
            task_name=rest,
            original=original,
        )

    for pattern in (_VOLUME_IN_NAME_RE, _VOLUME_TRAILING_RE):
        m = pattern.search(text)
        if not m:
            continue
        name = text[: m.start()].rstrip(" -–—:(").strip()
        if not name or _is_fastening_interval(name):
            continue
        unit = _norm_unit(m.group(2) if m.lastindex and m.lastindex >= 2 else None)
        return QtyParseResult(
            position="suffix",
            volume=_to_number(m.group(1)),
            unit=unit or "шт",
            task_name=name,
            original=original,
        )

    return QtyParseResult("none", None, None, original, original)


def format_qty_canonical(parsed: QtyParseResult) -> str:
    """Rewrite line as «название — N ед» so the model always sees qty after the name."""
    if parsed.position == "none" or parsed.volume is None:
        return parsed.original
    unit = parsed.unit or "шт"
    return f"{parsed.task_name} — {parsed.volume} {unit}"


def _split_glued_report_text(text: str) -> str:
    """Turn a Word-style one-line report into one job per line."""
    t = (text or "").replace("\u00a0", " ")
    t = t.replace("–", "—").replace("−", "—")
    t = re.sub(r"(?<=[а-яё])(?=[А-ЯЁ])", "\n", t)
    t = re.sub(
        r"(?<=\d)\s*(шт\.?|час(?:а|ов)?|ч|м)(?=[А-Яа-яЁёA-Za-z])",
        lambda match: match.group(1) + "\n",
        t,
        flags=re.IGNORECASE,
    )
    return t


def collect_qty_hints(source_text: str) -> list[QtyParseResult]:
    hints: list[QtyParseResult] = []
    for line in _split_glued_report_text(source_text).splitlines():
        parsed = analyze_line_quantity(line)
        if parsed.position != "none" and parsed.volume is not None and parsed.task_name:
            hints.append(parsed)
    return hints


def _name_similarity(a: str, b: str) -> float:
    def norm(value: str) -> str:
        text = (value or "").lower().replace("ё", "е")
        text = re.sub(r"[«»\"']", "", text)
        text = re.sub(r"\s+", " ", text).strip()
        return text

    na, nb = norm(a), norm(b)
    if not na or not nb:
        return 0.0
    if na == nb:
        return 1.0
    if na in nb or nb in na:
        shorter, longer = (na, nb) if len(na) <= len(nb) else (nb, na)
        return 0.8 + 0.2 * (len(shorter) / max(len(longer), 1))
    ta = set(re.findall(r"[a-zа-я0-9]{3,}", na, flags=re.IGNORECASE))
    tb = set(re.findall(r"[a-zа-я0-9]{3,}", nb, flags=re.IGNORECASE))
    if not ta or not tb:
        return 0.0
    return len(ta & tb) / len(ta | tb)


def reconcile_volumes_from_source(
    report: dict[str, Any],
    source_text: str,
) -> dict[str, Any]:
    """
    After the model returns JSON, re-check volumes against source lines.

    Uses qty-position analysis of the original report; strong name matches
    overwrite volume/unit (and clean the task name).
    """
    hints = collect_qty_hints(source_text)
    if not hints:
        return report

    used: set[int] = set()
    for worker in report.get("workers") or []:
        jobs = worker.get("performed_jobs") or []
        for job in jobs:
            if not isinstance(job, dict):
                continue
            raw = str(job.get("raw_task_name") or "")
            desc = str(job.get("job_description") or "")
            best_i = -1
            best_score = 0.0
            for i, hint in enumerate(hints):
                if i in used:
                    continue
                score = max(
                    _name_similarity(raw, hint.task_name),
                    _name_similarity(desc, hint.task_name),
                    _name_similarity(raw, hint.original),
                )
                if score > best_score:
                    best_score = score
                    best_i = i
            if best_i < 0 or best_score < 0.55:
                continue
            hint = hints[best_i]
            used.add(best_i)
            job["volume"] = hint.volume
            if hint.unit:
                job["unit"] = hint.unit
            # Prefer cleaned name without embedded qty
            if hint.task_name:
                job["raw_task_name"] = hint.task_name
                job["job_description"] = hint.task_name
    return report


class ParseError(Exception):
    """Raised when the model response cannot be turned into a valid report."""


def source_text_hash(text: str) -> str:
    return hashlib.sha256(text.strip().encode("utf-8")).hexdigest()[:16]


def _employee_surnames() -> list[tuple[str, str]]:
    """Return [(surname_lower, full_name), ...] longest surnames first."""
    if not config.EMPLOYEES_CACHE.exists():
        return []
    data = json.loads(config.EMPLOYEES_CACHE.read_text(encoding="utf-8"))
    pairs: list[tuple[str, str]] = []
    for item in data:
        full = item["name"] if isinstance(item, dict) else str(item)
        surname = full.split()[0].lower().replace("ё", "е")
        if surname:
            pairs.append((surname, full))
    pairs.sort(key=lambda x: len(x[0]), reverse=True)
    return pairs


def _norm_person_key(value: str) -> str:
    text = (value or "").lower().replace("ё", "е")
    text = re.sub(r"[.\s]+", " ", text).strip()
    return text


def resolve_employee_name(raw: str) -> str:
    """
    Expand surname-only (or short) names to штатный ФИО с инициалами.

    Unique surname «Карандак» → «Карандак В.Е.».
    Ambiguous surname (Бирюков, Жмыхов, …) left unchanged unless initials match.
    """
    name = (raw or "").strip()
    if not name:
        return name

    employees = _employee_surnames()
    if not employees:
        return name

    # Already an exact штатный ФИО
    key = _norm_person_key(name)
    for _, full in employees:
        if _norm_person_key(full) == key:
            return full

    parts = name.split()
    surname = parts[0].lower().replace("ё", "е")
    candidates: list[str] = []
    seen_full: set[str] = set()
    for sur, full in employees:
        if sur != surname:
            continue
        person_key = _norm_person_key(full)
        if person_key in seen_full:
            continue
        seen_full.add(person_key)
        candidates.append(full)
    if not candidates:
        return name
    if len(candidates) == 1:
        return candidates[0]

    # Several people with same surname — match by given initials if present
    if len(parts) >= 2:
        initials = _norm_person_key(" ".join(parts[1:]))
        # «В.Е.» / «В Е» / «ВЕ»
        compact = initials.replace(" ", "").replace(".", "")
        matched = []
        for full in candidates:
            rest = _norm_person_key(" ".join(full.split()[1:]))
            rest_compact = rest.replace(" ", "").replace(".", "")
            if initials and (initials in rest or rest.startswith(initials) or compact == rest_compact[: len(compact)]):
                matched.append(full)
        if len(matched) == 1:
            return matched[0]

    return name


def resolve_members(members: list[str]) -> list[str]:
    """Resolve each member and drop empty duplicates (keep order)."""
    out: list[str] = []
    seen: set[str] = set()
    for m in members:
        resolved = resolve_employee_name(str(m).strip())
        if not resolved:
            continue
        key = _norm_person_key(resolved)
        if key in seen:
            continue
        seen.add(key)
        out.append(resolved)
    return out


def preprocess_report_text(text: str) -> str:
    """Normalize messy report text before sending to the model.

    - Keep line breaks (multi-block reports).
    - Insert commas between brigade surnames on the first line(s).
    - Split jobs glued to the previous unit or surname («7штОбмер», «15мМонтаж»).
    - Rewrite qty-before/qty-after lines to canonical «название — N ед».
    """
    t = _split_glued_report_text(text)

    lines = t.splitlines()
    surnames = {s for s, _ in _employee_surnames()}

    def _fix_brigade_commas(line: str) -> str:
        if not surnames:
            return line
        words = line.split()
        head_count = 0
        i = 0
        while i < len(words):
            token = re.sub(r"[^А-Яа-яЁёA-Za-z]", "", words[i]).lower().replace("ё", "е")
            if token in surnames:
                head_count += 1
                i += 1
                continue
            if token == "и" and head_count >= 1:
                i += 1
                continue
            break
        if head_count < 2:
            return line
        rebuilt: list[str] = []
        seen = 0
        for j, w in enumerate(words):
            token = re.sub(r"[^А-Яа-яЁёA-Za-z]", "", w).lower().replace("ё", "е")
            if j < i and token in surnames:
                seen += 1
                clean = re.sub(r"[,;]+$", "", w)
                rebuilt.append(clean + ("," if seen < head_count else ""))
                continue
            if j < i and token == "и":
                continue
            rebuilt.append(w)
        return " ".join(rebuilt)

    out: list[str] = []
    for idx, line in enumerate(lines):
        line = line.strip()
        if not line:
            out.append("")
            continue
        if idx < 3:
            line = _fix_brigade_commas(line)
        line = _LEADING_DATE_RE.sub("", line).strip(" ,.;")
        if not line:
            continue
        parsed = analyze_line_quantity(line)
        out.append(format_qty_canonical(parsed))
    # Collapse runs of blank lines but keep structure
    text_out = "\n".join(out)
    text_out = re.sub(r"\n{3,}", "\n\n", text_out)
    return text_out.strip()


def strip_volume_from_task_fields(
    raw_task_name: str,
    job_description: str,
    volume: float | int,
    unit: str,
) -> tuple[str, str, float | int, str]:
    """Remove qty from names (prefix/suffix); recover volume if only present in the name."""

    def _clean(name: str) -> tuple[str, float | None, str | None]:
        text = (name or "").strip()
        parsed = analyze_line_quantity(text)
        if parsed.position != "none" and parsed.volume is not None:
            cleaned = parsed.task_name
            cleaned = re.sub(
                r"\s*\(не найдено[^)]*\)\s*$", "", cleaned, flags=re.IGNORECASE
            ).strip()
            return cleaned, parsed.volume, parsed.unit

        # Fallback: trailing patterns on strings that were skipped as headers
        found_vol: float | None = None
        found_unit: str | None = None
        for pattern in (_VOLUME_IN_NAME_RE, _VOLUME_TRAILING_RE):
            m = pattern.search(text)
            if not m:
                continue
            head = text[: m.start()].rstrip(" -–—:(").strip()
            if not head or _is_fastening_interval(head):
                continue
            found_vol = _to_number(m.group(1))
            if m.lastindex and m.lastindex >= 2 and m.group(2):
                found_unit = _norm_unit(m.group(2))
            text = head
            break
        text = re.sub(r"\s*\(не найдено[^)]*\)\s*$", "", text, flags=re.IGNORECASE).strip()
        return text, found_vol, found_unit

    raw_clean, vol_raw, unit_raw = _clean(raw_task_name)
    desc_clean, vol_desc, unit_desc = _clean(job_description)
    found_vol = vol_raw if vol_raw is not None else vol_desc
    found_unit = unit_raw or unit_desc
    out_vol = volume
    out_unit = (unit or "шт").strip() or "шт"
    if found_vol is not None and (volume in (None, "", 0) or volume == found_vol):
        out_vol = found_vol
    elif found_vol is not None and volume in (0, 1) and found_vol > 1:
        # Model put real qty only in the name (e.g. name «…-19 шт», volume 1)
        out_vol = found_vol
    elif found_vol is not None and found_vol != volume and found_vol > 0:
        # Prefer quantity extracted from the name when it disagrees with a weak model value
        out_vol = found_vol
    if found_unit:
        if out_unit in {"", "-"} or (
            found_unit != out_unit and found_vol is not None and found_vol == out_vol
        ):
            out_unit = found_unit
    if not desc_clean:
        desc_clean = raw_clean
    return raw_clean or raw_task_name, desc_clean or job_description, out_vol, out_unit


def _is_initial_word(word: str) -> bool:
    """One letter of «С.П.» / «А». Not a surname and not a job word."""
    return len(word) == 1 and word.isalpha()


def _staff_for_surname(surname_word: str, initials: list[str]) -> str | None:
    """Pick a штатный ФИО. Initials separate «Жмыхов С.П.» from «Жмыхов А.П.»."""
    if initials:
        resolved = resolve_employee_name(f"{surname_word} {' '.join(initials)}")
        known = {_norm_person_key(full) for _, full in _employee_surnames()}
        if _norm_person_key(resolved) in known:
            return resolved
    surname = surname_word.lower().replace("ё", "е")
    for sur, full in _employee_surnames():
        if sur == surname:
            return full
    return None


def detect_brigade_from_text(text: str) -> list[str]:
    """Surnames of known employees at the start of the report (brigade header)."""
    surnames = _employee_surnames()
    if not surnames:
        return []
    # Dates are digits («16.03.26 Карандак…»). Cutting the head on the first
    # digit used to drop the surnames that follow the date.
    head_zone = _DATE_TOKEN_RE.sub(" ", (text or "")[:500])
    head_zone = re.sub(r"(?<=[а-яё])(?=[А-ЯЁ])", " ", head_zone)
    head = re.split(
        r"заявк|настрой|монтаж|проклад|подключ|сварк|ремонт|обжим|демонтаж|выклад",
        head_zone,
        maxsplit=1,
        flags=re.IGNORECASE,
    )[0]
    words = re.findall(r"[А-Яа-яЁёA-Za-z]+", head)
    surname_keys = {surname for surname, _full in surnames}
    found: list[str] = []
    seen: set[str] = set()
    index = 0
    while index < len(words):
        word = words[index]
        key = word.lower().replace("ё", "е")
        if key in surname_keys:
            initials: list[str] = []
            nxt = index + 1
            while nxt < len(words) and _is_initial_word(words[nxt]) and len(initials) < 3:
                initials.append(words[nxt])
                nxt += 1
            person = _staff_for_surname(word, initials)
            if person and person not in seen:
                found.append(person)
                seen.add(person)
            index = nxt
            continue
        if _is_initial_word(word) or key in {"и", "с", "по", "на", "в"}:
            index += 1
            continue
        if found:
            break
        index += 1
    return found


def expand_brigade_workers(report: dict[str, Any], source_text: str) -> dict[str, Any]:
    """Normalize brigade JSON: one workers[] entry with members[], shared jobs once."""
    return normalize_brigade_workers(report, source_text)


def _jobs_fingerprint(jobs: list[dict[str, Any]]) -> tuple:
    rows = []
    for j in jobs:
        rows.append(
            (
                str(j.get("raw_task_name") or "").strip().lower(),
                str(j.get("volume") or ""),
                str(j.get("unit") or "").strip().lower(),
            )
        )
    return tuple(rows)


def _member_list(worker: dict[str, Any]) -> list[str]:
    members = worker.get("members")
    if isinstance(members, list) and members:
        out = [str(m).strip() for m in members if str(m).strip()]
        if out:
            return out
    name = (worker.get("raw_worker_name") or "").strip()
    if not name:
        return []
    # «А, Б» or «А и Б»
    parts = re.split(r"\s*,\s*|\s+и\s+", name)
    parts = [p.strip() for p in parts if p.strip()]
    return parts or [name]


def normalize_brigade_workers(report: dict[str, Any], source_text: str) -> dict[str, Any]:
    """
    Ensure brigade = one workers[] item with members[].

    - Merge several workers that share identical performed_jobs into one brigade.
    - If source text starts with 2+ known surnames and JSON has one person — fill members.
    """
    workers = list(report.get("workers") or [])
    if not workers:
        return report

    # 1) Merge groups with identical job lists
    groups: dict[tuple, list[dict[str, Any]]] = {}
    order: list[tuple] = []
    for w in workers:
        key = _jobs_fingerprint(w.get("performed_jobs") or [])
        if key not in groups:
            groups[key] = []
            order.append(key)
        groups[key].append(w)

    merged: list[dict[str, Any]] = []
    for key in order:
        group = groups[key]
        members: list[str] = []
        seen: set[str] = set()
        for w in group:
            for m in resolve_members(_member_list(w)):
                if m not in seen:
                    members.append(m)
                    seen.add(m)
        jobs = [dict(j) for j in (group[0].get("performed_jobs") or [])]
        merged.append(
            {
                "raw_worker_name": ", ".join(members),
                "members": members,
                "performed_jobs": jobs,
            }
        )

    # 2) Enrich single-member brigade from source header surnames
    brigade = detect_brigade_from_text(source_text)
    if len(brigade) >= 2 and len(merged) == 1 and len(merged[0]["members"]) < len(brigade):
        existing = {_norm_person_key(m) for m in merged[0]["members"]}
        for full in brigade:
            key = _norm_person_key(full)
            sur = full.split()[0].lower().replace("ё", "е")
            if key not in existing and not any(
                _norm_person_key(m).startswith(sur) for m in merged[0]["members"]
            ):
                merged[0]["members"].append(full)
        merged[0]["members"] = resolve_members(merged[0]["members"])
        merged[0]["raw_worker_name"] = ", ".join(merged[0]["members"])

    # 3) Address/place lines mistaken for workers → fold jobs into previous brigade
    folded: list[dict[str, Any]] = []
    for w in merged:
        label = str(w.get("raw_worker_name") or "")
        members = w.get("members") or []
        looks_place = bool(
            _is_skip_qty_line(label)
            or any(_is_skip_qty_line(str(m)) for m in members)
            or re.search(r"\d", label)
        )
        # Known employee surnames only → keep; pure place/address → fold
        if looks_place and folded:
            prev = folded[-1]
            prev["performed_jobs"] = list(prev.get("performed_jobs") or []) + list(
                w.get("performed_jobs") or []
            )
            continue
        if looks_place and not folded:
            # No previous worker — keep jobs under first source brigade if known
            if brigade:
                w = {
                    "raw_worker_name": ", ".join(brigade),
                    "members": list(brigade),
                    "performed_jobs": list(w.get("performed_jobs") or []),
                }
        folded.append(w)

    report["workers"] = folded
    return report


def clean_json_text(raw: str) -> str:
    text = raw.strip()
    text = re.sub(r"^```(?:json)?\s*", "", text, flags=re.IGNORECASE)
    text = re.sub(r"\s*```$", "", text)
    # Prefer object that contains "workers"
    workers_match = re.search(
        r"\{[^{}]*\"workers\"\s*:\s*\[.*?\]\s*(?:,\s*\"[^\"]+\"\s*:\s*.+?)?\s*\}",
        text,
        flags=re.DOTALL,
    )
    if workers_match:
        candidate = workers_match.group(0)
        # Expand to outermost braces around workers if nested
        start = text.find("{")
        end = text.rfind("}")
        if start >= 0 and end > start:
            return text[start : end + 1].strip()
        return candidate.strip()
    start = text.find("{")
    end = text.rfind("}")
    if start >= 0 and end > start:
        text = text[start : end + 1]
    return text.strip()


def _normalize_legacy(parsed: dict[str, Any]) -> dict[str, Any]:
    """Convert old single-worker schema to workers[]."""
    if "workers" in parsed:
        return parsed
    name = parsed.get("raw_worker_name")
    jobs = parsed.get("performed_jobs")
    if name and isinstance(jobs, list):
        return {
            "report_date": parsed.get("report_date"),
            "workers": [{"raw_worker_name": name, "performed_jobs": jobs}],
        }
    return parsed


def validate_report(parsed: dict[str, Any]) -> dict[str, Any]:
    parsed = _normalize_legacy(parsed)
    workers = parsed.get("workers")
    if not isinstance(workers, list) or not workers:
        raise ParseError("JSON без непустого массива workers")

    clean_workers: list[dict[str, Any]] = []
    for w in workers:
        if not isinstance(w, dict):
            raise ParseError("Элемент workers не объект")
        members = resolve_members(_member_list(w))
        if not members:
            raise ParseError("Пустые members / raw_worker_name")
        name = ", ".join(members)
        label = safe_worker_label(name, members)
        jobs = w.get("performed_jobs")
        if not isinstance(jobs, list) or not jobs:
            raise ParseError(f"У {label} нет performed_jobs")
        #(Правка в коде Новиков С.С 29.07)
        clean_jobs = []
        for j in jobs:
            if not isinstance(j, dict):
                raise ParseError(f"Работа у {label} не объект")
            if not REQUIRED_JOB_KEYS.issubset(j.keys()):
                raise ParseError(f"У {label} неполная структура работы")
            vol = j["volume"]

            # (правка Новиков С.С. 29.07.2026) защита от None и пустых значений от модели
            if vol in (None, "", []):
                # если модель не поставила объём, считаем 0 — работа будет без денег
                # (альтернатива: 1, если по бизнес-логике "1 шт" по умолчанию)
                vol = 0

            if isinstance(vol, str):
                raw_vol = vol
                vol = vol.replace(",", ".").strip()
                try:
                    vol = float(vol) if "." in vol else int(vol)
                except ValueError:
                    # пробуем вытащить первое число из строки, например "4 шт"
                    m = re.search(r"(\d+(?:[.,]\d+)?)", raw_vol)
                    if m:
                        num_s = m.group(1).replace(",", ".")
                        vol = float(num_s) if "." in num_s else int(num_s)
                    else:
                        raise ParseError(f"Некорректный volume у {label}")
            if not isinstance(vol, (int, float)):
                raise ParseError(f"volume должен быть числом у {label}")
            raw_name, job_desc, vol, unit = strip_volume_from_task_fields(
                str(j["raw_task_name"]).strip(),
                str(j["job_description"]).strip(),
                vol,
                str(j["unit"]).strip(),
            )
            clean_jobs.append(
                {
                    "raw_task_name": raw_name,
                    "job_description": job_desc,
                    "service_type": str(j.get("service_type") or "Общее").strip(),
                    "volume": vol,
                    "unit": unit,
                }
            )
        clean_workers.append(
            {
                "raw_worker_name": name,
                "members": members,
                "performed_jobs": clean_jobs,
            }
        )

    report_date = parsed.get("report_date")
    if report_date in ("", "null", None):
        report_date = None
    elif isinstance(report_date, str):
        report_date = report_date.strip() or None

    return {"report_date": report_date, "workers": clean_workers}


#(Правка в коде Новиков С.С 29.07)
def apply_service_type_from_sections(
    report: dict[str, Any],
    source_text: str,
) -> dict[str, Any]:
    """
    Постобработка service_type по разделам в исходном тексте.

    Логика простая:
    - если в тексте перед блоком работ явно встречается «заявки по тв»,
      считаем все работы этого работника ТВ;
    - если встречается «заявки по интернету» — считаем Интернет;
    - иначе оставляем то, что поставила модель / "Общее".
    """

    text = (source_text or "").lower().replace("ё", "е")

    # Простые маркеры разделов
    tv_markers = ("заявки по тв", "заявки по телевидению", "заявки по телевизору")
    net_markers = ("заявки по интернету", "заявки по интернет", "заявки по инт")

    workers = report.get("workers")
    if not isinstance(workers, list):
        return report

    for w in workers:
        if not isinstance(w, dict):
            continue
        jobs = w.get("performed_jobs")
        if not isinstance(jobs, list) or not jobs:
            continue

        # Пытаемся найти в исходном тексте фамилию/ФИО работника,
        # чтобы определить, какой раздел ближе всего к его блоку.
        raw_name = str(w.get("raw_worker_name") or "").strip()
        name_key = raw_name.split()[0].lower().replace("ё", "е") if raw_name else ""

        # По умолчанию берём первый раздел, который встречается после имени
        current_service_type = None

        # Ищем позицию имени в тексте
        pos = text.find(name_key) if name_key else -1
        search_start = pos if pos != -1 else 0

        # Берём кусок от имени до конца и ищем в нём маркеры разделов
        tail = text[search_start:]

        tv_pos = min((tail.find(m) for m in tv_markers if m in tail), default=-1)
        net_pos = min((tail.find(m) for m in net_markers if m in tail), default=-1)

        if tv_pos != -1 and (net_pos == -1 or tv_pos <= net_pos):
            current_service_type = "ТВ"
        elif net_pos != -1 and (tv_pos == -1 or net_pos < tv_pos):
            current_service_type = "Интернет"

        # Если никакой раздел не найден, оставляем всё как есть
        if not current_service_type:
            continue

        # Перезаписываем service_type для всех работ этого работника
        for j in jobs:
            if not isinstance(j, dict):
                continue
            j["service_type"] = current_service_type

    return report


def call_ollama(report_text: str, extra_prompt: str = "", timeout: int | None = None) -> str:
    system = build_system_prompt()
    user_parts = []
    safe_extra = sanitize_extra_prompt(extra_prompt)
    if safe_extra:
        user_parts.append(f"ДОПОЛНИТЕЛЬНАЯ ИНСТРУКЦИЯ:\n{safe_extra}")
    user_parts.append(
        "Верни ТОЛЬКО JSON по схеме (workers[]). Без Markdown.\n\n"
        f"ОТЧЕТ:\n{report_text.strip()}"
    )
    user_content = "\n\n".join(user_parts)

    # Prefer chat API + JSON mode — qwen often ignores generate-only prompts.
    from core.model_settings import get_active_model

    model_name = get_active_model()
    chat_url = getattr(config, "OLLAMA_CHAT_URL", None) or "http://localhost:11434/api/chat"
    payload = {
        "model": model_name,
        "stream": False,
        "format": "json",
        "options": {"temperature": 0.1},
        "messages": [
            {"role": "system", "content": system},
            {"role": "user", "content": user_content},
        ],
    }

    try:
        response = requests.post(
            chat_url,
            json=payload,
            timeout=timeout or config.OLLAMA_TIMEOUT_SEC,
        )
    except requests.exceptions.Timeout as exc:
        limit = timeout or config.OLLAMA_TIMEOUT_SEC
        from core.app_journal import note_timeout

        note_timeout(f"Таймаут Ollama ({limit} с)")
        raise ParseError(f"Таймаут Ollama ({limit} с)") from exc
    except requests.exceptions.ConnectionError as exc:
        raise ParseError("Не удалось соединиться с Ollama. Проверь, запущен ли сервис.") from exc

    if response.status_code != 200:
        # Fallback to /api/generate with format=json
        gen_payload = {
            "model": model_name,
            "prompt": f"{system}\n\n{user_content}\n\nJSON:",
            "stream": False,
            "format": "json",
            "options": {"temperature": 0.1},
        }
        try:
            response = requests.post(
                config.OLLAMA_URL,
                json=gen_payload,
                timeout=timeout or config.OLLAMA_TIMEOUT_SEC,
            )
        except requests.exceptions.Timeout as exc:
            limit = timeout or config.OLLAMA_TIMEOUT_SEC
            from core.app_journal import note_timeout

            note_timeout(f"Таймаут Ollama ({limit} с)")
            raise ParseError(f"Таймаут Ollama ({limit} с)") from exc
        except requests.exceptions.RequestException as exc:
            raise ParseError(f"Ollama недоступна: {exc}") from exc
        if response.status_code != 200:
            raise ParseError(
                f"Ollama статус {response.status_code}: {response.text[:300]}"
            )
        data = response.json()
        raw = data.get("response") or ""
    else:
        data = response.json()
        message = data.get("message") or {}
        raw = message.get("content") or data.get("response") or ""

    if not raw.strip():
        raise ParseError("Пустой ответ от модели")
    return raw


def _parse_json_response(raw: str) -> dict[str, Any]:
    try:
        parsed = json.loads(clean_json_text(raw))
    except json.JSONDecodeError as exc:
        raise ParseError(f"Модель вернула некорректный JSON: {raw[:300]}") from exc
    if not isinstance(parsed, dict):
        raise ParseError("Корень JSON должен быть объектом")
    return parsed


def _section_service_type(line: str, current: str) -> tuple[str, bool]:
    """
    If line is a section header («заявки по тв/интернету»), return (type, True).
    Job lines with volume («…интернета 7 шт») are not section headers.
    """
    low = (line or "").lower().replace("ё", "е")
    if "заявк" not in low:
        return current, False
    # Priced job row, not a section title
    if _has_explicit_job_volume(line):
        if "тв" in low or "телевид" in low:
            return "ТВ", False
        if "интернет" in low or re.search(r"\bинет", low):
            return "Интернет", False
        return current, False
    if re.search(r"заявк\w*\s+по\s+(тв|телевид)", low):
        return "ТВ", True
    if re.search(r"заявк\w*\s+по\s+(интернет|инт)\b", low):
        return "Интернет", True
    # «2 заявки» alone — header without service change
    if re.match(r"^\d+\s+заявк", low) or re.match(r"^заявк", low):
        return current, True
    return current, False


def _leading_people_from_text(text: str) -> list[str]:
    """ФИО/бригада в начале отчёта: штатный список или сырая первая строка."""
    brigade = detect_brigade_from_text(text)
    if brigade:
        return resolve_members(brigade)

    for line in (text or "").splitlines():
        line = line.strip()
        if not line:
            continue
        skip = _is_skip_qty_line(line)
        if skip == "header_or_address":
            continue
        parsed = analyze_line_quantity(line)
        if parsed.position != "none" and parsed.volume is not None:
            break
        if skip == "brigade_header" or parsed.position == "none":
            # Strip trailing section markers on same line
            head = re.split(
                r"\bзаявк|\bнастрой|\bмонтаж|\bпроклад|\bотключ|\bсварк",
                line,
                maxsplit=1,
                flags=re.IGNORECASE,
            )[0].strip(" :,—-")
            if not head:
                continue
            parts = re.split(r"\s*,\s*|\s+и\s+", head)
            names = [p.strip() for p in parts if p.strip()]
            names = [n for n in names if not re.fullmatch(r"\d+", n)]
            if names:
                resolved = resolve_members(names)
                return resolved or names
        break
    return []


def _jobs_from_rules_text(prepared: str) -> list[dict[str, Any]]:
    """Extract performed_jobs from preprocessed lines (volume required)."""
    jobs: list[dict[str, Any]] = []
    service = "Общее"
    for line in (prepared or "").splitlines():
        line = line.strip()
        if not line:
            continue
        service, is_section = _section_service_type(line, service)
        if is_section:
            # Section-only line may still contain a job after «:»
            if ":" in line:
                after = line.split(":", 1)[1].strip()
                if after:
                    line = after
                else:
                    continue
            else:
                parsed_hdr = analyze_line_quantity(line)
                if parsed_hdr.position == "none" or parsed_hdr.volume is None:
                    continue

        skip = _is_skip_qty_line(line)
        if skip in ("header_or_address", "brigade_header", "empty"):
            continue

        parsed = analyze_line_quantity(line)
        if parsed.position == "none" or parsed.volume is None:
            continue
        name = (parsed.task_name or "").strip()
        if not name or len(name) < 2:
            continue
        # Skip leftover people-only fragments
        if _is_skip_qty_line(name) == "brigade_header":
            continue
        unit = parsed.unit or "шт"
        jobs.append(
            {
                "raw_task_name": name,
                "job_description": name,
                "service_type": service,
                "volume": parsed.volume,
                "unit": unit,
            }
        )
    return jobs


def _drop_banner_jobs(report: dict[str, Any]) -> dict[str, Any]:
    """Drop a fake job that is really the date-and-names header copied by the model."""
    for worker in report.get("workers") or []:
        jobs = worker.get("performed_jobs") or []
        if len(jobs) < 2:
            continue
        kept = []
        for job in jobs:
            if not isinstance(job, dict):
                kept.append(job)
                continue
            name = str(job.get("raw_task_name") or job.get("job_description") or "")
            if _LEADING_DATE_RE.match(name) and len(name) > 30:
                continue
            kept.append(job)
        if kept:
            worker["performed_jobs"] = kept
    return report


def _strip_leading_known_names(line: str) -> str:
    """Remove a leading brigade from a job title. A line of only names stays."""
    surnames = {s for s, _ in _employee_surnames()}
    if not surnames:
        return line
    words = (line or "").split()
    index = 0
    consumed = 0
    while index < len(words):
        core = re.sub(r"^[,;]+|[,;]+$", "", words[index])
        token = re.sub(r"[^А-Яа-яЁёA-Za-z]", "", core).lower().replace("ё", "е")
        if not token:
            if consumed:
                index += 1
                continue
            break
        if token in surnames or (token == "и" and consumed):
            consumed += 1
            index += 1
            continue
        if consumed and re.fullmatch(r"(?:[А-ЯA-Z]\.?){1,3}", core):
            index += 1
            continue
        break
    if consumed == 0 or index >= len(words):
        return line
    return " ".join(words[index:]).strip(" ,.;")


def _strip_names_from_job_titles(report: dict[str, Any]) -> dict[str, Any]:
    for worker in report.get("workers") or []:
        for job in worker.get("performed_jobs") or []:
            if not isinstance(job, dict):
                continue
            for key in ("raw_task_name", "job_description"):
                cleaned = _strip_leading_known_names(str(job.get(key) or ""))
                if cleaned:
                    job[key] = cleaned
    return report


def _finalize_parsed_report(
    validated: dict[str, Any],
    original_text: str,
    report_date: str | None,
    *,
    parse_mode: str,
) -> dict[str, Any]:
    validated = _drop_banner_jobs(validated)
    validated = apply_service_type_from_sections(validated, original_text)
    validated = expand_brigade_workers(validated, original_text)
    validated = reconcile_volumes_from_source(validated, original_text)
    validated = _strip_names_from_job_titles(validated)

    if report_date:
        validated["report_date"] = report_date
    if not validated.get("report_date"):
        validated["report_date"] = date.today().isoformat()

    validated["source_text_hash"] = source_text_hash(original_text)
    validated["parsed_at"] = datetime.now().isoformat(timespec="seconds")
    validated["parse_mode"] = parse_mode
    return validated


def parse_report_text_rules(
    report_text: str,
    report_date: str | None = None,
) -> dict[str, Any]:
    """
    Rule-based parse without Ollama.

    Expects: FIO/brigade on the first lines, jobs with explicit volumes
    (prefix or suffix). Matches price later via aliases — same as AI path.
    """
    if not report_text or not report_text.strip():
        raise ParseError("Пустой текст отчёта")

    original_text = report_text.strip()
    prepared = preprocess_report_text(original_text)
    members = _leading_people_from_text(original_text)
    if not members:
        members = _leading_people_from_text(prepared)
    if not members:
        raise ParseError(
            "Без ИИ не удалось найти ФИО в начале отчёта. "
            "Укажите фамилию или бригаду в первой строке."
        )

    jobs = _jobs_from_rules_text(prepared)
    if not jobs:
        # Fallback: scan original lines too (before canonical rewrite)
        jobs = _jobs_from_rules_text(original_text)
    if not jobs:
        raise ParseError(
            "Без ИИ не найдены работы с объёмом. "
            "Пишите явно: «3 выкладки…» или «… 2 шт» / «… 30 м»."
        )

    draft = {
        "report_date": report_date,
        "workers": [
            {
                "raw_worker_name": ", ".join(members),
                "members": members,
                "performed_jobs": jobs,
            }
        ],
    }
    validated = validate_report(draft)
    return _finalize_parsed_report(
        validated, original_text, report_date, parse_mode="rules"
    )


#(правка Новиков С.С. 29.07.2026)
def parse_report_text(
    report_text: str,
    extra_prompt: str = "",
    report_date: str | None = None,
    timeout: int | None = None,
) -> dict[str, Any]:
    if not report_text or not report_text.strip():
        raise ParseError("Пустой текст отчёта")

    original_text = report_text.strip()
    prepared = preprocess_report_text(original_text)

    raw = call_ollama(prepared, extra_prompt, timeout=timeout)
    try:
        parsed = _parse_json_response(raw)
        validated = validate_report(parsed)
    except ParseError:
        # One retry with an even stricter nudge
        retry_extra = (
            (extra_prompt + "\n" if extra_prompt else "")
            + "CRITICAL: output MUST be a single JSON object with key workers. "
            "Surnames standing together = ONE workers item with members[] and shared jobs once. "
            "Never put volume inside raw_task_name."
        )
        raw2 = call_ollama(prepared, retry_extra, timeout=timeout)
        parsed = _parse_json_response(raw2)
        validated = validate_report(parsed)

    return _finalize_parsed_report(
        validated, original_text, report_date, parse_mode="ai"
    )



def save_report_json(report: dict[str, Any], directory: Path | None = None) -> Path:
    """Optional helper — JSON is not auto-saved in the main flow."""
    directory = Path(directory or config.REPORTS_JSON_DIR)
    directory.mkdir(parents=True, exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    path = directory / f"report_{ts}.json"
    path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    return path
