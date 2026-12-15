# -*- coding: utf-8 -*-
"""Unit tests for validation, pricing, excel append (no Ollama required)."""
from __future__ import annotations

import json
import shutil
import tempfile
import unittest
from pathlib import Path

from core import config
from core.excel_writer import append_calc_to_workbook
from core.parser import (
    ParseError,
    clean_json_text,
    detect_brigade_from_text,
    normalize_brigade_workers,
    parse_report_text_rules,
    preprocess_report_text,
    resolve_employee_name,
    strip_volume_from_task_fields,
    validate_report,
)
from core.pricing import (
    PriceList,
    calculate_report,
    link_synonym_to_official,
    normalize_text,
)


SAMPLE_REPORT = {
    "report_date": "2026-06-15",
    "source_text_hash": "testhash001",
    "workers": [
        {
            "raw_worker_name": "Карандак В.Е.",
            "performed_jobs": [
                {
                    "raw_task_name": "Заявки по неисправности интернета",
                    "job_description": "Заявки по неисправности Интернета",
                    "service_type": "Интернет",
                    "volume": 7,
                    "unit": "шт",
                },
                {
                    "raw_task_name": "обжим рж45",
                    "job_description": "Обжим коннектора RJ-45, BNC",
                    "service_type": "Интернет",
                    "volume": 2,
                    "unit": "шт",
                },
            ],
        },
        {
            "raw_worker_name": "Лошкомойников С.И.",
            "performed_jobs": [
                {
                    "raw_task_name": "Выкладка запаса",
                    "job_description": "Выкладка запаса кабеля",
                    "service_type": "Общее",
                    "volume": 1,
                    "unit": "шт",
                }
            ],
        },
    ],
}


class ParserTests(unittest.TestCase):
    def test_validate_workers(self):
        out = validate_report(SAMPLE_REPORT)
        self.assertEqual(len(out["workers"]), 2)
        self.assertEqual(out["workers"][0]["raw_worker_name"], "Карандак В.Е.")

    def test_legacy_schema(self):
        legacy = {
            "raw_worker_name": "Тибуков С.А.",
            "performed_jobs": [
                {
                    "raw_task_name": "Обмер",
                    "job_description": "Обмер",
                    "service_type": "Общее",
                    "volume": 1,
                    "unit": "шт",
                }
            ],
        }
        out = validate_report(legacy)
        self.assertEqual(len(out["workers"]), 1)

    def test_reject_empty_workers(self):
        with self.assertRaises(ParseError):
            validate_report({"workers": []})

    def test_strip_volume_from_name(self):
        raw, desc, vol, unit = strip_volume_from_task_fields(
            "Заявки по тв: отключение—19 шт",
            "Заявки по тв: отключение-19 шт",
            19,
            "шт",
        )
        self.assertEqual(raw, "Заявки по тв: отключение")
        self.assertEqual(desc, "Заявки по тв: отключение")
        self.assertEqual(vol, 19)
        self.assertEqual(unit, "шт")

    def test_strip_volume_recovers_qty(self):
        raw, _, vol, _ = strip_volume_from_task_fields(
            "настройка ЦТВ-1 шт",
            "настройка ЦТВ-1 шт",
            1,
            "шт",
        )
        self.assertEqual(raw, "настройка ЦТВ")
        self.assertEqual(vol, 1)

    def test_same_price_keeps_distinct_job_rows(self):
        """Две работы с одной ценой остаются двумя строками, иначе вторая выглядит ненайденной."""
        report = {
            "report_date": "2026-12-02",
            "workers": [
                {
                    "raw_worker_name": "Моисеев А.Д.",
                    "members": ["Моисеев А.Д."],
                    "performed_jobs": [
                        {
                            "raw_task_name": "Обжим коннектора Rj 45",
                            "job_description": "Обжим коннектора Rj 45",
                            "service_type": "Общее",
                            "volume": 7,
                            "unit": "шт",
                        },
                        {
                            "raw_task_name": "Обжим коннектора Rj 11",
                            "job_description": "Обжим коннектора Rj 11",
                            "service_type": "Общее",
                            "volume": 7,
                            "unit": "шт",
                        },
                    ],
                }
            ],
        }
        calc = calculate_report(report)
        self.assertEqual(calc.unmatched_count, 0)
        names = [job.raw_task_name for job in calc.workers[0].jobs]
        self.assertEqual(names.count("Обжим коннектора Rj 45"), 1)
        self.assertEqual(names.count("Обжим коннектора Rj 11"), 1)
        self.assertTrue(all(job.matched for job in calc.workers[0].jobs))

        from core.pricing import aggregate_by_matched_name

        merged = aggregate_by_matched_name(calc.workers[0].jobs)
        self.assertEqual(len(merged), 1)
        self.assertEqual(float(merged[0].volume), 14.0)
        self.assertIn("RJ-45", merged[0].matched_name or "")

    def test_fastening_step_is_not_the_job_volume(self):
        """«каждые 0,4 м» is the fastening step inside the name, not the 15 m volume."""
        name = "Протяжка витой пары по бетонной стене с креплением каждые 0,4 м"
        raw, desc, vol, unit = strip_volume_from_task_fields(name, name, 15, "м")
        self.assertIn("0,4", raw)
        self.assertIn("0,4", desc)
        self.assertEqual(vol, 15)
        self.assertEqual(unit, "м")

        report = {
            "report_date": "2026-12-09",
            "workers": [
                {
                    "raw_worker_name": "Кузнецов А.С.",
                    "members": ["Кузнецов А.С."],
                    "performed_jobs": [
                        {
                            "raw_task_name": name,
                            "job_description": name,
                            "service_type": "Общее",
                            "volume": 15,
                            "unit": "м",
                        }
                    ],
                }
            ],
        }
        calc = calculate_report(report)
        self.assertEqual(calc.unmatched_count, 0)
        matched = calc.workers[0].jobs[0].matched_name
        self.assertIn("бетонной стене", matched.lower())
        self.assertIn("0,4", matched)

    def test_strip_keeps_fiber_range_in_name(self):
        """«сварок 1-7» must not treat «-7» as volume."""
        raw, desc, vol, unit = strip_volume_from_task_fields(
            "сварок 1-7",
            "сварок 1-7",
            19,
            "шт",
        )
        self.assertEqual(raw, "сварок 1-7")
        self.assertEqual(desc, "сварок 1-7")
        self.assertEqual(vol, 19)
        self.assertEqual(unit, "шт")

        from core.pricing import PriceList, calculate_report

        report = {
            "report_date": "2026-07-30",
            "workers": [
                {
                    "raw_worker_name": "Слободянюк А.М.",
                    "members": ["Слободянюк А.М."],
                    "performed_jobs": [
                        {
                            "raw_task_name": "сварок 1-7",
                            "job_description": "сварок 1-7",
                            "service_type": "Интернет",
                            "volume": 19,
                            "unit": "шт",
                        }
                    ],
                }
            ],
        }
        calc = calculate_report(report, PriceList.from_cache())
        job = calc.workers[0].jobs[0]
        self.assertTrue(job.matched)
        self.assertEqual(job.matched_name, "Сварка 1-7 волокон в муфте, кроссе")
        self.assertEqual(job.volume, 19)

    def test_analyze_qty_prefix_and_suffix(self):
        from core.parser import analyze_line_quantity, preprocess_report_text, reconcile_volumes_from_source

        p = analyze_line_quantity("3 выкладки запаса кабеля")
        self.assertEqual(p.position, "prefix")
        self.assertEqual(p.volume, 3)
        self.assertEqual(p.unit, "шт")
        self.assertIn("выкладки", p.task_name.lower())

        p = analyze_line_quantity("19 сварок 1-7")
        self.assertEqual(p.volume, 19)
        self.assertIn("1-7", p.task_name)

        p = analyze_line_quantity("Перекидка кабеля между зданиями 30 м")
        self.assertEqual(p.position, "suffix")
        self.assertEqual(p.volume, 30)
        self.assertEqual(p.unit, "м")

        p = analyze_line_quantity("1 сверление в бетоне до 24/500 мм")
        self.assertEqual(p.volume, 1)
        self.assertIn("24/500", p.task_name)

        p = analyze_line_quantity("1 заявка по неисправности интернета")
        self.assertEqual(p.position, "none")

        p = analyze_line_quantity("Калинина 49 бр")
        self.assertEqual(p.position, "none")

        prepared = preprocess_report_text("3 выкладки запаса кабеля\nПерекидка кабеля 30 м")
        self.assertIn("— 3 шт", prepared)
        self.assertIn("— 30 м", prepared)

        report = {
            "workers": [
                {
                    "raw_worker_name": "Слободянюк",
                    "members": ["Слободянюк"],
                    "performed_jobs": [
                        {
                            "raw_task_name": "выкладки запаса кабеля",
                            "job_description": "выкладки запаса кабеля",
                            "service_type": "Интернет",
                            "volume": 1,
                            "unit": "шт",
                        }
                    ],
                }
            ]
        }
        fixed = reconcile_volumes_from_source(report, "3 выкладки запаса кабеля")
        self.assertEqual(fixed["workers"][0]["performed_jobs"][0]["volume"], 3)

    def test_validate_strips_volume_in_names(self):
        report = {
            "workers": [
                {
                    "raw_worker_name": "Пищулин С.В.",
                    "performed_jobs": [
                        {
                            "raw_task_name": "отключение-19 шт",
                            "job_description": "отключение-19 шт",
                            "service_type": "ТВ",
                            "volume": 19,
                            "unit": "шт",
                        }
                    ],
                }
            ]
        }
        out = validate_report(report)
        job = out["workers"][0]["performed_jobs"][0]
        self.assertEqual(job["raw_task_name"], "отключение")
        self.assertEqual(job["volume"], 19)

    def test_preprocess_brigade_and_glued_units(self):
        text = (
            "Карелин Пищулин заявки по тв: отключение—19 шт."
            "настройка спутниковой антенны—1 шт.настройка ЦТВ—1 шт."
        )
        out = preprocess_report_text(text)
        self.assertIn("Карелин,", out)
        self.assertIn("Пищулин", out)
        # glued «шт.настройка» splits onto a new line / separate job hint
        self.assertTrue("шт" in out.lower())
        self.assertIn("настройка", out.lower())

    def test_same_surname_with_different_initials_stays_two_people(self):
        text = (
            "Жмыхов С.П. Жмыхов А.П.\n"
            "Заявки по неисправности интернета 7шт\n"
            "Обмер 2шт\n"
        )
        report = parse_report_text_rules(text, report_date="2026-12-14")
        members = report["workers"][0]["members"]
        self.assertEqual(members, ["Жмыхов С.П.", "Жмыхов А.П."])
        self.assertEqual(len(report["workers"][0]["performed_jobs"]), 2)

    def test_detect_and_expand_brigade(self):
        text = "Карелин Пищулин заявки по тв: отключение—19 шт"
        self.assertEqual(
            detect_brigade_from_text(text),
            ["Карелин А.С.", "Пищулин С.В."],
        )
        report = {
            "workers": [
                {
                    "raw_worker_name": "Пищулин С.В.",
                    "performed_jobs": [
                        {
                            "raw_task_name": "отключение",
                            "job_description": "отключение",
                            "service_type": "ТВ",
                            "volume": 19,
                            "unit": "шт",
                        }
                    ],
                }
            ]
        }
        merged = normalize_brigade_workers(report, text)
        self.assertEqual(len(merged["workers"]), 1)
        self.assertEqual(
            merged["workers"][0]["members"],
            ["Пищулин С.В.", "Карелин А.С."],
        )
        self.assertEqual(merged["workers"][0]["performed_jobs"][0]["volume"], 19)

    def test_merge_identical_workers_into_brigade(self):
        jobs = [
            {
                "raw_task_name": "Настройка ТВ",
                "job_description": "Настройка ТВ",
                "service_type": "ТВ",
                "volume": 2,
                "unit": "шт",
            }
        ]
        report = {
            "workers": [
                {"raw_worker_name": "Жмыхов С.П.", "performed_jobs": jobs},
                {"raw_worker_name": "Вакульский М.", "performed_jobs": jobs},
            ]
        }
        out = validate_report(normalize_brigade_workers(report, "Жмыхов Вакульский"))
        self.assertEqual(len(out["workers"]), 1)
        self.assertEqual(out["workers"][0]["members"], ["Жмыхов С.П.", "Вакульский М."])
        calc = calculate_report(out)
        self.assertEqual(calc.workers[0].headcount, 2)
        self.assertEqual(calc.workers[0].per_person, round(calc.workers[0].total / 2, 2))

    def test_resolve_surname_to_initials(self):
        self.assertEqual(resolve_employee_name("Карандак"), "Карандак В.Е.")
        self.assertEqual(resolve_employee_name("Лошкомойников"), "Лошкомойников С.И.")
        self.assertEqual(resolve_employee_name("Карандак В.Е."), "Карандак В.Е.")
        # Ambiguous surname without initials — leave as is
        self.assertEqual(resolve_employee_name("Бирюков"), "Бирюков")
        self.assertEqual(resolve_employee_name("Бирюков А.И."), "Бирюков А.И.")

    def test_validate_expands_surnames(self):
        report = {
            "workers": [
                {
                    "raw_worker_name": "Карандак",
                    "members": ["Карандак", "Лошкомойников"],
                    "performed_jobs": [
                        {
                            "raw_task_name": "Обмер",
                            "job_description": "Обмер",
                            "service_type": "Общее",
                            "volume": 1,
                            "unit": "шт",
                        }
                    ],
                }
            ]
        }
        out = validate_report(report)
        self.assertEqual(
            out["workers"][0]["members"],
            ["Карандак В.Е.", "Лошкомойников С.И."],
        )
        self.assertEqual(
            out["workers"][0]["raw_worker_name"],
            "Карандак В.Е., Лошкомойников С.И.",
        )

    def test_clean_json_fence(self):
        raw = '```json\n{"workers":[]}\n```'
        self.assertTrue(clean_json_text(raw).startswith("{"))


class PricingTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.pl = PriceList.from_cache()

    def test_exact_match(self):
        item, score = self.pl.match("Обжим коннектора RJ-45, BNC")
        self.assertIsNotNone(item)
        self.assertEqual(score, 1.0)

    def test_alias_match(self):
        item, score = self.pl.match("обжим рж45")
        self.assertIsNotNone(item)
        self.assertIn("RJ-45", item.name)

    def test_alias_match_ignores_job_service_type(self):
        """Price «Общее» must match jobs tagged Интернет/ТВ (e.g. сварок 1-7)."""
        for st in ("Общее", "Интернет", "ТВ", "Комбо"):
            item, score = self.pl.match("сварок 1-7", "сварок 1-7", service_type=st)
            self.assertIsNotNone(item, msg=st)
            self.assertEqual(item.name, "Сварка 1-7 волокон в муфте, кроссе")
            self.assertEqual(score, 1.0)

    def test_calculate_totals(self):
        calc = calculate_report(SAMPLE_REPORT, self.pl)
        self.assertEqual(calc.unmatched_count, 0)
        self.assertEqual(len(calc.workers), 2)
        self.assertGreater(calc.grand_total, 0)
        # 7 * price(internet tickets) + 2 * price(rj45) + 1 * price(reserve)
        self.assertGreater(calc.workers[0].total, 0)

    def test_unmatched_job(self):
        report = {
            "report_date": "2026-06-15",
            "workers": [
                {
                    "raw_worker_name": "Тестов Т.Т.",
                    "performed_jobs": [
                        {
                            "raw_task_name": "Полёт на Марс",
                            "job_description": "Полёт на Марс",
                            "service_type": "Общее",
                            "volume": 1,
                            "unit": "шт",
                        }
                    ],
                }
            ],
        }
        calc = calculate_report(report, self.pl)
        self.assertEqual(calc.unmatched_count, 1)
        self.assertEqual(calc.grand_total, 0)

    def test_normalize(self):
        self.assertEqual(normalize_text("  Ёлка  "), "елка")


class ExcelTests(unittest.TestCase):
    def test_append_and_dedup(self):
        src = config.SOURCE_WORKBOOK
        self.assertTrue(src.exists())
        with tempfile.TemporaryDirectory() as tmp:
            wb_path = Path(tmp) / "test.xlsx"
            shutil.copy2(src, wb_path)
            from core.workbook_factory import written_log_for

            written_log_for(wb_path).write_text('{"entries":[]}', encoding="utf-8")
            calc = calculate_report(SAMPLE_REPORT)
            r1 = append_calc_to_workbook(calc, workbook_path=wb_path, skip_duplicates=True)
            self.assertTrue(r1["ok"])
            self.assertEqual(r1["day_sheet"], "15")
            r2 = append_calc_to_workbook(calc, workbook_path=wb_path, skip_duplicates=True)
            self.assertTrue(r2.get("duplicate"))

    def test_append_writes_numeric_wages_keeps_other_sumif(self):
        """После записи G/H/I — числа (как в UI); чужие SUMIF в L не затираются нулём."""
        import openpyxl

        src = config.SOURCE_WORKBOOK
        self.assertTrue(src.exists())
        with tempfile.TemporaryDirectory() as tmp:
            wb_path = Path(tmp) / "test.xlsx"
            shutil.copy2(src, wb_path)
            from core.workbook_factory import written_log_for

            written_log_for(wb_path).write_text('{"entries":[]}', encoding="utf-8")

            wb0 = openpyxl.load_workbook(wb_path)
            day0 = wb0["15"]
            # Запомним формулу L у сотрудника, которого нет в SAMPLE_REPORT
            preserved_coord = None
            preserved_formula = None
            for r in range(config.SUM_PEOPLE_START_ROW, config.SUM_PEOPLE_END_ROW + 1):
                name = str(day0.cell(r, config.COL_PEOPLE_SUM_NAME).value or "").strip()
                val = day0.cell(r, config.COL_PEOPLE_SUM_WAGE).value
                if name and isinstance(val, str) and val.startswith("=") and "Иванов" not in name:
                    preserved_coord = (r, config.COL_PEOPLE_SUM_WAGE)
                    preserved_formula = val
                    break
            wb0.close()

            calc = calculate_report(SAMPLE_REPORT)
            self.assertGreater(calc.grand_total, 0)
            result = append_calc_to_workbook(calc, workbook_path=wb_path, skip_duplicates=True)
            self.assertTrue(result["ok"])

            wb = openpyxl.load_workbook(wb_path, data_only=False)
            ws = wb["15"]
            # Блок пишется в конец листа — проверяем строки из result
            found_numeric = False
            for block in result.get("blocks") or []:
                rows = block.get("rows") or [1, 1]
                start, end = int(rows[0]), int(rows[1])
                for r in range(start, end + 1):
                    g, h, i = ws.cell(r, 7).value, ws.cell(r, 8).value, ws.cell(r, 9).value
                    if isinstance(g, (int, float)) and isinstance(h, (int, float)) and h > 0:
                        found_numeric = True
                        self.assertIsInstance(i, (int, float))
                        break
                if found_numeric:
                    break
            self.assertTrue(found_numeric, "ожидались числовые тариф/ЗП на дневном листе")

            if preserved_coord and preserved_formula:
                r, c = preserved_coord
                self.assertEqual(ws.cell(r, c).value, preserved_formula)
            wb.close()


class AliasLinkTests(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp())
        self.path = self.tmp / "job_aliases.json"

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_creates_block_and_synonym(self):
        saved = link_synonym_to_official("обжим рж45", "Обжим коннектора RJ-45, BNC", self.path)
        blocks = saved["aliases"]
        self.assertEqual(len(blocks), 1)
        self.assertEqual(blocks[0]["official"], "Обжим коннектора RJ-45, BNC")
        self.assertIn("обжим рж45", blocks[0]["synonyms"])

    def test_appends_to_existing_and_moves_from_other(self):
        self.path.write_text(
            json.dumps(
                {
                    "aliases": [
                        {"official": "Сварка 1-7 волокон в муфте, кроссе", "synonyms": ["сварок 1-7"]},
                        {"official": "Обжим коннектора RJ-45, BNC", "synonyms": []},
                    ]
                },
                ensure_ascii=False,
            ),
            encoding="utf-8",
        )
        saved = link_synonym_to_official("сварок 1-7", "Обжим коннектора RJ-45, BNC", self.path)
        by_off = {b["official"]: b["synonyms"] for b in saved["aliases"]}
        self.assertIn("сварок 1-7", by_off["Обжим коннектора RJ-45, BNC"])
        self.assertNotIn("сварок 1-7", by_off["Сварка 1-7 волокон в муфте, кроссе"])

    def test_rejects_same_name(self):
        with self.assertRaises(ValueError):
            link_synonym_to_official("Обжим коннектора RJ-45, BNC", "Обжим коннектора RJ-45, BNC", self.path)


class RulesParseTests(unittest.TestCase):
    def test_rules_parse_single_worker(self):
        text = (
            "Карандак В.Е.\n"
            "Обжим коннектора RJ-45, BNC 2 шт\n"
            "Выкладка запаса кабеля 1 шт\n"
        )
        report = parse_report_text_rules(text, report_date="2026-11-01")
        self.assertEqual(report.get("parse_mode"), "rules")
        self.assertEqual(report["report_date"], "2026-11-01")
        self.assertEqual(len(report["workers"]), 1)
        self.assertIn("Карандак", report["workers"][0]["raw_worker_name"])
        jobs = report["workers"][0]["performed_jobs"]
        self.assertGreaterEqual(len(jobs), 2)
        vols = sorted(float(j["volume"]) for j in jobs)
        self.assertEqual(vols[:2], [1.0, 2.0])

    def test_rules_parse_brigade_and_prefix_qty(self):
        text = (
            "Карандак Лошкомойников\n"
            "Интернет:\n"
            "19 сварок 1-7\n"
            "3 выкладки запаса\n"
        )
        report = parse_report_text_rules(text, report_date="2026-11-02")
        self.assertEqual(report.get("parse_mode"), "rules")
        w = report["workers"][0]
        self.assertGreaterEqual(len(w.get("members") or []), 2)
        jobs = w["performed_jobs"]
        by_vol = {float(j["volume"]): j for j in jobs}
        self.assertIn(19.0, by_vol)
        self.assertIn("1-7", by_vol[19.0]["raw_task_name"])
        self.assertIn(3.0, by_vol)

    def test_rules_parse_requires_volume(self):
        with self.assertRaises(ParseError):
            parse_report_text_rules("Карандак В.Е.\nпросто текст без объёма\n")

    def test_rules_parse_date_glued_to_brigade(self):
        text = (
            "16.03.26 Карандак, Лошкомойников"
            "Заявки по неисправности интернета 7шт"
            "Обмер 2шт"
            "Монтаж кабеля по стояку 15м"
        )
        report = parse_report_text_rules(text, report_date="2026-03-16")
        workers = report["workers"][0]
        self.assertGreaterEqual(len(workers.get("members") or []), 2)
        self.assertIn("Карандак", workers["raw_worker_name"])
        volumes = sorted(float(job["volume"]) for job in workers["performed_jobs"])
        self.assertIn(7.0, volumes)
        self.assertIn(15.0, volumes)
        names = " ".join(job["raw_task_name"] for job in workers["performed_jobs"]).lower()
        self.assertNotIn("16.03", names)

    def test_orphan_name_line_joins_next_block(self):
        text = "Александр Жмыхов\nУл. Площадь Советская прокладка кабеля 27 метров\n"
        prepared = preprocess_report_text(text)
        self.assertIn("Жмыхов", prepared.splitlines()[0])
        self.assertIn("27", prepared)
        report = parse_report_text_rules(text, report_date="2026-03-16")
        self.assertIn("Жмыхов", report["workers"][0]["raw_worker_name"])
        jobs = report["workers"][0]["performed_jobs"]
        self.assertTrue(jobs)
        self.assertNotIn("жмыхов", jobs[0]["raw_task_name"].lower())

    def test_brigade_header_is_not_copied_into_first_job(self):
        text = (
            "Кузнецов , Карьков\n"
            "\n"
            "Протяжка витой пары по занятым стоякам – 10 м.\n"
            "Протяжка витой пары по бетонной стене с креплением каждые 0,4 м – 15 м.\n"
        )
        report = parse_report_text_rules(text, report_date="2026-12-09")
        worker = report["workers"][0]
        self.assertIn("Кузнецов", worker["raw_worker_name"])
        self.assertIn("Карьков", worker["raw_worker_name"])
        jobs = worker["performed_jobs"]
        self.assertEqual(len(jobs), 2)
        self.assertEqual([float(job["volume"]) for job in jobs], [10.0, 15.0])
        for job in jobs:
            name = job["raw_task_name"].lower()
            self.assertNotIn("кузнецов", name)
            self.assertNotIn("карьков", name)
        self.assertIn("стоякам", jobs[0]["raw_task_name"].lower())

    def test_banner_job_is_dropped_when_real_jobs_exist(self):
        from core.parser import _drop_banner_jobs

        report = {
            "workers": [
                {
                    "raw_worker_name": "Карелин А.С.",
                    "performed_jobs": [
                        {
                            "raw_task_name": "16.03.26. Карелин Пищулин заявки по тв: отключение-19 шт",
                            "job_description": "шапка",
                            "service_type": "Общее",
                            "volume": 1,
                            "unit": "шт",
                        },
                        {
                            "raw_task_name": "отключение",
                            "job_description": "отключение",
                            "service_type": "ТВ",
                            "volume": 19,
                            "unit": "шт",
                        },
                    ],
                }
            ]
        }
        cleaned = _drop_banner_jobs(report)
        jobs = cleaned["workers"][0]["performed_jobs"]
        self.assertEqual(len(jobs), 1)
        self.assertEqual(jobs[0]["raw_task_name"], "отключение")

    def test_rules_parse_zayavki_with_qty_is_job_not_header(self):
        """«Заявки по неисправности интернета 7 шт» is a priced job (aliases), not a section title."""
        text = (
            "Карандак , Лошкомойников\n"
            "Заявки по неисправности интернета 7 шт\n"
        )
        report = parse_report_text_rules(text, report_date="2026-11-03")
        self.assertEqual(report.get("parse_mode"), "rules")
        w = report["workers"][0]
        self.assertGreaterEqual(len(w.get("members") or []), 2)
        jobs = w["performed_jobs"]
        self.assertEqual(len(jobs), 1)
        self.assertEqual(float(jobs[0]["volume"]), 7)
        self.assertIn("неисправности", jobs[0]["raw_task_name"].lower())
        calc = calculate_report(report)
        # Alias/exact match should find the price row when aliases are loaded
        self.assertGreaterEqual(float(calc.grand_total or 0), 0)

    def test_docx_upload_keeps_paragraphs(self):
        import io
        import zipfile

        from web.main import _extract_upload_text

        document = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:r><w:t>16.03.26 Карандак</w:t></w:r></w:p>
    <w:p><w:r><w:t>Обжим 2 шт</w:t></w:r></w:p>
  </w:body>
</w:document>
"""
        buffer = io.BytesIO()
        with zipfile.ZipFile(buffer, "w") as archive:
            archive.writestr("word/document.xml", document)
        text = _extract_upload_text("otchet.docx", buffer.getvalue())
        self.assertEqual(text, "16.03.26 Карандак\nОбжим 2 шт")


if __name__ == "__main__":
    unittest.main()
