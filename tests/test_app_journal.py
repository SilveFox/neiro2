# -*- coding: utf-8 -*-
"""Application journal: startup, visits, duration, timeouts."""
from __future__ import annotations

import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

from core import config
from core import app_journal


class AppJournalTests(unittest.TestCase):
    def setUp(self):
        self._tmp = TemporaryDirectory()
        self._old = config.APP_JOURNAL_DB
        config.APP_JOURNAL_DB = Path(self._tmp.name) / "journal.db"
        app_journal._READY = False
        app_journal._NOTE.set("")
        app_journal._IN_REQUEST.set(False)

    def tearDown(self):
        config.APP_JOURNAL_DB = self._old
        app_journal._READY = False
        self._tmp.cleanup()

    def test_startup_visit_request_and_timeout(self):
        app_journal.record("startup", "Запуск на 127.0.0.1:8000")
        app_journal.finish_request(
            method="GET",
            path="/",
            status=200,
            duration_ms=12,
            client="127.0.0.1",
        )
        app_journal.finish_request(
            method="GET",
            path="/api/health",
            status=200,
            duration_ms=40,
            client="127.0.0.1",
        )
        app_journal.finish_request(
            method="GET",
            path="/static/app.js",
            status=200,
            duration_ms=3,
        )
        app_journal.finish_request(
            method="GET",
            path="/api/journal",
            status=200,
            duration_ms=5,
        )
        tokens = app_journal.begin_request()
        try:
            app_journal.note_timeout("Таймаут Ollama (300 с)")
            app_journal.finish_request(
                method="POST",
                path="/api/parse",
                status=422,
                duration_ms=300000,
                client="127.0.0.1",
            )
        finally:
            app_journal.end_request(tokens)

        app_journal.note_timeout("Таймаут вне запроса")

        rows = app_journal.list_entries()
        kinds = [row["kind"] for row in rows]
        self.assertEqual(kinds, ["timeout", "timeout", "request", "visit", "startup"])
        self.assertTrue(all(row["path"] != "/static/app.js" for row in rows))
        self.assertTrue(all(row["path"] != "/api/journal" for row in rows))

        parse = next(row for row in rows if row["path"] == "/api/parse")
        self.assertEqual(parse["kind"], "timeout")
        self.assertEqual(parse["duration_ms"], 300000)
        self.assertIn("300", parse["message"])

        visits = app_journal.list_entries(kind="visit")
        self.assertEqual(len(visits), 1)
        self.assertEqual(visits[0]["duration_ms"], 12)

        tokens = app_journal.begin_request()
        try:
            app_journal.finish_request(
                method="POST",
                path="/api/excel",
                status=500,
                duration_ms=8,
                error="сбой",
            )
        finally:
            app_journal.end_request(tokens)
        self.assertEqual(app_journal.list_entries(kind="error")[0]["message"], "сбой")


if __name__ == "__main__":
    unittest.main()
