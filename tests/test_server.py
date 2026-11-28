"""Integration & security tests for SheetDrill's loopback HTTP API server."""

from __future__ import annotations

import json
import sys
import tempfile
import threading
import unittest
import urllib.error
import urllib.request
from http.server import ThreadingHTTPServer
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from sheetdrill import __version__
from sheetdrill.server import TrainerBackend, make_handler, pick_free_port


class TestServer(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls._tmp = tempfile.TemporaryDirectory()
        cls.backend = TrainerBackend(Path(cls._tmp.name))
        cls.port = pick_free_port()
        cls.server = ThreadingHTTPServer(("127.0.0.1", cls.port), make_handler(cls.backend))
        cls.thread = threading.Thread(target=cls.server.serve_forever, daemon=True)
        cls.thread.start()
        cls.base_url = f"http://127.0.0.1:{cls.port}"

    @classmethod
    def tearDownClass(cls) -> None:
        cls.server.shutdown()
        cls.server.server_close()
        cls._tmp.cleanup()

    def test_index_and_health_and_catalog(self) -> None:
        html = urllib.request.urlopen(f"{self.base_url}/").read().decode("utf-8")
        self.assertIn("SheetDrill", html)
        self.assertIn("Not affiliated with or endorsed by Microsoft", html)
        self.assertIn("util-menu", html)
        self.assertIn("domain-readiness", html)

        health = json.loads(urllib.request.urlopen(f"{self.base_url}/api/health").read())
        self.assertTrue(health["ok"])
        self.assertEqual(health["app"], "SheetDrill")
        self.assertEqual(health["version"], __version__)

        catalog = json.loads(urllib.request.urlopen(f"{self.base_url}/api/catalog").read())
        self.assertEqual(len(catalog["exams"]), 5)
        self.assertEqual(len(catalog["domains"]), 5)
        self.assertIn("list_separator", catalog)
        self.assertIn("decimal_separator", catalog)
        self.assertIn("domain_summary", catalog)

        for asset in ("/favicon.svg", "/icon.png", "/favicon.ico"):
            with urllib.request.urlopen(f"{self.base_url}{asset}") as resp:
                self.assertEqual(resp.status, 200)
                self.assertGreater(len(resp.read()), 100)

    def test_open_file_blocks_path_traversal(self) -> None:
        payload = json.dumps({"path": "C:/Windows/win.ini"}).encode("utf-8")
        req = urllib.request.Request(
            f"{self.base_url}/api/open_file",
            data=payload,
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        with self.assertRaises(urllib.error.HTTPError) as ctx:
            urllib.request.urlopen(req)
        self.assertEqual(ctx.exception.code, 403)
        ctx.exception.close()

    def test_reset_exam_rejects_invalid_exam_id(self) -> None:
        payload = json.dumps({"exam_id": "../../malicious"}).encode("utf-8")
        req = urllib.request.Request(
            f"{self.base_url}/api/reset_exam",
            data=payload,
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        with self.assertRaises(urllib.error.HTTPError) as ctx:
            urllib.request.urlopen(req)
        self.assertEqual(ctx.exception.code, 400)
        ctx.exception.close()

    def test_grade_task_and_focus_task_endpoints(self) -> None:
        # Ensure workspace exists for practice_exam_1
        self.backend.ensure_workspace(self.backend._exam_by_id("practice_exam_1"), force_reset=False)

        # /api/grade_task on baseline project 0 task 0 returns ok + failed task result
        payload = json.dumps({"exam_id": "practice_exam_1", "project_idx": 0, "task_idx": 0}).encode("utf-8")
        req = urllib.request.Request(
            f"{self.base_url}/api/grade_task",
            data=payload,
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        with urllib.request.urlopen(req) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        self.assertTrue(data["ok"])
        self.assertEqual(data["task_idx"], 0)
        self.assertEqual(data["result"]["task_id"], "T1")
        self.assertFalse(data["result"]["passed"])

        # /api/focus_task infers sheet & cell without crashing even when Excel is not open
        req_f = urllib.request.Request(
            f"{self.base_url}/api/focus_task",
            data=payload,
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        with urllib.request.urlopen(req_f) as resp_f:
            fdata = json.loads(resp_f.read().decode("utf-8"))
        self.assertTrue(fdata["ok"])
        self.assertEqual(fdata["sheet"], "Imported")

        # Out-of-range task_idx returns 400
        bad_payload = json.dumps({"exam_id": "practice_exam_1", "project_idx": 0, "task_idx": 99}).encode("utf-8")
        req_bad = urllib.request.Request(
            f"{self.base_url}/api/grade_task",
            data=bad_payload,
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        with self.assertRaises(urllib.error.HTTPError) as ctx:
            urllib.request.urlopen(req_bad)
        self.assertEqual(ctx.exception.code, 400)
        ctx.exception.close()


if __name__ == "__main__":
    unittest.main()
