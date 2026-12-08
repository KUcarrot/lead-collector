"""외부 서비스 없이 분기 갱신의 명령 순서와 산출물 처리를 확인한다."""

import os
import subprocess
import sys
import unittest
from contextlib import ExitStack
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

import main


class QuarterlyWorkflowTests(unittest.TestCase):
    def setUp(self):
        resources = ExitStack()
        self.addCleanup(resources.close)
        directory = resources.enter_context(TemporaryDirectory())
        self.project_dir = Path(directory)
        self.output = self.project_dir / "output"
        self.output.mkdir()
        self.commands = []
        self.has_mf_targets = True
        self.fail_mf_contacts = False
        resources.enter_context(patch.object(main, "PROJECT_DIR", self.project_dir))
        resources.enter_context(patch.object(main.config, "OUTPUT_DIR", "output"))
        self.sheet_url = "https://example.test/spreadsheets/d/example/edit?gid=1"
        resources.enter_context(
            patch.object(main.config, "GSHEET_SALES_URL", self.sheet_url)
        )
        resources.enter_context(patch.dict(os.environ, {"WORKERS": "3"}))
        resources.enter_context(patch.object(main, "_step"))
        resources.enter_context(
            patch.object(main.subprocess, "run", side_effect=self.run_script)
        )

    def run_script(self, command, *, cwd, check):
        self.assertEqual(command[0], sys.executable)
        self.assertEqual(cwd, self.project_dir)
        self.assertTrue(check)
        script, *args = [
            item.as_posix() if isinstance(item, Path) else item for item in command[1:]
        ]
        self.commands.append((script, *args))
        if script == "sync_myfranchise.py" and "--export-contact-targets" in args:
            body = "url\nhttps://example.test\n" if self.has_mf_targets else "url\n"
            (self.project_dir / args[1]).write_text(body, encoding="utf-8")
        if script == "find_contacts.py":
            is_myfranchise = args[0].endswith("mf_contact_targets.csv")
            (self.output / "summary.csv").write_text(
                "myfranchise" if is_myfranchise else "ftc", encoding="utf-8"
            )
            if is_myfranchise and self.fail_mf_contacts:
                raise subprocess.CalledProcessError(9, command)

    def test_default_order_and_contact_files(self):
        main.main([])

        self.assertEqual(
            self.commands,
            [
                ("collect.py", "run", "--no-homepage", "--year", "auto"),
                ("collect_myfranchise.py",),
                ("sync_sheet.py", "--apply", "--addr-fill-only"),
                (
                    "sync_sheet.py",
                    "--export-contact-targets",
                    "output/contact_targets.csv",
                ),
                (
                    "find_contacts.py",
                    "output/contact_targets.csv",
                    "--no-email",
                    "--workers",
                    "3",
                ),
                (
                    "sync_sheet.py",
                    "--contacts",
                    "output/summary.csv",
                    "--only-contacts",
                    "--no-fill",
                    "--no-new",
                    "--no-naver",
                    "--apply",
                ),
                (
                    "sync_myfranchise.py",
                    "--export-contact-targets",
                    "output/mf_contact_targets.csv",
                    "--homepage-check",
                ),
                (
                    "find_contacts.py",
                    "output/mf_contact_targets.csv",
                    "--no-email",
                    "--workers",
                    "3",
                ),
                (
                    "sync_myfranchise.py",
                    "--contacts",
                    "output/mf_summary.csv",
                    "--apply",
                    "--fill-sales",
                    "--homepage-check",
                ),
                ("build_ftc.py", "auto", "auto-1", "--fill", "auto-2"),
                (
                    "collect_myfranchise.py",
                    "--refresh-xlsx",
                    "--sheet-url",
                    self.sheet_url,
                    "--apply",
                    "--delay",
                    "0.5",
                ),
                (
                    "export_integrated.py",
                    "--check-homepages",
                    "--apply",
                    "--url",
                    self.sheet_url,
                ),
            ],
        )
        self.assertEqual(
            (self.output / "summary.csv").read_text(encoding="utf-8"), "ftc"
        )
        self.assertEqual(
            (self.output / "mf_summary.csv").read_text(encoding="utf-8"), "myfranchise"
        )
        self.assertFalse((self.output / "summary_ftc.csv").exists())

    def test_skip_options_keep_ftc_collection_and_build(self):
        main.main(["--no-contacts", "--no-myfranchise", "--no-new"])

        self.assertEqual(
            self.commands,
            [
                ("collect.py", "run", "--no-homepage", "--year", "auto"),
                ("sync_sheet.py", "--apply", "--addr-fill-only", "--no-new"),
                ("build_ftc.py", "auto", "auto-1", "--fill", "auto-2"),
            ],
        )

    def test_no_myfranchise_targets_still_syncs_sales_tabs(self):
        self.has_mf_targets = False
        main.main([])

        self.assertNotIn(
            "output/mf_contact_targets.csv",
            [
                command[1]
                for command in self.commands
                if command[0] == "find_contacts.py"
            ],
        )
        self.assertIn(
            ("sync_myfranchise.py", "--apply", "--fill-sales", "--homepage-check"),
            self.commands,
        )

    def test_myfranchise_contact_failure_restores_ftc_summary_and_stops(self):
        self.fail_mf_contacts = True
        with self.assertRaises(subprocess.CalledProcessError):
            main.main([])

        self.assertEqual(
            self.commands[-1][:2], ("find_contacts.py", "output/mf_contact_targets.csv")
        )
        self.assertEqual(
            (self.output / "summary.csv").read_text(encoding="utf-8"), "ftc"
        )
        self.assertFalse((self.output / "summary_ftc.csv").exists())
