"""Offline specification checks. These do not exercise Office or a real model."""

import csv
import json
from decimal import Decimal
from hashlib import sha256
from pathlib import Path
import re
import unittest
from urllib.parse import unquote, urlsplit
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1]


class SpecTests(unittest.TestCase):
    def test_acceptance_ids(self):
        expected = [f"{group}-{n:02}" for group, count in
                    (("CORE", 8), ("PPT", 4), ("ADV", 3)) for n in range(1, count + 1)]
        for path in ("docs/acceptance.md", "templates/validation.md"):
            text = (ROOT / path).read_text(encoding="utf-8")
            ids = re.findall(r"^\|\s*([A-Z]+-\d+)\s*\|", text, re.MULTILINE)
            self.assertCountEqual(ids, expected, path)  # Also catches duplicate rows.

    def test_relative_links(self):
        pages = [ROOT / "README.md", ROOT / "AGENTS.md", ROOT / "CHANGELOG.md"]
        for folder in ("docs", "templates"):
            pages.extend((ROOT / folder).rglob("*.md"))
        for page in pages:
            text = page.read_text(encoding="utf-8")
            for target in re.findall(r"\[[^\]\n]*\]\(([^)\n]+)\)", text):
                link = urlsplit(target.strip("<>"))
                if link.scheme or link.netloc or not link.path:
                    continue
                with self.subTest(page=page.name, target=target):
                    path = (page.parent / unquote(link.path)).resolve()
                    self.assertIn(ROOT, (path, *path.parents))
                    self.assertTrue(path.exists(), str(path))

    def test_weekly_totals(self):
        with (ROOT / "examples/weekly.csv").open(encoding="utf-8", newline="") as f:
            rows = list(csv.DictReader(f))
        self.assertEqual([r["week"] for r in rows], [f"W{i:02}" for i in range(1, 13)])
        for row in rows:
            net = Decimal(row["paid_usd"]) - Decimal(row["refund_usd"])
            self.assertEqual(net, Decimal(row["net_usd"]), row["week"])
        self.assertEqual(Decimal(rows[8]["net_usd"]), Decimal("22748.31"))

    def test_example_plan(self):
        plan = json.loads((ROOT / "examples/plan.json").read_text(encoding="utf-8"))
        refs = {ref["refId"]: ref for ref in plan["references"]}
        self.assertEqual(len(refs), len(plan["references"]))
        self.assertCountEqual([r["role"] for r in refs.values()], ["source", "style", "target"])
        self.assertEqual(plan["mode"]["effective"], "advanced")
        done = set()
        for step in plan["steps"]:
            self.assertNotIn(step["stepId"], done)
            self.assertLessEqual(set(step["dependsOn"]), done)
            self.assertLessEqual(set(step["reads"]), set(refs))
            if "target" in step or "set" in step:
                ref = refs[step["target"]]
                self.assertEqual(ref["role"], "target")
                self.assertEqual(set(step["set"]), {"line.color", "line.weightPt"})
                self.assertEqual(set(step["set"]), set(ref["write"]))
            done.add(step["stepId"])
        self.assertEqual(done, {"inspect", "sample", "apply", "verify"})
        self.assertEqual(plan["steps"][-1]["stepId"], "verify")

    def test_archived_release_071(self):
        self.check_archives("0.7.1")

    def test_archived_release_072(self):
        self.check_archives("0.7.2", ["WebView2Loader.dll"])

    def test_archived_release_073(self):
        self.check_archives("0.7.3", ["WebView2Loader.dll"], "Excel CC Sidecar")
        folder = ROOT / "releases/excel/v0.7.3"
        slug = "Excel-CC-Sidecar-v0.7.3"
        with ZipFile(folder / (slug + "-source.zip")) as z:
            config = json.loads(z.read(slug + "/src-tauri/tauri.conf.json"))
            self.assertEqual(config["productName"], "Excel CC Sidecar")
            self.assertEqual(config["app"]["windows"][0]["title"], "Excel CC Sidecar")
            self.assertEqual(config["identifier"], "com.milosisyphe.excellive")
            self.assertEqual(config["bundle"]["publisher"], "Milo Zhuang")
            self.assertEqual(json.loads(z.read(slug + "/package.json"))["author"], "Milo Zhuang")
        with ZipFile(folder / (slug + "-Windows-x64.zip")) as z:
            for file in ("Tutorial.html", "README.txt"):
                text = z.read("Excel CC Sidecar v0.7.3/" + file).decode("utf-8-sig")
                self.assertIn("Excel CC Sidecar v0.7.3.exe", text)
                self.assertIn("Milo Zhuang", text)

    def test_archived_release_074(self):
        self.check_archives("0.7.4", ["WebView2Loader.dll"], "Excel CC Sidecar")
        folder = ROOT / "releases/excel/v0.7.4"
        base = "Excel CC Sidecar v0.7.4"
        slug = base.replace(" ", "-")
        with ZipFile(folder / (slug + "-source.zip")) as z:
            self.assertIn("contact：<strong>Milo Zhuang</strong>", z.read(slug + "/src/components/AppInfo.tsx").decode())
            config = json.loads(z.read(slug + "/src-tauri/tauri.conf.json"))
            self.assertEqual(config["app"]["windows"][0]["title"], "Excel CC Sidecar")
            self.assertEqual(config["identifier"], "com.milosisyphe.excellive")
            template = z.read(slug + "/scripts/portable-readme.txt")
            notes = [z.read(slug + "/README.md")]
        with ZipFile(folder / (slug + "-Windows-x64.zip")) as z:
            notes.extend(z.read(base + "/" + file) for file in ("README.txt", "Tutorial.html"))
        self.assertEqual(notes[1].splitlines(), template.replace(b"{version}", b"0.7.4").splitlines())
        for note in notes:
            self.assertNotRegex(note.decode("utf-8-sig"), r"(?i)Milo Zhuang|milzhuang|作者")
            self.assertIn(base + ".exe", note.decode("utf-8-sig"))

    def test_archived_powerpoint_144(self):
        folder = ROOT / "releases/powerpoint/v1.4.4"
        base = "PowerPoint-Live-v1.4.4"
        runtime = ["PowerPointLive.exe", "PowerPointComBridge.exe", "WebView2Loader.dll"]
        qa = ["QA-v1.4.4.md", "AGENT_WORKFLOW_SPEC.md", "tests/windows-smoke.ps1",
              "examples/Practice.pptx", "examples/W27.xlsx", "examples/W28.xlsx"]
        archives = {
            base + "-Windows-x64.zip": runtime + qa,
            base + "-source.zip": ["build.ps1", "bridge-win/Program.cs", "src-tauri/Cargo.lock",
                                   "src-tauri/tauri.conf.json", "src/index.html", *qa],
        }
        self.assertCountEqual(
            (folder / "SHA256SUMS").read_text(encoding="ascii").splitlines(),
            [f"{sha256((folder / name).read_bytes()).hexdigest()}  {name}" for name in archives],
        )
        for name, files in archives.items():
            with self.subTest(archive=name), ZipFile(folder / name) as archive:
                self.assertIsNone(archive.testzip())
                for file in files:
                    self.assertGreater(archive.getinfo(file).file_size, 0)
                if name.endswith("-source.zip"):
                    config = json.loads(archive.read("src-tauri/tauri.conf.json"))
                    self.assertEqual(config["version"], "1.4.4")
                    self.assertTrue(set(runtime).isdisjoint(archive.namelist()))
                else:
                    for file in runtime:
                        binary = archive.read(file)
                        offset = int.from_bytes(binary[60:64], "little")
                        self.assertEqual(binary[:2], b"MZ")
                        self.assertEqual(binary[offset:offset + 6], b"PE\0\0\x64\x86")

    def check_archives(self, version, extra_runtime=(), product="Excel Live Sidecar"):
        # The extracted excel/ working tree may evolve independently of this release.
        folder = ROOT / f"releases/excel/v{version}"
        base = f"{product} v{version}"
        slug = base.replace(" ", "-")
        archives = {
            slug + "-Windows-x64.zip": (base, [
                base + ".exe", "bin/ExcelComBridge.exe", "CBT_Live_Raw.xlsx",
                "Tutorial.html", "README.txt", "resources/AGENT_WORKFLOW_SPEC.md",
                "resources/pty-LICENSE.txt", *extra_runtime,
            ]),
            slug + "-source.zip": (slug, [
                "README.md", "build.ps1", "package.json", "src/App.tsx",
                "src-tauri/src/lib.rs", "bridge-win/Program.cs",
                "bridge-win/WorkbookAnchor.cs", "examples/CBT_Live_Raw.xlsx",
                "examples/Tutorial.html",
            ]),
        }
        lines = (folder / "SHA256SUMS").read_text(encoding="ascii").splitlines()
        self.assertCountEqual(lines, [
            f"{sha256((folder / name).read_bytes()).hexdigest()}  {name}" for name in archives
        ])
        for name, (prefix, files) in archives.items():
            with self.subTest(archive=name), ZipFile(folder / name) as archive:
                self.assertIsNone(archive.testzip())
                for file in files:
                    self.assertGreater(archive.getinfo(f"{prefix}/{file}").file_size, 0)


if __name__ == "__main__":
    unittest.main()
