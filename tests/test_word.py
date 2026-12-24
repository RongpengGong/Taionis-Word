# ruff: noqa: E402
"""Offline regression tests. Run with python-docx and lxml installed."""

import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
from samples import sample

BASE = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(BASE / "scripts"))
import apps
from formatting import apply, check, plan
from roles import learn, rows
from wordml import ET, Package, page


class Tests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.root = Path(self.tmp.name)
        self.draft = self.root / "中文 draft.docx"
        self.result = self.root / "套版 copy.docx"
        self.preset = json.loads((BASE / "presets" / "en-paper.json").read_text())

    def work(self, profile=None, tables=False, pages="auto"):
        a = Package(self.draft)
        items = rows(a)
        task = plan(a, items, profile or self.preset, tables, pages)
        apply(a, items, task)
        a.save(self.result)
        result = Package(self.result)
        audit = check(Package(self.draft), result, task)
        self.assertEqual(audit["deviations"], [])
        return result, task

    def test_extract(self):
        sample(self.root, True)
        sample(self.root, False)
        doc = Package(self.root / "reference.docx")
        profile = learn(doc, rows(doc))
        self.assertEqual(profile["roles"]["body"]["r"]["sz"], "24")
        self.assertNotIn("校园公共", json.dumps(profile, ensure_ascii=False))
        (self.root / "draft.docx").rename(self.draft)
        out, task = self.work(profile, True, "keep")
        self.assertEqual(len(task["jobs"]), 27)
        self.assertEqual(page(out.sections[0]), page(Package(self.draft).sections[0]))
        self.assertEqual(len(Document(self.result).tables[0].rows), 4)

    def test_complex(self):
        d = Document()
        d.add_heading("Materials and methods", 1)
        p = d.add_paragraph("We observed local emphasis in a long text. ")
        p.add_run("Local").italic = True
        p.add_run("2").font.superscript = True
        f = d.add_paragraph("See ")
        for step in ("begin", "instrText", "separate", "result", "end"):
            r = f.add_run()
            if step == "result":
                r.text = "[4]"
            elif step == "instrText":
                t = OxmlElement("w:instrText")
                t.text = " ADDIN ZOTERO_ITEM CSL_CITATION {} "
                r._r.append(t)
            else:
                t = OxmlElement("w:fldChar")
                t.set(qn("w:fldCharType"), step)
                r._r.append(t)
        eq = d.add_paragraph()
        math = OxmlElement("m:oMath")
        r = OxmlElement("m:r")
        t = OxmlElement("m:t")
        t.text = "x+y"
        r.append(t)
        math.append(r)
        eq._p.append(math)
        rev = d.add_paragraph("In revision.")
        ins = OxmlElement("w:ins")
        ins.set(qn("w:id"), "3")
        ins.set(qn("w:author"), "Test")
        rev._p.append(ins)
        d.add_picture(str(BASE / "assets" / "taionis-logo.png"), width=Pt(32))
        d.add_paragraph("Figure 1. Example")
        d.add_paragraph("References")
        d.add_paragraph("[1] Example citation.")
        d.save(self.draft)
        before = Package(self.draft)
        out, task = self.work()
        self.assertEqual(
            task["kept"], {"field": 1, "empty/math": 1, "revision/control": 1}
        )
        for i in [2, 3, 4]:
            self.assertEqual(ET.tostring(before.paras[i]), ET.tostring(out.paras[i]))
        p = Document(self.result).paragraphs[1]
        self.assertTrue(p.runs[1].italic)
        self.assertTrue(p.runs[2].font.superscript)
        self.assertEqual(len(Document(self.result).inline_shapes), 1)
        self.assertEqual(rows(out)[-1]["role"], "reference")

    def test_overrides_and_ambiguous(self):
        d = Document()
        d.add_paragraph("Unit and authors")
        d.add_paragraph("Body one").runs[0].font.size = Pt(14)
        d.add_paragraph("Body two").runs[0].font.size = Pt(10)
        d.add_paragraph("Body three").runs[0].font.size = Pt(10)
        d.add_paragraph("2.1 Methods")
        d.save(self.draft)
        doc = Package(self.draft)
        r = rows(doc, {"1": "skip"})
        self.assertEqual(r[-1]["role"], "h2")
        self.assertEqual(learn(doc, r)["roles"]["body"]["r"]["sz"], "20")
        self.assertEqual(learn(doc, r, {"body": 2})["roles"]["body"]["r"]["sz"], "28")

    def test_sections(self):
        d = Document()
        d.add_paragraph("First text")
        d.add_section()
        d.add_paragraph("Second text")
        d.save(self.draft)
        doc = Package(self.draft)
        self.assertEqual(plan(doc, rows(doc), self.preset)["sections"], [])
        out, _ = self.work(pages="repeat")
        self.assertEqual(len(out.sections), 2)
        for sec in out.sections:
            self.assertEqual(page(sec)["pgMar"]["left"], "1440")

    def test_change_guard(self):
        sample(self.root, False)
        (self.root / "draft.docx").rename(self.draft)
        cmd = [sys.executable, str(BASE / "scripts" / "word_session.py")]
        session = ["--session", str(self.root / "job")]
        subprocess.run(
            cmd
            + [
                "plan",
                "--input",
                str(self.draft),
                "--template",
                str(BASE / "presets" / "zh-paper.json"),
            ]
            + session,
            check=True,
            capture_output=True,
        )
        changed = Document(self.draft)
        changed.add_paragraph("Changed")
        changed.save(self.draft)
        run = subprocess.run(cmd + ["apply"] + session, capture_output=True)
        self.assertNotEqual(run.returncode, 0)
        self.assertIn("changed", json.loads(run.stdout)["error"])
        self.assertFalse((self.root / "job" / "formatted.docx").exists())

    def test_content_guard(self):
        d = Document()
        d.add_paragraph("Unchanged manuscript")
        d.save(self.draft)
        out, task = self.work()
        edited = Document(self.result)
        edited.paragraphs[0].runs[0].text = "Altered"
        edited.save(self.result)
        with self.assertRaises(ValueError):
            check(Package(self.draft), Package(self.result), task)

    def test_launch(self):
        for osname in ["darwin", "win32"]:
            for app in ["wps", "word"]:
                with (
                    patch.object(apps.sys, "platform", osname),
                    patch.object(apps, "find", return_value="Test app"),
                    patch.object(apps.subprocess, "run") as run,
                    patch.object(apps.subprocess, "Popen") as popen,
                ):
                    apps.launch(self.result, app)
                    if osname == "darwin":
                        self.assertEqual(
                            run.call_args.args[0],
                            ["open", "-a", "Test app", str(self.result)],
                        )
                    else:
                        self.assertEqual(
                            popen.call_args.args[0], ["Test app", str(self.result)]
                        )


if __name__ == "__main__":
    unittest.main()
