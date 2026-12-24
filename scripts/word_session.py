#!/usr/bin/env python3
"""Taionis Word CLI. Outputs exactly one JSON object per command."""

import argparse
import importlib.util
import json
import platform
import sys
import uuid
from pathlib import Path

sys.dont_write_bytecode = True
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")
import apps  # noqa: E402


def output(**fields):
    print(json.dumps(fields, ensure_ascii=False))


try:
    from dashboard import editor, html, live_view
    from formatting import apply, check, plan, validate
    from roles import inspect_rows, learn, rows, summarize
    from wordml import Package, page, write
except ImportError as e:
    output(
        ok=False,
        error=str(e),
        hint="Install the dependencies in requirements.txt using this interpreter",
    )
    sys.exit(1)


def read(p):
    return json.loads(Path(p).read_text(encoding="utf-8-sig"))


def load_plan(folder):
    task = read(folder / "plan.json")
    doc = Package(task["input"])
    if doc.digest != task["digest"]:
        raise ValueError("Manuscript changed. Run plan again in a fresh folder.")
    items = rows(doc, task["overrides"])
    rebuilt = plan(doc, items, task["profile"], task["tables"], task["pages"])
    if any(v != task[k] for k, v in rebuilt.items()):
        raise ValueError("Plan differs from source. Re-plan with corrected roles.")
    return doc, items, task


def saved_check(folder):
    doc, items, task = load_plan(folder)
    after = Package(folder / "formatted.docx")
    result = check(doc, after, task)
    result["same_as_export"] = (
        after.digest == read(folder / "check.json")["output_digest"]
    )
    return result, task


def cli():
    parser = argparse.ArgumentParser(description=__doc__)
    subs = parser.add_subparsers(dest="cmd", required=True)
    subs.add_parser("doctor")
    for key in ("inspect", "extract", "plan", "apply", "check", "preview", "finish"):
        p = subs.add_parser(key)
        if key in ("inspect", "extract", "plan"):
            p.add_argument("--input", required=True, type=Path)
            p.add_argument(
                "--roles", type=Path, help="JSON mapping paragraph ID to role"
            )
        else:
            p.add_argument("--session", type=Path, required=True)
        if key in ("inspect", "extract"):
            p.add_argument("--out", type=Path, required=True)
        if key == "inspect":
            p.add_argument("--chars", type=int, default=72)
        if key == "extract":
            p.add_argument(
                "--editor",
                type=Path,
                help="Optional self-contained HTML profile editor",
            )
        if key == "extract":
            p.add_argument(
                "--pick", type=Path, help="JSON mapping role to preferred sample ID"
            )
        if key == "plan":
            p.add_argument("--template", type=Path, required=True)
            p.add_argument("--session", type=Path, required=True)
            p.add_argument("--tables", action="store_true")
            p.add_argument(
                "--pages", choices=["auto", "keep", "repeat"], default="auto"
            )
        if key == "apply":
            p.add_argument("--live", action="store_true")
            p.add_argument("--delay", type=float, default=0.55)
        if key == "preview":
            p.add_argument("--count", type=int, default=3)
        if key == "finish":
            p.add_argument("--app", choices=["word", "wps", "none"], required=True)
    a = parser.parse_args()
    if a.cmd == "doctor":
        return dict(
            version="1.0.0",
            os=platform.system(),
            python=platform.python_version(),
            **{k: apps.find(k) for k in ("word", "wps", "libreoffice")},
            preview_packages=all(
                importlib.util.find_spec(m) is not None for m in ["pypdfium2", "PIL"]
            ),
        )
    if hasattr(a, "session"):
        folder = a.session.resolve()
    if a.cmd in ("inspect", "extract", "plan"):
        doc = Package(a.input)
        overrides = read(a.roles) if a.roles else {}
        items = rows(doc, overrides)
        summary = dict(counts=summarize(items), warnings=doc.warnings)
        if a.cmd == "inspect":
            write(
                a.out,
                dict(
                    **summary,
                    sections=[page(s) for s in doc.sections],
                    paragraphs=inspect_rows(items, max(0, a.chars)),
                ),
            )
            return dict(**summary, report=str(a.out.resolve()))
        if a.cmd == "extract":
            prof = validate(learn(doc, items, read(a.pick) if a.pick else {}))
            if a.editor and (
                a.editor.exists()
                or a.editor.resolve() == a.out.resolve()
                or a.editor.suffix.lower() != ".html"
            ):
                raise ValueError("Choose a new .html file for the editor")
            write(a.out, prof)
            if a.editor:
                a.editor.parent.mkdir(parents=True, exist_ok=True)
                editor(a.editor, prof)
                summary["editor"] = str(a.editor.resolve())
            return dict(
                **summary,
                template=str(a.out.resolve()),
                mixed=[
                    k for k, v in prof["roles"].items() if v["matches"] < v["samples"]
                ],
            )
        template = read(a.template)
        task = plan(doc, items, template, a.tables, a.pages)
        task.update(
            input=str(doc.path),
            digest=doc.digest,
            overrides=overrides,
            profile=template,
            tables=a.tables,
            pages=a.pages,
        )
        folder.mkdir(parents=True, exist_ok=False)
        write(folder / "plan.json", task)
        return dict(
            session=str(folder),
            matched=len(task["jobs"]),
            sections=len(task["sections"]),
            kept=task["kept"],
            warnings=task["warnings"],
        )
    dest = folder / "formatted.docx"
    if a.cmd == "apply":
        doc, items, task = load_plan(folder)
        if any(
            (folder / f).exists()
            for f in (
                "formatted.docx",
                "check.json",
                "report.html",
                "live.html",
                "status.js",
            )
        ):
            raise ValueError("Use a fresh session to avoid overwriting prior results")
        if not 0.05 <= a.delay <= 10:
            raise ValueError("Delay must be 0.05–10 seconds")
        tmp = folder / ("pending-" + uuid.uuid4().hex + ".docx")
        progress = live_view(folder, task, a.delay) if a.live else None
        try:
            exceptions = apply(doc, items, task, progress)
            doc.save(tmp)
            before = Package(task["input"])
            if before.digest != task["digest"]:
                raise ValueError("Manuscript changed during formatting")
            after = Package(tmp)
            audit = check(before, after, task)
            audit.update(output_digest=after.digest, preserved=exceptions)
            with dest.open("xb") as f:
                f.write(tmp.read_bytes())
            write(folder / "check.json", audit)
            html(folder / "report.html", task, audit)
            if progress:
                progress(len(task["jobs"]), "done")
            return dict(
                output=str(dest),
                report=str(folder / "report.html"),
                deviations=len(audit["deviations"]),
                preserved=exceptions,
                content_unchanged=True,
            )
        except Exception:
            if progress:
                progress(0, "error")
            raise
        finally:
            tmp.unlink(missing_ok=True)
    result, task = saved_check(folder)
    if a.cmd == "check":
        return result
    if not result["same_as_export"]:
        raise ValueError("Export has since been edited. Recheck a fresh session.")
    if a.cmd == "preview":
        if not 1 <= a.count <= 50:
            raise ValueError("Choose 1–50 preview pages")
        if (folder / "comparison.html").exists():
            raise ValueError("Comparison already generated")
        view = apps.render(
            [Path(task["input"]), dest],
            folder / ("pages-" + uuid.uuid4().hex[:6]),
            a.count,
        )
        html(folder / "comparison.html", task, result, view)
        return dict(pages=view[1], comparison=str(folder / "comparison.html"))
    if a.app != "none":
        apps.launch(dest, a.app)
    return dict(output=str(dest), app=a.app, deviations=len(result["deviations"]))


if __name__ == "__main__":
    try:
        output(ok=True, **cli())
    except Exception as e:
        output(ok=False, error=str(e), kind=type(e).__name__)
        sys.exit(1)
