import base64
import json
import time
import webbrowser
from pathlib import Path

from roles import LABELS

ASSETS = Path(__file__).resolve().parents[1] / "assets"


def html(path, task, check=None, preview=None, live=False):
    data = {
        "jobs": task["jobs"],
        "labels": LABELS,
        "kept": task["kept"],
        "held": task["held"],
        "warnings": task["warnings"],
        "check": check,
        "preview": preview,
        "live": live,
    }
    template = (ASSETS / "review.html").read_text(encoding="utf-8")
    content = template.replace(
        "/*LOGO*/",
        base64.b64encode((ASSETS / "taionis-logo.png").read_bytes()).decode(),
    ).replace("/*DATA*/", json.dumps(data, ensure_ascii=False).replace("<", r"\u003c"))
    with path.open("x", encoding="utf-8") as f:
        f.write(content)


def live_view(folder, task, delay):
    path = folder / "live.html"
    state = folder / "status.js"

    def progress(n, stage="working"):
        tmp = state.with_suffix(".tmp")
        tmp.write_text(
            "window.tick(" + str(n) + "," + json.dumps(stage) + ")", encoding="utf-8"
        )
        tmp.replace(state)
        if stage == "working" and n:
            time.sleep(delay)

    html(path, task, live=True)
    progress(0)
    webbrowser.open(path.as_uri())
    time.sleep(1)
    return progress


def editor(path, profile):
    data = {"labels": LABELS, "profile": profile}
    template = (ASSETS / "editor.html").read_text(encoding="utf-8")
    content = template.replace(
        "/*LOGO*/",
        base64.b64encode((ASSETS / "taionis-logo.png").read_bytes()).decode(),
    ).replace("/*DATA*/", json.dumps(data, ensure_ascii=False).replace("<", r"\u003c"))
    with path.open("x", encoding="utf-8") as f:
        f.write(content)
