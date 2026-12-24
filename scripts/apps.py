"""Desktop adapters; no COM server, macro or Office plug-in is required."""

import base64
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path


def find(app):
    if app == "libreoffice":
        paths = [
            "/Applications/LibreOffice.app/Contents/MacOS/soffice",
            shutil.which("soffice"),
        ]
        for v in ("ProgramFiles", "ProgramFiles(x86)"):
            if os.environ.get(v):
                paths.append(
                    str(Path(os.environ[v]) / "LibreOffice/program/soffice.exe")
                )
        return next((p for p in paths if p and Path(p).exists()), None)
    if sys.platform == "darwin":
        for folder in (Path("/Applications"), Path.home() / "Applications"):
            for n in (
                ["Microsoft Word"]
                if app == "word"
                else ["wpsoffice", "WPS Office", "WPS"]
            ):
                p = folder / (n + ".app")
                if p.exists():
                    return str(p)
    if sys.platform == "win32":
        import winreg

        exe = "WINWORD.EXE" if app == "word" else "wps.exe"
        for root in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
            for flag in (winreg.KEY_WOW64_64KEY, winreg.KEY_WOW64_32KEY):
                try:
                    with winreg.OpenKey(
                        root,
                        r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths"
                        + chr(92)
                        + exe,
                        0,
                        winreg.KEY_READ | flag,
                    ) as k:
                        path = winreg.QueryValueEx(k, "")[0].strip('"')
                        if Path(path).is_file():
                            return path
                except OSError:
                    pass
        for env in ("LOCALAPPDATA", "ProgramFiles", "ProgramFiles(x86)"):
            if not os.environ.get(env):
                continue
            base = Path(os.environ[env])
            for pattern in (
                [
                    "Microsoft Office/root/Office*/WINWORD.EXE",
                    "Microsoft Office/Office*/WINWORD.EXE",
                ]
                if app == "word"
                else [
                    "Kingsoft/WPS Office/*/office6/wps.exe",
                    "Kingsoft/WPS Office/office6/wps.exe",
                ]
            ):
                choices = sorted(base.glob(pattern), reverse=True)
                if choices:
                    return str(choices[0])
        return shutil.which(exe)


def launch(path, app):
    exe = find(app)
    if not exe:
        raise RuntimeError("Cannot find " + app + ". Open the exported .docx manually.")
    args = (
        ["open", "-a", exe, str(path)] if sys.platform == "darwin" else [exe, str(path)]
    )
    if sys.platform == "darwin":
        subprocess.run(args, check=True)
    else:
        subprocess.Popen(
            args,
            stdin=subprocess.DEVNULL,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
        )


def render(paths, folder, count):
    import pypdfium2 as pdf

    lo = find("libreoffice")
    if not lo:
        raise RuntimeError("Install LibreOffice to preview pages")
    folder.mkdir(parents=True, exist_ok=False)
    images = []
    sizes = []
    with tempfile.TemporaryDirectory() as tmp:
        base = Path(tmp)
        for label, source in zip(("before", "after"), paths):
            dest = base / (label + ".docx")
            shutil.copyfile(source, dest)
            subprocess.run(
                [
                    lo,
                    "-env:UserInstallation=" + (base / "profile").as_uri(),
                    "--headless",
                    "--norestore",
                    "--convert-to",
                    "pdf",
                    "--outdir",
                    tmp,
                    str(dest),
                ],
                check=True,
                capture_output=True,
                timeout=150,
            )
            out = folder / (label + ".pdf")
            shutil.copyfile(dest.with_suffix(".pdf"), out)
            file = pdf.PdfDocument(out)
            sizes.append(len(file))
            stack = []
            for i in range(min(count, len(file))):
                page = file[i]
                bmp = page.render(scale=1.5)
                pic = folder / f"{label}-{i + 1}.png"
                bmp.to_pil().save(pic)
                stack.append(
                    "data:image/png;base64,"
                    + base64.b64encode(pic.read_bytes()).decode()
                )
                bmp.close()
                page.close()
            images.append(stack)
            file.close()
    return images, sizes
