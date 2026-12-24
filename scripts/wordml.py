"""Loss-minimizing OOXML operations. Never move or re-create text runs."""

import hashlib
import json
import zipfile
from collections import Counter
from pathlib import Path

from lxml import etree as ET

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
DOC, STY = "word/document.xml", "word/styles.xml"


def sha(data):
    return hashlib.sha256(data).hexdigest()


def dump(obj):
    return json.dumps(obj, ensure_ascii=False, sort_keys=True)


def write(path, data):
    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)
    with p.open("x", encoding="utf-8") as f:
        f.write(json.dumps(data, ensure_ascii=False, indent=2) + "\n")


def xml(raw):
    node = ET.fromstring(
        raw,
        parser=ET.XMLParser(resolve_entities=False, no_network=True, load_dtd=False),
    )
    if node.getroottree().docinfo.doctype:
        raise ValueError("DTD is not accepted")
    return node


def encode(root):
    return ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def val(node, key="val", default=None):
    return node.get(W + key, default) if node is not None else default


def value(node, tag, default=None):
    return val(node.find(W + tag), default=default) if node is not None else default


def on(n):
    return val(n, default="1") not in ("false", "off", "0")


def common(values):
    return Counter(values).most_common(1)[0][0]


def short(el):
    return ET.QName(el).localname


PORDER = "pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange".split()
RORDER = "rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath rPrChange".split()
SORDER = "headerReference footerReference footnotePr endnotePr type pgSz pgMar paperSrc pgBorders lnNumType pgNumType cols formProt vAlign noEndnote titlePg textDirection bidi rtlGutter docGrid printerSettings sectPrChange".split()


def ensure(parent, key, order=None):
    e = parent.find(W + key)
    if e is None:
        e = ET.Element(W + key)
        idx = 0
        if order:
            idx = next(
                (
                    i
                    for i, c in enumerate(parent)
                    if c.tag in [W + t for t in order[order.index(key) + 1 :]]
                ),
                len(parent),
            )
        parent.insert(idx, e)
    return e


def setv(node, key, v, order):
    ensure(node, key, order).set(W + "val", str(v))


def props(node, key):
    return node.find(W + key) if node is not None else None


def nearest(p, tag):
    return next(p.iterancestors(W + tag), None)


class Package:
    def __init__(self, path):
        self.path = Path(path).resolve()
        if self.path.suffix.lower() not in (".docx", ".dotx"):
            raise ValueError(
                "Use a saved .docx or .dotx. Convert legacy .doc/.wps first."
            )
        with zipfile.ZipFile(self.path) as z:
            names = z.namelist()
            if (
                len(names) != len(set(names))
                or sum(i.file_size for i in z.infolist()) > 512 * 1024**2
            ):
                raise ValueError(
                    "Duplicate parts or document over 512 MiB uncompressed"
                )
            if any(
                n.lower().endswith("vbaproject.bin") or n.startswith("_xmlsignatures/")
                for n in names
            ):
                raise ValueError(
                    "Macro or signed package. Supply an unsigned .docx copy."
                )
            self.data = {n: z.read(n) for n in names}
        self.digest = sha(dump({n: sha(b) for n, b in self.data.items()}).encode())
        self.root = xml(self.data[DOC])
        self.body = props(self.root, "body")
        if self.body is None:
            raise ValueError(
                "Unsupported OOXML namespace. Save as standard Word document."
            )
        self.styles = (
            xml(self.data[STY]) if STY in self.data else ET.Element(W + "styles")
        )
        self.ids = {val(s, "styleId"): s for s in self.styles.findall(W + "style")}
        self.default = next(
            (
                k
                for k, s in self.ids.items()
                if val(s, "type") == "paragraph" and val(s, "default") in ("1", "true")
            ),
            "Normal",
        )
        self.defaults = self.styles.find(W + "docDefaults")
        self.theme = {}
        if "word/theme/theme1.xml" in self.data:
            theme = xml(self.data["word/theme/theme1.xml"])
            for kind in ("major", "minor"):
                font = theme.find(".//" + A + kind + "Font")
                if font is None:
                    continue
                for script in ("latin", "ea"):
                    f = font.find(A + script)
                    if f is not None and f.get("typeface"):
                        self.theme[kind + script] = f.get("typeface")
                for f in font.findall(A + "font"):
                    self.theme[kind + f.get("script", "")] = f.get("typeface")
        self.paras = [p for p in self.body.iter(W + "p") if nearest(p, "p") is None]
        self.sections = [
            s
            for s in self.body.iter(W + "sectPr")
            if nearest(s, "sectPrChange") is None and nearest(s, "del") is None
        ]
        self.warnings = []
        self.settings = (
            xml(self.data["word/settings.xml"])
            if "word/settings.xml" in self.data
            else ET.Element(W + "settings")
        )
        self.lang = val(
            self.defaults.find(".//" + W + "lang")
            if self.defaults is not None
            else None,
            "eastAsia",
            "",
        )
        if self.body.find(".//" + W + "tbl") is not None:
            self.warnings.append("表格仅提取段落格式，原有边框、底纹和列宽保持不变")
        if self.root.find(".//" + W + "txbxContent") is not None:
            self.warnings.append("文本框内部保持原样")
        if self.body.find(".//" + W + "altChunk") is not None:
            self.warnings.append("外部嵌入内容未参与排版")
        if len(self.sections) > 1:
            self.warnings.append("多节文档，请复核分节、横向页及页边距")
        if any(
            self.root.find(".//" + W + x) is not None
            for x in ("ins", "del", "pPrChange", "moveFrom", "moveTo")
        ):
            self.warnings.append("含修订，涉及修订的段落保持原样")

    def chain(self, key):
        seen = set()
        while key and key in self.ids and key not in seen:
            seen.add(key)
            yield self.ids[key]
            key = value(self.ids[key], "basedOn")

    def bases(self, p):
        sid = value(props(p, "pPr"), "pStyle", self.default)
        return list(reversed(list(self.chain(sid))))

    def read_props(self, pr, out, run=False, toggle=False):
        if pr is None:
            return
        if not run:
            for tag in ("jc", "outlineLvl", "textAlignment"):
                v = value(pr, tag)
                if v is not None:
                    out[tag] = v
            for tag in (
                "keepNext",
                "keepLines",
                "pageBreakBefore",
                "snapToGrid",
                "widowControl",
                "contextualSpacing",
                "adjustRightInd",
            ):
                node = props(pr, tag)
                if node is not None:
                    out[tag] = on(node)
            for tag, attrs in ATTRS.items():
                e = props(pr, tag)
                if e is None:
                    continue
                for key in attrs:
                    if val(e, key) is None:
                        continue
                    if tag == "ind" and key in (
                        "firstLine",
                        "firstLineChars",
                        "hanging",
                        "hangingChars",
                    ):
                        for alt in (
                            "firstLine",
                            "firstLineChars",
                            "hanging",
                            "hangingChars",
                        ):
                            if alt.startswith("hanging") != key.startswith("hanging"):
                                out.pop(alt, None)
                    out[key] = val(e, key)
            return
        f = props(pr, "rFonts")
        for script in ("ascii", "hAnsi", "eastAsia", "cs"):
            theme = val(f, script + "Theme") or (
                val(f, "cstheme") if script == "cs" else None
            )
            v = val(f, script)
            if theme:
                kind = theme[:5]
                lang = val(props(pr, "lang"), "eastAsia", self.lang).lower()
                code = {
                    "ja": "Jpan",
                    "ko": "Hang",
                    "zh-tw": "Hant",
                    "zh-hk": "Hant",
                }.get(lang, {"ja": "Jpan", "ko": "Hang"}.get(lang[:2], "Hans"))
                v = (
                    self.theme.get(kind + "ea", self.theme.get(kind + code, v))
                    if script == "eastAsia"
                    else self.theme.get(kind + "latin", v)
                    if script != "cs"
                    else v
                )
            if v:
                out[script] = v
        for key in ("sz", "color", "spacing"):
            v = value(pr, key)
            if v:
                out["tracking" if key == "spacing" else key] = v
        for key in ("b", "i", "smallCaps", "caps"):
            n = props(pr, key)
            if n is not None:
                if toggle:
                    if on(n):
                        out[key] = not out.get(key, False)
                else:
                    out[key] = on(n)

    def formats(self, p):
        par, base = {}, {}
        for key, out in [("pPr", par), ("rPr", base)]:
            if self.defaults is not None:
                self.read_props(
                    self.defaults.find(W + key + "Default/" + W + key),
                    out,
                    key == "rPr",
                )
            for s in self.bases(p):
                self.read_props(props(s, key), out, key == "rPr", True)
        self.read_props(props(p, "pPr"), par)
        runs = []
        for r in p.findall(W + "r"):
            text = "".join(t.text or "" for t in r.findall(W + "t")).strip()
            rp = props(r, "rPr")
            if not text or props(rp, "vertAlign") is not None:
                continue
            fmt = base.copy()
            for s in reversed(list(self.chain(value(rp, "rStyle")))):
                self.read_props(props(s, "rPr"), fmt, True, True)
            self.read_props(rp, fmt, True)
            runs.append((r, fmt, text))
        dominant = base.copy()
        for key in set().union(*(fmt for _, fmt, _ in runs)):
            counts = Counter()
            for r, fmt, t in runs:
                if key in fmt or key in FLAGS:
                    counts[fmt.get(key, False)] += len(t)
            if counts:
                dominant[key] = counts.most_common(1)[0][0]
        return par, dominant, runs

    def save(self, out):
        self.data[DOC] = encode(self.root)
        if STY in self.data:
            self.data[STY] = encode(self.styles)
        with zipfile.ZipFile(out, "x", zipfile.ZIP_DEFLATED) as z:
            for n, b in self.data.items():
                z.writestr(n, b)


ATTRS = {
    "spacing": "before after beforeLines afterLines beforeAutospacing afterAutospacing line lineRule".split(),
    "ind": "left leftChars right rightChars start startChars end endChars firstLine firstLineChars hanging hangingChars".split(),
}
FLAGS = ("b", "i", "caps", "smallCaps")
FONTS = ("ascii", "hAnsi", "eastAsia", "cs")


def page(s):
    out = {}
    for tag, keys in [
        ("pgSz", ("w", "h", "orient")),
        ("pgMar", ("top", "right", "bottom", "left", "header", "footer", "gutter")),
    ]:
        elem = props(s, tag)
        if elem is not None:
            out[tag] = {k: val(elem, k) for k in keys if val(elem, k) is not None}
    if "pgSz" in out:
        out["pgSz"].setdefault("orient", "portrait")
    return out
