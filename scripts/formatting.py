"""Constrained profile writer and independent post-write checks."""

import re
from collections import Counter

from roles import LABELS
from wordml import (
    ATTRS,
    DOC,
    ET,
    FLAGS,
    FONTS,
    PORDER,
    RORDER,
    SORDER,
    STY,
    W,
    dump,
    ensure,
    nearest,
    page,
    props,
    setv,
    sha,
    val,
    value,
    xml,
)

PBOOL = (
    "keepNext",
    "keepLines",
    "pageBreakBefore",
    "widowControl",
    "snapToGrid",
    "contextualSpacing",
    "adjustRightInd",
)
PKEYS = (
    set(PBOOL) | set(sum(ATTRS.values(), [])) | {"jc", "outlineLvl", "textAlignment"}
)
RKEYS = set(FONTS + FLAGS) | {"color", "sz", "tracking"}


def validate(t):
    if t.get("schema") != "taionis-word/1" or not t.get("roles"):
        raise ValueError("Expected a taionis-word/1 profile")
    for role, rule in t["roles"].items():
        if role not in LABELS or role == "skip":
            raise ValueError("Unknown role " + role)
        for group, allowed in [("p", PKEYS), ("r", RKEYS)]:
            for k, v in rule.get(group, {}).items():
                if k not in allowed:
                    raise ValueError("Invalid property " + k)
                if k in FLAGS + PBOOL:
                    if not isinstance(v, bool):
                        raise ValueError(k + " must be true or false")
                elif k in FONTS:
                    if not isinstance(v, str) or len(v) > 128:
                        raise ValueError("Invalid font")
                elif k == "color":
                    if not re.fullmatch("auto|[a-fA-F0-9]{6}", str(v)):
                        raise ValueError("Invalid color")
                elif k in ("jc", "lineRule", "textAlignment"):
                    if (
                        v
                        not in {
                            "jc": "left right center both distribute start end mediumKashida numTab highKashida lowKashida thaiDistribute",
                            "lineRule": "exact atLeast auto",
                            "textAlignment": "auto top center baseline bottom",
                        }[k].split()
                    ):
                        raise ValueError("Invalid " + k)
                elif not re.fullmatch(r"-?\d{1,8}|true|false|on|off", str(v)):
                    raise ValueError("Invalid value for " + k)
    for section in t.get("sections", []):
        for tag, attrs in section.items():
            allowed = {
                "pgSz": {"w", "h", "orient"},
                "pgMar": set("top bottom left right header footer gutter".split()),
            }
            if tag not in allowed or set(attrs) - allowed[tag]:
                raise ValueError("Invalid section format")
            for k, v in attrs.items():
                if not (
                    v in ("portrait", "landscape")
                    if k == "orient"
                    else re.fullmatch("-?\\d{1,7}", str(v))
                ):
                    raise ValueError("Invalid page size")
    return t


def set_p(pr, fmt):
    for k in PBOOL + ("jc", "outlineLvl", "textAlignment"):
        if k in fmt:
            setv(pr, k, int(fmt[k]) if k in PBOOL else fmt[k], PORDER)
    for group, keys in ATTRS.items():
        changes = {k: str(fmt[k]) for k in keys if k in fmt}
        if not changes:
            continue
        n = ensure(pr, group, PORDER)
        for subset in (
            ("firstLine", "firstLineChars", "hanging", "hangingChars"),
            ("left", "leftChars", "start", "startChars"),
            ("right", "rightChars", "end", "endChars"),
            ("before", "beforeLines", "beforeAutospacing"),
            ("after", "afterLines", "afterAutospacing"),
        ):
            if set(subset) & changes.keys():
                for k in subset:
                    n.attrib.pop(W + k, None)
        for k, v in changes.items():
            n.set(W + k, v)


def set_r(pr, fmt):
    for key, v in fmt.items():
        if key in FONTS:
            f = ensure(pr, "rFonts", RORDER)
            f.attrib.pop(W + key + "Theme", None)
            if key == "cs":
                f.attrib.pop(W + "cstheme", None)
            f.set(W + key, str(v))
        elif key in FLAGS:
            setv(pr, key, int(v), RORDER)
        elif key == "color":
            color = ensure(pr, "color", RORDER)
            for k in ("themeColor", "themeTint", "themeShade"):
                color.attrib.pop(W + k, None)
            color.set(W + "val", v)
        else:
            setv(pr, "spacing" if key == "tracking" else key, v, RORDER)


def matching(role, profile):
    rules = profile["roles"]
    if role in rules:
        return role
    if role in ("figure_caption", "table_caption") and "caption" in rules:
        return "caption"
    if role in ("references_heading", "abstract_heading") and "h1" in rules:
        return "h1"
    if role in ("abstract", "keywords") and "body" in rules:
        return "body"
    return None


def plan(doc, items, profile, tables=False, pages="auto"):
    validate(profile)
    if doc.path.suffix.lower() != ".docx":
        raise ValueError("Manuscript must be .docx")
    if STY not in doc.data:
        raise ValueError("Missing styles.xml. Re-save a copy in Word or WPS.")
    if on_protected(doc):
        raise ValueError("Editing protection enabled. Use an editable copy.")
    jobs = []
    warnings = list(doc.warnings)
    for d in items:
        role = d["role"]
        key = matching(role, profile)
        if nearest(d["node"], "tbl") is not None and not tables:
            key = None
        if key:
            rule = profile["roles"][key]
            jobs.append(
                {
                    "id": d["id"],
                    "role": role,
                    "rule": key,
                    "preview": d["text"][:72],
                    "why": d["why"],
                    "before": {"p": d["p"], "r": d["r"]},
                    "after": {k: rule.get(k, {}) for k in ("p", "r")},
                }
            )
    mapped = {j["id"] for j in jobs}
    kept = Counter(
        d["role"] if d["role"] != "skip" else d["why"]
        for d in items
        if d["id"] not in mapped
    )
    sections = []
    src = profile.get("sections", [])
    if pages != "keep" and src:
        dest = doc.sections
        if len(src) == len(dest) or (pages == "repeat" and len(src) == 1):
            for i, s in enumerate(dest):
                rule = src[i % len(src)]
                if props(s, "sectPrChange") is not None:
                    warnings.append(f"第 {i + 1} 节含页面修订，已跳过")
                    continue

                def orientation(x):
                    return x.get("pgSz", {}).get("orient", "portrait")

                if (
                    pages == "auto"
                    and len(dest) > 1
                    and orientation(page(s)) != orientation(rule)
                ):
                    warnings.append(f"第 {i + 1} 节横竖方向不一致，已保留")
                else:
                    sections.append({"id": i + 1, "after": rule})
        else:
            warnings.append("范文与稿件节数不同，保留稿件页面设置")
    if any(d["why"] == "field" for d in items):
        warnings.append("含域的整段已跳过，保留引文、目录和交叉引用")
    if kept.get("table_body") or kept.get("table_header"):
        warnings.append("部分或全部表格保持原样")
    if not jobs and not sections:
        raise ValueError("No matching roles or sections to apply")
    if not jobs:
        warnings.append("没有匹配到段落，只调整了页面设置")
    held = [
        dict(id=d["id"], reason=d["why"] if d["role"] == "skip" else d["role"])
        for d in items
        if d["id"] not in mapped
    ]
    return dict(
        jobs=jobs, sections=sections, kept=dict(kept), held=held, warnings=warnings
    )


def on_protected(doc):
    return val(props(doc.settings, "documentProtection"), "enforcement") in (
        "true",
        "1",
        "on",
    )


def add_style(doc, d, rule, cache):
    # Derive from the original paragraph style to retain numbering, borders and tabs.
    base = value(props(d["node"], "pPr"), "pStyle", doc.default)
    role = d["role"]
    key = (base, role)
    if key in cache:
        return cache[key]
    ident = "TW" + sha(dump([base, role, rule]).encode())[:12]
    stem = "Taionis " + LABELS[role]
    name = stem
    names = {value(s, "name", "").casefold() for s in doc.styles.findall(W + "style")}
    index = 1
    while name.casefold() in names:
        index += 1
        name = stem + " (" + str(index) + ")"
    node = ET.Element(
        W + "style",
        {W + "type": "paragraph", W + "styleId": ident, W + "customStyle": "1"},
    )
    ET.SubElement(node, W + "name", {W + "val": name})
    if base in doc.ids:
        ET.SubElement(node, W + "basedOn", {W + "val": base})
    ET.SubElement(node, W + "qFormat")
    set_p(ET.SubElement(node, W + "pPr"), rule["p"])
    # Bold, italic and capitals toggle in style hierarchies. Emit a toggle only on change.
    inherited = {}
    for s in doc.bases(d["node"]):
        doc.read_props(props(s, "rPr"), inherited, True, True)
    rf = rule["r"].copy()
    for flag in FLAGS:
        if flag in rf:
            if rf[flag] == inherited.get(flag, False):
                rf.pop(flag)
            else:
                rf[flag] = True
    set_r(ET.SubElement(node, W + "rPr"), rf)
    if ident in doc.ids:
        raise ValueError("Style conflict: use an unformatted source")
    doc.styles.append(node)
    cache[key] = ident
    return ident


def apply(doc, items, task, progress=None):
    cache = {}
    exceptions = Counter()
    for pos, j in enumerate(task["jobs"], 1):
        d = items[j["id"] - 1]
        p = d["node"]
        rule = j["after"]
        sid = add_style(doc, d, rule, cache)
        pp = ensure(p, "pPr")
        setv(pp, "pStyle", sid, PORDER)
        # Clear directly competing properties; let Word edit the new named style globally.
        for k in PBOOL + ("jc", "outlineLvl", "textAlignment"):
            e = props(pp, k)
            if k in rule["p"] and e is not None:
                pp.remove(e)
        for group, keys in ATTRS.items():
            e = props(pp, group)
            if e is None:
                continue
            if any(k in rule["p"] for k in keys):
                competing = set(rule["p"])
                for subset in (
                    ("firstLine", "firstLineChars", "hanging", "hangingChars"),
                    ("left", "leftChars", "start", "startChars"),
                    ("right", "rightChars", "end", "endChars"),
                    ("before", "beforeLines", "beforeAutospacing"),
                    ("after", "afterLines", "afterAutospacing"),
                ):
                    if competing.intersection(subset):
                        competing.update(subset)
                for k in keys:
                    if k in competing:
                        e.attrib.pop(W + k, None)
                if not e.attrib:
                    pp.remove(e)
        for r, fmt, t in d["runs"]:
            rp = props(r, "rPr")
            if rp is None:
                continue
            if value(rp, "rStyle") or props(rp, "vanish") is not None:
                exceptions["character_style"] += 1
                continue
            for key in rule["r"]:
                if key in FONTS:
                    f = props(rp, "rFonts")
                    if f is not None:
                        for k in (
                            key,
                            key + "Theme",
                            *(["cstheme"] if key == "cs" else []),
                        ):
                            f.attrib.pop(W + k, None)
                        if not f.attrib:
                            rp.remove(f)
                else:
                    n = props(rp, "spacing" if key == "tracking" else key)
                    if n is None:
                        continue
                    if key in (*FLAGS, "color", "sz") and fmt.get(key) != d["r"].get(
                        key
                    ):
                        exceptions["local_emphasis"] += 1
                        continue
                    rp.remove(n)
            if not len(rp) and not rp.attrib:
                r.remove(rp)
        if progress:
            progress(pos)
    for sec in task["sections"]:
        s = doc.sections[sec["id"] - 1]
        for tag, attrs in sec["after"].items():
            e = ensure(s, tag, SORDER)
            if tag == "pgSz":
                e.attrib.pop(W + "code", None)
            for key, v in attrs.items():
                e.set(W + key, str(v))
    return dict(exceptions)


def invariant(doc):
    # Compare content, relationships and complex objects independently of permitted formatting edits.
    root = xml(doc.data[DOC])
    for p in root.iter(W + "p"):
        if nearest(p, "p") is not None:
            continue
        pp = props(p, "pPr")
        if pp is not None:
            for n in list(pp):
                if n.tag in [
                    W + k
                    for k in (
                        *PBOOL,
                        "pStyle",
                        "ind",
                        "spacing",
                        "jc",
                        "outlineLvl",
                        "textAlignment",
                    )
                ]:
                    pp.remove(n)
            if not len(pp) and not pp.attrib:
                p.remove(pp)
        for r in p.findall(W + "r"):
            rp = props(r, "rPr")
            if rp is None:
                continue
            for n in list(rp):
                if n.tag in [
                    W + k for k in (*FLAGS, "rFonts", "sz", "color", "spacing")
                ]:
                    rp.remove(n)
            if not len(rp) and not rp.attrib:
                r.remove(rp)
    for s in root.iter(W + "sectPr"):
        for tag in ("pgSz", "pgMar"):
            e = props(s, tag)
            if e is not None:
                s.remove(e)
    return sha(ET.tostring(root, method="c14n")), {
        k: sha(v) for k, v in doc.data.items() if k not in (DOC, STY)
    }


def protected_xml(p):
    # Section geometry is independent even if attached to an otherwise untouched paragraph.
    from copy import deepcopy

    p = deepcopy(p)
    for s in p.iter(W + "sectPr"):
        for tag in ("pgSz", "pgMar"):
            e = props(s, tag)
            if e is not None:
                s.remove(e)
    return ET.tostring(p, method="c14n")


def check(before, after, task):
    if invariant(before) != invariant(after):
        raise ValueError("Content or auxiliary parts changed")
    if len(before.paras) != len(after.paras):
        raise ValueError("Paragraph count changed")
    for k, node in before.ids.items():
        if k not in after.ids or ET.tostring(node, method="c14n") != ET.tostring(
            after.ids[k], method="c14n"
        ):
            raise ValueError("Original style changed")
    errors = []
    covered = {j["id"] for j in task["jobs"]}
    for i, (p, q) in enumerate(zip(before.paras, after.paras), 1):
        if i not in covered and protected_xml(p) != protected_xml(q):
            raise ValueError("Protected paragraph changed: " + str(i))
    for j in task["jobs"]:
        p = after.paras[j["id"] - 1]
        fmt, run, _ = after.formats(p)
        for group, actual in [("p", fmt), ("r", run)]:
            for k, v in j["after"][group].items():
                if str(actual.get(k, False if k in FLAGS else None)) != str(v):
                    errors.append(
                        dict(id=j["id"], key=k, expected=v, actual=actual.get(k))
                    )
    for sec in task["sections"]:
        real = page(after.sections[sec["id"] - 1])
        for tag, attrs in sec["after"].items():
            for k, v in attrs.items():
                if real.get(tag, {}).get(k) != str(v):
                    errors.append({"section": sec["id"], "key": k})
    return dict(
        content_unchanged=True,
        other_parts=len(before.data) - 2,
        checked=len(covered),
        sections=len(task["sections"]),
        deviations=errors,
    )
