"""Role proposals are local hints. The agent can correct them by paragraph ID."""

import json
import re
from collections import Counter

from wordml import FLAGS, W, common, dump, nearest, page, props, val, value

LABELS = dict(
    title="标题",
    subtitle="副标题",
    abstract_heading="摘要标题",
    abstract="摘要",
    keywords="关键词",
    body="正文",
    figure="插图",
    figure_caption="图题",
    table_caption="表题",
    table_header="表头",
    table_body="表格",
    references_heading="文献标题",
    reference="参考文献",
    caption="题注",
    list="列表",
    skip="保留",
    **{"h" + str(i): str(i) + " 级标题" for i in range(1, 10)},
)


def role_style(name):
    if name.startswith("Taionis "):
        label = re.sub(r" (?:[0-9a-f]{6}|\(\d+\))$", "", name[8:])
        return next((k for k, v in LABELS.items() if v == label), None)
    key = re.sub(r"[\s_-]+", "", name).lower()
    m = re.fullmatch(r"(?:heading|标题|標題|标题级别)([1-9])", key)
    if m:
        return "h" + m[1]
    return {
        "title": "title",
        "标题": "title",
        "題名": "title",
        "论文题目": "title",
        "subtitle": "subtitle",
        "副标题": "subtitle",
        "caption": "caption",
        "题注": "caption",
        "bibliography": "reference",
        "references": "reference",
        "参考文献条目": "reference",
        "abstract": "abstract",
        "摘要": "abstract",
        "keywords": "keywords",
        "关键词": "keywords",
    }.get(key)


def visual_text(p):
    return "".join(
        t.text or "" for t in p.iter(W + "t") if nearest(t, "p") is p
    ).strip()


def rows(doc, overrides=None):
    overrides = overrides or {}
    bad = set(overrides) - set(map(str, range(1, len(doc.paras) + 1)))
    if bad:
        raise ValueError("Unknown paragraph ids: " + str(bad))
    data = []
    for p in doc.paras:
        par, fmt, runs = doc.formats(p)
        sid = value(props(p, "pPr"), "pStyle", doc.default)
        name = value(doc.ids.get(sid), "name", sid)
        data.append((p, visual_text(p), name, par, fmt, runs))
    sizes = [
        fmt["sz"]
        for p, t, _, _, fmt, _ in data
        if len(t) > 30 and "sz" in fmt and nearest(p, "tbl") is None
    ]
    normal = int(common(sizes)) if sizes else 22
    zone = None
    seen = 0
    field_depth = 0
    result = []
    for i, (p, t, name, par, fmt, runs) in enumerate(data, 1):
        hard = None
        style = role_style(name)
        outline = par.get("outlineLvl", "9")
        level = (
            "h" + str(int(outline) + 1)
            if outline.isdigit() and int(outline) < 9
            else None
        )
        compact = re.sub(r"\s", "", t).lower()
        table = nearest(p, "tbl")
        field = field_depth > 0
        for n in p.iter(W + "fldChar"):
            kind = val(n, "fldCharType")
            field = True
            field_depth = max(0, field_depth + {"begin": 1, "end": -1}.get(kind, 0))
        if field or any(
            p.find(".//" + W + x) is not None for x in ("fldSimple", "instrText")
        ):
            hard = "field"
        elif any(
            nearest(p, x) is not None or p.find(".//" + W + x) is not None
            for x in (
                "sdt",
                "ins",
                "del",
                "moveFrom",
                "moveTo",
                "pPrChange",
                "rPrChange",
                "sectPrChange",
            )
        ):
            hard = "revision/control"
        elif re.match(r"^(toc|目录|目次|索引|index)\s*\d*$", name, re.I) or compact in (
            "目录",
            "contents",
            "tableofcontents",
        ):
            hard = "toc"
        elif not t and any(
            p.find(".//" + W + x) is not None for x in ("drawing", "pict")
        ):
            pass
        elif not t:
            hard = "empty/math"
        if hard:
            role, why = "skip", hard
        elif table is not None:
            tr = nearest(p, "tr")
            header = tr is not None and (
                tr is table.find(W + "tr")
                or props(props(tr, "trPr"), "tblHeader") is not None
            )
            role, why = ("table_header" if header else "table_body"), "table"
        elif not t:
            role, why = "figure", "drawing"
        elif compact in (
            "参考文献",
            "主要参考文献",
            "references",
            "bibliography",
            "literaturecited",
            "references:",
            "参考文献：",
        ):
            role, why = "references_heading", "section"
            zone = "refs"
        elif compact in (
            "摘要",
            "中文摘要",
            "英文摘要",
            "abstract",
            "abstract:",
            "摘要：",
        ):
            role, why = "abstract_heading", "section"
            zone = "abstract"
        elif re.match(r"^(?:摘\s*要|abstract)\s*[:：.\s]", t, re.I):
            role, why = "abstract", "prefix"
        elif re.match(r"^(?:关\s*键\s*[词字]|key\s*words?)\s*[:：.\s]", t, re.I):
            role, why = "keywords", "prefix"
            zone = None
        elif re.match(
            r"^(?:图|附图|figure|fig\.)\s*[SＡ-ＺA-Z]?\d+(?:[.\-–－]\d+)*(?:$|[：:．.）)\s、])",
            t,
            re.I,
        ) and not re.match(r"^[图表]\s*\d+\s*(?:显示|表明|中|为|给出|所示)", t):
            role, why = "figure_caption", "caption prefix"
        elif re.match(
            r"^(?:表|附表|table)\s*[SA-Z]?\d+(?:[.\-–－]\d+)*(?:$|[：:．.）)\s、])",
            t,
            re.I,
        ) and not re.match(r"^表\s*\d+\s*(?:显示|表明|中|为|给出|所示)", t):
            role, why = "table_caption", "caption prefix"
        elif style or level:
            role, why = style or level, "style"
        elif compact in (
            "引言",
            "前言",
            "绪论",
            "研究背景",
            "结果",
            "讨论",
            "结论",
            "结语",
            "致谢",
            "附录",
            "材料与方法",
            "方法",
            "introduction",
            "methods",
            "materialsandmethods",
            "results",
            "discussion",
            "conclusions",
            "conclusion",
            "acknowledgments",
            "acknowledgements",
            "appendix",
            "supplementaryinformation",
        ):
            role, why = "h1", "section"
        elif re.match(
            r"^(?:附录|appendix)\s*[A-Z一二三四五六七八九十0-9](?:\s|$)", t, re.I
        ):
            role, why = "h1", "section"
        elif zone == "refs" or re.match(r"^\[\d+\]\s*.+", t):
            role, why = "reference", "bibliography"
        elif props(props(p, "pPr"), "numPr") is not None or re.match(
            r"^(?:list|列表|项目符号)", name, re.I
        ):
            role, why = "list", "numbering"
        elif len(t) < 90 and re.match(r"^第[一二三四五六七八九十百零〇\d]+[章节篇]", t):
            role, why = ("h2" if re.match("^第.+?节", t) else "h1"), "number"
        elif len(t) < 80 and re.match(r"^[一二三四五六七八九十]+[、.]", t):
            role, why = "h1", "number"
        elif len(t) < 80 and re.match(r"^[（(][一二三四五六七八九十]+[）)]", t):
            role, why = "h2", "number"
        elif (
            len(t) < 85
            and re.match(
                r"^\d+(?:[.．]\d+){0,8}(?:[.、．]?\s+|[、．]|[\u4e00-\u9fff])", t
            )
            and not re.search(r"[。；;！？]$", t)
        ):
            m = re.match(r"^\d+(?:[.．]\d+)*", t)
            role, why = "h" + str(1 + len(re.findall("[.．]", m[0]))), "number"
        elif (
            not seen
            and len(t) < 140
            and (
                par.get("jc") == "center"
                or int(fmt.get("sz", 0)) >= normal + 6
                or fmt.get("b")
            )
        ):
            role, why = "title", "appearance"
        elif (
            len(t) < 70
            and fmt.get("b")
            and int(fmt.get("sz", 0)) >= normal + 2
            and not re.search(r"[.。；;：:]$", t)
        ):
            role, why = "h2", "appearance"
        elif zone == "abstract":
            role, why = "abstract", "section context"
        else:
            role, why = "body", "fallback"
        if str(i) in overrides:
            new = overrides[str(i)]
            if new not in LABELS or (hard and new != "skip"):
                raise ValueError("Protected or invalid role at " + str(i))
            role, why = new, "override"
        if (
            role.startswith("h")
            or role == "title"
            or role == "body"
            and why == "override"
        ):
            zone = None
        if role == "references_heading":
            zone = "refs"
        if role == "abstract_heading":
            zone = "abstract"
        if t and not hard:
            seen += 1
        result.append(
            dict(
                id=i,
                role=role,
                why=why,
                text=t,
                style=name,
                p=par,
                r=fmt,
                node=p,
                runs=runs,
            )
        )
    return result


def inspect_rows(items, limit=72):
    return [
        dict(
            id=d["id"],
            role=d["role"],
            why=d["why"],
            style=d["style"],
            preview=d["text"][:limit],
            p=d["p"],
            r=d["r"],
        )
        for d in items
    ]


def summarize(items):
    return dict(Counter(d["role"] for d in items))


def learn(doc, items, picks=None):
    picks = picks or {}
    rules = {}
    for role in summarize(items):
        if role in ("skip", "list"):
            continue
        samples = [d for d in items if d["role"] == role]

        def norm(d):
            p = d["p"].copy()
            r = d["r"].copy()
            p.setdefault("jc", "left")
            if not any(
                x in p
                for x in ("firstLine", "firstLineChars", "hanging", "hangingChars")
            ):
                p["firstLine"] = "0"
            for k in ("left", "right"):
                if not any(
                    a in p
                    for a in (
                        k,
                        k + "Chars",
                        "start" if k == "left" else "end",
                        "startChars" if k == "left" else "endChars",
                    )
                ):
                    p[k] = "0"
            for k in ("before", "after"):
                if k + "Lines" not in p:
                    p.setdefault(k, "0")
            p.setdefault("line", "240")
            p.setdefault("lineRule", "auto")
            if role.startswith("h"):
                p["outlineLvl"] = str(int(role[1]) - 1)
            if role == "figure":
                r = {}
            else:
                for k in FLAGS:
                    r.setdefault(k, False)
                r.setdefault("color", "auto")
                r.setdefault("tracking", "0")
            return {"p": p, "r": r}

        counts = Counter(dump(norm(d)) for d in samples)
        pick, num = counts.most_common(1)[0]
        if role in picks:
            chosen = next((d for d in samples if d["id"] == picks[role]), None)
            if chosen is None:
                raise ValueError("Example ID does not match role " + role)
            pick = dump(norm(chosen))
            num = counts[pick]
        rule = json.loads(pick)
        rule.update(
            samples=len(samples),
            matches=num,
            example=next(d["id"] for d in samples if dump(norm(d)) == pick),
        )
        rules[role] = rule
    if set(picks) - set(rules):
        raise ValueError("Selected role not found")
    if not rules:
        raise ValueError(
            "No usable sample paragraphs. Provide a filled reference document."
        )
    return {
        "schema": "taionis-word/1",
        "roles": rules,
        "sections": [page(s) for s in doc.sections],
    }
