#!/usr/bin/env python3
"""扫描论文初稿中的结构化线索，把需要人判断的问题定位到段落。

用法:
    python3 scan_draft.py <draft.docx|draft.md|draft.txt> [--section 名称]

输出为中文纯文本报告，分十个区块。脚本只负责定位和计数，是否算问题由审稿人判断。
"""

import argparse
import re
import statistics
import sys
import zipfile
from pathlib import Path

NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

# ---------- 词表 ----------

TRANSITIONS = [
    "值得注意的是", "需要指出的是", "不难发现", "综上所述", "总而言之", "总的来说",
    "由此可见", "换言之", "换句话说", "进一步来说", "具体而言", "具体来说",
    "首先", "其次", "再次", "最后", "一方面", "另一方面",
    "与此同时", "此外", "另外", "不仅如此", "更重要的是",
]

BUZZWORDS = [
    "赋能", "抓手", "闭环", "助力", "打造", "深度赋能", "全面赋能", "强力支撑",
    "深刻变革", "全方位", "多维度", "系统性", "具有重要意义", "具有重要价值",
    "起到积极作用", "产生深远影响", "提供了有力支撑", "奠定了坚实基础",
    "注入了新动能", "开辟了新路径", "具有广阔前景",
]

ABSOLUTES = [
    "完全证明", "充分证明", "足以证明", "必然导致", "必然引起", "毫无疑问",
    "毋庸置疑", "绝对", "彻底解决", "彻底改变", "完全一致", "完全相同",
    "极大提升", "极大改善", "显著提升", "显著改善", "显著优于", "远远高于",
    "无一例外", "从根本上", "决定性地",
]

HEDGES = [
    "一定程度上", "某种程度上", "相对来说", "相对而言", "或多或少",
    "在某种意义上", "可以说", "似乎", "或许", "可能", "大概", "基本",
    "较为", "一定程度上可以说",
]

AI_META = [
    "由ai生成", "由 ai 生成", "ai生成", "ai 生成", "由人工智能生成",
    "chatgpt", "gpt-4", "gpt4", "claude", "文心一言", "通义千问", "kimi",
    "deepseek", "豆包", "生成式", "本段由", "此处由", "以上内容由",
    "以下内容由", "ai辅助", "ai 辅助", "ai润色", "ai 润色", "ai改写",
]

PLACEHOLDERS = [
    "[待补充]", "[待填]", "[todo]", "todo", "待补充", "待完善", "待核实",
    "此处插入", "此处补充", "xxx", "XXX", "某某", "略", "……略",
]

MARKDOWN_RESIDUE = ["**", "##", "###", "```", "|---", "- [ ]", "&nbsp;", "<br>"]

FIGURE_REF = re.compile(r"(图|表)\s*([0-9]+)\s*[-－—.．]\s*([0-9]+)")
FIGURE_CAPTION = re.compile(r"^\s*(图|表)\s*([0-9]+)\s*[-－—.．]\s*([0-9]+)")
FIGURE_CHAPTERED = re.compile(r"^\s*(图|表)\s*([0-9]+)\s*$")

PERCENT = re.compile(r"([0-9]+(?:\.[0-9]+)?)\s*%")
SAMPLE_SIZE = re.compile(r"([Nn])\s*=\s*([0-9]+)")
COUNT_UNIT = re.compile(r"([0-9]+)\s*(份|人|名|位|个样本|个对象|家企业|家单位)")

ASCII_PUNCT_IN_CN = re.compile(r"[\u4e00-\u9fa5][:;,]|[:;,]\(?[\u4e00-\u9fa5]")

CN_NUM = "一二三四五六七八九十"


# ---------- 读取 ----------

def iter_block_items(doc):
    """按文档顺序产出 ('p', paragraph) 与 ('tbl', table)。"""
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    body = doc.element.body
    p_idx = 0
    t_idx = 0
    for child in body.iterchildren():
        if child.tag == NS + "p":
            yield "p", Paragraph(child, doc), p_idx
            p_idx += 1
        elif child.tag == NS + "tbl":
            yield "tbl", Table(child, doc), t_idx
            t_idx += 1


def load_docx(path):
    import docx

    d = docx.Document(str(path))
    paras, tables = [], []
    for kind, obj, idx in iter_block_items(d):
        if kind == "p":
            paras.append({"idx": idx, "text": obj.text, "style": obj.style.name if obj.style is not None else ""})
        else:
            rows = []
            for row in obj.rows:
                rows.append([c.text.strip() for c in row.cells])
            tables.append({"idx": idx, "rows": rows})
    return paras, tables


def load_plain(path):
    raw = path.read_text(encoding="utf-8", errors="ignore")
    lines = raw.splitlines()
    paras = [{"idx": i, "text": ln, "style": ""} for i, ln in enumerate(lines)]
    return paras, []


def docx_extras(path):
    """直接读 zip，抓批注、修订、高亮、彩色字体。"""
    out = {"comments": [], "ins": 0, "del": 0, "highlight": 0, "colors": {}, "meta": {}}
    try:
        with zipfile.ZipFile(path) as z:
            names = z.namelist()
            if "docProps/core.xml" in names:
                core = z.read("docProps/core.xml").decode("utf-8", "ignore")
                for tag, key in (("dc:creator", "作者"), ("cp:lastModifiedBy", "最后修改人"),
                                 ("dcterms:created", "创建时间"), ("dcterms:modified", "修改时间")):
                    m = re.search(rf"<{tag}[^>]*>(.*?)</{tag}>", core, re.S)
                    if m and m.group(1).strip():
                        out["meta"][key] = m.group(1).strip()
            if "docProps/app.xml" in names:
                app = z.read("docProps/app.xml").decode("utf-8", "ignore")
                m = re.search(r"<Application>(.*?)</Application>", app, re.S)
                if m:
                    out["meta"]["生成工具"] = m.group(1).strip()
            if "word/comments.xml" in names:
                xml = z.read("word/comments.xml").decode("utf-8", "ignore")
                for cmt in re.findall(r"<w:comment\b.*?</w:comment>", xml, re.S):
                    texts = re.findall(r"<w:t[^>]*>(.*?)</w:t>", cmt, re.S)
                    body = "".join(texts).strip()
                    author = re.search(r'w:author="([^"]*)"', cmt)
                    if body:
                        out["comments"].append((author.group(1) if author else "", body))
            if "word/document.xml" in names:
                xml = z.read("word/document.xml").decode("utf-8", "ignore")
                out["ins"] = len(re.findall(r"<w:ins\b", xml))
                out["del"] = len(re.findall(r"<w:del\b", xml))
                out["highlight"] = len(re.findall(r'<w:highlight w:val="(?!none)', xml))
                for val in re.findall(r'<w:color w:val="([0-9A-Fa-f]{6})"', xml):
                    v = val.upper()
                    if v not in ("000000", "AUTO", "FFFFFF"):
                        out["colors"][v] = out["colors"].get(v, 0) + 1
    except Exception as exc:  # noqa: BLE001
        out["error"] = str(exc)
    return out


# ---------- 扫描 ----------

def scan(paras, tables):
    r = {}

    # 1 图表编号
    caps, refs = [], []
    for p in paras:
        t = p["text"].strip()
        if not t:
            continue
        m = FIGURE_CAPTION.match(t)
        if m:
            caps.append((f"{m.group(1)}{m.group(2)}-{m.group(3)}", p["idx"], t[:60]))
        for m in FIGURE_REF.finditer(t):
            key = f"{m.group(1)}{m.group(2)}-{m.group(3)}"
            if not (FIGURE_CAPTION.match(t) and m.start() < 6):
                refs.append((key, p["idx"], t[:60]))
    r["captions"] = caps
    r["refs"] = refs

    # 2 数字线索
    percents, samples, counts = [], [], []
    for p in paras:
        t = p["text"]
        for m in PERCENT.finditer(t):
            percents.append((m.group(1), p["idx"], clip(t, m.start())))
        for m in SAMPLE_SIZE.finditer(t):
            samples.append((f"{m.group(1)}={m.group(2)}", p["idx"], clip(t, m.start())))
        for m in COUNT_UNIT.finditer(t):
            counts.append((f"{m.group(1)}{m.group(2)}", p["idx"], clip(t, m.start())))
    r["percents"] = percents
    r["samples"] = samples
    r["counts"] = counts

    # 3 表格数值列求和
    table_sums = []
    for tb in tables:
        rows = [row for row in tb["rows"] if any(c for c in row)]
        if len(rows) < 2:
            continue
        width = max(len(row) for row in rows)
        cols = []
        for ci in range(width):
            vals = []
            ok = True
            for row in rows[1:]:
                cell = row[ci] if ci < len(row) else ""
                num = to_number(cell)
                if num is None:
                    ok = False
                    break
                vals.append(num)
            if ok and vals:
                cols.append({"col": ci, "n": len(vals), "sum": round(sum(vals), 4),
                             "min": min(vals), "max": max(vals)})
        if cols:
            table_sums.append({"table": tb["idx"], "header": rows[0], "rows": len(rows) - 1, "cols": cols})
    r["table_sums"] = table_sums

    # 4 词表命中
    r["hits"] = {}
    for name, words in (("过渡语", TRANSITIONS), ("空泛大词", BUZZWORDS),
                        ("绝对化", ABSOLUTES), ("限定词", HEDGES),
                        ("AI元信息", AI_META), ("占位符", PLACEHOLDERS)):
        found = []
        for p in paras:
            low = p["text"].lower()
            for w in words:
                start = 0
                while True:
                    pos = low.find(w.lower(), start)
                    if pos < 0:
                        break
                    found.append((w, p["idx"], clip(p["text"], pos)))
                    start = pos + len(w)
        r["hits"][name] = found

    # 5 段落节奏
    lens = [(p["idx"], len(re.sub(r"\s", "", p["text"]))) for p in paras if len(re.sub(r"\s", "", p["text"])) >= 15]
    r["para_lens"] = lens
    if len(lens) >= 4:
        vals = [x[1] for x in lens]
        mean = statistics.mean(vals)
        sd = statistics.pstdev(vals)
        r["rhythm"] = {"count": len(vals), "mean": round(mean, 1), "sd": round(sd, 1),
                       "cv": round(sd / mean, 3) if mean else 0}
        flat = []
        for i in range(len(lens) - 2):
            trio = [lens[i][1], lens[i + 1][1], lens[i + 2][1]]
            if max(trio) - min(trio) <= 12:
                flat.append((lens[i][0], trio))
        r["flat_runs"] = flat
    else:
        r["rhythm"] = None
        r["flat_runs"] = []

    # 6 标点
    ascii_hits, half = [], 0
    cn_comma, en_comma = 0, 0
    for p in paras:
        t = p["text"]
        cn_comma += t.count("，")
        en_comma += t.count(",")
        for m in ASCII_PUNCT_IN_CN.finditer(t):
            ascii_hits.append((p["idx"], clip(t, m.start(), 24)))
    r["punct"] = {"ascii": ascii_hits, "cn_comma": cn_comma, "en_comma": en_comma}

    # 7 Markdown 残留
    md = []
    for p in paras:
        for tok in MARKDOWN_RESIDUE:
            if tok in p["text"]:
                pos = p["text"].find(tok)
                md.append((tok, p["idx"], clip(p["text"], pos)))
    r["markdown"] = md

    # 8 章节标题
    ANCHORS = ["摘要", "abstract", "关键词", "引言", "绪论", "文献综述", "研究设计",
               "研究方法", "研究结果", "数据分析", "讨论", "结论", "结语", "研究结论",
               "参考文献", "致谢", "附录"]
    heads = []
    for p in paras:
        raw = p["text"].strip()
        if not raw:
            continue
        t = re.sub(r"^#{1,4}\s*", "", raw).strip()
        if not t or len(t) > 40:
            continue
        hit = (
            re.match(rf"^第\s*[{CN_NUM}0-9]+\s*[章节部分]", t)
            or re.match(r"^[0-9]+(\.[0-9]+){0,2}\s+\S", t)
            or t.lower() in ANCHORS
            or raw.startswith("#")
        )
        if hit:
            heads.append((p["idx"], raw))
    r["headings"] = heads

    # 8.1 样本量冲突，同一单位在不同段落出现不同数值才提示
    buckets = {}
    for v, idx, _ in r["counts"]:
        m = re.fullmatch(r"([0-9]+)(.*)", v)
        if m:
            buckets.setdefault(m.group(2), {}).setdefault(m.group(1), set()).add(idx)
    conflict = {}
    for unit, vals in buckets.items():
        if len(vals) < 2:
            continue
        where = set()
        for idxs in vals.values():
            where |= idxs
        if len(where) >= 2:
            conflict[unit] = {k: sorted(v) for k, v in vals.items()}
    r["conflict"] = conflict

    # 9 重复表述
    grams = []
    for p in paras:
        t = re.sub(r"[^\u4e00-\u9fa5A-Za-z0-9]", "", p["text"])
        if len(t) >= 20:
            grams.append((p["idx"], {t[i:i + 6] for i in range(len(t) - 5)}))
    dupes = []
    for i in range(len(grams)):
        for j in range(i + 1, len(grams)):
            a, b = grams[i][1], grams[j][1]
            if not a or not b:
                continue
            jac = len(a & b) / len(a | b)
            if jac >= 0.45:
                dupes.append((grams[i][0], grams[j][0], round(jac, 2)))
    r["dupes"] = dupes

    return r


def to_number(cell):
    if cell is None:
        return None
    s = cell.strip().replace(",", "").replace("，", "")
    if not s:
        return None
    m = re.fullmatch(r"(-?[0-9]+(?:\.[0-9]+)?)\s*%?", s)
    if not m:
        return None
    return float(m.group(1))


def clip(text, pos, width=34):
    s = max(0, pos - width // 2)
    e = min(len(text), pos + width)
    frag = text[s:e].replace("\n", " ")
    return ("…" if s > 0 else "") + frag + ("…" if e < len(text) else "")


# ---------- 输出 ----------

def emit(r, extras, path):
    out = []
    add = out.append

    add(f"# 初稿扫描报告  {path.name}")
    add("")

    # 1
    add("## 1 图表编号")
    if not r["captions"] and not r["refs"]:
        add("未发现「图x-y」「表x-y」形式的编号。")
    else:
        add(f"图题表题 {len(r['captions'])} 处，正文引用 {len(r['refs'])} 处。")
        cap_keys = [c[0] for c in r["captions"]]
        ref_keys = [f[0] for f in r["refs"]]
        add("")
        add("图题表题清单")
        for k, idx, t in r["captions"]:
            add(f"  - {k}  [段{idx}]  {t}")
        dup = {k for k in cap_keys if cap_keys.count(k) > 1}
        if dup:
            add(f"  ! 重复编号  {', '.join(sorted(dup))}")
        missing = sorted({k for k in ref_keys if k not in cap_keys})
        if missing:
            add(f"  ! 正文引用但找不到对应题注  {', '.join(missing)}")
        unused = sorted({k for k in cap_keys if k not in ref_keys})
        if unused:
            add(f"  ! 有题注但正文从未引用  {', '.join(unused)}")
        order = []
        for k in cap_keys:
            if k not in [o[0] for o in order]:
                order.append((k, cap_keys.index(k)))
        add("")
        add("编号出现顺序  " + " → ".join(k for k, _ in order))

    # 2
    add("")
    add("## 2 数字与样本量")
    add(f"百分比 {len(r['percents'])} 处，样本量写法 {len(r['samples'])} 处，频数写法 {len(r['counts'])} 处。")
    if r["percents"]:
        add("")
        add("百分比清单（同一指标在不同位置的说法要能对上）")
        for v, idx, t in r["percents"][:80]:
            add(f"  - {v}%  [段{idx}]  {t}")
    if r["samples"]:
        add("")
        add("样本量写法")
        for v, idx, t in r["samples"]:
            add(f"  - {v}  [段{idx}]  {t}")
    if r["counts"]:
        add("")
        add("频数写法")
        for v, idx, t in r["counts"][:60]:
            add(f"  - {v}  [段{idx}]  {t}")
    if r.get("conflict"):
        add("")
        for unit, vals in r["conflict"].items():
            detail = "  ".join(f"{k}→段{','.join(map(str, v))}" for k, v in vals.items())
            add(f"  ! 同单位「{unit}」在不同段落出现不同数值  {detail}  核对是否指向同一总体")

    # 3
    add("")
    add("## 3 表格数值列求和")
    if not r["table_sums"]:
        add("未发现可整列求和的数值表。")
    for tb in r["table_sums"]:
        add("")
        add(f"表{tb['table']}  数据行 {tb['rows']} 行  表头 {tb['header']}")
        for c in tb["cols"]:
            flag = ""
            if c["n"] >= 3 and c["max"] <= 100:
                if 99 <= c["sum"] <= 101:
                    flag = "  ← 合计约等于100，符合百分比列"
                elif c["sum"] > 100:
                    flag = "  ← 合计超过100，若是百分比列需要核对"
                elif c["sum"] < 90:
                    flag = "  ← 合计不足90，若是百分比列可能漏项"
            add(f"  - 第{c['col'] + 1}列  n={c['n']}  合计={c['sum']}  范围 {c['min']}~{c['max']}{flag}")

    # 4
    add("")
    add("## 4 词表命中")
    for name, hits in r["hits"].items():
        if not hits:
            add(f"- {name}  0 处")
            continue
        add(f"- {name}  {len(hits)} 处")
        seen = {}
        for w, idx, t in hits:
            seen.setdefault(w, []).append(idx)
        for w, idxs in sorted(seen.items(), key=lambda x: -len(x[1])):
            add(f"    {w} × {len(idxs)}  [段 {', '.join(map(str, idxs[:12]))}]")

    # 5
    add("")
    add("## 5 段落节奏")
    if r["rhythm"]:
        rh = r["rhythm"]
        add(f"正文段落 {rh['count']} 段，平均 {rh['mean']} 字，标准差 {rh['sd']}，变异系数 {rh['cv']}")
        if rh["count"] >= 15 and rh["cv"] < 0.28:
            add("  ! 段落长度高度接近，读起来像流水线产物，需要拆合处理")
        if r["flat_runs"]:
            add(f"  ! 连续三段长度差不超过12字的位置 {len(r['flat_runs'])} 处")
            for idx, trio in r["flat_runs"][:10]:
                add(f"      [段{idx} 起] {trio}")

    # 6
    add("")
    add("## 6 标点")
    add(f"全角逗号 {r['punct']['cn_comma']} 个，半角逗号 {r['punct']['en_comma']} 个")
    if r["punct"]["ascii"]:
        add(f"中文语境里夹半角标点 {len(r['punct']['ascii'])} 处")
        for idx, t in r["punct"]["ascii"][:20]:
            add(f"  - [段{idx}]  {t}")

    # 7
    add("")
    add("## 7 Markdown 与占位符残留")
    if not r["markdown"]:
        add("未发现 ** ## ``` 这类符号残留。")
    for tok, idx, t in r["markdown"][:30]:
        add(f"  - {tok}  [段{idx}]  {t}")

    # 8
    add("")
    add("## 8 Word 文档内的痕迹")
    if extras is None:
        add("非 docx 文件，跳过。")
    else:
        add(f"批注 {len(extras['comments'])} 条，修订插入 {extras['ins']} 处，修订删除 {extras['del']} 处，高亮 {extras['highlight']} 处")
        if extras.get("meta"):
            add("文档属性  " + "  ".join(f"{k}={v}" for k, v in extras["meta"].items()))
        if extras["colors"]:
            add("非黑色字体  " + "  ".join(f"#{k}×{v}" for k, v in extras["colors"].items()))
        for author, body in extras["comments"]:
            add(f"  - 批注[{author}]  {body[:80]}")

    add("")
    add("## 9 疑似重复表述")
    if not r["dupes"]:
        add("未发现高度重复的段落。")
    for a, b, jac in r["dupes"][:15]:
        add(f"  - [段{a}] 与 [段{b}]  相似度 {jac}  需要比对是否同一件事说了两遍")

    add("")
    add("## 10 章节标题")
    for idx, t in r["headings"]:
        add(f"  [段{idx}]  {t}")

    return "\n".join(out)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("path")
    ap.add_argument("--section", default=None, help="仅保留包含该关键词的段落，便于分段审阅")
    args = ap.parse_args()

    path = Path(args.path)
    if not path.exists():
        sys.exit(f"文件不存在 {path}")

    if path.suffix.lower() == ".docx":
        paras, tables = load_docx(path)
        extras = docx_extras(path)
    else:
        paras, tables = load_plain(path)
        extras = None

    if args.section:
        paras = [p for p in paras if args.section in p["text"]]

    report = scan(paras, tables)
    print(emit(report, extras, path))


if __name__ == "__main__":
    main()
