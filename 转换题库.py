#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
工程经济学与项目融资（08263）自考真题题库转换器
================================================================
读取 `真题/` 目录下的历年试卷（Word 2003 XML 格式，扩展名为 .doc），
按题型汇总为一套题库，生成：

    questions.json      —— 纯数据（供 fetch 加载）
    questions-data.js   —— window.QUIZ_DATA = {...}（双击 index.html 即可离线使用）
    assets/q/*.png      —— 试卷插图（现金流量表、E-R 图、模块结构图等）

题目结构
--------
客观题（单选题 / 多选题 / 判断题）::

    {
      "question": "题干",
      "options": ["A. ...", "B. ...", "C. ...", "D. ..."],
      "correct": 2,                       # 多选为索引数组 [0, 2]
      "explanation": "",
      "source": "2019年04月",             # 首次出现的考期
      "freq": 3,                          # 历年重复出现次数（高频考点）
      "sources": ["2019年04月", ...],     # 全部考期
      "images": ["assets/q/xx.png"],      # 题干插图（可选）
      "optionImages": [[], ["assets/q/y.png"], [], []]   # 选项插图（可选）
    }

主观题（填空 / 名词解释 / 简答 / 计算 / 论述 / 应用）::

    {
      "question": "题干",
      "type": "answer",
      "answer": "参考答案",
      "explanation": "",
      "source": "2019年04月",
      "freq": 1,
      "sources": ["2019年04月"],
      "images": [...]
    }

去重规则
--------
同一道题（题型 + 题干 + 选项 相同）在多份试卷中重复出现时只保留一条，
并把 `freq` 加 1、考期追加进 `sources`，页面上显示为「🔥 高频考点 · 考过 N 次」。

同一道题在不同年份给出的参考答案不一致时：
  - 客观题按出现次数投票取多数，并在该题解析里标注分歧详情；
  - 主观题取最完整的一份（空答案、疑似把题干误录成答案的会被降权）。

用法::

    python 转换题库.py                # 转换并写出数据文件
    python 转换题库.py --dry-run      # 只统计，不写文件
    python 转换题库.py --report       # 额外输出全部提示与冲突明细
"""

import base64
import hashlib
import io
import json
import os
import re
import sys
import xml.etree.ElementTree as ET
from collections import OrderedDict

try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

ROOT = os.path.dirname(os.path.abspath(__file__))
DOC_DIR = os.path.join(ROOT, "真题")
ASSET_DIR = os.path.join(ROOT, "assets", "q")

SUBJECT = "工程经济学与项目融资"
COURSE_CODE = "08263"

W = "{http://schemas.microsoft.com/office/word/2003/wordml}"
VML = "{urn:schemas-microsoft-com:vml}"

# ===== 题型：归一化后按此顺序输出为分类 =====
SECTION_ORDER = ["单选题", "多选题", "判断题", "填空题",
                 "名词解释题", "简答题", "计算题", "论述题", "应用题"]
SECTION_ALIAS = {
    "单项选择": "单选题", "单项选择题": "单选题", "单选题": "单选题", "选择题": "单选题",
    "多项选择": "多选题", "多项选择题": "多选题", "多选题": "多选题",
    "判断": "判断题", "判断题": "判断题",
    "填空": "填空题", "填空题": "填空题",
    "名词解释": "名词解释题", "名词解释题": "名词解释题",
    "简答": "简答题", "简答题": "简答题",
    "计算": "计算题", "计算题": "计算题",
    "论述": "论述题", "论述题": "论述题",
    "应用": "应用题", "应用题": "应用题",
}
OBJECTIVE = ("单选题", "多选题", "判断题")

# ===== 正则 =====
SEC_RE = re.compile(r"^\s*([一二三四五六七八九十]+)\s*[、.．]\s*(.+?)\s*[:：]?\s*$")
QNUM_RE = re.compile(r"^\s*(\d{1,3})\s*[、.．]\s*(.*)$")
OPT_RE = re.compile(r"^\s*([A-H])\s*[:：、.．]\s*(.*)$")
ANS_HDR_RE = re.compile(r"^\s*[【\[]?\s*答案解析\s*[】\]]?\s*$")
ANS_RE = re.compile(r"^\s*(\d{1,3})\s*[、.．]?\s*[【\[]\s*答案\s*[】\]]\s*[:：]?\s*(.*)$")
EXPL_RE = re.compile(r"^\s*[【\[]\s*解析\s*[】\]]\s*[:：]?\s*(.*)$")
TITLE_RE = re.compile(r"(\d{4})\s*年\s*(\d{1,2})\s*月")
# 无信息量的续行：分值说明、图片占位符等
JUNK_LINE = re.compile(r"^(共\s*\d+\s*分\s*[。.]?|image|图片|（?共?\d+\s*分）?[。.]?)$")
LETTERS = "ABCDEFGH"
CJK = re.compile(r"[\u3000-\u303f\u4e00-\u9fff\uff00-\uffef]")


# ================================================================ 文本工具
def _is_cjk(ch):
    return bool(ch) and bool(CJK.match(ch))


def clean_text(s):
    """清洗段落文本：去 BOM/零宽字符、压缩行内空白。"""
    if s is None:
        return ""
    s = str(s).replace("\ufeff", "").replace("\u200b", "")
    s = s.replace("\r\n", "\n").replace("\r", "\n")
    s = re.sub(r"[ \t]+", " ", s)
    return s.strip()


def join_lines(lines):
    """把多段合并为一段：中文之间直接拼接，其余用单个空格。"""
    out = ""
    for ln in lines:
        ln = (ln or "").strip()
        if not ln:
            continue
        if not out:
            out = ln
        else:
            out += ln if (_is_cjk(out[-1]) and _is_cjk(ln[0])) else " " + ln
    return out


def norm_answer_letters(raw):
    """'abcd' / 'A、B' / 'ＡＢ' -> 'AB'；非字母答案原样返回。"""
    s = clean_text(raw).replace("\n", "")
    if not s:
        return ""
    out = []
    for ch in s:
        code = ord(ch)
        if 0xFF21 <= code <= 0xFF3A:
            out.append(chr(code - 0xFF21 + ord("A")))
        elif 0xFF41 <= code <= 0xFF5A:
            out.append(chr(code - 0xFF41 + ord("a")))
        else:
            out.append(ch)
    s = "".join(out).upper()
    if re.fullmatch(r"[A-H\s、,，/|]+", s):
        return "".join(sorted({c for c in s if c in LETTERS}))
    return clean_text(raw)


# ================================================================ 图片
class ImageStore(object):
    """把 w:binData 里的图片落盘到 assets/q/，按内容哈希去重。"""

    def __init__(self, asset_dir, rel_prefix="assets/q"):
        self.asset_dir = asset_dir
        self.rel_prefix = rel_prefix
        self.saved = OrderedDict()

    def put(self, data):
        h = hashlib.sha1(data).hexdigest()[:14]
        if data[:8] == b"\x89PNG\r\n\x1a\n":
            ext = "png"
        elif data[:3] == b"\xff\xd8\xff":
            ext = "jpg"
        elif data[:6] in (b"GIF87a", b"GIF89a"):
            ext = "gif"
        else:
            ext = "img"
        name = "%s.%s" % (h, ext)
        self.saved[name] = data
        return "%s/%s" % (self.rel_prefix, name)

    def flush(self):
        os.makedirs(self.asset_dir, exist_ok=True)
        for name, data in self.saved.items():
            p = os.path.join(self.asset_dir, name)
            if not os.path.isfile(p) or os.path.getsize(p) != len(data):
                with open(p, "wb") as f:
                    f.write(data)
        return len(self.saved)


def collect_bindata(root):
    out = {}
    for bd in root.iter(W + "binData"):
        name = bd.attrib.get(W + "name") or ""
        txt = re.sub(r"\s+", "", bd.text or "")
        if not name or not txt:
            continue
        try:
            out[name] = base64.b64decode(txt)
        except Exception:
            continue
    return out


def para_images(p_el, bindata, store):
    paths = []
    for im in p_el.iter(VML + "imagedata"):
        data = bindata.get(im.attrib.get("src") or "")
        if data:
            paths.append(store.put(data))
    return paths


# ================================================================ 试卷解析
def paper_meta(root, fallback):
    """从试卷开头取考期，如 '2019年04月'。"""
    texts = []
    for p in root.iter(W + "p"):
        t = clean_text("".join(x.text or "" for x in p.iter(W + "t")))
        if t:
            texts.append(t)
        if len(texts) >= 4:
            break
    for t in texts:
        m = TITLE_RE.search(t)
        if m:
            return "%s年%02d月" % (m.group(1), int(m.group(2))), t
    return fallback, (texts[0] if texts else "")


def norm_section(name):
    n = clean_text(name).rstrip(":：").strip()
    n = re.sub(r"\s*[（(].*?[)）]\s*$", "", n).strip()   # 去掉「（共15分）」
    if n in SECTION_ALIAS:
        return SECTION_ALIAS[n]
    for key, val in SECTION_ALIAS.items():
        if n.startswith(key):
            return val
    return n or "其他"


def parse_paper(path, store):
    """解析一份试卷 -> (meta, questions, answers, problems)"""
    problems = []
    fname = os.path.basename(path)
    root = ET.parse(io.StringIO(
        io.open(path, "r", encoding="utf-8", errors="replace").read())).getroot()
    bindata = collect_bindata(root)

    source, title = paper_meta(root, fname[:12])
    if not TITLE_RE.search(title or ""):
        problems.append("无法从标题识别考期，已用文件名代替：%s" % fname)

    # 按文档流展开：[(text, [image_paths])]
    flow = []
    for p in root.iter(W + "p"):
        txt = clean_text("".join(x.text or "" for x in p.iter(W + "t")))
        flow.append((txt, para_images(p, bindata, store)))

    ans_start = None
    for i, (txt, _) in enumerate(flow):
        if ANS_HDR_RE.match(txt):
            ans_start = i
            break
    if ans_start is None:
        problems.append("%s 未找到【答案解析】区" % fname)
    body = flow[:ans_start] if ans_start is not None else flow

    # ---- 题目区 ----
    questions = OrderedDict()
    cur_sec = None
    cur_q = None
    last = None            # ('stem', q) / ('opt', q, idx)
    for txt, imgs in body:
        if not txt and not imgs:
            continue

        if txt:
            m = SEC_RE.match(txt)
            if (m and len(txt) <= 26 and not QNUM_RE.match(txt)
                    and not txt.startswith("本大题")):
                cur_sec = norm_section(m.group(2))
                last = None
                continue
            if txt.startswith(("本大题", "本试卷", "本卷")):
                continue

            qm = QNUM_RE.match(txt)
            if qm:
                stem = qm.group(2).strip()
                # 题干里重复带了题号（如 "41、41.库房里的..."）
                stem = re.sub(r"^\s*\d{1,3}\s*[、.．]\s*", "", stem).strip()
                cur_q = {"no": int(qm.group(1)), "section": cur_sec or "其他",
                         "stem": stem, "stem_extra": [], "options": [],
                         "opt_extra": [], "images": [], "option_images": []}
                questions[cur_q["no"]] = cur_q
                last = ("stem", cur_q)
                if imgs:
                    cur_q["images"] += imgs
                continue

            om = OPT_RE.match(txt)
            if om and cur_q is not None:
                cur_q["options"].append(om.group(2).strip())
                cur_q["opt_extra"].append([])
                cur_q["option_images"].append([])
                last = ("opt", cur_q, len(cur_q["options"]) - 1)
                if imgs:
                    cur_q["option_images"][-1] += imgs
                continue

            # 续行：并入题干或上一个选项
            if cur_q is not None:
                if JUNK_LINE.match(txt):
                    pass
                elif last and last[0] == "opt":
                    cur_q["opt_extra"][last[2]].append(txt)
                else:
                    cur_q["stem_extra"].append(txt)

        if imgs and last:
            if last[0] == "stem":
                last[1]["images"] += imgs
            elif last[0] == "opt":
                last[1]["option_images"][last[2]] += imgs

    # ---- 答案区 ----
    answers = OrderedDict()
    if ans_start is not None:
        cur_no, buf, expl, in_expl = None, [], [], False
        for txt, _ in flow[ans_start + 1:]:
            if not txt:
                continue
            am, em = ANS_RE.match(txt), EXPL_RE.match(txt)
            if am:
                if cur_no is not None:
                    answers[cur_no] = {"answer": "\n".join(buf).strip(),
                                       "explanation": "\n".join(expl).strip()}
                cur_no = int(am.group(1))
                buf = [am.group(2).strip()] if am.group(2).strip() else []
                expl, in_expl = [], False
            elif em:
                in_expl = True
                if em.group(1).strip():
                    expl.append(em.group(1).strip())
            elif cur_no is not None:
                (expl if in_expl else buf).append(txt)
        if cur_no is not None:
            answers[cur_no] = {"answer": "\n".join(buf).strip(),
                               "explanation": "\n".join(expl).strip()}

    return {"source": source, "title": title, "file": fname}, \
        questions, answers, problems


# ================================================================ 组装题目
def build_item(q, a, source):
    """组装一道题 -> (item 或 None, 提示信息 或 None)"""
    section = q["section"]
    stem = join_lines([q["stem"]] + q["stem_extra"])
    if not stem:
        if q["images"]:
            stem = "（本题题干为图片，见下图）"
        else:
            return None, "题干为空"

    options = []
    for i, opt in enumerate(q["options"]):
        extra = q["opt_extra"][i] if i < len(q["opt_extra"]) else []
        text = join_lines([opt] + extra)
        options.append("%s. %s" % (LETTERS[i], text))

    ans_text = (a or {}).get("answer", "").strip()
    explanation = (a or {}).get("explanation", "").strip()

    item = {
        "question": stem,
        "explanation": explanation,
        "source": source,
        "freq": 1,
        "sources": [source],
    }
    if q["images"]:
        item["images"] = q["images"]

    if section in OBJECTIVE and options:
        letters = norm_answer_letters(ans_text)
        idx = sorted({LETTERS.index(c) for c in letters
                      if c in LETTERS and LETTERS.index(c) < len(options)})
        if not idx:
            return None, "客观题答案无法识别：%r" % ans_text
        item["options"] = options
        if any(q["option_images"]):
            item["optionImages"] = q["option_images"]
        item["correct"] = idx if section == "多选题" else idx[0]
        if section != "多选题" and len(idx) > 1:
            return item, "单选题答案有多项 %r，已取第一项" % letters
        return item, None

    # 主观题
    item["type"] = "answer"
    item["answer"] = ans_text
    if options:                       # 少数主观题带选项（材料题），保留作参考
        item["options"] = options
        if any(q["option_images"]):
            item["optionImages"] = q["option_images"]
    if not ans_text:
        return item, "原卷未提供参考答案"
    return item, None


def dedup_key(section, item):
    """去重键：题型 + 题干 + 选项（不含答案）。

    同一道题在不同年份的试卷里，参考答案的措辞往往略有出入（名词解释、简答尤甚），
    若把答案也算进键里，同一考点会被拆成好几条，刷题时反复遇到。因此这里只按
    「题型 + 题干 + 选项」判重，答案冲突另行处理（见 pick_answer / vote_correct）。
    """
    return (section, item["question"], tuple(item.get("options", [])))


# 疑似「把题干误当答案」的特征：原卷个别计算题存在这种录入错误
STEM_LIKE = re.compile(r"(求|试求|要求计算|要求：|计算下列|如下表|如表\d)")


def answer_score(text):
    """参考答案质量打分，用于同题多份答案时择优。

    - 空答案 0 分
    - 看起来是题干（以「已知/某」开头且含「求」，或以问号结尾）1 分
    - 正常答案：100 + 字数（越完整越优先）
    """
    t = (text or "").strip()
    if not t:
        return 0
    if t.endswith(("？", "?")):
        return 1
    head = t[:6]
    if STEM_LIKE.search(t) and (head.startswith("已知") or head.startswith("某")
                                or "如下表" in t or "如表" in t):
        return 1
    return 100 + len(t)


def pick_answer(cands):
    """从多份参考答案里挑最好的一份 -> (答案文本, 是否有分歧)"""
    scored = sorted(((answer_score(t), len(t), i) for i, t in enumerate(cands)),
                    reverse=True)
    best = cands[scored[0][2]]
    distinct = {c.strip() for c in cands if c.strip()}
    return best, len(distinct) > 1


def vote_correct(cands):
    """客观题答案投票：按出现次数取多数；平票时取先出现的那份。

    cands: [(correct, weight)]，weight 为该条已累积的 freq。
    -> (correct, 是否有分歧, 说明文字)
    """
    tally = OrderedDict()
    for correct, weight in cands:
        key = json.dumps(correct)
        if key not in tally:
            tally[key] = [correct, 0]
        tally[key][1] += weight
    if len(tally) <= 1:
        return next(iter(tally.values()))[0], False, ""

    def letters(c):
        return "、".join(LETTERS[i] for i in (c if isinstance(c, list) else [c]))

    ranked = sorted(tally.values(), key=lambda kv: kv[1], reverse=True)
    detail = "、".join("%s（%d次）" % (letters(v[0]), v[1]) for v in ranked)
    note = ("⚠️ 本题在不同年份试卷中给出的答案不一致：%s。"
            "已按多数意见采用 %s，建议对照教材核实。" % (detail, letters(ranked[0][0])))
    return ranked[0][0], True, note


def convert():
    if not os.path.isdir(DOC_DIR):
        sys.exit("找不到真题目录：%s" % DOC_DIR)
    files = sorted(f for f in os.listdir(DOC_DIR)
                   if f.lower().endswith((".doc", ".docx")))
    if not files:
        sys.exit("真题目录为空：%s" % DOC_DIR)

    store = ImageStore(ASSET_DIR)
    buckets = OrderedDict((s, OrderedDict()) for s in SECTION_ORDER)
    problems, paper_stats, conflicts = [], [], []

    for fn in files:
        meta, qs, ans, probs = parse_paper(os.path.join(DOC_DIR, fn), store)
        problems += ["[%s] %s" % (meta["source"], p) for p in probs]
        n_ok = n_bad = 0
        for qno, q in qs.items():
            a = ans.get(qno)
            if a is None:
                problems.append("[%s] 第%d题（%s）缺答案，已跳过"
                                % (meta["source"], qno, q["section"]))
                n_bad += 1
                continue
            item, warn = build_item(q, a, meta["source"])
            if item is None:
                problems.append("[%s] 第%d题 跳过：%s" % (meta["source"], qno, warn))
                n_bad += 1
                continue
            if warn:
                problems.append("[%s] 第%d题 %s" % (meta["source"], qno, warn))

            sec = q["section"] if q["section"] in buckets else "其他"
            buckets.setdefault(sec, OrderedDict())
            key = dedup_key(sec, item)
            if key in buckets[sec]:
                exist = buckets[sec][key]
                exist["freq"] += 1
                if meta["source"] not in exist["sources"]:
                    exist["sources"].append(meta["source"])
                # 同题多份答案：客观题投票、主观题择优，并把分歧写进 explanation
                if sec in OBJECTIVE:
                    exist.setdefault("_votes", []).append(
                        (item.get("correct"), item.get("freq", 1)))
                else:
                    exist.setdefault("_answers", []).append(item.get("answer", ""))
                # 合并插图（不同试卷可能带不同的图）
                for fld in ("images",):
                    for src in item.get(fld, []):
                        if src not in exist.setdefault(fld, []):
                            exist[fld].append(src)
            else:
                if sec in OBJECTIVE:
                    item["_votes"] = [(item.get("correct"), 1)]
                else:
                    item["_answers"] = [item.get("answer", "")]
                buckets[sec][key] = item
            n_ok += 1
        paper_stats.append((meta["source"], fn, len(qs), n_ok, n_bad))

    # ---- 汇总阶段：消解同题多答案的分歧 ----
    data = OrderedDict()
    ordered = list(SECTION_ORDER) + [s for s in buckets if s not in SECTION_ORDER]
    for sec in ordered:
        items = list(buckets.get(sec, {}).values())
        if not items:
            continue
        for it in items:
            it["sources"] = sorted(set(it["sources"]))
            if sec in OBJECTIVE:
                votes = it.pop("_votes", None)
                if votes:
                    correct, differ, note = vote_correct(votes)
                    it["correct"] = correct
                    if differ:
                        conflicts.append((sec, it["question"][:36],
                                          "、".join(it["sources"]), note))
                        it["explanation"] = (note + ("\n\n" + it["explanation"]
                                                     if it.get("explanation") else "")).strip()
            else:
                answers = it.pop("_answers", None)
                if answers:
                    best, differ = pick_answer(answers)
                    it["answer"] = best
                    if differ:
                        conflicts.append((sec, it["question"][:36],
                                          "、".join(it["sources"]),
                                          "参考答案措辞不一致，已取最完整的一份"))
        data[sec] = items

    n_img = store.flush()
    return data, problems, paper_stats, conflicts, n_img


def write_outputs(data):
    jp = os.path.join(ROOT, "questions.json")
    sp = os.path.join(ROOT, "questions-data.js")
    with io.open(jp, "w", encoding="utf-8", newline="\n") as f:
        f.write(json.dumps(data, ensure_ascii=False, indent=2) + "\n")
    with io.open(sp, "w", encoding="utf-8", newline="\n") as f:
        f.write("window.QUIZ_DATA = "
                + json.dumps(data, ensure_ascii=False, indent=2) + ";\n")
    return jp, sp


def main():
    dry = "--dry-run" in sys.argv[1:]
    want_report = "--report" in sys.argv[1:]

    print("=" * 68)
    print("📚 %s（%s）自考真题题库转换器" % (SUBJECT, COURSE_CODE))
    print("=" * 68)

    data, problems, paper_stats, conflicts, n_img = convert()

    print("\n📄 试卷解析（%d 份）：" % len(paper_stats))
    for src, fn, nq, ok, bad in paper_stats:
        print("   %-9s %-44s 题%-3d 收录%-3d%s"
              % (src, fn[:42], nq, ok, (" 异常%d" % bad) if bad else ""))

    print("\n📊 题库统计（已去重，freq = 历年出现次数）：")
    total = 0
    for sec, items in data.items():
        hi = sum(1 for i in items if i["freq"] > 1)
        noans = sum(1 for i in items if i.get("type") == "answer"
                    and not (i.get("answer") or "").strip())
        withimg = sum(1 for i in items if i.get("images") or i.get("optionImages"))
        extra = ["客观题" if sec in OBJECTIVE else "主观题"]
        if hi:
            extra.append("高频 %d" % hi)
        if withimg:
            extra.append("带图 %d" % withimg)
        if noans:
            extra.append("原卷缺答案 %d" % noans)
        print("   %-8s %4d 题　（%s）" % (sec, len(items), "，".join(extra)))
        total += len(items)
    print("   合计：%d 题　插图：%d 张" % (total, n_img))

    if problems:
        show = problems if want_report else problems[:20]
        print("\n⚠️  提示 %d 条%s：" % (len(problems),
                                        "" if want_report else "（前 20 条）"))
        for p in show:
            print("   - %s" % p)
        if not want_report and len(problems) > 20:
            print("   ...其余 %d 条请加 --report 查看" % (len(problems) - 20))
    else:
        print("\n✅ 全部题目解析正常。")

    if conflicts:
        n_obj = sum(1 for c in conflicts if c[0] in OBJECTIVE)
        print("\n⚠️  同一道题在不同年份试卷中答案/措辞不一致：%d 处"
              "（其中客观题答案分歧 %d 处）" % (len(conflicts), n_obj))
        print("   客观题已按多数意见采用并在题目解析中标注；主观题已取最完整的一份。")
        for c in (conflicts if want_report else conflicts[:12]):
            print("   - [%s] %s…\n       考期：%s\n       %s" % c)
        if not want_report and len(conflicts) > 12:
            print("   ...其余 %d 处请加 --report 查看" % (len(conflicts) - 12))

    if dry:
        print("\n（--dry-run：未写入文件）")
        return 0

    jp, sp = write_outputs(data)
    print("\n✅ 已写入：%s" % os.path.relpath(jp, ROOT))
    print("✅ 已写入：%s" % os.path.relpath(sp, ROOT))
    print("✅ 插图目录：%s（%d 张）" % (os.path.relpath(ASSET_DIR, ROOT), n_img))
    print("\n📝 下一步：python 验证.py 校验，然后双击 index.html 做题。")
    return 0


if __name__ == "__main__":
    sys.exit(main())
