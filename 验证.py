#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
工程经济学与项目融资（08263）题库校验工具
检查 questions.json 的格式是否正确，并核对插图文件是否齐全。
"""

import json
import os
import sys

try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

OBJECTIVE = ("单选题", "多选题", "判断题")


def validate(filename="questions.json"):
    print("=" * 62)
    print("📝 工程经济学与项目融资 题库校验")
    print("=" * 62)

    if not os.path.exists(filename):
        print("❌ 找不到文件：%s（请先运行 python 转换题库.py）" % filename)
        return False

    try:
        with open(filename, "r", encoding="utf-8") as f:
            data = json.load(f)
    except json.JSONDecodeError as e:
        print("❌ JSON 格式错误：行 %d 列 %d —— %s" % (e.lineno, e.colno, e.msg))
        return False

    print("✅ JSON 格式正确\n")

    total = 0
    errors = []
    missing_imgs = []

    for category, questions in data.items():
        if category.startswith("_"):
            continue
        if not isinstance(questions, list):
            errors.append("分类 %r 的值必须是列表" % category)
            continue

        n_sub = sum(1 for q in questions if q.get("type") == "answer")
        n_obj = len(questions) - n_sub
        print("📚 %-8s %4d 题（客观 %d / 主观 %d）"
              % (category, len(questions), n_obj, n_sub))
        total += len(questions)

        for i, q in enumerate(questions, 1):
            tag = "%s#%d" % (category, i)
            if not q.get("question"):
                errors.append("%s 题干为空" % tag)
            if "explanation" not in q:
                errors.append("%s 缺 explanation 字段" % tag)
            if not q.get("source"):
                errors.append("%s 缺 source（考期）" % tag)

            if q.get("type") == "answer":
                if "answer" not in q:
                    errors.append("%s 主观题缺 answer 字段" % tag)
            else:
                opts = q.get("options")
                if not isinstance(opts, list) or len(opts) < 2:
                    errors.append("%s 选项不足：%r" % (tag, opts))
                    continue
                c = q.get("correct")
                if isinstance(c, list):
                    if not c or any(not isinstance(x, int) or not 0 <= x < len(opts)
                                    for x in c):
                        errors.append("%s correct 数组越界：%r" % (tag, c))
                elif not isinstance(c, int) or not 0 <= c < len(opts):
                    errors.append("%s correct 越界：%r（应为 0-%d）"
                                  % (tag, c, len(opts) - 1))

            paths = list(q.get("images") or [])
            for grp in (q.get("optionImages") or []):
                paths += list(grp or [])
            for src in paths:
                if not os.path.isfile(src):
                    missing_imgs.append("%s -> %s" % (tag, src))

    print()
    if errors:
        print("❌ 发现 %d 处问题：" % len(errors))
        for e in errors[:30]:
            print("   - %s" % e)
        return False
    if missing_imgs:
        print("⚠️  %d 处插图文件缺失（页面会显示裂图）：" % len(missing_imgs))
        for m in missing_imgs[:20]:
            print("   - %s" % m)
        return False

    print("=" * 62)
    print("✅ 校验通过！分类 %d 个，题目 %d 道，插图齐全。" % (len(data), total))
    print("=" * 62)
    print("\n现在可以双击 index.html 开始做题了。")
    return True


if __name__ == "__main__":
    sys.exit(0 if validate(sys.argv[1] if len(sys.argv) > 1 else "questions.json") else 1)
