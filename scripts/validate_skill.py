# -*- coding: utf-8 -*-
"""校验本 skill 的结构与 frontmatter 是否符合 DSH 约定。

用法：python validate_skill.py [skill目录，默认为脚本所在目录的上级]
"""
import os
import re
import sys

ALLOWED_KEYS = ["name", "description"]
NAME_RE = re.compile(r"^[a-z0-9-]{1,64}$")
REQUIRED_REFS = [
    "01-骨架总览.md",
    "02-七步构思法.md",
    "03-单元构思五法.md",
    "04-期待感工具箱.md",
    "05-情绪与铺垫.md",
    "06-卷级与矛盾网.md",
    "07-开篇与金手指与人设.md",
    "08-质检与扑街清单.md",
    "09-案例拆解.md",
    "10-素材库.md",
]
REQUIRED_OTHER = ["assets/剧情构建骨架.md", "scripts/new_workbook.py"]
# 四条硬标准必须出现在 SKILL.md 里，防止后续精简时被误删
REQUIRED_MARKERS = ["2 条长线", "功都是主角的", "一一对应", "先射箭"]


def main():
    root = sys.argv[1] if len(sys.argv) > 1 else os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    errors, warnings = [], []
    skill_md = os.path.join(root, "SKILL.md")
    if not os.path.isfile(skill_md):
        print("FAIL: 找不到 SKILL.md -> %s" % skill_md)
        return 1

    text = open(skill_md, encoding="utf-8").read()
    m = re.match(r"^---\n(.*?)\n---\n", text, re.S)
    if not m:
        errors.append("SKILL.md 缺少合法的 YAML frontmatter 边界（--- ... ---）")
        body = text
    else:
        fm = m.group(1)
        body = text[m.end():]
        keys = re.findall(r"^([A-Za-z0-9_-]+):", fm, re.M)
        if [k for k in keys if k in ("name", "description")] != ALLOWED_KEYS:
            warnings.append("frontmatter 键顺序/集合建议为 name, description；实际 %s" % keys)
        nm = re.search(r"^name:\s*(.+)$", fm, re.M)
        de = re.search(r"^description:\s*(.+)$", fm, re.M)
        name = nm.group(1).strip() if nm else ""
        desc = de.group(1).strip() if de else ""
        if not NAME_RE.fullmatch(name):
            errors.append("name 不合法（需匹配 %s）：%r" % (NAME_RE.pattern, name))
        if not desc:
            errors.append("description 为空")
        if len(desc) > 1024:
            errors.append("description 过长：%d 字符（上限 1024）" % len(desc))
        if "<" in desc or ">" in desc:
            errors.append("description 含尖括号，可能破坏解析")
        print("name: %s" % name)
        print("description: %d 字符" % len(desc))

    for rel in REQUIRED_REFS:
        p = os.path.join(root, "references", rel)
        if not os.path.isfile(p):
            errors.append("缺少 reference: references/%s" % rel)
        elif rel not in text:
            warnings.append("SKILL.md 未路由到 references/%s" % rel)
    for rel in REQUIRED_OTHER:
        if not os.path.isfile(os.path.join(root, rel)):
            errors.append("缺少文件: %s" % rel)
    for marker in REQUIRED_MARKERS:
        if marker not in body:
            errors.append("SKILL.md 正文缺少关键约束标记: %s" % marker)

    n_lines = body.count("\n") + 1
    if n_lines > 500:
        warnings.append("SKILL.md 正文 %d 行，偏长（渐进披露：细节应放 references）" % n_lines)
    print("SKILL.md 正文行数: %d" % n_lines)

    for w in warnings:
        print("WARN: %s" % w)
    for e in errors:
        print("FAIL: %s" % e)
    if errors:
        print("\n校验未通过：%d 项错误" % len(errors))
        return 1
    print("\n校验通过 ✔  （%d 个 warning）" % len(warnings))
    return 0


if __name__ == "__main__":
    sys.exit(main())
