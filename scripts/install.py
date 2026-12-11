#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""wangwen-plot-skeleton 安装器。

把本 skill 安装到各类 agent harness 的技能目录。

用法：
    python scripts/install.py                    # 交互式选择目标
    python scripts/install.py --target dsh       # ~/.agents/skills/
    python scripts/install.py --target claude    # ~/.claude/skills/
    python scripts/install.py --target codex     # ~/.codex/skills/
    python scripts/install.py --target project   # ./.agents/skills 与 ./.claude/skills
    python scripts/install.py --target <目录>     # 任意自定义技能根目录

目标目录里已有同名 skill 时先备份为 <name>.bak-<时间戳>。
仅依赖标准库；生成工作表另需 openpyxl。
"""
import argparse
import datetime
import os
import shutil
import sys

NAME = "wangwen-plot-skeleton"
HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))  # scripts/ 的上一级

TARGETS = {
    "dsh": os.path.join(os.path.expanduser("~"), ".agents", "skills"),
    "claude": os.path.join(os.path.expanduser("~"), ".claude", "skills"),
    "codex": os.path.join(os.path.expanduser("~"), ".codex", "skills"),
}
EXCLUDE_DIRS = {"__pycache__", ".git"}
EXCLUDE_FILES = {"install.py", "pack_release.py"}


def copy_tree(src, dst):
    n = 0
    for root, dirs, files in os.walk(src):
        rel = os.path.relpath(root, src)
        dirs[:] = [d for d in dirs if d not in EXCLUDE_DIRS]
        target_dir = dst if rel == "." else os.path.join(dst, rel)
        os.makedirs(target_dir, exist_ok=True)
        for f in files:
            if f in EXCLUDE_FILES or f.endswith(".pyc"):
                continue
            shutil.copy2(os.path.join(root, f), os.path.join(target_dir, f))
            n += 1
    return n


def install(target_root):
    dst = os.path.join(target_root, NAME)
    if os.path.isdir(dst):
        bak = dst + ".bak-" + datetime.datetime.now().strftime("%Y%m%d-%H%M%S")
        shutil.move(dst, bak)
        print("已备份旧安装 -> %s" % bak)
    os.makedirs(dst, exist_ok=True)
    n = copy_tree(HERE, dst)
    print("已安装到 %s（%d 个文件）" % (dst, n))
    return dst


def main():
    ap = argparse.ArgumentParser(description="安装 %s" % NAME)
    ap.add_argument("--target", help="dsh / claude / codex / project / 自定义技能根目录")
    args = ap.parse_args()

    target = args.target
    if not target:
        print("选择安装目标：")
        print("  1) dsh      ~/.agents/skills   （DeepSeek Harness 等通用 agents 目录）")
        print("  2) claude   ~/.claude/skills   （Claude Code）")
        print("  3) codex    ~/.codex/skills    （Codex CLI）")
        print("  4) project  当前项目的 .agents/skills 与 .claude/skills")
        print("  5) 自定义目录")
        choice = input("序号 [1-5，回车=1]：").strip() or "1"
        target = {"1": "dsh", "2": "claude", "3": "codex", "4": "project"}.get(choice, choice)

    if target == "project":
        roots = [os.path.join(os.getcwd(), ".agents", "skills"),
                 os.path.join(os.getcwd(), ".claude", "skills")]
    elif target in TARGETS:
        roots = [TARGETS[target]]
    else:
        roots = [os.path.abspath(os.path.expanduser(target))]

    done = []
    for r in roots:
        done.append(install(r))

    print("\n下一步：")
    print("  1) 在对话里说「用网文骨架帮我搭第一卷」「这个单元卡住了，帮我填七步」")
    print("  2) 生成可填写工作表（需 openpyxl）：")
    print('     python "%s/scripts/new_workbook.py" --out 我的书-剧情工作表.xlsx --title "我的书"' % done[0])
    print("  3) 自检： python \"%s/scripts/validate_skill.py\"" % done[0])
    return 0


if __name__ == "__main__":
    sys.exit(main())