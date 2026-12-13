#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""从 git clone 下来的大文件夹里提取 skill，拍平安装到 ~/.claude/skills/。

用法：
    python -I install_skills.py --src <克隆目录> [--dest <skills目录>] [--dry-run]
    python -I install_skills.py --src <克隆目录> --force          # 同名直接覆盖
    python -I install_skills.py --src <克隆目录> --skip           # 同名跳过
    python -I install_skills.py --src <克隆目录> --on-conflict ask   # 默认，同名时退出码 2 待决
    python -I install_skills.py --src <克隆目录> --delete-src     # 全部成功后才删克隆目录

设计原则：
1. 只读扫描，默认 --dry-run 之外才真正拷贝。
2. 目标目录固定为用户级 skills 目录，且每个 skill 只占一级（Claude Code 不递归扫描）。
3. 删除源目录带硬性安全检查，任何一步失败都不删。
4. 不使用交互输入；冲突策略由 --on-conflict 决定，ask 时脚本以退出码 2 返回待决列表。
"""

from __future__ import annotations

import argparse
import json
import os
import shutil
import sys
from pathlib import Path

SKIP_DIR_NAMES = {".git", "node_modules", "__pycache__", ".venv", "venv", ".idea", ".vscode", ".mypy_cache", ".pytest_cache"}
MAX_SCAN_DEPTH = 6


def out(msg: str = "") -> None:
    try:
        sys.stdout.reconfigure(encoding="utf-8")  # type: ignore[attr-defined]
    except Exception:
        pass
    print(msg)


def parse_frontmatter(path: Path) -> dict:
    """只解析 frontmatter 里的 name / description，够用即可。"""
    try:
        text = path.read_text(encoding="utf-8", errors="replace")
    except OSError:
        return {}
    if not text.startswith("---"):
        return {}
    end = text.find("\n---", 3)
    if end < 0:
        return {}
    block = text[3:end]
    data: dict = {}
    current_key = None
    for raw in block.splitlines():
        line = raw.rstrip()
        if not line.strip():
            continue
        if line.startswith((" ", "\t")) and current_key:
            data[current_key] = (data.get(current_key, "") + " " + line.strip()).strip()
            continue
        if ":" in line:
            key, _, value = line.partition(":")
            key = key.strip()
            current_key = key
            data[key] = value.strip().strip("|").strip()
    return data


def find_skill_dirs(src: Path) -> tuple[list[Path], list[Path]]:
    """返回 (可安装的 skill 目录, 被跳过的嵌套 skill)。"""
    candidates: list[Path] = []
    for root, dirs, files in os.walk(src):
        rel_depth = len(Path(root).relative_to(src).parts)
        dirs[:] = [d for d in dirs if d not in SKIP_DIR_NAMES]
        if rel_depth >= MAX_SCAN_DEPTH:
            dirs[:] = []
        if "SKILL.md" in files:
            candidates.append(Path(root))

    # 去重 + 去掉嵌套在别的 skill 里的子 skill（例如 artifact/SKILL.md）
    unique = sorted(set(candidates), key=lambda p: len(p.parts))
    top: list[Path] = []
    nested: list[Path] = []
    for cand in unique:
        if any(parent == cand or parent in cand.parents for parent in top):
            nested.append(cand)
        else:
            top.append(cand)
    return top, nested


def skill_name(skill_dir: Path, src: Path) -> str:
    """调用名以 frontmatter 的 name 为准，缺失时退回目录名。

    官方要求 name 与目录名一致，所以安装时按 name 建目录，
    这样两者的不一致就被消除了，不需要再警告。
    """
    name = frontmatter_name(skill_dir)
    if name:
        return sanitize_name(name)
    if skill_dir == src:
        # 仓库根就是 skill 且没写 name：用仓库目录名，避免叫 "skills"
        return sanitize_name(src.name)
    return sanitize_name(skill_dir.name)


def sanitize_name(name: str) -> str:
    """把不允许出现在目录名里的字符替换掉，只留字母数字点下划线连字符。"""
    cleaned = "".join(ch if (ch.isalnum() or ch in "._-") else "-" for ch in name.strip())
    cleaned = cleaned.strip("-.")
    return cleaned or "unnamed-skill"


def frontmatter_name(skill_dir: Path) -> str:
    fm = parse_frontmatter(skill_dir / "SKILL.md")
    return (fm.get("name") or "").strip()


def missing_description(skill_dir: Path) -> bool:
    fm = parse_frontmatter(skill_dir / "SKILL.md")
    return not (fm.get("description") or "").strip()


def copy_skill(src_dir: Path, dest_dir: Path) -> None:
    if dest_dir.exists():
        shutil.rmtree(dest_dir)
    shutil.copytree(
        src_dir,
        dest_dir,
        ignore=shutil.ignore_patterns(*SKIP_DIR_NAMES),
    )


def safe_to_delete(src: Path, dest: Path) -> tuple[bool, str]:
    src = src.resolve()
    dest = dest.resolve()
    if not src.exists():
        return False, "源目录不存在"
    if not src.is_dir():
        return False, "源路径不是目录"
    if src.parent == src:
        return False, "拒绝删除盘符根目录"
    if src == Path.home().resolve():
        return False, "拒绝删除用户主目录"
    if src == dest or src in dest.parents:
        return False, "源目录是 skills 目录本身或其上级，拒绝删除"
    if dest in src.parents:
        return False, "源目录包含 skills 目录，拒绝删除"
    return True, ""


def main() -> int:
    ap = argparse.ArgumentParser(description="把克隆仓库里的 skill 拍平安装到 ~/.claude/skills/")
    ap.add_argument("--src", required=True, help="git clone 下来的大文件夹")
    ap.add_argument("--dry-run", action="store_true", help="只报告计划，不写盘")
    ap.add_argument("--force", action="store_true", help="同名覆盖")
    ap.add_argument("--skip", action="store_true", help="同名跳过")
    ap.add_argument("--on-conflict", choices=["ask", "force", "skip"], default=None, help="冲突策略，优先级高于 --force/--skip")
    ap.add_argument("--dest", default=None, help=argparse.SUPPRESS)  # 已废弃，传入会被拒绝
    ap.add_argument("--delete-src", action="store_true", help="全部安装成功后删除 --src 目录")
    ap.add_argument("--keep-nested", action="store_true", help="把嵌套子 skill 也各自当作独立 skill 安装")
    args = ap.parse_args()

    if args.dest is not None:
        out("[错误] 已取消项目级安装，--dest 不再支持；skill 统一安装到用户级 skills 目录")
        return 1

    src = Path(args.src).expanduser()
    dest = Path.home() / ".claude" / "skills"
    conflict = args.on_conflict or ("force" if args.force else "skip" if args.skip else "ask")

    if not src.is_dir():
        out(f"[错误] 源目录不存在或不是目录：{src}")
        return 1
    if dest.name != "skills":
        out(f"[错误] 目标目录异常，不是 skills 目录：{dest}")
        return 1

    skill_dirs, nested = find_skill_dirs(src)
    if not skill_dirs:
        out(f"[错误] 在 {src} 下没有找到任何 SKILL.md（已跳过 .git/node_modules 等）")
        return 1

    plan = []
    seen_names: dict[str, str] = {}
    for sd in skill_dirs:
        name = skill_name(sd, src)
        target = dest / name
        renamed_from = sd.name if sd.name != name else None
        dup = None
        if name in seen_names:
            dup = f"与 {seen_names[name]} 撞名，后装的会覆盖先装的，请改名"
        seen_names[name] = str(sd)
        plan.append(
            {
                "name": name,
                "source": str(sd),
                "target": str(target),
                "conflict": target.exists(),
                "renamed_from": renamed_from,
                "warning": dup,
                "no_description": missing_description(sd),
            }
        )

    out(f"源目录：{src}")
    out(f"目标目录：{dest}")
    out(f"发现 skill {len(plan)} 个：\n")
    for item in plan:
        flags = []
        if item["conflict"]:
            flags.append(f"本地已存在，策略={conflict}")
        if item["renamed_from"]:
            flags.append(f"目录名为 {item['renamed_from']!r}，按 frontmatter 的 name 安装为 {item['name']!r}")
        if item["warning"]:
            flags.append(item["warning"])
        if item["no_description"]:
            flags.append("缺少 description，可能不会被自动触发")
        mark = "！" if flags else "·"
        out(f"  {mark} {item['name']:<28} <- {item['source']}")
        for f in flags:
            out(f"      - {f}")
    for nd in nested:
        out(f"  · [嵌套，默认跳过] {nd}")
        if args.keep_nested:
            out("      - 已指定 --keep-nested，将单独安装")

    if args.dry_run:
        out("\n[dry-run] 未写入任何文件。")
        return 0

    if conflict == "ask" and any(item["conflict"] for item in plan):
        out("\n[待确认] 存在同名 skill。请让用户选择：覆盖 / 跳过 / 改名并存，然后带 --on-conflict 重跑。")
        out(json.dumps([i["name"] for i in plan if i["conflict"]], ensure_ascii=False))
        return 2

    dest.mkdir(parents=True, exist_ok=True)
    installed: list[str] = []
    skipped: list[str] = []
    failed: list[tuple[str, str]] = []

    install_items = list(plan)
    if args.keep_nested:
        for nd in nested:
            name = skill_name(nd, src)
            target = dest / name
            install_items.append(
                {
                    "name": name,
                    "source": str(nd),
                    "target": str(target),
                    "conflict": target.exists(),
                    "renamed_from": nd.name if nd.name != name else None,
                    "warning": None,
                    "no_description": missing_description(nd),
                }
            )

    for item in install_items:
        name = item["name"]
        target = Path(item["target"])
        if item["conflict"]:
            if conflict == "skip":
                skipped.append(name)
                out(f"[跳过] {name}")
                continue
            if conflict == "ask":
                skipped.append(name)
                out(f"[跳过，未授权覆盖] {name}")
                continue
        try:
            copy_skill(Path(item["source"]), target)
            installed.append(name)
            out(f"[完成] {name} -> {target}")
        except OSError as exc:
            failed.append((name, str(exc)))
            out(f"[失败] {name}：{exc}")

    out("")
    out(f"汇总：安装 {len(installed)}，跳过 {len(skipped)}，失败 {len(failed)}")

    if failed:
        out("存在失败项，不执行源目录删除。")
        return 1

    if args.delete_src:
        ok, reason = safe_to_delete(src, dest)
        if not ok:
            out(f"未删除源目录：{reason}")
            return 0
        shutil.rmtree(src)
        out(f"已删除克隆目录：{src}")

    if installed:
        out("下一步：在 Claude Code 中执行 /reload-skills 让新 skill 生效，或重启会话。")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
