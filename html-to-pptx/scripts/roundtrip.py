# -*- coding: utf-8 -*-
"""roundtrip.py —— 一条命令跑完 预检 → 转换 → 结构校验 → 导出预览。

用法::

    python -I roundtrip.py 源.html [-o out.pptx] [--tol 1] [--render]

流程：
  1. lint_html.py     预检不支持的写法，有 CRIT 直接中止（--force 可跳过）
  2. html2pptx.py     转换，同时 --dump-geometry 写出期望坐标
  3. verify_geometry.py   结构比对，位置尺寸逐个核，偏差超容差即报错
  4. render_check.ps1 导出每页 PNG，附带文字溢出检测（仅 --render 时）

为什么不做像素比对：字体渲染与抗锯齿的差异足以让每页都"差异很大"，
阈值无法设定，判不出真问题。结构比对只看形状在哪、多大、几个，
这些数字在转换时就已算定，是确定的判据。

stdout 摘要::

    ROUNDTRIP_OK slides=23 mismatch=0 overflow=skip dir=...
"""
from __future__ import annotations

import argparse
import hashlib
import os
import subprocess
import sys

# Windows 控制台默认 GBK，中文路径回显会直接抛 UnicodeEncodeError
try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

SKILL_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SCRIPTS = os.path.join(SKILL_DIR, "scripts")
PY = sys.executable


def sh(cmd, **kw):
    kw.setdefault("encoding", "utf-8")
    kw.setdefault("errors", "replace")
    return subprocess.run(cmd, capture_output=True, text=True, **kw)


def last_line(text, default=""):
    lines = [l for l in (text or "").strip().splitlines() if l.strip()]
    return lines[-1] if lines else default


def main(argv=None):
    ap = argparse.ArgumentParser(description="HTML→PPTX 全流程回环")
    ap.add_argument("html")
    ap.add_argument("-o", "--out", default=None)
    ap.add_argument("--tol", type=float, default=1.0, help="几何容差（px），默认 1")
    ap.add_argument("--force", action="store_true", help="lint 有 CRIT 也继续")
    ap.add_argument("--skip-lint", action="store_true")
    ap.add_argument("--render", action="store_true",
                    help="导出 PNG 预览（默认不做，先问用户是否需要看效果）")
    ap.add_argument("--width", type=int, default=1600)
    args = ap.parse_args(argv)

    html = os.path.abspath(args.html)
    base = os.path.splitext(html)[0]
    out = args.out or (base + ".pptx")
    tag = hashlib.md5(html.encode("utf-8")).hexdigest()[:8]
    work = os.path.join(os.environ.get("TEMP", "."), "h2p_rt_" + tag)
    os.makedirs(work, exist_ok=True)

    # ---- 1. lint ----
    if not args.skip_lint:
        r = sh([PY, "-I", os.path.join(SCRIPTS, "lint_html.py"), html])
        print(last_line(r.stdout, "LINT_SKIP"))
        if r.returncode == 1 and not args.force:
            print("ROUNDTRIP_ABORT reason=lint_critical")
            return 1

    # ---- 2. 转换（同时导出期望几何）----
    r = sh([PY, "-I", os.path.join(SCRIPTS, "html2pptx.py"), html,
            "-o", out, "--dump-geometry", "--no-backup",
            "--report", os.path.join(work, "report.txt")])
    print(last_line(r.stdout, "HTML2PPTX_FAIL"))
    if not os.path.exists(out):
        print("ROUNDTRIP_FAIL reason=convert_failed")
        print((r.stderr or "")[-800:])
        return 2

    # ---- 3. 结构校验 ----
    r = sh([PY, "-I", os.path.join(SCRIPTS, "verify_geometry.py"), out,
            "--tol", str(args.tol), "--json", os.path.join(work, "geom.json")])
    geom_line = last_line(r.stdout, "GEOM_FAIL reason=no_output")
    print(geom_line)
    geom_bad = r.returncode != 0
    if geom_bad:
        for line in (r.stdout or "").strip().splitlines()[:-1]:
            print(line)

    # ---- 4. 导出预览 ----
    overflow = "skip"
    if args.render:
        ps = ("& '{0}' -Path '{1}' -OutDir '{2}' -Width {3} -CheckOverflow"
              .format(os.path.join(SCRIPTS, "render_check.ps1"), out,
                      os.path.join(work, "pptx"), args.width))
        r = sh(["powershell", "-NoProfile", "-Command", ps])
        render_line = last_line(r.stdout, "")
        print(render_line)
        if "RENDER_FAIL" in render_line:
            print("ROUNDTRIP_FAIL reason=render_failed")
            return 3
        if "overflow=" in render_line:
            overflow = render_line.split("overflow=")[1].split()[0]

    slides = "?"
    try:
        from pptx import Presentation
        slides = len(Presentation(out).slides)
    except Exception:
        pass

    mismatch = "?"
    if "mismatch=" in geom_line:
        mismatch = geom_line.split("mismatch=")[1].split()[0]

    status = "ROUNDTRIP_FAIL" if geom_bad else "ROUNDTRIP_OK"
    print("%s slides=%s mismatch=%s overflow=%s dir=%s"
          % (status, slides, mismatch, overflow, work))
    return 1 if geom_bad else 0


if __name__ == "__main__":
    sys.exit(main())
