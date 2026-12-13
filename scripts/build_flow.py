#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""把 docs/flow.mmd 渲染为 docs/flow.png。

依赖 mermaid-cli（npm 包 @mermaid-js/mermaid-cli，命令 mmdc）。mermaid-cli 用无头浏览器
渲染，若本机没有 Chromium，可任选其一：
  1) 设置环境变量 PUPPETEER_EXECUTABLE_PATH 指向本机 Chrome / Edge 可执行文件；
  2) 运行 npx puppeteer browsers install chrome-headless-shell 安装内置浏览器。
脚本会自动探测常见的 Chrome / Edge 安装位置并在未显式设置时注入该环境变量，探测不到就
按原始环境运行，失败时打印可执行的修复建议。

用法：python scripts/build_flow.py
退出码：0 渲染成功；3 未找到 mmdc；4 渲染失败或产物不合规
"""
import os
import shutil
import subprocess
import sys

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = os.path.join(ROOT, "docs", "flow.mmd")
OUT = os.path.join(ROOT, "docs", "flow.png")
PNG_MAGIC = b"\x89PNG\r\n\x1a\n"


def browser_candidates():
    """按环境变量拼出常见安装位置，避免在仓库里写死任何本机路径。"""
    roots = [
        os.environ.get("PROGRAMFILES(X86)"),
        os.environ.get("PROGRAMFILES"),
        os.environ.get("LOCALAPPDATA"),
    ]
    rels = [
        os.path.join("Microsoft", "Edge", "Application", "msedge.exe"),
        os.path.join("Google", "Chrome", "Application", "chrome.exe"),
    ]
    found = []
    for root in filter(None, roots):
        for rel in rels:
            path = os.path.join(root, rel)
            if os.path.isfile(path):
                found.append(path)
    return found


def find_mmdc():
    for name in ("mmdc", "mmdc.cmd", "mmdc.ps1"):
        path = shutil.which(name)
        if path:
            return path
    return None


def png_size(path):
    """读 PNG 的 IHDR，返回 (宽, 高)。"""
    with open(path, "rb") as fh:
        head = fh.read(33)
    if head[:8] != PNG_MAGIC:
        return None
    width = int.from_bytes(head[16:20], "big")
    height = int.from_bytes(head[20:24], "big")
    return width, height


def main():
    if not os.path.isfile(SRC):
        print("[FAIL] 找不到源文件 docs/flow.mmd")
        return 4
    mmdc = find_mmdc()
    if not mmdc:
        print("[FAIL] 未找到 mmdc（mermaid-cli）。安装：npm i -g @mermaid-js/mermaid-cli")
        return 3

    env = dict(os.environ)
    injected = False
    if not env.get("PUPPETEER_EXECUTABLE_PATH"):
        browsers = browser_candidates()
        if browsers:
            env["PUPPETEER_EXECUTABLE_PATH"] = browsers[0]
            injected = True
            print("[info] 使用本机浏览器渲染：%s" % os.path.basename(browsers[0]))
        else:
            print("[info] 未探测到 Chrome/Edge，按 mermaid-cli 默认方式渲染")

    cmd = [mmdc, "-i", SRC, "-o", OUT, "-w", "1600", "-b", "white", "-s", "2"]
    print("[cmd] mmdc -i docs/flow.mmd -o docs/flow.png -w 1600 -b white -s 2")
    proc = subprocess.run(cmd, cwd=ROOT, env=env, capture_output=True, text=True)
    tail = (proc.stdout or "").strip()
    if tail:
        print(tail)
    if proc.returncode != 0:
        err = (proc.stderr or "").strip()
        print("[FAIL] mmdc 退出码 %d" % proc.returncode)
        if err:
            print(err[-1500:])
        print("[hint] 若无头浏览器缺失：设置 PUPPETEER_EXECUTABLE_PATH，或运行 "
              "npx puppeteer browsers install chrome-headless-shell")
        return 4

    if not os.path.isfile(OUT):
        print("[FAIL] 渲染命令成功但未生成 docs/flow.png")
        return 4
    size = os.path.getsize(OUT)
    dims = png_size(OUT)
    if not dims:
        print("[FAIL] docs/flow.png 不是合法 PNG")
        return 4
    print("[OK] docs/flow.png  %d bytes  %dx%d  (PUPPETEER_EXECUTABLE_PATH 注入=%s)" % (size, dims[0], dims[1], injected))
    if dims[0] < 800 or dims[1] < 800 or size < 50000:
        print("[FAIL] 产物尺寸或体积异常")
        return 4
    return 0


if __name__ == "__main__":
    sys.exit(main())
