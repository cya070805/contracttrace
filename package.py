# -*- coding: utf-8 -*-
"""打包提交物：dist/01_法律合同处理_<姓名>_ContractTrace.zip"""
import os
import sys
import json
import shutil
import zipfile

ROOT = os.path.dirname(os.path.abspath(__file__))
NAME = sys.argv[1] if len(sys.argv) > 1 else "姓名"
PKG = f"01_法律合同处理_{NAME}_ContractTrace"
DIST = os.path.join(ROOT, "dist")
STAGE = os.path.join(DIST, PKG)

FILES = [
    "README.md", "requirements.txt", "一键运行.bat",
    "engine.py", "llm.py", "exporters.py", "app.py", "md2docx.py", "make_change.py",
    "config.example.json", "Dockerfile", ".dockerignore",
]
DIRS = ["资料", "资料_变更", "资料_复测样例", "资料_上传样例", "runs", "docs", "截图", ".cache",
        "deploy"]

SKIP = {"__pycache__", ".DS_Store", "_dump.txt", "extract.py", "dump.py", "crop_test.png"}


def ignore(d, names):
    return [n for n in names if n in SKIP or n.startswith("p0") or n.startswith("crop_")]


def main():
    if os.path.isdir(STAGE):
        shutil.rmtree(STAGE)
    os.makedirs(STAGE, exist_ok=True)

    for f in FILES:
        src = os.path.join(ROOT, f)
        if os.path.exists(src):
            shutil.copy2(src, os.path.join(STAGE, f))

    for d in DIRS:
        src = os.path.join(ROOT, d)
        if os.path.isdir(src):
            shutil.copytree(src, os.path.join(STAGE, d), ignore=ignore)

    # 目录自检
    report = {}
    for d in DIRS:
        p = os.path.join(STAGE, d)
        if os.path.isdir(p):
            report[d] = sorted(os.listdir(p))[:8]

    zpath = os.path.join(DIST, PKG + ".zip")
    if os.path.exists(zpath):
        os.remove(zpath)
    with zipfile.ZipFile(zpath, "w", zipfile.ZIP_DEFLATED) as z:
        for root, dirs, files in os.walk(STAGE):
            dirs[:] = [d for d in dirs if d != "__pycache__"]
            for f in files:
                full = os.path.join(root, f)
                rel = os.path.relpath(full, DIST)
                z.write(full, rel)

    size = os.path.getsize(zpath) / 1024 / 1024
    print(f"打包完成：{zpath}  ({size:.2f} MB)")
    print("包含目录：", json.dumps(report, ensure_ascii=False))
    n = sum(len(fs) for _, _, fs in os.walk(STAGE))
    print(f"文件总数：{n}")


if __name__ == "__main__":
    main()
