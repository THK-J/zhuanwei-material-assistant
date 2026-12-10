# -*- coding: utf-8 -*-
"""一键打包脚本（文件夹模式 onedir，启动快）。

相比单文件 onefile 每次启动要解压几十 MB 到临时目录（实测 21~90 秒），
文件夹模式直接运行，启动只需几秒。

额外做两件事：
1. 在 spec 的 Analysis 阶段过滤 opencv 数据目录（cv2.py 是桩，用不到）
2. 打印产物体积供确认
"""
import os
import shutil
import subprocess
import sys

ROOT = os.path.dirname(os.path.abspath(__file__))
PY = sys.executable
DIST = os.path.join(ROOT, "dist", "转维材料助手")
INTERNAL = os.path.join(DIST, "_internal")
CV2_DATA = os.path.join(INTERNAL, "cv2")


def size_mb(path):
    total = 0
    for dirpath, _, files in os.walk(path):
        for f in files:
            try:
                total += os.path.getsize(os.path.join(dirpath, f))
            except OSError:
                pass
    return total / 1024 / 1024


def main():
    print("==> 开始 PyInstaller 打包（文件夹模式 onedir）...")
    subprocess.check_call(
        [PY, "-m", "PyInstaller", "转维材料助手.spec",
         "--distpath", "./dist", "--workpath", "./build", "--noconfirm"],
        cwd=ROOT,
    )

    # 清理 opencv 数据目录（保留 _internal/cv2.py 桩）
    if os.path.isdir(CV2_DATA):
        shutil.rmtree(CV2_DATA, ignore_errors=True)
        print("==> 已清理 opencv 数据目录（桩模块保留）")

    # 删除旧的单文件产物，避免混淆
    single_exe = os.path.join(ROOT, "dist", "转维材料助手.exe")
    if os.path.isfile(single_exe):
        os.remove(single_exe)
        print("==> 已清理旧的单文件 exe")

    print(f"==> 打包完成：{DIST}")
    print(f"==> 产物体积：{size_mb(DIST):.1f} MB")
    print("==> exe 路径：", os.path.join(DIST, "转维材料助手.exe"))


if __name__ == "__main__":
    main()
