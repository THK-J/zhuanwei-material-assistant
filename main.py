# -*- coding: utf-8 -*-
"""转维材料助手 —— 程序入口。

基于 pywebview（Windows 上使用系统自带的 Edge WebView2，无需打包 Chromium），
前端是纯 HTML/CSS/Vue 3，后端是 Python 业务逻辑。

相比原 tkinter + PyInstaller 版本：
- UI：现代化深色仪表盘，取代 90 年代风格的 tkinter
- 体积：不再打包 opencv/ddddocr/onnxruntime/numpy（约 250MB），
  验证码改为默认人工输入（可选外挂 ddddocr 自动识别）
"""

import os
import sys

import webview

from backend.app import Api, APP_DIR


def resource_path(rel):
    """兼容源码运行与 PyInstaller 打包的资源路径。"""
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, rel)


def _selftest():
    """环境变量 MT_SELFTEST=1 触发：验证打包环境 OCR 与模型路径，写结果文件。"""
    import io
    out = os.path.join(os.path.dirname(sys.executable) if getattr(sys, "frozen", False)
                       else os.getcwd(), "_selftest_result.txt")
    lines = []
    try:
        from backend import ocr
        lines.append(f"OCR available: {ocr.available()}")
        lines.append(f"ddddocr file: {__import__('ddddocr').__file__}")
        # 直接 init 抓异常
        try:
            import ddddocr
            e = ddddocr.DdddOcr(show_ad=False)
            lines.append("direct init: OK")
        except Exception as ie:
            import traceback
            lines.append("direct init FAILED: " + traceback.format_exc())
        from PIL import Image, ImageDraw, ImageFont
        img = Image.new("L", (100, 36), 255)
        d = ImageDraw.Draw(img)
        try:
            font = ImageFont.truetype("C:/Windows/Fonts/arialbd.ttf", 26)
        except Exception:
            font = None
        d.text((12, 2), "8K3M", fill=0, font=font)
        buf = io.BytesIO(); img.save(buf, format="PNG")
        lines.append(f"OCR result: {ocr.recognize(buf.getvalue())!r}")
    except Exception as e:
        import traceback
        lines.append("ERROR: " + traceback.format_exc())
    with open(out, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))
    print("\n".join(lines))
    sys.exit(0)


def main():
    if os.environ.get("MT_SELFTEST") == "1":
        _selftest()

    api = Api()
    ui_index = resource_path(os.path.join("ui", "index.html"))
    icon = resource_path(os.path.join("assets", "app_icon.ico"))

    window = webview.create_window(
        title="转维材料助手 v2.5 · 工程交付工具",
        url=ui_index,
        js_api=api,
        width=1500,
        height=940,
        min_size=(1180, 720),
        resizable=True,
        background_color="#0f1420",
        confirm_close=False,
        text_select=True,
    )
    api.bind_window(window)

    # 依赖检查提示（缺失时给出友好信息，而不是白屏）
    try:
        import paramiko  # noqa: F401
        import openpyxl  # noqa: F401
    except ImportError as e:
        import tkinter.messagebox as mb
        import tkinter as tk
        r = tk.Tk(); r.withdraw()
        mb.showerror("依赖缺失", f"缺少依赖：{e}\n请执行：pip install paramiko openpyxl xlrd selenium pywebview")
        r.destroy()
        return

    # private_mode=True：每次启动使用干净的 WebView2 临时配置，
    # 避免旧版 index.html / app.js 被磁盘缓存导致界面不更新。
    webview.start(debug=False, private_mode=True)


if __name__ == "__main__":
    main()
