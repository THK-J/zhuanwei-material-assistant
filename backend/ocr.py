# -*- coding: utf-8 -*-
"""轻量验证码 OCR 封装。

设计目标：
- 识别 4 位数字/字母验证码，供维保查询自动填充
- 打包体积可控：ddddocr 的分类识别实际只用 PIL+numpy+onnxruntime，
  cv2 只是模块级 import（分类路径不用）。打包时用 cv2 桩模块替代真实
  opencv-python-headless（113MB），节省约 110MB。
- 若 ddddocr 不可用，优雅降级返回空串（由上层回退人工输入）
"""

import base64
import io
import os
import sys
import threading

_engine = None
_engine_lock = threading.Lock()
_init_failed = False


def _ensure_cv2_stub():
    """若真实 cv2 不可用，注入一个空桩模块满足 ddddocr 的模块级 import。"""
    try:
        import cv2  # noqa: F401
        return
    except ImportError:
        pass
    # 构造最小 cv2 桩（classification 路径不调用任何 cv2 函数）
    if "cv2" not in sys.modules:
        mod = type(sys)("cv2")
        mod.__doc__ = "lightweight stub: ddddocr classification does not use cv2"
        mod.__version__ = "stub"
        sys.modules["cv2"] = mod


def _model_dir():
    """定位 ddddocr 的模型目录（兼容打包 PYZ 与源码运行）。"""
    import ddddocr
    return os.path.dirname(os.path.abspath(ddddocr.__file__))


def get_engine():
    """延迟初始化 OCR 引擎（线程安全）。"""
    global _engine, _init_failed
    if _engine is not None:
        return _engine
    if _init_failed:
        return None
    with _engine_lock:
        if _engine is not None:
            return _engine
        if _init_failed:
            return None
        try:
            _ensure_cv2_stub()
            import ddddocr
            _engine = ddddocr.DdddOcr(show_ad=False)
            return _engine
        except Exception:
            _init_failed = True
            return None


def available():
    """OCR 引擎是否可用。"""
    return get_engine() is not None


def recognize(img_bytes):
    """识别图片中的验证码，返回纯文本（失败返回空串）。"""
    eng = get_engine()
    if eng is None:
        return ""
    try:
        raw = eng.classification(img_bytes)
        # 只保留字母数字，验证码场景通常 4 位
        text = "".join(ch for ch in str(raw) if ch.isalnum())
        return text
    except Exception:
        return ""


def recognize_data_url(data_url):
    """从 data:image/...;base64,... 中识别，返回文本。"""
    try:
        if not data_url or "," not in data_url:
            return ""
        img_bytes = base64.b64decode(data_url.split(",", 1)[1])
        return recognize(img_bytes)
    except Exception:
        return ""
