"""极简 cv2 桩：ddddocr 的分类识别（classification）不调用任何 cv2 函数，
此模块仅用于满足 ddddocr 的模块级 `import cv2`，避免打包 113MB 的 opencv。
如运行中出现 NotImplError，说明某路径用到了 cv2 函数，请检查。"""
__version__ = "stub-1.0"
