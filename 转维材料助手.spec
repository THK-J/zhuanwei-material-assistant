# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller 打包配置（文件夹模式 onedir）。

关键优化：
- 内置轻量 OCR（ddddocr 分类模型），验证码全自动识别填充
- 用 _stubs/cv2.py 桩替代 113MB 的 opencv-python-headless
  （classification 路径不调用任何 cv2 函数，已验证）
- 打包完整分类模型 common.onnx + common_old.onnx，保证识别率
- tkinter 保留（原生文件对话框）

采用 onedir（文件夹）而非 onefile：单文件每次启动都要把整个包解压到
临时目录，实测冷启动 21~90 秒；文件夹模式直接运行，启动只需几秒。
"""
import os

block_cipher = None

a = Analysis(
    ['main.py'],
    # 桩目录放最前，优先于 site-packages 里的真 cv2
    pathex=['_stubs'],
    binaries=[],
    datas=[
        ('ui/index.html', 'ui'),
        ('ui/assets/style.css', 'ui/assets'),
        ('ui/assets/app.js', 'ui/assets'),
        ('ui/assets/vue.global.prod.js', 'ui/assets'),
        ('assets/XXX项目-设备档案.xlsx', 'assets'),
        ('assets/批量设备IP登录模版.xlsx', 'assets'),
        ('assets/app_icon.ico', 'assets'),
        # ddddocr 分类模型：common_old.onnx 是默认 DdddOcr() 走的主模型，
        # common.onnx 是 beta 模式备用。都打包，不再为 Gitee 附件上限瘦身。
        ('../venv/Lib/site-packages/ddddocr/common.onnx', 'ddddocr'),
        ('../venv/Lib/site-packages/ddddocr/common_old.onnx', 'ddddocr'),
    ],
    hiddenimports=[
        'pythonnet', 'clr',
        'paramiko', 'openpyxl', 'xlrd', 'selenium',
        'webview', 'webview.platforms.winforms',
        'tkinter', 'tkinter.filedialog', 'tkinter.messagebox',
        # 轻量 OCR：cv2 用 _stubs 桩，不引入 opencv
        'ddddocr', 'onnxruntime', 'numpy', 'PIL',
        'cv2',
        # Selenium 浏览器驱动管理
        'webdriver_manager.microsoft', 'webdriver_manager.chrome',
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        'opencv', 'opencv-python', 'matplotlib', 'scipy', 'pandas',
        # 注意：不能排除 cv2 —— 我们用 _stubs/cv2.py 桩（通过 pathex 优先）
    ],
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=block_cipher,
    noarchive=False,
)
# opencv hook 会强制收集 cv2 的数据文件，但我们的 cv2.py 是桩（在 PYZ 里），
# 这些 dll 完全用不到。在 Analysis 阶段过滤掉，省 30MB。
def _keep_no_cv2_data(item):
    name = str(item[0]).replace('/', os.sep).lower()
    return not name.startswith('cv2' + os.sep)


a.datas = [d for d in a.datas if _keep_no_cv2_data(d)]
a.binaries = [d for d in a.binaries if _keep_no_cv2_data(d)]

pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

# 文件夹模式（onedir）：exe + _internal 依赖目录，启动快（无需解压）。
exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name='转维材料助手',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    console=False,
    icon='assets/app_icon.ico',
)
coll = COLLECT(
    exe,
    a.binaries,
    a.zipfiles,
    a.datas,
    strip=False,
    upx=True,
    upx_exclude=[],
    name='转维材料助手',
)
