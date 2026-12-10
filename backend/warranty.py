# -*- coding: utf-8 -*-
"""华为 eCare 维保查询自动化。

设计要点：
- 使用本机已安装的 Edge/Chrome，并加载用户日常浏览器配置（复用登录态/cookie），
  不再用临时空 profile，避免每次重新登录 eCare。
- 验证码：默认用内置轻量 OCR（backend.ocr）自动识别并填充，失败回退人工输入。
- Selenium 自动填 ESN + 自动点查询 + 自动点导出的完整流程保留。
"""

import base64
import json
import os
import time

from . import ocr as ocr_module

HUAWEI_ECARE_URL = "https://support.huawei.com/enterprise/ecareWechat"
HUAWEI_ECARE_DIRECT = "https://app.huawei.com/escpportal/pub/wechat.html?Language=CN"

BATCH_SIZE = 20
MAX_QUERY_RETRY = 5


def batch_split(items, size=BATCH_SIZE):
    return [items[i:i + size] for i in range(0, len(items), size)]


def _grab_captcha_data_url(driver, captcha_img_elem):
    """取验证码图片 data URL（canvas 优先，失败用元素截图）。"""
    try:
        js = """
        var img = arguments[0];
        var c = document.createElement('canvas');
        c.width = img.naturalWidth; c.height = img.naturalHeight;
        c.getContext('2d').drawImage(img, 0, 0);
        return c.toDataURL('image/png');
        """
        data = driver.execute_script(js, captcha_img_elem)
        if data and data.startswith("data:image"):
            return data
    except Exception:
        pass
    try:
        return "data:image/png;base64," + base64.b64encode(
            captcha_img_elem.screenshot_as_png).decode("ascii")
    except Exception:
        return ""


def _auto_recognize(driver, captcha_img_elem, log, expect_digits=4):
    """内置 OCR 自动识别验证码；返回文本（失败空串）。"""
    data_url = _grab_captcha_data_url(driver, captcha_img_elem)
    if not data_url:
        log("    OCR 取图失败", "err")
        return ""
    text = ocr_module.recognize_data_url(data_url)
    if not text:
        return ""
    # 数字验证码场景：优先纯数字结果
    digits = "".join(ch for ch in text if ch.isdigit())
    if expect_digits and len(digits) >= expect_digits:
        log(f"    ✅ 自动识别验证码: {digits}", "ok")
        return digits[:expect_digits] if len(digits) > expect_digits else digits
    # 保留原文本（可能是字母数字混合）
    if 3 <= len(text) <= 8:
        log(f"    ✅ 自动识别验证码: {text}", "ok")
        return text
    return ""


# ---------- 本机浏览器检测与启动 ----------
def _browser_profiles():
    """返回本机 Edge/Chrome 的可执行文件路径与用户配置目录。"""
    local = os.environ.get("LOCALAPPDATA", "")
    candidates = [
        {
            "name": "Edge",
            "exe": [
                r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
                r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
            ],
            "profile": os.path.join(local, "Microsoft", "Edge", "User Data"),
        },
        {
            "name": "Chrome",
            "exe": [
                r"C:\Program Files\Google\Chrome\Application\chrome.exe",
                r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
                os.path.join(local, "Google", "Chrome", "Application", "chrome.exe"),
            ],
            "profile": os.path.join(local, "Google", "Chrome", "User Data"),
        },
    ]
    out = []
    for c in candidates:
        exe = next((p for p in c["exe"] if os.path.exists(p)), None)
        if exe:
            out.append({"name": c["name"], "exe": exe, "profile": c["profile"]})
    return out


def _profile_in_use(profile_dir):
    """检测用户配置是否正被浏览器占用（profile 被锁）。"""
    lock = os.path.join(profile_dir, "SingletonLock")
    # Windows 下 Edge/Chrome 用 Lock 文件 + 命名管道，检查进程更可靠
    marker = os.path.join(profile_dir, "SingletonCookie")
    return os.path.exists(lock) or os.path.exists(marker)


def _resolve_download_dir(profile_dir):
    """读取用户浏览器实际下载目录，让临时配置也下载到同一个位置。"""
    fallback = os.path.join(os.path.expanduser("~"), "Downloads")
    if not profile_dir:
        return fallback
    for rel in (os.path.join("Default", "Preferences"),
                os.path.join("Profile 1", "Preferences")):
        prefs_path = os.path.join(profile_dir, rel)
        try:
            with open(prefs_path, "r", encoding="utf-8") as f:
                data = json.load(f)
            dl = data.get("download", {}).get("default_directory")
            if dl and os.path.isdir(dl):
                return dl
        except Exception:
            pass
    return fallback


def launch_browser(log, browser="auto", background=True):
    """启动本机 Edge/Chrome（干净临时配置）。返回 (driver, name, download_dir)。

    background=True：窗口移到屏幕外（仍有头渲染），不占用主屏幕；
    background=False：保持原来的最大化窗口，便于观察/手动导出。
    """
    from selenium import webdriver
    from selenium.webdriver.chrome.service import Service as ChromeService
    from selenium.webdriver.chrome.options import Options as ChromeOptions
    from selenium.webdriver.edge.service import Service as EdgeService
    from selenium.webdriver.edge.options import Options as EdgeOptions

    profiles = _browser_profiles()
    if not profiles:
        raise RuntimeError("未找到本机 Edge 或 Chrome 浏览器")

    # auto 时优先 Edge（eCare 在 Edge 上验证过）；否则按用户选择
    chosen = profiles[0]
    if browser != "auto":
        matched = [p for p in profiles if p["name"].lower() == str(browser).lower()]
        if not matched:
            raise RuntimeError(f"未找到本机 {browser} 浏览器")
        chosen = matched[0]

    name = chosen["name"]
    is_edge = name == "Edge"
    log(f"🖥 使用本机 {name} 浏览器（独立临时配置，不受已打开浏览器影响）", "info")

    Opts = EdgeOptions if is_edge else ChromeOptions
    Service = EdgeService if is_edge else ChromeService
    opts = Opts()
    opts.add_experimental_option("excludeSwitches", ["enable-logging"])
    # 不指定 --user-data-dir：查询页无需登录，干净配置更稳定，也不与已打开浏览器抢 profile。
    # 但临时配置不知道用户日常下载目录，必须显式指定，否则文件可能落到别处。
    dl_dir = _resolve_download_dir(chosen.get("profile", ""))
    opts.add_experimental_option("prefs", {
        "download.default_directory": dl_dir,
        "download.prompt_for_download": False,
        "directory_upgrade": True,
    })
    log(f"  📂 下载目录：{dl_dir}", "info")
    if background:
        # 有头模式 + 窗口移出屏幕：页面照常渲染、下载照常触发，但不占用主屏幕。
        # 不用 headless，避免华为安全验证/验证码被风控识别。
        opts.add_argument("--window-position=-32000,-32000")
        opts.add_argument("--window-size=1280,900")
        log("  🫥 后台模式：浏览器窗口已移出屏幕，不占用主屏幕", "info")
    else:
        opts.add_argument("--start-maximized")
    opts.add_argument("--disable-blink-features=AutomationControlled")

    service = None
    log("  🔧 正在准备浏览器驱动（首次可能需要下载，请稍候）...", "info")
    try:
        if is_edge:
            from webdriver_manager.microsoft import EdgeChromiumDriverManager
            driver_path = EdgeChromiumDriverManager().install()
        else:
            from webdriver_manager.chrome import ChromeDriverManager
            driver_path = ChromeDriverManager().install()
        service = Service(driver_path)
        log("  ✅ 浏览器驱动就绪", "ok")
    except Exception as e1:
        log(f"  ⚠️ webdriver-manager 失败({e1})，改用 Selenium 自启驱动 ...", "info")

    if service:
        driver = webdriver.Edge(service=service, options=opts) if is_edge \
            else webdriver.Chrome(service=service, options=opts)
    else:
        driver = webdriver.Edge(options=opts) if is_edge \
            else webdriver.Chrome(options=opts)
    return driver, name, dl_dir


class WarrantyWorker:
    """维保查询执行器。通过回调与 UI 通信，不直接依赖任何 GUI 框架。"""

    def __init__(self, log, on_progress, on_status, on_captcha, stop_check,
                 browser="auto", background=True):
        self.log = log
        self.on_progress = on_progress
        self.on_status = on_status
        # on_captcha(image_base64: str, batch_index: int, total: int) -> str
        # 返回用户输入的验证码；返回 None 表示用户取消
        self.on_captcha = on_captcha
        self.stop_check = stop_check
        self.browser = browser or "auto"  # auto / Edge / Chrome
        self.background = background      # True=浏览器窗口移出屏幕
        self._ocr_engine = None
        self._driver = None          # 保持 driver 引用，避免浏览器被 GC 提前关闭
        self.download_dir = ""       # 实际下载目录
        self.downloaded_path = ""    # 本次已捕获的维保表
        self.download_timeout = False

    def _launch_browser(self, webdriver, EdgeService, EdgeOptions, By):
        """启动本机浏览器（复用公共实现）。返回 (driver, name)。"""
        driver, name, dl_dir = launch_browser(self.log, self.browser, self.background)
        self.download_dir = dl_dir
        return driver, name

    def _empty_status(self, text):
        self.on_status(text)
        self.on_progress(None, None)  # 切不确定进度

    def _close_browser(self):
        """维保表已落盘后关闭浏览器，释放资源。"""
        driver = getattr(self, "_driver", None)
        if driver is None:
            return
        try:
            driver.quit()
            self.log("  🔒 维保表已获取，浏览器已关闭", "ok")
        except Exception:
            pass
        finally:
            self._driver = None

    def _wait_for_export_download(self, started, timeout=180, poll=1.0):
        """在浏览器仍打开时等待 ivyborg 落盘。返回文件 dict 或 None。"""
        from . import warranty_auto

        dirs = [self.download_dir] if self.download_dir else None
        where = self.download_dir or "默认下载目录"
        self.log(f"  ⏳ 等待维保表下载到 {where} ...", "info")
        deadline = time.time() + timeout
        last_state = {}
        ticks = 0
        while time.time() < deadline:
            if self.stop_check():
                break
            item = warranty_auto.find_latest(dirs=dirs, after_ts=started)
            if item:
                key = item["path"]
                state = (item["size"], round(item["mtime"], 2))
                if key in last_state and last_state[key] == state:
                    return item
                last_state[key] = state
            ticks += 1
            if ticks % 15 == 0:
                self.log(f"  ⏳ 仍在等待导出（已等 {ticks} 秒）；如未自动下载请在浏览器中手动导出", "info")
            time.sleep(poll)
        return None

    def run(self, esns):
        """执行维保查询。返回 (success: bool, message: str)。"""
        if not esns:
            self.log("没有可用的 ESN，无法查询维保", "err")
            return False, "没有可用的 ESN"

        batches = batch_split(esns)
        n = len(batches)
        self.downloaded_path = ""
        self.download_timeout = False
        started = getattr(self, "download_started", None) or time.time()
        self.log(f"🔎 维保查询：共 {len(esns)} 个 ESN，分 {n} 批（每批 ≤20）", "head")

        # Selenium 检查
        try:
            from selenium import webdriver
            from selenium.webdriver.edge.service import Service as EdgeService
            from selenium.webdriver.edge.options import Options as EdgeOptions
            from selenium.webdriver.common.by import By
            from selenium.webdriver.support.ui import WebDriverWait
            from selenium.webdriver.support import expected_conditions as EC
        except ImportError:
            msg = "需要 selenium 库实现自动填表：pip install selenium"
            self.log(msg, "err")
            return False, msg

        # OCR 引擎初始化（内置轻量 OCR，失败回退人工）
        ocr_enabled = ocr_module.available()
        if ocr_enabled:
            self.log("✅ 内置 OCR 已就绪，验证码将自动识别并填充", "ok")
        else:
            self.log("⚠️ OCR 引擎不可用，验证码将弹出图片由人工输入", "err")

        driver = None
        browser_name = "浏览器"
        try:
            # ① 启动本机浏览器（复用用户配置）
            self._empty_status("维保查询 · 第 1/3 步：启动浏览器")
            self.log("🚀 正在启动本机浏览器 ...", "info")
            driver, browser_name = self._launch_browser(
                webdriver, EdgeService, EdgeOptions, By)
            self._driver = driver  # 保活：run 返回后浏览器不会被 GC 立刻关闭

            # ② 加载页面
            self._empty_status("维保查询 · 第 2/3 步：加载 eCare 页面")
            driver.get(HUAWEI_ECARE_DIRECT)
            self.log(f"✅ {browser_name} 已打开 eCare 页面", "ok")

            wait = WebDriverWait(driver, 20)
            textarea = wait.until(EC.presence_of_element_located((By.ID, "borderNum")))
            search_btn = wait.until(EC.presence_of_element_located((By.ID, "btnSearch")))
            captcha_img_elem = wait.until(EC.presence_of_element_located((By.ID, "imgObj")))

            # 定位验证码输入框
            captcha_input = None
            for by, sel in [
                (By.ID, "yzm"),
                (By.CSS_SELECTOR, ".yanzmainput"),
                (By.CSS_SELECTOR, "[id*='yzm']"),
                (By.CSS_SELECTOR, "[class*='yzm']"),
                (By.CSS_SELECTOR, "[class*='yan']"),
                (By.XPATH, "//input[contains(@placeholder,'验证')]"),
            ]:
                try:
                    found = driver.find_elements(by, sel)
                    if found:
                        captcha_input = found[0]
                        self.log(f"  验证码输入框定位成功: {by}='{sel}'", "ok")
                        break
                except Exception:
                    continue
            if captcha_input is None:
                raise RuntimeError("找不到验证码输入框，无法继续")

            # ③ 分批查询
            self.on_status(f"维保查询 · 第 3/3 步：查询 ESN（共 {n} 批）")
            self.log("✅ eCare 页面就绪，开始自动查询", "ok")

            for i, batch in enumerate(batches, 1):
                if self.stop_check():
                    self.log("用户已停止", "err")
                    break

                self.on_progress(i - 1, n)
                batch_text = "\n".join(batch)
                self.log(f"\n[{i}/{n}] 填 ESN（{len(batch)} 个）...", "head")

                driver.execute_script(
                    "var t=document.getElementById('borderNum'); t.value=arguments[0];"
                    " t.dispatchEvent(new Event('input',{bubbles:true}));"
                    " t.dispatchEvent(new Event('change',{bubbles:true}));",
                    batch_text,
                )
                self.log("  ✅ ESN 已自动填入", "ok")

                query_ok = False
                for qretry in range(MAX_QUERY_RETRY):
                    if self.stop_check():
                        break

                    # ---- 验证码 ----
                    captcha_text = ""
                    if ocr_enabled:
                        captcha_text = _auto_recognize(driver, captcha_img_elem, self.log)

                    if not captcha_text:
                        # 取验证码图片 base64 → 交给 UI 展示给用户
                        try:
                            js2 = """
                            var img = arguments[0];
                            var c = document.createElement('canvas');
                            c.width = img.naturalWidth; c.height = img.naturalHeight;
                            c.getContext('2d').drawImage(img, 0, 0);
                            return c.toDataURL('image/png');
                            """
                            data = driver.execute_script(js2, captcha_img_elem)
                            if not data or not data.startswith("data:image"):
                                data = "data:image/png;base64," + base64.b64encode(
                                    captcha_img_elem.screenshot_as_png).decode("ascii")
                        except Exception:
                            data = "data:image/png;base64," + base64.b64encode(
                                captcha_img_elem.screenshot_as_png).decode("ascii")

                        self.log(f"  ⚠️ 等待人工输入验证码（第 {i}/{n} 批）", "info")
                        captcha_text = self.on_captcha(data, i, n) or ""
                        if not captcha_text:
                            self.log("  ⏭ 用户跳过此批", "info")
                            break

                    # ---- 填验证码 ----
                    filled = False
                    try:
                        driver.execute_script(
                            "var el=arguments[0]; el.value=arguments[1];"
                            " el.dispatchEvent(new Event('input',{bubbles:true}));"
                            " el.dispatchEvent(new Event('change',{bubbles:true}));",
                            captcha_input, captcha_text,
                        )
                        actual = driver.execute_script("return arguments[0].value;", captcha_input)
                        filled = (actual == captcha_text)
                    except Exception:
                        pass
                    if not filled:
                        try:
                            driver.execute_script(
                                "arguments[0].scrollIntoView({block:'center'});", captcha_input)
                            captcha_input.click()
                            captcha_input.clear()
                            captcha_input.send_keys(captcha_text)
                            filled = True
                        except Exception as e:
                            self.log(f"  验证码填入失败: {e}", "err")
                    if filled:
                        self.log(f"  ✅ 验证码已填入: {captcha_text}", "ok")

                    # ---- 点查询 ----
                    try:
                        search_btn.click()
                    except Exception:
                        driver.execute_script(
                            "document.getElementById('btnSearch').click();")
                    self.log("  ✅ 已点击查询", "ok")

                    # ---- 等结果 ----
                    success = False
                    query_fail = False
                    for _poll in range(30):
                        if self.stop_check():
                            break
                        time.sleep(1)
                        try:
                            grid = driver.find_element(By.ID, "IGridTable")
                            try:
                                no_result = driver.find_element(By.ID, "noRetsultHard")
                                if no_result.is_displayed():
                                    self.log("  ℹ️ ESN 查无维保记录", "info")
                                    success = True
                                    break
                            except Exception:
                                pass
                            rows = grid.find_elements(By.TAG_NAME, "tr")
                            visible = [r for r in rows if r.is_displayed()]
                            if len(visible) >= 2:
                                self.log(f"  ✅ 查到 {len(visible) - 1} 条维保记录", "ok")
                                success = True
                                break
                        except Exception:
                            pass

                        page_text = driver.page_source or ""
                        if any(k in page_text for k in ["验证码错误", "校验失败"]):
                            self.log(f"  ❌ 验证码错误（第 {qretry + 1} 次），刷新重试...", "err")
                            try:
                                captcha_img_elem.click()
                            except Exception:
                                driver.execute_script(
                                    "arguments[0].click();", captcha_img_elem)
                            time.sleep(0.8)
                            query_fail = True
                            break

                    if success:
                        query_ok = True
                        break
                    if not query_fail and qretry < MAX_QUERY_RETRY - 1:
                        self.log(f"  ⏱ 等待超时，第 {qretry + 2} 次重试...", "info")

                if not query_ok:
                    self.log(f"  ⚠️ 第 {i} 批查询重试 {MAX_QUERY_RETRY} 次仍未成功，跳过", "err")

            # ---- 自动点导出 ----
            self.log("\n📥 所有批次查询完成，自动点击导出 Excel ...", "head")
            try:
                export_btn = driver.find_element(By.ID, "export")
                driver.execute_script(
                    "arguments[0].scrollIntoView({block:'center'});", export_btn)
                time.sleep(0.5)
                try:
                    export_btn.click()
                except Exception:
                    driver.execute_script(
                        "document.getElementById('export').click(); execlClick();")
                self.log("  ✅ 已点击【导出 Excel】按钮", "ok")
                self.on_progress(n, n)
            except Exception as e:
                self.log(f"  ❌ 自动点击导出失败: {e}", "err")

            # ---- 浏览器保持打开，等待本批下载真正落盘 ----
            item = self._wait_for_export_download(started)
            if item:
                self.downloaded_path = item["path"]
                self.log(f"  ✅ 已捕获本批维保表：{item['name']}（{item['size']} 字节）", "ok")
                self._close_browser()
                return True, "维保表已下载并读取"

            self.download_timeout = True
            self.log("  ⏳ 暂未检测到新下载的维保表，浏览器保持打开；"
                     "请手动导出后点【读取维保表】", "err")
            return False, "未检测到维保表下载"

        except Exception as e:
            self.log(f"❌ 维保查询异常: {e}", "err")
            import traceback
            self.log(traceback.format_exc(), "err")
            return False, str(e)
        # 注意：维保表捕获成功后关闭浏览器；超时未捕获则保持打开，供手动导出。
