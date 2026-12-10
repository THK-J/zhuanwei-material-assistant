# -*- coding: utf-8 -*-
"""华为产品文档 & 维护宝典链接抓取。

流程（全部在本机浏览器中自动完成，无需登录）：
1. 打开 Info-Finder 首页，按设备型号搜索；
2. 在「常用链接」里点「文档合集」，进入该型号文档列表；
3. 自动通过华为的安全检测（点击 iframe 里的勾选框）；
4. 「选择版本」是级联下拉（如 V800R026 → V800R026C00 → V800R026C00SPC500），
   按主机版本逐级选到最匹配；
5. 打开筛选后的「产品文档包」第一条，取页面标题与链接；
6. 回到列表点「故障处理」→「维护宝典」，同样方式打开一条，取标题与链接。

WLAN 类产品的维护宝典可能是「WLAN维护宝典(V600)」「WLAN维护宝典(V200)」多个，
按型号版本前缀（如 V600）匹配对应的那一条。
"""

import re
import time

BASE_URL = "https://info.support.huawei.com/info-finder/vue/zh/enterprise/index"


def version_prefix(host_ver):
    """从主机版本提取 V800R025 / V600 这类版本前缀。"""
    text = str(host_ver or "").strip().upper()
    m = re.search(r"(V\d+R\d+)", text)
    if m:
        return m.group(1)
    # WLAN 等产品版本写作 V600 / V200（没有 R 段）
    m = re.match(r"(V\d{2,})", text)
    if m:
        return m.group(1)
    # 兜底：取前 8 位
    if len(text) >= 8 and text.startswith("V"):
        return text[:8]
    return ""


def version_levels(host_ver):
    """把主机版本拆成级联下拉的候选逐级值。

    V800R026C00SPC500 → ['V800R026', 'V800R026C00', 'V800R026C00SPC500']
    V600R023C00SPC500  → ['V600R023', 'V600R023C00', 'V600R023C00SPC500']
    """
    text = str(host_ver or "").strip().upper()
    m = re.match(r"(V\d+R\d+)(C\d+)?(SPC\d+)?", text)
    if not m:
        p = version_prefix(text)
        return [p] if p else []
    levels = [m.group(1)]
    if m.group(2):
        levels.append(m.group(1) + m.group(2))
    if m.group(3):
        levels.append(m.group(1) + m.group(2 or "") + m.group(3))
    return [x for x in levels if x]


class ProductDocsWorker:
    """抓取单个设备型号+版本对应的产品文档与维护宝典链接。"""

    def __init__(self, log, browser="auto", stop_check=None, background=True):
        self.log = log
        self.browser = browser or "auto"
        self.background = background
        self.stop_check = stop_check or (lambda: False)
        self.driver = None

    # ---------- 通用工具 ----------
    def _check_stop(self):
        if self.stop_check():
            raise RuntimeError("用户已停止")

    def _wait_text(self, text, timeout=30, poll=0.5):
        """等待页面出现指定文字（Vue 异步渲染）。"""
        deadline = time.time() + timeout
        while time.time() < deadline:
            self._check_stop()
            try:
                body = self.driver.find_element("tag name", "body").text
                if text in body:
                    return True
            except Exception:
                pass
            time.sleep(poll)
        raise RuntimeError(f"页面未出现「{text}」（可能网络慢或页面结构变化）")

    def _body(self, n=None):
        try:
            t = self.driver.find_element("tag name", "body").text
            return t if n is None else t[:n]
        except Exception:
            return ""

    def _click_js(self, elem):
        self.driver.execute_script(
            "arguments[0].scrollIntoView({block:'center'});arguments[0].click();", elem)

    def _switch_to_new_tab(self, old_handles, timeout=12):
        deadline = time.time() + timeout
        while time.time() < deadline:
            handles = self.driver.window_handles
            new = [h for h in handles if h not in old_handles]
            if new:
                self.driver.switch_to.window(new[-1])
                return True
            time.sleep(0.3)
        return False

    def _back_to_list(self, list_handle):
        """关闭当前文档标签，切回文档列表页。"""
        try:
            if self.driver.current_window_handle != list_handle:
                self.driver.close()
        except Exception:
            pass
        try:
            if list_handle in self.driver.window_handles:
                self.driver.switch_to.window(list_handle)
        except Exception:
            pass

    # ---------- 华为安全验证 ----------
    def _pass_security_check(self, ready_text=None, timeout=45):
        """自动点击华为安全检测 iframe 里的勾选框，直到页面就绪。

        ready_text: 期望最终页面出现的文字（如「选择版本」）。提供后会一直
        等待该文字出现，期间反复尝试点击验证勾选框；不提供则在确认非验证页后返回。
        """
        from selenium.webdriver.common.by import By

        deadline = time.time() + timeout
        clicked = 0
        last_click = 0.0
        while time.time() < deadline:
            self._check_stop()
            title = ""
            body = ""
            try:
                title = self.driver.title or ""
            except Exception:
                pass
            try:
                body = self.driver.find_element("tag name", "body").text
            except Exception:
                pass
            is_security = ("安全检测" in title or "安全验证" in title
                           or "正在校验浏览器环境" in body)
            if is_security:
                # 点击后给 6 秒让验证流程走完，避免重复点击打断它
                if time.time() - last_click >= 6:
                    frames = self.driver.find_elements(By.TAG_NAME, "iframe")
                    for frame in frames:
                        try:
                            self.driver.switch_to.frame(frame)
                            cbs = self.driver.find_elements(
                                By.CSS_SELECTOR, "input[type=checkbox]")
                            if cbs:
                                self._click_js(cbs[0])
                                clicked += 1
                                last_click = time.time()
                                self.log("  ✅ 已自动点击安全验证勾选框", "ok")
                        except Exception:
                            pass
                        finally:
                            try:
                                self.driver.switch_to.default_content()
                            except Exception:
                                pass
                time.sleep(1.0)
                continue
            # 非验证页
            if ready_text:
                if ready_text in body:
                    return True
                time.sleep(0.6)
                continue
            return True
        if ready_text:
            raise RuntimeError(
                f"等待页面「{ready_text}」超时（期间点击验证 {clicked} 次）")
        return True

    # ---------- 级联版本选择 ----------
    def _select_versions(self, host_ver):
        """逐级选择版本下拉，选到最匹配的一级；返回实际选到的版本列表。"""
        from selenium.webdriver.common.by import By

        want_levels = version_levels(host_ver)
        if not want_levels:
            raise RuntimeError(f"无法从主机版本「{host_ver}」识别版本")
        self.log(f"  🔎 逐级筛选版本：{' → '.join(want_levels)}", "info")

        chosen = []
        for want in want_levels:
            self._check_stop()
            inputs = self.driver.find_elements(By.CSS_SELECTOR, "input.el-select__input")
            # 第 1 个通常是 disabled 的「全部版本」占位；排序下拉的选项含「发布时间」
            selected = False
            for inp in inputs:
                if inp.get_attribute("disabled"):
                    continue
                try:
                    self._click_js(inp)
                except Exception:
                    continue
                time.sleep(0.6)

                # 找到包含目标选项的那个下拉面板
                target = None
                panels = self.driver.find_elements(By.CSS_SELECTOR, ".el-select-dropdown")
                for panel in panels:
                    try:
                        display = self.driver.execute_script(
                            "return getComputedStyle(arguments[0]).display", panel)
                    except Exception:
                        display = "none"
                    if display == "none":
                        continue
                    items = panel.find_elements(By.CSS_SELECTOR,
                                                ".el-select-dropdown__item")
                    texts = [it.text.strip() for it in items if it.text.strip()]
                    if not texts:
                        continue
                    # 排除排序下拉（选项为 版本/发布时间）
                    if "发布时间" in texts:
                        continue
                    if want in texts:
                        for it in items:
                            if it.text.strip() == want:
                                target = it
                                break
                    if target:
                        break
                if target:
                    self._click_js(target)
                    chosen.append(want)
                    selected = True
                    time.sleep(1.5)
                    break
                # 关闭未选中的下拉，继续试下一个
                try:
                    self.driver.execute_script("document.body.click();")
                except Exception:
                    pass
                time.sleep(0.2)
            if not selected:
                self.log(f"  ℹ️ 版本 {want} 无匹配项，已停在上一级 {chosen[-1] if chosen else '全部版本'}", "info")
                break
        if chosen:
            self.log(f"  ✅ 已选版本：{' → '.join(chosen)}", "ok")
        return chosen

    # ---------- 抓取文档条目 ----------
    def _doc_items(self):
        """返回当前列表里所有文档条目元素（span.doc-name）。"""
        from selenium.webdriver.common.by import By
        return [d for d in self.driver.find_elements(By.CSS_SELECTOR, "span.doc-name")
                if d.text.strip()]

    def _pick_doc(self, items, exclude_chm=False):
        """从文档条目里挑一条：优先非 (chm)；WLAN 类按版本前缀匹配。"""
        candidates = [d for d in items
                      if not (exclude_chm and "(chm)" in d.text)]
        pool = candidates or items
        if not pool:
            return None
        # WLAN 维护宝典多版本：按版本主前缀匹配标题中的 (V600)/(V200)
        main = version_prefix(self._host_ver)
        m = re.search(r"(V\d+)", main) if main else None
        short = m.group(1) if m else ""
        if short:
            for d in pool:
                text = d.text.upper()
                if re.search(rf"\(\s*{re.escape(short)}\s*\)", text):
                    return d
        return pool[0]

    def _open_doc_and_capture(self, item, label):
        """点击文档条目，切到新标签，取 (标题, 链接)。"""
        old = list(self.driver.window_handles)
        self._click_js(item)
        if not self._switch_to_new_tab(old):
            time.sleep(2)  # 未开新标签则可能原地跳转
        time.sleep(2)
        title = ""
        try:
            title = (self.driver.title or "").strip()
        except Exception:
            pass
        # 标题兜底：从正文顶部取
        if not title:
            for sel in ("h1", "h2"):
                try:
                    els = self.driver.find_elements(By.TAG_NAME, sel)
                    if els:
                        title = els[0].text.strip()
                        break
                except Exception:
                    pass
        link = (self.driver.current_url or "").strip()
        if not link.startswith("http"):
            raise RuntimeError(f"{label}取到的链接无效：{link}")
        if not title:
            title = label
        self.log(f"  🔗 {label}：{title} → {link}", "ok")
        return title, link

    # ---------- 主流程 ----------
    def run(self, model, host_ver):
        """返回 [(标题, 链接), ...]：产品文档 + 维护宝典。失败抛异常。"""
        from selenium.webdriver.common.by import By
        from .warranty import launch_browser

        self._host_ver = host_ver
        model = str(model or "").strip()
        if not model:
            raise RuntimeError("设备型号为空，无法查询产品文档")
        if not version_prefix(host_ver):
            raise RuntimeError(f"无法从主机版本「{host_ver}」识别版本前缀")

        self.driver, name = launch_browser(self.log, self.browser, self.background)[:2]
        try:
            self.log(f"🌐 正在打开华为 Info-Finder，搜索型号：{model}", "head")
            self.driver.get(BASE_URL)
            time.sleep(3)
            self._pass_security_check()

            # ① 搜索型号
            inputs = self.driver.find_elements(
                By.CSS_SELECTOR, 'input[placeholder*="产品型号"]')
            if not inputs:
                raise RuntimeError("找不到搜索框")
            search = inputs[0]
            search.click()
            search.clear()
            search.send_keys(model)
            search.send_keys("\n")
            self.log("  ✅ 已提交型号搜索", "ok")
            self._wait_text("文档合集", timeout=45)

            # ② 常用链接 → 文档合集
            links = self.driver.find_elements(
                By.XPATH, "//a[contains(normalize-space(.),'文档合集')]")
            if not links:
                raise RuntimeError("搜索结果中没有「文档合集」链接")
            old = list(self.driver.window_handles)
            self._click_js(links[0])
            self._switch_to_new_tab(old)
            # 文档合集页会再次触发安全验证，边点勾选框边等「选择版本」出现
            self._pass_security_check(ready_text="选择版本", timeout=60)
            self.log("  ✅ 已进入该型号的文档合集页", "ok")
            list_handle = self.driver.current_window_handle

            results = []

            # ③ 级联选择版本
            self._select_versions(host_ver)

            # ④ 产品文档包第一条（优先非 chm）
            docs = self._doc_items()
            if not docs:
                raise RuntimeError("筛选后未找到「产品文档包」")
            picked = self._pick_doc(docs)
            if picked is None:
                raise RuntimeError("筛选后未找到有效的产品文档包")
            self.log(f"  ✅ 筛选后共 {len(docs)} 个产品文档包，打开「{picked.text.strip()[:60]}」", "ok")
            results.append(self._open_doc_and_capture(picked, "产品文档"))

            # ⑤ 故障处理 → 维护宝典
            self._back_to_list(list_handle)
            fault = self.driver.find_elements(
                By.XPATH, "//div[normalize-space(text())='故障处理']")
            if not fault:
                fault = self.driver.find_elements(
                    By.XPATH, "//li[normalize-space(text())='故障处理']")
            if fault:
                self._click_js(fault[0])
                time.sleep(2.5)
                # 点「维护宝典」栏目（li 元素）
                tabs = self.driver.find_elements(
                    By.XPATH, "//li[normalize-space(text())='维护宝典']")
                if tabs:
                    self._click_js(tabs[0])
                    time.sleep(2.5)
                    mb = self._doc_items()
                    if mb:
                        picked_mb = self._pick_doc(mb)
                        results.append(self._open_doc_and_capture(picked_mb, "维护宝典"))
                        self.log(f"  ✅ 已获取维护宝典（{len(mb)} 条候选）", "ok")
                    else:
                        self.log("  ⚠️ 维护宝典栏目下暂无文档", "info")
                else:
                    self.log("  ⚠️ 未找到「维护宝典」栏目", "info")
            else:
                self.log("  ⚠️ 未找到「故障处理」栏目，跳过维护宝典", "info")

            return results
        finally:
            if self.driver is not None:
                try:
                    self.driver.quit()
                except Exception:
                    pass
                self.driver = None
