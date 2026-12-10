# -*- coding: utf-8 -*-
"""应用控制器 —— 前端 JS 通过 pywebview 的 js_api 调用这里的方法。

职责：
- 设备列表的增删改查 + 本地缓存
- 把测试/采集/导出配置/维保查询等耗时任务放到后台线程
- 通过 js_callback 把日志、进度、状态、验证码图片实时推送到前端
"""

import json
import os
import re
import shutil
import sys
import threading
import time
import webbrowser
import subprocess
import urllib.request
import zipfile
from concurrent.futures import ThreadPoolExecutor, as_completed

from .collector import DeviceCollector
from . import excel_utils

# ---- 路径解析（兼容源码运行 & PyInstaller 打包）----
if getattr(sys, "frozen", False):
    APP_DIR = os.path.dirname(sys.executable)
    RESOURCE_DIR = getattr(sys, "_MEIPASS", APP_DIR)
else:
    APP_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    RESOURCE_DIR = APP_DIR

TEMPLATE_FILE = os.path.join(RESOURCE_DIR, "assets", "XXX项目-设备档案.xlsx")
BATCH_TEMPLATE_FILE = os.path.join(RESOURCE_DIR, "assets", "批量设备IP登录模版.xlsx")
CACHE_FILE = os.path.join(APP_DIR, "device_list_cache.json")

# ---- 自动更新（GitHub Releases）----
CURRENT_VERSION = "2.6.0"
DEFAULT_UPDATE_REPO = "THK-J/zhuanwei-material-assistant"
UPDATE_CONFIG_FILE = os.path.join(APP_DIR, "update_config.json")
UPDATE_DIR = os.path.join(APP_DIR, "updates")
APP_EXE_NAME = "转维材料助手.exe"


class Api:
    """暴露给前端的 API 对象。所有返回值都会被 pywebview 序列化成 JSON。"""

    def __init__(self):
        self._window = None
        self._devices = []          # list[dict]，每个设备含 id/ip/user/pwd/port/... 字段
        self._seq = 0
        self._stop_flag = False
        self._busy = False
        self._batch_records = []          # 内存临时区：设备信息（导出 Excel 时落盘并清空）
        self._last_result_path = None
        self._warranty_cache = []          # 内存临时区：维保信息（导出 Excel 时落盘并清空）
        self._warranty_loaded_sig = None   # 已加载维保文件签名，避免重复导入
        self._last_project_name = ""
        # 预览缓存：产品文档 / 配置在各自任务完成后留存内容，供「预览」按钮查看
        self._preview_store = {"product_docs": [], "config": []}
        self._task_lock = threading.Lock()
        self._buffer_lock = threading.RLock()   # 保护内存临时区的并发读写
        # 并发采集相关锁：JS 推送 / 缓存落盘 / 设备列表修改
        self._js_lock = threading.Lock()
        self._cache_lock = threading.Lock()
        self._devices_lock = threading.RLock()
        self._parallel = 4

        # 验证码同步等待：worker 线程 put 请求，前端提交时 set 结果
        self._captcha_event = threading.Event()
        self._captcha_result = {"value": None}

        # 维保查询浏览器选择（auto/Edge/Chrome）+ 后台运行开关，持久化到本地
        self._browser = self._load_browser_setting()
        self._browser_background = self._load_background_setting()

        # 自动更新：GitHub 仓库地址（持久化），默认空表示未配置
        self._update_repo = self._load_update_repo()

    # ============ 窗口/事件 ============
    def bind_window(self, window):
        self._window = window

    def _js(self, expr):
        """线程安全地调用前端 JS（多线程采集时会有多个线程同时推送）。"""
        if self._window is None:
            return
        with self._js_lock:
            try:
                self._window.evaluate_js(expr)
            except Exception:
                pass

    def _js_str(self, s):
        return json.dumps(s, ensure_ascii=False)

    # ============ 推送到前端 ============
    def push_log(self, msg, tag="info"):
        self._js(f"window.App.pushLog({self._js_str(str(msg))}, {self._js_str(tag)})")

    def push_progress(self, current, total, label=None):
        if current is None:
            self._js(f"window.App.setIndeterminate({self._js_str(label or '处理中 ...')})")
        else:
            self._js(f"window.App.setProgress({current}, {total}, {self._js_str(label or '')})")

    def push_status(self, text):
        self._js(f"window.App.setStatus({self._js_str(text)})")

    def push_devices(self):
        # 不把密码发到前端展示（前端只需要展示字段）；但保留标记以区分
        with self._devices_lock:
            safe = [{k: v for k, v in d.items() if k != "pwd"}
                    for d in self._devices]
        self._js(f"window.App.setDevices({json.dumps(safe, ensure_ascii=False)})")

    def push_busy(self, busy):
        self._busy = busy
        self._js(f"window.App.setBusy({str(busy).lower()})")

    # ============ 设备列表 ============
    def _next_id(self):
        self._seq += 1
        return f"dev_{self._seq}"

    def load_state(self):
        """前端启动时调用：返回设备列表、配置、缓存状态。"""
        self._load_cache()
        self.push_devices()
        return {
            "devices": [{k: v for k, v in d.items() if k != "pwd"}
                        for d in self._devices],
            "template_ok": os.path.isfile(TEMPLATE_FILE),
            "batch_template_ok": os.path.isfile(BATCH_TEMPLATE_FILE),
            "ocr_hint": "内置 OCR 自动识别验证码，失败可人工输入",
            "browser": self.get_browser_setting(),
            "parallel": self._parallel,
            "app_dir": APP_DIR,
            "update": self.get_update_setting(),
            "export_status": self.get_export_status(),
        }

    @staticmethod
    def _normalize_mode(mode):
        """统一登录模式字段：ssh / telnet。"""
        return "telnet" if str(mode or "ssh").strip().lower() in ("telnet", "tel") else "ssh"

    def add_device(self, ip, user, pwd, port=22, mode="ssh"):
        ip = str(ip).strip()
        user = str(user).strip()
        pwd = str(pwd).strip()
        if not ip or not user or not pwd:
            return {"ok": False, "error": "IP、账号名、密码均为必填"}
        try:
            port = int(port)
        except (ValueError, TypeError):
            return {"ok": False, "error": "端口必须为整数"}
        mode = self._normalize_mode(mode)
        dev = {
            "id": self._next_id(), "sel": True, "status": "",
            "ip": ip, "user": user, "pwd": pwd, "port": port, "mode": mode,
            "ne_name": "", "device_model": "", "host_ver": "", "patch_ver": "",
        }
        with self._devices_lock:
            self._devices.append(dev)
        self._save_cache()
        self.push_devices()
        self.push_log(f"➕ 新增设备: {ip} ({user}, {mode.upper()})", "ok")
        return {"ok": True, "id": dev["id"]}

    def update_device(self, dev_id, fields):
        dev = self._find(dev_id)
        if not dev:
            return {"ok": False, "error": "设备不存在"}
        with self._devices_lock:
            for k in ("ip", "user", "pwd", "ne_name", "device_model", "host_ver", "patch_ver"):
                if k in fields and fields[k] is not None:
                    dev[k] = str(fields[k])
            if "mode" in fields and fields["mode"] is not None:
                dev["mode"] = self._normalize_mode(fields["mode"])
            if "port" in fields:
                try:
                    dev["port"] = int(fields["port"])
                except (ValueError, TypeError):
                    pass
            if "sel" in fields:
                dev["sel"] = bool(fields["sel"])
        self._save_cache()
        self.push_devices()
        self.push_log(f"✏️ 已编辑设备: {dev['ip']} ({dev['user']})", "ok")
        return {"ok": True}

    def delete_devices(self, ids):
        with self._devices_lock:
            before = len(self._devices)
            self._devices = [d for d in self._devices if d["id"] not in ids]
            removed = before - len(self._devices)
        self._save_cache()
        self.push_devices()
        self.push_log(f"🗑️ 已删除 {removed} 台设备", "ok")
        return {"ok": True, "removed": removed}

    def clear_devices(self):
        with self._devices_lock:
            n = len(self._devices)
            self._devices = []
        self._save_cache()
        self.push_devices()
        self.push_log(f"🗑️ 已清空 {n} 台设备", "ok")
        return {"ok": True}

    def set_all_selected(self, selected):
        with self._devices_lock:
            for d in self._devices:
                d["sel"] = bool(selected)
        self._save_cache()
        self.push_devices()
        self.push_log(f"{'全选' if selected else '取消全选'} {len(self._devices)} 台设备", "ok")
        return {"ok": True}

    def sort_devices(self, key, desc=False):
        valid = {"ip", "ne_name", "device_model", "host_ver", "patch_ver"}
        if key not in valid:
            return {"ok": False, "error": "无效排序列"}

        def sk(dev):
            v = dev.get(key, "") or ""
            if key == "ip" and v:
                parts = v.split(".")
                try:
                    return (0, tuple(int(p) for p in parts))
                except ValueError:
                    pass
            return (1, str(v).lower())

        with self._devices_lock:
            self._devices.sort(key=sk, reverse=desc)
        self._save_cache()
        self.push_devices()
        self.push_log(f"↕️ 已按 [{key}] {'降序' if desc else '升序'} 排序", "ok")
        return {"ok": True}

    def set_location(self, province, city, address):
        self._location = {
            "province": str(province or "").strip(),
            "city": str(city or "").strip(),
            "address": str(address or "").strip(),
        }

    def set_settings(self, timeout=10, port=22, append=False, parallel=4):
        self._timeout = int(timeout) if str(timeout).isdigit() else 10
        self._default_port = int(port) if str(port).isdigit() else 22
        self._append_mode = bool(append)
        try:
            p = int(parallel)
        except (ValueError, TypeError):
            p = 4
        self._parallel = max(1, min(p, 32))

    # ============ 维保浏览器设置 ============
    def _browser_config_path(self):
        return os.path.join(APP_DIR, "browser_config.json")

    def _load_browser_setting(self):
        try:
            with open(self._browser_config_path(), "r", encoding="utf-8") as f:
                val = json.load(f).get("browser", "auto")
            return val if val in ("auto", "Edge", "Chrome") else "auto"
        except Exception:
            return "auto"

    def _load_background_setting(self):
        """浏览器是否后台运行（默认 True，窗口移出屏幕）。"""
        try:
            with open(self._browser_config_path(), "r", encoding="utf-8") as f:
                val = json.load(f).get("background", True)
            return bool(val)
        except Exception:
            return True

    def _save_browser_config(self):
        try:
            with open(self._browser_config_path(), "w", encoding="utf-8") as f:
                json.dump({"browser": self._browser,
                           "background": self._browser_background},
                          f, ensure_ascii=False)
        except Exception:
            pass

    def get_browser_setting(self):
        """当前浏览器选择 + 本机可用浏览器列表 + 后台运行开关。"""
        from .warranty import _browser_profiles
        return {
            "current": self._browser,
            "available": [p["name"] for p in _browser_profiles()],
            "background": self._browser_background,
        }

    def set_browser(self, browser="auto", background=None):
        """设置维保查询使用的浏览器/后台模式，并持久化。"""
        b = str(browser or "auto")
        if b.lower() == "edge":
            b = "Edge"
        elif b.lower() == "chrome":
            b = "Chrome"
        else:
            b = "auto"
        self._browser = b
        if background is not None:
            self._browser_background = bool(background)
        self._save_browser_config()
        return {"ok": True, "browser": b, "background": self._browser_background}

    def _find(self, dev_id):
        for d in self._devices:
            if d["id"] == dev_id:
                return d
        return None

    def _checked(self):
        return [d for d in self._devices if d.get("sel")]

    # ============ 缓存 ============
    def _save_cache(self):
        try:
            with self._cache_lock:
                with self._devices_lock:
                    items = [{
                        "ip": d["ip"], "user": d["user"], "pwd": d["pwd"],
                        "port": d["port"], "mode": d.get("mode", "ssh"),
                        "ne_name": d.get("ne_name", ""),
                        "device_model": d.get("device_model", ""),
                        "host_ver": d.get("host_ver", ""), "patch_ver": d.get("patch_ver", ""),
                        "sel": d.get("sel", True),
                    } for d in self._devices]
                with open(CACHE_FILE, "w", encoding="utf-8") as f:
                    json.dump(items, f, ensure_ascii=False, indent=2)
        except Exception:
            pass

    def _load_cache(self):
        if not os.path.isfile(CACHE_FILE):
            return
        try:
            with open(CACHE_FILE, "r", encoding="utf-8") as f:
                items = json.load(f)
            self._devices = []
            for item in items:
                self._devices.append({
                    "id": self._next_id(), "sel": item.get("sel", True), "status": "",
                    "ip": item["ip"], "user": item["user"], "pwd": item["pwd"],
                    "port": item.get("port", 22),
                    "mode": self._normalize_mode(item.get("mode", "ssh")),
                    "ne_name": item.get("ne_name", ""),
                    "device_model": item.get("device_model", ""),
                    "host_ver": item.get("host_ver", ""),
                    "patch_ver": item.get("patch_ver", ""),
                })
            if items:
                self.push_log(f"💾 已从缓存加载 {len(items)} 台设备", "ok")
        except Exception:
            pass

    # ============ 内存临时档案（导出 Excel 时才落盘、才清空）============
    @staticmethod
    def _device_record_key(rec):
        """设备记录的去重指纹：优先整机条码 ESN，其次「网元名+IP」，最后整行。"""
        esn = str(rec.get("esn") or "").strip()
        if esn:
            return ("esn", esn.upper())
        ne = str(rec.get("ne_name") or "").strip()
        host = str(rec.get("_host") or rec.get("ip") or "").strip()
        if ne or host:
            return ("host", ne.upper(), host.lower())
        return ("row", tuple(str(rec.get(k, "")) for k in
                             ("device_model", "host_ver", "patch_ver", "province", "city", "address")))

    def _merge_device_records(self, records):
        """把设备记录合并进内存临时区（去重、不覆盖），返回新增条数。"""
        added = 0
        with self._buffer_lock:
            seen = {self._device_record_key(r) for r in self._batch_records}
            for rec in records:
                key = self._device_record_key(rec)
                if key in seen:
                    continue
                seen.add(key)
                self._batch_records.append(rec)
                added += 1
        return added

    def _merge_warranty_rows(self, rows):
        """把维保行合并进内存临时区（内容级去重、不覆盖），返回新增条数。"""
        added = 0
        with self._buffer_lock:
            seen = {excel_utils._warranty_row_key(r) for r in self._warranty_cache}
            for row in rows:
                key = excel_utils._warranty_row_key(row)
                if key in seen:
                    continue
                seen.add(key)
                self._warranty_cache.append(row)
                added += 1
        return added

    def get_export_status(self):
        """前端据此决定是否允许导出 Excel，以及按钮上的计数提示。"""
        with self._buffer_lock:
            dev = len(self._batch_records)
            war = len(self._warranty_cache)
        return {"ok": True, "devices": dev, "warranty": war, "can_export": bool(dev or war)}

    def push_export_status(self):
        """把临时区计数推送到前端，实时更新导出按钮可用状态。"""
        s = self.get_export_status()
        self._js(f"window.App.setExportStatus({json.dumps(s, ensure_ascii=False)})")

    def clear_temp_buffer(self):
        """清空内存临时档案（导出 Excel 成功后调用）。"""
        with self._buffer_lock:
            d = len(self._batch_records)
            w = len(self._warranty_cache)
            self._batch_records = []
            self._warranty_cache = []
        self.push_export_status()
        return d, w

    # ============ 文件对话框（tkinter 原生，稳定可靠）============
    # 说明：pywebview 的对话框 API 在不同版本间差异较大（open_file_dialog /
    # create_file_dialog / save_file_dialog 等），且必须在窗口就绪后调用。
    # 改用标准库 tkinter.filedialog，不增加打包体积，任何版本都能用。
    def _tk_root(self):
        import tkinter as tk
        root = tk.Tk()
        root.withdraw()          # 隐藏主窗口
        root.attributes("-topmost", True)
        return root

    def _parse_file_types(self, file_types):
        """把 ['Excel (*.xlsx;*.xls)', '所有文件 (*.*)'] 转成 tkinter 格式。"""
        result = []
        for ft in (file_types or []):
            m = re.match(r"^(.*?)\((.*?)\)\s*$", ft)
            if m:
                desc, pats = m.group(1).strip(), m.group(2).strip()
                result.append((desc or "文件", pats.replace(";", " ")))
            else:
                result.append(("文件", ft))
        return result or [("所有文件", "*.*")]

    def _run_dialog(self, fn):
        """在独立线程跑 tkinter 对话框（避免阻塞 pywebview 主线程）。"""
        import tkinter.messagebox as mb
        result = {"value": None}
        done = threading.Event()

        def worker():
            root = None
            try:
                root = self._tk_root()
                result["value"] = fn(root)
            except Exception as e:
                result["error"] = str(e)
            finally:
                try:
                    if root is not None:
                        root.destroy()
                except Exception:
                    pass
                done.set()

        t = threading.Thread(target=worker, daemon=True)
        t.start()
        done.wait(timeout=120)
        if "error" in result:
            self.push_log(f"打开文件对话框失败: {result['error']}", "err")
        return result["value"]

    def pick_file(self, multiple=False, file_types=None):
        """打开原生文件选择对话框，返回路径字符串（取消返回 None）。"""
        import tkinter.filedialog as fd
        ft = self._parse_file_types(file_types)
        def _open(root):
            p = fd.askopenfilename(
                title="选择文件", filetypes=ft,
                multiple=False, parent=root,
            )
            return p or None
        return self._run_dialog(_open)

    def pick_folder(self):
        """打开原生文件夹选择对话框。"""
        import tkinter.filedialog as fd
        def _open(root):
            p = fd.askdirectory(title="选择文件夹", parent=root)
            return p or None
        return self._run_dialog(_open)

    def save_file(self, file_types=None, filename=""):
        """打开原生保存对话框，返回路径字符串。"""
        import tkinter.filedialog as fd
        ft = self._parse_file_types(file_types)
        def _open(root):
            p = fd.asksaveasfilename(
                title="保存文件", filetypes=ft,
                initialfile=filename or "", parent=root,
            )
            return p or None
        return self._run_dialog(_open)

    def get_record_count(self):
        return len(self._batch_records)

    def import_batch_from_path(self, path):
        """前端选好文件后调用：读取 Excel 并导入设备。"""
        devices, errors = excel_utils.load_batch_template(path)
        if errors:
            self.push_log(f"📥 批量导入：{len(errors)} 行有问题（已跳过）", "err")
            for e in errors[:10]:
                self.push_log(f"   {e}", "err")

        with self._devices_lock:
            existing = {(d["ip"], d["user"]) for d in self._devices}
            added = 0
            for d in devices:
                key = (d["ip"], d["user"])
                if key not in existing:
                    self._devices.append({
                        "id": self._next_id(), "sel": True, "status": "",
                        "ip": d["ip"], "user": d["user"], "pwd": d["pwd"],
                        "port": d.get("port", 22),
                        "mode": self._normalize_mode(d.get("mode", "ssh")),
                        "ne_name": "", "device_model": "", "host_ver": "", "patch_ver": "",
                    })
                    existing.add(key)
                    added += 1
        self._save_cache()
        self.push_devices()
        self.push_log(f"📥 批量导入: {os.path.basename(path)} → 新增 {added} 台，共 {len(self._devices)} 台",
                      "ok" if added else "err")
        return {"ok": True, "added": added, "errors": errors, "total": len(self._devices)}

    @staticmethod
    def _warranty_sig(path):
        """文件内容签名（MD5），用于避免同一份维保表重复导入。

        用内容而非路径/时间：浏览器多次下载会生成 ivyborg(1).xls 等新文件，
        路径与 mtime 都不同，但内容一样 —— 按内容比对才能正确去重。
        """
        try:
            import hashlib
            h = hashlib.md5()
            with open(path, "rb") as f:
                for chunk in iter(lambda: f.read(65536), b""):
                    h.update(chunk)
            return h.hexdigest()
        except Exception:
            return None

    def _ingest_warranty(self, path, source="导入"):
        """读取并吸收一份 ivyborg 维保表（自动/手动共用）。"""
        sig = self._warranty_sig(path)
        if sig and sig == self._warranty_loaded_sig:
            self.push_log("  ℹ️ 该维保表与上次读取的相同，已跳过重复导入", "info")
            return {"ok": True, "rows": 0, "skipped": True}
        try:
            rows, meta = excel_utils.load_ivyborg(path)
        except Exception as e:
            self.push_log(f"读取维保文件失败: {e}", "err")
            return {"ok": False, "error": str(e)}
        self.push_log(f"📂 {source} ivyborg 维保表: [{meta['sheet']}] {meta['rows']} 行 × {meta['cols']} 列", "head")
        self.push_log(f"  有效数据行: {len(rows)}", "ok")
        if not rows:
            return {"ok": False, "error": "未找到有效数据行"}

        # 统一合并进内存临时区：按内容去重、不覆盖，导出 Excel 时一并落盘
        fresh = self._merge_warranty_rows(rows)
        dup = len(rows) - fresh
        if dup:
            self.push_log(f"  ℹ️ 跳过 {dup} 行重复维保数据（临时档案中已存在）", "info")
        with self._buffer_lock:
            total_war = len(self._warranty_cache)
        self.push_log(f"  ✅ 维保数据已合并到临时档案（新增 {fresh} 行，累计 {total_war} 行），导出 Excel 时写入", "ok")
        self.push_export_status()
        if sig:
            self._warranty_loaded_sig = sig
        return {"ok": True, "rows": len(rows), "added": fresh}

    def import_warranty_from_path(self, path):
        """手动指定路径读取维保表（保留原有的手动导入入口）。"""
        return self._ingest_warranty(path, "手动导入")

    def auto_import_warranty(self):
        """自动读取下载目录里最新的一份 ivyborg.xls（含带括号重名文件）。"""
        from . import warranty_auto
        item = warranty_auto.find_latest()
        if not item:
            self.push_log("未在下载目录找到 ivyborg.xls，请在浏览器导出后重试", "err")
            return {"ok": False, "error": "未找到 ivyborg.xls"}
        self.push_log(f"🔎 自动定位到最新维保表：{warranty_auto.describe(item)}", "info")
        return self._ingest_warranty(item["path"], "自动读取")

    def download_template(self, save_path):
        """把内置批量模板复制到用户指定路径。"""
        try:
            import shutil
            shutil.copyfile(BATCH_TEMPLATE_FILE, save_path)
            self.push_log(f"📤 已下载批量模板到: {save_path}", "ok")
            return {"ok": True}
        except Exception as e:
            return {"ok": False, "error": str(e)}

    def open_external(self, url):
        webbrowser.open(url)
        return {"ok": True}

    # ---- 产品文档 & 维护手册 ----
    def export_product_docs(self):
        """查询设备列表中所有不同型号的产品文档链接，汇总导出为 txt。

        按设备型号去重（同一型号只查一次，版本取该型号第一台设备的值）。
        """
        with self._devices_lock:
            devices = [dict(d) for d in self._devices]

        seen = set()
        pairs = []
        missing_model = missing_ver = 0
        for d in devices:
            model = (d.get("device_model") or "").strip()
            host_ver = (d.get("host_ver") or "").strip()
            if not model:
                missing_model += 1
                continue
            if not host_ver:
                missing_ver += 1
                continue
            key = re.sub(r"\s+", " ", model).upper()
            if key in seen:
                continue
            seen.add(key)
            pairs.append((model, host_ver))

        if missing_model:
            self.push_log(f"ℹ️ {missing_model} 台设备没有设备型号（先执行采集/测试连通），已跳过", "info")
        if missing_ver:
            self.push_log(f"ℹ️ {missing_ver} 台设备没有主机版本（先执行采集/测试连通），已跳过", "info")
        if not pairs:
            self.push_log("没有可查询的产品文档：设备列表中没有可用的型号+主机版本", "err")
            return {"ok": False, "error": "设备列表中没有可用的型号和主机版本"}

        duplicates = len(devices) - missing_model - missing_ver - len(pairs)
        extra = f"（已跳过 {duplicates} 台重复型号的设备）" if duplicates else ""
        self.push_log(f"📚 共 {len(devices)} 台设备，去重后需查询 {len(pairs)} 个型号{extra}", "head")
        return self._run_task(self._product_docs_worker, pairs)

    def _product_docs_worker(self, pairs):
        from .product_docs import ProductDocsWorker

        results = []
        total = len(pairs)
        for i, (model, host_ver) in enumerate(pairs, 1):
            if self._stop_flag:
                self.push_log("用户已停止产品文档查询", "err")
                break
            self.push_log(f"[{i}/{total}] 📚 正在查询 [{model}]（{host_ver}）的产品文档&维护手册", "head")
            worker = ProductDocsWorker(
                log=lambda m, tag="info": self.push_log(m, tag),
                browser=self._browser,
                background=self._browser_background,
                stop_check=lambda: self._stop_flag,
            )
            try:
                entries = worker.run(model, host_ver)  # [(标题, 链接), ...]
            except Exception as e:
                self.push_log(f"  ❌ [{model}] 获取产品文档链接失败：{e}", "err")
            else:
                results.extend(entries)
            finally:
                try:
                    if worker.driver is not None:
                        worker.driver.quit()
                except Exception:
                    pass
                worker.driver = None
            self.push_progress(i, total, "产品文档&维护手册")

        if not results:
            self.push_log("本次没有获取到任何产品文档链接，未导出 txt", "err")
            return

        # 缓存本次结果，供「预览」按钮查看（无需落盘）
        self._preview_store["product_docs"] = [list(t) for t in results]
        self.push_log(f"💾 共获取 {len(results)} 条文档链接，请选择保存位置导出「产品文档&维护手册.txt」", "info")
        path = self.save_file(
            ["文本文件 (*.txt)", "所有文件 (*.*)"], "产品文档&维护手册.txt")
        if not path:
            self.push_log("已取消导出", "info")
            return
        if not str(path).lower().endswith(".txt"):
            path = str(path) + ".txt"
        try:
            lines = []
            for title, link in results:
                lines.append(f"{title}：")
                lines.append(link)
            with open(path, "w", encoding="utf-8") as f:
                f.write("\n".join(lines) + "\n")
            self.push_log(f"✅ 已导出 {len(results)} 条文档链接：{path}", "ok")
        except Exception as e:
            self.push_log(f"写入文件失败：{e}", "err")

    # ============ 任务控制 ============
    def stop(self):
        self._stop_flag = True
        self.push_log("收到停止信号，等待当前操作结束 ...", "err")
        return {"ok": True}

    def clear_log(self):
        self._js("window.App.clearLog()")
        return {"ok": True}

    def _run_task(self, fn, *args):
        """启动后台任务（保证同一时间只有一个任务）。"""
        if self._busy:
            return {"ok": False, "error": "有任务正在运行"}
        self._stop_flag = False
        self.push_busy(True)
        self.push_status("准备中 ...")

        def wrapper():
            try:
                fn(*args)
            except Exception as e:
                self.push_log(f"任务异常: {e}", "err")
            finally:
                self.push_busy(False)
                self.push_status("就绪")
                self.push_progress(0, 0)

        t = threading.Thread(target=wrapper, daemon=True)
        t.start()
        return {"ok": True}

    def _parallel_limit(self, total):
        """实际并发数：受设置与设备数双重限制。"""
        try:
            p = int(getattr(self, "_parallel", 4))
        except (ValueError, TypeError):
            p = 4
        return max(1, min(p, max(1, total)))

    def _run_devices_parallel(self, devices, fn, label):
        """并发执行每台设备的任务，结果按设备原顺序返回。

        fn(dev, index) 返回 (ok: bool, payload)；异常按失败处理。
        返回 [(ok, payload), ...]，顺序与 devices 一致。
        """
        total = len(devices)
        workers = self._parallel_limit(total)
        results = [None] * total
        done = [0]
        done_lock = threading.Lock()
        self.push_log(f"⚡ 并发模式：{workers} 台设备同时进行（共 {total} 台）", "info")

        def run(idx, dev):
            fail_payload = dev.get("ip", "?") if isinstance(dev, dict) else None
            try:
                if self._stop_flag:
                    results[idx] = (False, fail_payload)
                else:
                    results[idx] = fn(dev, idx + 1)
            except Exception as e:
                self.push_log(f"[{idx + 1}/{total}] 异常: {e}", "err")
                results[idx] = (False, fail_payload)
            finally:
                with done_lock:
                    done[0] += 1
                    self.push_progress(done[0], total, label)

        with ThreadPoolExecutor(max_workers=workers) as pool:
            futures = [pool.submit(run, i, dev) for i, dev in enumerate(devices)]
            for f in as_completed(futures):
                try:
                    f.result()
                except Exception as e:
                    self.push_log(f"并发任务异常: {e}", "err")
        return results

    def _set_row_status(self, dev_id, status):
        with self._devices_lock:
            d = self._find(dev_id)
            if d:
                d["status"] = status
        self.push_devices()

    def _update_row_version(self, dev_id, ne_name=None, device_model=None,
                            host_ver=None, patch_ver=None):
        with self._devices_lock:
            d = self._find(dev_id)
            if not d:
                return
            if ne_name is not None:
                d["ne_name"] = ne_name
            if device_model is not None:
                d["device_model"] = device_model
            if host_ver is not None:
                d["host_ver"] = host_ver
            if patch_ver is not None:
                d["patch_ver"] = patch_ver
        self._save_cache()
        self.push_devices()

    # ---- 测试连通 ----
    def test_connection(self):
        devices = self._checked()
        if not devices:
            self.push_log("没有选中的设备，请先勾选设备", "err")
            return {"ok": False, "error": "没有选中的设备"}
        return self._run_task(self._test_worker, devices)

    def _test_worker(self, devices):
        timeout = getattr(self, "_timeout", 10)
        total = len(devices)

        def test_one(dev, i):
            self._set_row_status(dev["id"], "")
            self.push_log(f"[{i}/{total}] 测试 {dev['ip']} ({dev['user']}, "
                          f"{dev.get('mode', 'ssh').upper()}) ...", "head")
            collector = DeviceCollector(
                dev["ip"], dev["user"], dev["pwd"], port=dev["port"],
                timeout=timeout, log_callback=lambda m: self.push_log(m),
                stop_check=lambda: self._stop_flag,
                mode=dev.get("mode", "ssh"),
            )
            try:
                if collector.connect():
                    info = collector.probe()
                    self._update_row_version(
                        dev["id"], ne_name=info["ne_name"],
                        device_model=info["device_model"],
                        host_ver=info["host_ver"], patch_ver=info["patch_ver"])
                    self._set_row_status(dev["id"], "ok")
                    self.push_log(
                        f"  ✅ 成功 | 设备名:{info['ne_name'] or '(未识别)'} | "
                        f"型号:{info['device_model'] or '(未识别)'} | "
                        f"主机版本:{info['host_ver'] or '(未识别)'} | 补丁:{info['patch_ver'] or '(未识别)'}", "ok")
                    return True, None
                self._set_row_status(dev["id"], "fail")
                self.push_log("  ❌ 连接失败", "err")
                return False, dev["ip"]
            except Exception as e:
                self._set_row_status(dev["id"], "fail")
                self.push_log(f"  ❌ 异常: {e}", "err")
                return False, dev["ip"]
            finally:
                collector.close()

        results = self._run_devices_parallel(devices, test_one, "测试连通")
        ok_count = sum(1 for ok, _ in results if ok)
        fail_count = total - ok_count
        if self._stop_flag:
            self.push_log("用户已停止测试", "err")
        self.push_log(f"\n测试完成：✅ {ok_count} 台成功，❌ {fail_count} 台失败",
                      "ok" if fail_count == 0 else "err")

    # ---- 开始采集 ----
    def collect(self):
        devices = self._checked()
        if not devices:
            self.push_log("没有选中的设备，请先勾选设备", "err")
            return {"ok": False, "error": "没有选中的设备"}
        if not os.path.isfile(TEMPLATE_FILE):
            self.push_log(f"模板缺失: {TEMPLATE_FILE}", "err")
            return {"ok": False, "error": "设备档案模板缺失"}
        return self._run_task(self._collect_worker, devices)

    def _collect_worker(self, devices, for_warranty=False):
        timeout = getattr(self, "_timeout", 10)
        loc = getattr(self, "_location", {"province": "", "city": "", "address": ""})
        total = len(devices)

        def collect_one(dev, i):
            self._set_row_status(dev["id"], "")
            self.push_log(f"[{i}/{total}] 采集 {dev['ip']} ({dev['user']}, "
                          f"{dev.get('mode', 'ssh').upper()})", "head")
            collector = DeviceCollector(
                dev["ip"], dev["user"], dev["pwd"], port=dev["port"],
                timeout=timeout, log_callback=lambda m: self.push_log(m),
                stop_check=lambda: self._stop_flag,
                mode=dev.get("mode", "ssh"),
            )
            try:
                if collector.connect():
                    def ver_cb(nn, m, hv, pv, _id=dev["id"]):
                        self._update_row_version(_id, ne_name=nn, device_model=m,
                                                 host_ver=hv, patch_ver=pv)

                    # 维保自动采集优化：设备已有型号/主机版本/补丁时，只查 ESN，
                    # 避免重复执行 display version（测试连通已采集过这些信息）。
                    have_info = all((dev.get(k) or "").strip() for k in
                                    ("device_model", "host_ver", "patch_ver"))
                    if for_warranty and have_info:
                        self.push_log("  ⚡ 型号/版本/补丁已有，仅查询 ESN（跳过重复采集）")
                        rec = collector.collect_esn_only(
                            known={k: dev.get(k, "") for k in
                                   ("ne_name", "device_model", "host_ver", "patch_ver")},
                            province=loc["province"], city=loc["city"],
                            address=loc["address"])
                        # 兜底：只查 ESN 没拿到时，回退完整采集
                        if not (rec.get("esn") or "").strip():
                            self.push_log("  ⚠️ 仅查 ESN 未获取到，回退完整采集", "info")
                            rec = collector.collect(
                                province=loc["province"], city=loc["city"],
                                address=loc["address"], version_callback=ver_cb)
                    else:
                        rec = collector.collect(
                            province=loc["province"], city=loc["city"],
                            address=loc["address"], version_callback=ver_cb)
                    rec["_host"] = dev["ip"]
                    self._set_row_status(dev["id"], "ok")
                    return True, rec
                self._set_row_status(dev["id"], "fail")
                return False, dev["ip"]
            except Exception as e:
                self.push_log(f"异常：{e}", "err")
                self._set_row_status(dev["id"], "fail")
                return False, dev["ip"]
            finally:
                collector.close()

        results = self._run_devices_parallel(devices, collect_one, "采集设备")
        records = [payload for ok, payload in results if ok]
        failed = [payload for ok, payload in results if not ok and payload]

        # 统一合并进内存临时区：去重、不覆盖，直到导出 Excel 才落盘并清空
        added = self._merge_device_records(records)
        dup = len(records) - added
        if dup:
            self.push_log(f"  ℹ️ 本次有 {dup} 条设备记录与已有档案重复，已自动跳过", "info")
        if self._stop_flag:
            self.push_log("用户已停止采集", "err")
        self.push_log(f"\n采集结束：成功 {len(records)}，失败 {len(failed)}",
                      "ok" if not failed else "err")
        if failed:
            self.push_log("失败列表: " + ", ".join(failed), "err")
        with self._buffer_lock:
            total_records = len(self._batch_records)
        if for_warranty:
            self.push_log(f"✅ 已为维保查询采集 {len(records)} 台设备（临时档案累计 {total_records} 条）", "ok")
        else:
            self.push_log(f"✅ 采集记录已就绪（临时档案累计 {total_records} 条），点击【导出 Excel】保存", "ok")
        self.push_export_status()
        return records

    # ---- 导出配置 ----
    def export_config(self, save_dir, project_name=""):
        devices = self._checked()
        if not devices:
            return {"ok": False, "error": "没有选中的设备"}
        return self._run_task(self._export_config_worker, devices, save_dir, project_name)

    def _export_config_worker(self, devices, save_dir, project_name):
        timeout = getattr(self, "_timeout", 10)
        total = len(devices)

        def export_one(dev, i):
            self._set_row_status(dev["id"], "")
            self.push_log(f"[{i}/{total}] 导出配置 {dev['ip']} ({dev['user']}, "
                          f"{dev.get('mode', 'ssh').upper()})", "head")
            collector = DeviceCollector(
                dev["ip"], dev["user"], dev["pwd"], port=dev["port"],
                timeout=timeout, log_callback=lambda m: self.push_log(m),
                stop_check=lambda: self._stop_flag,
                mode=dev.get("mode", "ssh"),
            )
            try:
                if collector.connect():
                    out_ver, _ = collector._send_and_read("display version", timeout)
                    model, hv, pv = DeviceCollector.parse_version_info(out_ver)
                    if model or hv or pv:
                        self._update_row_version(dev["id"], device_model=model,
                                                 host_ver=hv, patch_ver=pv)
                    ne_name, config_text = collector.export_config()
                    self._update_row_version(dev["id"], ne_name=ne_name)
                    self._set_row_status(dev["id"], "ok")
                    return True, (ne_name or dev["ip"], config_text)
                self._set_row_status(dev["id"], "fail")
                return False, None
            except Exception as e:
                self._set_row_status(dev["id"], "fail")
                self.push_log(f"  ❌ 异常: {e}", "err")
                return False, None
            finally:
                collector.close()

        results = self._run_devices_parallel(devices, export_one, "导出配置")
        configs = [payload for ok, payload in results if ok]
        if self._stop_flag:
            self.push_log("用户已停止导出配置", "err")

        if not configs:
            self.push_log("没有成功导出的配置", "err")
            return

        # 缓存本次结果，供「预览」按钮查看（无需落盘）
        self._preview_store["config"] = [[n, c] for n, c in configs]
        self.push_log(f"\n导出配置完成：成功 {len(configs)} 台", "ok")
        if not save_dir:
            self.push_log("未选择保存目录，配置未在磁盘保存", "info")
            return
        if "项目" not in project_name:
            project_name = project_name + "项目"
        target_dir = os.path.join(save_dir, f"{project_name}-配置文件")
        os.makedirs(target_dir, exist_ok=True)
        written = 0
        for ne_name, config_text in configs:
            safe = re.sub(r'[\\/:*?"<>|]', "_", ne_name)
            try:
                with open(os.path.join(target_dir, f"{safe}.txt"), "w", encoding="utf-8") as f:
                    f.write(config_text)
                written += 1
            except Exception as e:
                self.push_log(f"  ❌ 保存 {safe}.txt 失败: {e}", "err")
        self.push_log(f"\n✅ 共保存 {written} 个配置文件到：{target_dir}", "ok")

    # ---- 导出 Excel ----
    def save_excel(self, save_path, project_name="", province=None, city=None, address=None):
        # 设备记录不是必需：只手工查了 ESN / 只读了维保表时，也可导出（设备信息表为空）
        if not self.get_export_status()["can_export"]:
            return {"ok": False, "error": "暂无可保存的数据（设备记录或维保信息）"}
        # 导出时以界面当前位置信息为准（用户可能先采集、后填写位置）
        if province is not None or city is not None or address is not None:
            self.set_location(province, city, address)
        return self._run_task(self._save_excel_worker, save_path, project_name)

    def _save_excel_worker(self, save_path, project_name):
        try:
            append = getattr(self, "_append_mode", False)
            # 每条记录都回填最新的项目位置信息，确保「设备信息」表的省份/城市/详细地址不为空
            loc = getattr(self, "_location", {"province": "", "city": "", "address": ""})
            with self._buffer_lock:
                records = [dict(r) for r in self._batch_records]
                warranty_rows = list(self._warranty_cache)
            for rec in records:
                if (loc.get("province") or loc.get("city") or loc.get("address")):
                    rec["province"] = loc.get("province", "")
                    rec["city"] = loc.get("city", "")
                    rec["address"] = loc.get("address", "")

            if records:
                excel_utils.write_device_records(
                    TEMPLATE_FILE, records, save_path, append=append)
            else:
                # 无设备记录：仍需生成一份基于模板的空档案（设备信息表为空）
                if not (append and os.path.isfile(save_path)):
                    shutil.copyfile(TEMPLATE_FILE, save_path)
                self.push_log("  ⚠️ 本次没有设备采集记录，「设备信息」表为空", "warn")

            if warranty_rows:
                written, skipped = excel_utils.append_warranty_to_excel(
                    save_path, warranty_rows)
                if skipped:
                    self.push_log(f"  ℹ️ 跳过 {skipped} 行重复维保数据（档案中已存在）", "info")

            self._last_result_path = save_path
            self.push_log(f"\n✅ 已保存档案到：", "ok")
            self.push_log(f"   {save_path}", "ok")
            self.push_log(f"   设备信息 {len(records)} 条 / 维保信息 {len(warranty_rows)} 条", "ok")

            # 导出成功后清空内存临时区（无论是否勾追加模式）
            d, w = self.clear_temp_buffer()
            self.push_log(f"🧹 已清空临时档案（设备 {d} / 维保 {w}），后续新增数据将重新开始累积", "info")
            if not records:
                self.push_log("ℹ️ 提示：设备信息表为空，因为本次只查询了 ESN/维保、未采集设备", "info")
        except Exception as e:
            self.push_log(f"保存失败: {e}", "err")

    # ---- 维保查询 ----
    @staticmethod
    def parse_esn_text(text):
        """从粘贴文本中提取 ESN（按非字母数字分隔，去重保序）。"""
        raw = str(text or "").upper()
        found = []
        for tok in re.findall(r"[A-Z0-9]{6,24}", raw):
            if not re.search(r"\d", tok):
                continue
            # 字母数字混合，或至少 10 位纯数字，才视为 ESN
            if not (re.search(r"[A-Z]", tok) or len(tok) >= 10):
                continue
            if tok not in found:
                found.append(tok)
        return found

    def _wait_captcha(self, image_base64, batch_idx, total):
        """阻塞等待前端提交验证码。"""
        self._captcha_result["value"] = None
        self._captcha_event.clear()
        self._js(
            f"window.App.showCaptcha({self._js_str(image_base64)}, "
            f"{batch_idx}, {total})")
        if not self._captcha_event.wait(timeout=180):
            return None
        return self._captcha_result["value"]

    def _auto_collect_then_warranty(self, devices):
        """自动模式：先并发登录设备采集 ESN，再拿这些 ESN 查询维保。"""
        self.push_log("🔎 自动模式：先并发登录设备采集 ESN，再查询维保", "head")
        records = self._collect_worker(devices, for_warranty=True) or []
        esns = []
        for rec in records:
            e = (rec.get("esn") or "").strip()
            if e and e not in esns:
                esns.append(e)
        if not esns:
            self.push_log("并发采集后未获得有效 ESN，无法查询维保", "err")
            return
        self.push_log(f"✅ 已从 {len(devices)} 台设备获取 {len(esns)} 个 ESN，开始维保查询", "ok")
        self._warranty_query_worker(esns, "自动采集")

    def query_warranty(self):
        """自动模式：无需先点「开始采集」，直接并发采集设备 ESN 再查询维保。"""
        devices = self._checked()
        if not devices:
            self.push_log("没有选中的设备，请先勾选设备", "err")
            return {"ok": False, "error": "没有选中的设备"}
        return self._run_task(self._auto_collect_then_warranty, devices)

    def query_warranty_manual(self, esn_text):
        """手工模式：粘贴 ESN；超过 20 个自动分批，每批独立打开浏览器。"""
        esns = self.parse_esn_text(esn_text)
        if not esns:
            self.push_log("未从粘贴内容中识别出 ESN", "err")
            return {"ok": False, "error": "未识别出 ESN"}
        return self._run_task(self._warranty_query_worker, esns, "手工 ESN")

    def _warranty_query_worker(self, esns, source):
        from . import warranty_auto
        from .warranty import WarrantyWorker, batch_split

        batches = batch_split(esns)
        multi = len(batches) > 1
        self.push_log(
            f"🔎 {source}维保查询：共 {len(esns)} 个 ESN，分 {len(batches)} 批（每批≤20）", "head")
        self.push_log(
            "  多批次（>20）：各批结果合并后写入档案" if multi
            else "  单批次（≤20）：本次结果覆盖档案中的旧维保数据", "info")

        session_rows = []      # 本次查询所有批次合并后的结果
        seen_keys = set()
        consumed_paths = set() # 已读取过的 ivyborg 文件，避免两批取到同一份

        for i, batch in enumerate(batches, 1):
            if self._stop_flag:
                self.push_log("用户已停止维保查询", "err")
                break
            # 上一批浏览器如果还开着，先关闭再开新的，避免多窗口堆积
            old_driver = getattr(self, "_warranty_driver", None)
            if old_driver is not None:
                try:
                    old_driver.quit()
                except Exception:
                    pass
                self._warranty_driver = None
            self.push_log(f"\n[{i}/{len(batches)}] 启动浏览器查询 {len(batch)} 个 ESN", "head")

            def on_captcha(image, _bi, _bt, _idx=i, _total=len(batches)):
                return self._wait_captcha(image, _idx, _total)

            worker = WarrantyWorker(
                log=lambda m, tag="info": self.push_log(m, tag),
                on_progress=lambda c, t: self.push_progress(c, t, "维保查询"),
                on_status=lambda s: self.push_status(s),
                on_captcha=on_captcha,
                stop_check=lambda: self._stop_flag,
                browser=self._browser,
                background=self._browser_background,
            )
            started = time.time()
            worker.download_started = started
            ok, msg = worker.run(batch)
            # 保活：浏览器由 App 持有，文件读取完之前不会被回收关闭
            driver = getattr(worker, "_driver", None)
            if driver is not None:
                self._warranty_driver = driver
            if not ok:
                self.push_log(f"  第 {i} 批查询未完成：{msg}", "err")
                continue

            # 优先使用 Worker 在浏览器还开着时捕获到的文件
            path = getattr(worker, "downloaded_path", "")
            item = None
            if path and os.path.isfile(path):
                item = warranty_auto.scan_ivyborg([os.path.dirname(path)])
                item = next((x for x in item if x["path"] == path), None)
            if not item:
                self.push_log("  ⏳ 补充等待本批维保表下载（ivyborg.xls）...", "info")
                item = warranty_auto.wait_for_download(
                    started, timeout=60, exclude_paths=consumed_paths,
                    log=lambda m, tag="info": self.push_log(m, tag))
            if not item:
                # 浏览器可能覆盖同名文件而不是新建带括号文件，退回最近更新的那份
                cands = [x for x in warranty_auto.scan_ivyborg()
                         if x["mtime"] >= started - 2]
                if cands:
                    item = cands[0]
                    self.push_log("  ℹ️ 未发现新文件名，改用最近更新的维保表", "info")
            if not item:
                self.push_log("  未捕获到本批维保表，可点【读取维保表】重试", "err")
                continue
            consumed_paths.add(item["path"])

            try:
                rows, meta = excel_utils.load_ivyborg(item["path"])
            except Exception as e:
                self.push_log(f"  读取维保表失败：{e}", "err")
                continue
            self.push_log(
                f"  📂 {warranty_auto.describe(item)} → [{meta['sheet']}] 有效 {len(rows)} 行",
                "head")

            fresh = []
            for r in rows:
                k = excel_utils._warranty_row_key(r)
                if k in seen_keys:
                    continue
                seen_keys.add(k)
                fresh.append(r)
            if len(fresh) != len(rows):
                self.push_log(f"  ℹ️ 本批跳过 {len(rows) - len(fresh)} 行重复维保数据", "info")
            session_rows.extend(fresh)
            self.push_log(f"  ✅ 本批新增 {len(fresh)} 行，累计 {len(session_rows)} 行", "ok")
            self.push_progress(i, len(batches), "维保查询")

        if not session_rows:
            self.push_log("本次未获得有效维保数据，档案未改动", "err")
            return
        self._commit_warranty_rows(session_rows, multi)

    def _commit_warranty_rows(self, rows, multi):
        """把本次查询的最终结果合并进内存临时区（去重、不覆盖）。

        无论单批还是多批，都只在临时档案中累积；导出 Excel 时统一落盘。
        """
        added = self._merge_warranty_rows(rows)
        dup = len(rows) - added
        tag = "多批" if multi else "单批"
        if dup:
            self.push_log(f"  ℹ️ 跳过 {dup} 行重复维保数据（临时档案中已存在）", "info")
        with self._buffer_lock:
            total_war = len(self._warranty_cache)
        self.push_log(
            f"✅ {tag}查询结果已合并到临时档案（新增 {added} 行，累计 {total_war} 行），导出 Excel 时写入",
            "ok")
        self.push_export_status()
        # 查询已从「读单个文件」变为「一批结果」，旧的按文件签名去重不再适用
        self._warranty_loaded_sig = None

    def submit_captcha(self, value):
        """前端提交验证码（或空串表示跳过）。"""
        self._captcha_result["value"] = str(value or "").strip()
        self._captcha_event.set()
        self._js("window.App.hideCaptcha()")
        return {"ok": True}

    # ---- 预览（不落盘，只在弹窗展示）----
    @staticmethod
    def _text_table(headers, rows, max_rows=200, max_cell=42):
        """把行数据排版成等宽文本表格，供 <pre> 展示。"""
        headers = [str(h) for h in headers]
        body = [[("" if v is None else str(v)) for v in r] for r in rows[:max_rows]]
        width = [len(h) for h in headers]
        for r in body:
            for i, v in enumerate(r):
                if i < len(width):
                    width[i] = max(width[i], min(len(v), max_cell))

        def clip(v, w):
            v = v.replace("\n", " ")
            return (v[:w - 1] + "…") if len(v) > w else v.ljust(w)

        line = " | ".join(clip(h, width[i]) for i, h in enumerate(headers))
        sep = "-+-".join("-" * w for w in width)
        out = [line, sep]
        out += [" | ".join(clip(v, width[i]) for i, v in enumerate(r)) for r in body]
        if not body:
            out.append("(空)")
        if len(rows) > max_rows:
            out.append(f"... 其余 {len(rows) - max_rows} 行省略")
        return "\n".join(out)

    def preview_excel(self):
        """预览即将导出的设备档案：设备信息表 + 维保信息表。"""
        with self._buffer_lock:
            records = [dict(r) for r in self._batch_records]
            warranty = list(self._warranty_cache)

        dev_headers = ["序号", "网元名称", "设备型号", "ESN", "省份", "城市", "详细地址", "主机版本", "补丁版本"]
        dev_rows = [[i + 1, r.get("ne_name", ""), r.get("device_model", ""), r.get("esn", ""),
                     r.get("province", ""), r.get("city", ""), r.get("address", ""),
                     r.get("host_ver", ""), r.get("patch_ver", "")] for i, r in enumerate(records)]
        war_headers = ["发货条码", "型号", "描述", "服务开始", "服务结束", "服务包名称"]
        war_rows = [list(r)[:6] for r in warranty]

        parts = ["【设备信息】", self._text_table(dev_headers, dev_rows),
                 "", "【维保信息】", self._text_table(war_headers, war_rows)]
        if not records:
            parts.append("")
            parts.append("提示：设备信息表为空（本次未采集设备，仅手工查询 ESN/维保）。")
        return {"ok": True, "title": "设备档案导出预览",
                "text": "\n".join(parts),
                "devices": len(records), "warranty": len(warranty)}

    def preview_config(self):
        """预览最近一次导出的配置内容。"""
        configs = self._preview_store.get("config") or []
        if not configs:
            return {"ok": False, "error": "暂无配置预览：请先执行一次「导出配置」"}
        chunks = []
        for ne_name, text in configs[:20]:
            chunks.append(f"===== {ne_name} =====")
            chunks.append(str(text)[:4000])
        if len(configs) > 20:
            chunks.append(f"... 其余 {len(configs) - 20} 台配置省略")
        return {"ok": True, "title": f"配置导出预览（{len(configs)} 台）", "text": "\n".join(chunks)}

    def preview_product_docs(self):
        """预览最近一次查询的产品文档&维护手册内容。"""
        entries = self._preview_store.get("product_docs") or []
        if not entries:
            return {"ok": False, "error": "暂无产品文档预览：请先执行一次「产品文档&维护手册」查询"}
        lines = []
        for title, link in entries:
            lines.append(f"{title}：")
            lines.append(str(link))
        return {"ok": True, "title": f"产品文档&维护手册预览（{len(entries)} 条）",
                "text": "\n".join(lines)}

    # ---- 工具 ----
    def get_project_name(self):
        return self._last_project_name

    def set_project_name(self, name):
        self._last_project_name = str(name or "").strip()
        return {"ok": True}

    # ============ 自动更新（GitHub Releases）============
    @staticmethod
    def _version_key(v):
        """把 v2.6 / 2.6.1 这样的版本号转成可比较的元组。"""
        nums = re.findall(r"\d+", str(v or ""))
        return tuple(int(x) for x in nums[:3]) if nums else (0, 0, 0)

    def _load_update_repo(self):
        try:
            with open(UPDATE_CONFIG_FILE, "r", encoding="utf-8") as f:
                return str(json.load(f).get("repo", "") or "").strip()
        except Exception:
            return DEFAULT_UPDATE_REPO

    def get_update_setting(self):
        """当前更新源与版本，供前端启动时回填。"""
        return {"repo": self._update_repo, "current": CURRENT_VERSION}

    def set_update_repo(self, repo=""):
        """设置 GitHub 仓库，支持 owner/repo 或完整仓库 URL。"""
        text = str(repo or "").strip()
        m = re.search(r"github\.com[:/]([^/]+)/([^/]+?)(?:\.git)?/?$", text, re.I)
        if m:
            text = f"{m.group(1)}/{m.group(2)}"
        text = text.strip().strip("/")
        try:
            os.makedirs(APP_DIR, exist_ok=True)
            with open(UPDATE_CONFIG_FILE, "w", encoding="utf-8") as f:
                json.dump({"repo": text}, f, ensure_ascii=False)
        except Exception:
            pass
        self._update_repo = text
        return {"ok": True, "repo": text}

    def check_update(self):
        """联网检查 GitHub 最新 Release。公开仓库无需 token，失败静默返回。"""
        repo = getattr(self, "_update_repo", "")
        if not repo or "/" not in repo:
            return {"ok": False, "repo_configured": False,
                    "reason": "未配置 GitHub 仓库（格式 owner/repo）"}
        try:
            url = f"https://api.github.com/repos/{repo}/releases/latest"
            req = urllib.request.Request(url, headers={
                "User-Agent": f"ZhuanweiAssistant/{CURRENT_VERSION}",
                "Accept": "application/vnd.github+json",
            })
            with urllib.request.urlopen(req, timeout=8) as resp:
                data = json.loads(resp.read().decode("utf-8", "replace"))

            tag = str(data.get("tag_name") or "").strip()
            latest = tag.lstrip("vV").strip() or tag
            has = self._version_key(latest) > self._version_key(CURRENT_VERSION)

            # 优先整包 zip（覆盖 _internal 依赖），其次单文件 exe
            asset = None
            assets = data.get("assets") or []
            for ext in (".zip", ".exe"):
                for a in assets:
                    name = str(a.get("name") or "")
                    if name.lower().endswith(ext):
                        asset = {
                            "name": name,
                            "url": str(a.get("browser_download_url") or ""),
                            "size": int(a.get("size") or 0),
                            "kind": "zip" if ext == ".zip" else "exe",
                        }
                        break
                if asset:
                    break
            return {
                "ok": True,
                "repo_configured": True,
                "has_update": bool(has and asset and asset["url"]),
                "current": CURRENT_VERSION,
                "latest": latest,
                "tag": tag,
                "name": str(data.get("name") or ""),
                "notes": str(data.get("body") or "")[:1500],
                "published_at": str(data.get("published_at") or data.get("created_at") or ""),
                "asset": asset,
                "release_url": str(data.get("html_url") or ""),
            }
        except Exception as e:
            return {"ok": False, "repo_configured": True, "reason": str(e)[:300]}

    def download_update(self):
        """下载最新更新包（zip 整包或单 exe）到 updates 目录（流式写入，带进度）。"""
        info = self.check_update()
        if not info.get("ok") or not info.get("asset"):
            return {"ok": False, "error": info.get("reason") or "该版本没有可下载的更新包"}
        asset = info["asset"]
        try:
            os.makedirs(UPDATE_DIR, exist_ok=True)
        except Exception as e:
            return {"ok": False, "error": f"创建更新目录失败: {e}"}

        ext = ".zip" if asset.get("kind") == "zip" else ".exe"
        target = os.path.join(UPDATE_DIR, f"{APP_EXE_NAME[:-4]}_{info['latest']}{ext}")
        part = target + ".part"
        try:
            req = urllib.request.Request(asset["url"], headers={
                "User-Agent": f"DeviceArchiveAssistant/{CURRENT_VERSION}"})
            with urllib.request.urlopen(req, timeout=60) as resp, open(part, "wb") as f:
                total = int(resp.headers.get("Content-Length") or 0)
                done = 0
                while True:
                    chunk = resp.read(256 * 1024)
                    if not chunk:
                        break
                    f.write(chunk)
                    done += len(chunk)
                    if total:
                        self.push_progress(done, total, "下载更新包")
            os.replace(part, target)
            return {"ok": True, "path": target, "version": info["latest"],
                    "size": os.path.getsize(target), "kind": asset.get("kind", "exe")}
        except Exception as e:
            try:
                if os.path.exists(part):
                    os.remove(part)
            except Exception:
                pass
            return {"ok": False, "error": f"下载失败: {e}"}

    def apply_update(self):
        """下载更新包 → 解压到暂存目录 → 启动独立 bat 整包替换 → 重启。

        Windows 下运行中的 exe / _internal 里的 dll 都被占用，无法直接覆盖。
        做法：先把新版本解压到 updates/staging，bat 等主程序退出后，
        把旧的 exe 和 _internal 改名备份，再把 staging 里的内容移动就位。
        配置文件（update_config.json / device_list_cache.json 等）在程序目录根，
        不属于替换范围，原地保留。
        """
        dl = self.download_update()
        if not dl.get("ok"):
            return {"ok": False, "error": dl.get("error") or "更新包下载失败"}

        new_pkg = dl["path"]
        kind = dl.get("kind", "exe")
        old_exe = (sys.executable if getattr(sys, "frozen", False)
                   else os.path.join(APP_DIR, APP_EXE_NAME))
        if not os.path.isfile(old_exe):
            return {"ok": False, "error": f"找不到当前程序: {old_exe}"}

        staging = os.path.join(UPDATE_DIR, "staging")
        single_mode = (kind != "zip")

        if not single_mode:
            # 整包模式：把 zip 解压到 staging（程序仍在运行，但写的是新目录）
            try:
                if os.path.isdir(staging):
                    shutil.rmtree(staging, ignore_errors=True)
                os.makedirs(staging, exist_ok=True)
                with zipfile.ZipFile(new_pkg) as zf:
                    # 防止 zip-slip：只解出程序目录内的相对路径
                    for member in zf.infolist():
                        name = member.filename.replace("\\", "/")
                        if name.startswith("/") or ".." in name.split("/"):
                            continue
                        zf.extract(member, staging)
                if not os.path.isfile(os.path.join(staging, APP_EXE_NAME)):
                    return {"ok": False, "error": "更新包内缺少程序主文件，已取消更新"}
            except Exception as e:
                return {"ok": False, "error": f"解压更新包失败: {e}"}

        # bat 保持纯 ASCII；中文路径/进程名通过命令行参数传入，避免编码问题
        bat_content = """@echo off
set "APP=%~1"
set "PKG=%~2"
set "EXE=%~3"
set "PROC=%~4"
set "MODE=%~5"
echo [%date% %time%] update started, mode=%MODE% > "%APP%\\updates\\update.log"
timeout /t 2 /nobreak >nul
set /a N=0
:waitloop
tasklist /FI "IMAGENAME eq %PROC%" 2>NUL | find /I "%PROC%" >NUL
if errorlevel 1 goto gone
set /a N+=1
if %N% GEQ 25 taskkill /F /IM "%PROC%" >nul 2>&1
timeout /t 1 /nobreak >nul
goto waitloop
:gone
echo [%date% %time%] process gone, replacing >> "%APP%\\updates\\update.log"
if "%MODE%"=="single" goto single
rem ---- folder mode: replace exe + _internal only, keep config files ----
if exist "%APP%\\_internal.old" rmdir /S /Q "%APP%\\_internal.old" >nul 2>&1
if exist "%APP%\\_internal" move /Y "%APP%\\_internal" "%APP%\\_internal.old" >> "%APP%\\updates\\update.log" 2>&1
if errorlevel 1 goto failed
if exist "%APP%\\updates\\staging\\_internal" move /Y "%APP%\\updates\\staging\\_internal" "%APP%\\_internal" >> "%APP%\\updates\\update.log" 2>&1
if errorlevel 1 goto failed_rollback
if exist "%APP%\\%EXE%.old" del /F /Q "%APP%\\%EXE%.old" >nul 2>&1
move /Y "%APP%\\%EXE%" "%APP%\\%EXE%.old" >> "%APP%\\updates\\update.log" 2>&1
if errorlevel 1 goto failed_rollback
move /Y "%APP%\\updates\\staging\\%EXE%" "%APP%\\%EXE%" >> "%APP%\\updates\\update.log" 2>&1
if errorlevel 1 goto failed_rollback
goto restart
:single
rem ---- single exe mode (legacy) ----
if exist "%APP%\\%EXE%.old" del /F /Q "%APP%\\%EXE%.old" >nul 2>&1
move /Y "%APP%\\%EXE%" "%APP%\\%EXE%.old" >> "%APP%\\updates\\update.log" 2>&1
if errorlevel 1 goto failed
move /Y "%PKG%" "%APP%\\%EXE%" >> "%APP%\\updates\\update.log" 2>&1
if errorlevel 1 goto failed
:restart
echo [%date% %time%] restarting >> "%APP%\\updates\\update.log"
start "" "%APP%\\%EXE%"
rmdir /S /Q "%APP%\\updates\\staging" >nul 2>&1
del "%~f0" >nul 2>&1
exit /b 0
:failed_rollback
rem best-effort rollback of _internal
if exist "%APP%\\_internal.old" move /Y "%APP%\\_internal.old" "%APP%\\_internal" >nul 2>&1
:failed
echo [%date% %time%] FAILED >> "%APP%\\updates\\update.log"
exit /b 1
"""
        bat_path = os.path.join(UPDATE_DIR, "apply_update.bat")
        try:
            os.makedirs(UPDATE_DIR, exist_ok=True)
            with open(bat_path, "w", encoding="ascii") as f:
                f.write(bat_content)
        except Exception as e:
            return {"ok": False, "error": f"写入更新脚本失败: {e}"}

        try:
            kwargs = {"cwd": APP_DIR, "shell": False}
            if os.name == "nt":
                kwargs["creationflags"] = subprocess.CREATE_NO_WINDOW
            args = [bat_path, APP_DIR, new_pkg, APP_EXE_NAME, APP_EXE_NAME,
                    "single" if single_mode else "folder"]
            subprocess.Popen(["cmd", "/c"] + args, **kwargs)
        except Exception as e:
            return {"ok": False, "error": f"启动更新脚本失败: {e}"}

        # 让 bat 接管：关闭窗口后 Python 进程退出，bat 完成替换并重启
        try:
            if self._window is not None:
                self._window.destroy()
        except Exception:
            pass
        return {"ok": True, "message": "更新已开始，程序即将自动重启",
                "version": dl["version"]}

    def version(self):
        return CURRENT_VERSION
