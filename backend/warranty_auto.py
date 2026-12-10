# -*- coding: utf-8 -*-
"""自动发现浏览器最新下载的 ivyborg 维保表。

需求背景：
- 维保查询在浏览器中导出 ivyborg.xls，用户下载到本地。
- 浏览器对重名文件会自动加序号：ivyborg.xls、ivyborg(1).xls、ivyborg(2).xls …
- 程序需自动取「最新下载」的那一份（通常是带括号且序号最大的），
  无需用户手动在文件对话框里选。

策略：
1. 候选下载目录：浏览器配置里的下载目录 + 系统 Downloads + 桌面 + 程序目录。
2. 正则匹配 ivyborg 及 ivyborg(1)/ivyborg (2) 等带括号变体，排除临时/隐藏文件。
3. 排序优先级：修改时间(mtime) 降序为主，括号序号为辅 —— 符合「最新下载」语义。
4. 提供等待函数：导出后轮询目录，等文件落盘且大小稳定后返回。
"""

import json
import os
import re
import time

# ivyborg.xls / ivyborg(1).xls / ivyborg (2).xls / IVYBORG(10).XLS
# 捕获组：括号内的数字（无括号则为 None）
_IVY_RE = re.compile(r"^ivyborg\s*\(\s*(\d+)\s*\)\s*\.xls$", re.IGNORECASE)
_IVY_PLAIN_RE = re.compile(r"^ivyborg\s*\.xls$", re.IGNORECASE)


def _bracket_num(name):
    """返回 ivyborg 文件名里的括号序号；无括号返回 0；非 ivyborg 返回 None。"""
    m = _IVY_RE.match(name)
    if m:
        return int(m.group(1))
    if _IVY_PLAIN_RE.match(name):
        return 0
    return None


def is_ivyborg_file(name):
    return _bracket_num(name) is not None


def _user_download_dirs():
    """收集候选下载目录（去重、保序）。"""
    dirs = []
    home = os.path.expanduser("~")

    def add(d):
        if d and os.path.isdir(d) and d not in dirs:
            dirs.append(d)

    # 1) 从 Edge / Chrome 的 Preferences 读取用户配置的实际下载目录
    local = os.environ.get("LOCALAPPDATA", "")
    prefs_list = [
        os.path.join(local, "Microsoft", "Edge", "User Data", "Default", "Preferences"),
        os.path.join(local, "Google", "Chrome", "User Data", "Default", "Preferences"),
    ]
    for prefs in prefs_list:
        try:
            with open(prefs, "r", encoding="utf-8") as f:
                data = json.load(f)
            dl = data.get("download", {}).get("default_directory")
            if dl:
                add(os.path.expandvars(dl))
        except Exception:
            pass

    # 2) 系统默认下载目录（中文系统可能叫「下载」）
    add(os.path.join(home, "Downloads"))
    add(os.path.join(home, "下载"))

    # 3) 桌面 & 程序目录兜底（有些浏览器/环境会下到这里）
    add(os.path.join(home, "Desktop"))
    add(os.path.join(home, "桌面"))
    add(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))  # 项目根

    return dirs


def scan_ivyborg(dirs=None):
    """扫描所有候选目录，返回匹配文件列表。

    每项为 dict：path / name / mtime / size / bracket。
    按 (mtime, bracket) 降序 —— 最新下载的优先。
    """
    dirs = dirs if dirs is not None else _user_download_dirs()
    found = []
    for d in dirs:
        try:
            names = os.listdir(d)
        except Exception:
            continue
        for name in names:
            bracket = _bracket_num(name)
            if bracket is None:
                continue
            full = os.path.join(d, name)
            if not os.path.isfile(full):
                continue
            # 排除 Excel 锁文件 ~$xxx / 隐藏文件 / 0 字节占位
            if name.startswith("~$") or name.startswith("."):
                continue
            try:
                st = os.stat(full)
            except Exception:
                continue
            if st.st_size <= 0:
                continue
            found.append({
                "path": full, "name": name, "mtime": st.st_mtime,
                "size": st.st_size, "bracket": bracket,
            })
    found.sort(key=lambda x: (x["mtime"], x["bracket"]), reverse=True)
    return found


def find_latest(dirs=None, after_ts=None, exclude_paths=None):
    """返回最新的一份 ivyborg 文件 dict；没有则返回 None。

    after_ts: 仅考虑修改时间 >= 该时间戳的文件（用于「本次导出新下载的」）。
    exclude_paths: 已消费过的文件路径集合（分批查询时避免重复取到上一批的文件）。
    """
    items = scan_ivyborg(dirs)
    if exclude_paths:
        items = [x for x in items if x["path"] not in exclude_paths]
    if after_ts is not None:
        # 给 2 秒容差，避免时间戳精度/时钟误差遗漏刚下载的文件
        items = [x for x in items if x["mtime"] >= after_ts - 2]
    return items[0] if items else None


def wait_for_download(after_ts, timeout=60, poll=1.0, log=None, dirs=None,
                      exclude_paths=None):
    """轮询等待「新下载的」ivyborg 文件落盘且大小稳定。

    after_ts: 导出动作开始前记录的时间戳（time.time()）。
    exclude_paths: 已消费过的文件（多批次查询时每批取不同文件）。
    返回文件 dict；超时返回 None。
    """
    deadline = time.time() + timeout
    last_state = {}  # path -> (size, mtime, stable_rounds)
    while time.time() < deadline:
        item = find_latest(dirs=dirs, after_ts=after_ts,
                           exclude_paths=exclude_paths)
        if item:
            key = item["path"]
            state = (item["size"], round(item["mtime"], 2))
            prev = last_state.get(key)
            if prev and prev[0] == state:
                if log:
                    log(f"  ✅ 检测到新下载的维保表：{item['name']}（{item['size']} 字节）", "ok")
                return item
            last_state[key] = (state, 0)
            if log and (prev is None):
                log(f"  ⏳ 检测到维保表正在下载：{item['name']}，等待写入完成 ...", "info")
        time.sleep(poll)
    return None


def describe(item):
    """人类可读的文件描述。"""
    if not item:
        return "(无)"
    tag = "无括号" if item["bracket"] == 0 else f"括号#{item['bracket']}"
    return f"{item['name']}（{tag}, {item['size']} 字节）"
