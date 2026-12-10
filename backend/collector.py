# -*- coding: utf-8 -*-
"""设备采集核心逻辑（从原 Maintenance_Tool.py 移植，去除 UI 依赖）。

支持 SSH / Telnet 两种登录模式，通过交互式 Shell 采集华为网络设备的：
网元名称、型号、主机版本、补丁版本、ESN。
同时支持导出 display current-configuration 配置。
"""

import os
import re
import select
import socket
import time

import paramiko

# 采集结果列顺序（与原项目 Excel 模板一致）
COL_ORDER = {
    "device_seq": 1,
    "ne_name": 2,
    "device_model": 3,
    "esn": 4,
    "province": 5,
    "city": 6,
    "address": 7,
    "host_ver": 8,
    "patch_ver": 9,
}


class _TelnetShell:
    """轻量 Telnet 客户端（Python 3.13 已移除 telnetlib，这里只实现采集所需能力）。

    接口与 paramiko 的 Channel 对齐：send / recv / recv_ready / close，
    这样 DeviceCollector 的读写逻辑在原样复用。
    """

    IAC, DONT, DO, WONT, WILL, SB, SE = 255, 254, 253, 252, 251, 250, 240

    def __init__(self, host, port, username, password, timeout=10,
                 log_callback=None):
        self.host = host
        self.port = port
        self.username = username
        self.password = password
        self.timeout = timeout
        self.log = log_callback or (lambda m: None)
        self.sock = None
        self._buf = b""       # 已读取但未被消费的原始字节
        self._iac_tail = b""  # 跨 recv 分包的不完整 IAC 指令

    def _log(self, msg):
        self.log(msg)

    def connect(self):
        self._log(f"[TELNET] 正在连接 {self.host}:{self.port} ...")
        self.sock = socket.create_connection((self.host, self.port),
                                             timeout=self.timeout)
        self.sock.setblocking(False)

        # 1) 用户名提示
        ok, _ = self.expect(
            [r"user\s*name\s*:", r"login\s*:", r"username"], self.timeout)
        if not ok:
            raise RuntimeError("等待用户名提示超时")
        self.send(self.username + "\n")

        # 2) 密码提示
        ok, _ = self.expect([r"password\s*:", r"pass\s*word"], self.timeout)
        if not ok:
            raise RuntimeError("等待密码提示超时")
        self.send(self.password + "\n")

        # 3) 命令行提示符，如 <HUAWEI> / [HUAWEI] / HUAWEI#
        ok, text = self.expect(
            [r"[<\[][^\]>\r\n]+[>\]]\s*$", r"[A-Za-z0-9_\-]+#\s*$"],
            self.timeout, flags=re.MULTILINE)
        if not ok:
            raise RuntimeError("登录后未收到命令行提示符")
        self._log("[TELNET] ✓ 连接成功")
        return True

    def send(self, data):
        """发送命令；Telnet 约定使用 \\r\\n 结尾。"""
        if not self.sock:
            raise RuntimeError("Telnet 尚未连接")
        data = str(data).replace("\r\n", "\n").replace("\n", "\r\n")
        self.sock.sendall(data.encode("utf-8", errors="ignore"))

    def _raw_recv(self, wait=0.2):
        try:
            ready, _, _ = select.select([self.sock], [], [], wait)
            if not ready:
                return b""
            data = self.sock.recv(65535)
            return data or b""
        except (BlockingIOError, InterruptedError):
            return b""

    def _process(self, data):
        """处理 Telnet 协商指令，返回纯文本字节；对 DO/WILL 回复拒绝。"""
        data = self._iac_tail + data
        self._iac_tail = b""
        out = bytearray()
        i = 0
        while i < len(data):
            b = data[i]
            if b != self.IAC:
                out.append(b)
                i += 1
                continue
            if i + 1 >= len(data):
                self._iac_tail = data[i:]
                break
            cmd = data[i + 1]
            if cmd == self.IAC:
                out.append(self.IAC)
                i += 2
                continue
            if cmd in (self.DO, self.DONT, self.WILL, self.WONT):
                if i + 2 >= len(data):
                    self._iac_tail = data[i:]
                    break
                opt = data[i + 2]
                if cmd == self.DO:
                    self.sock.sendall(bytes([self.IAC, self.WONT, opt]))
                elif cmd == self.WILL:
                    self.sock.sendall(bytes([self.IAC, self.DONT, opt]))
                i += 3
                continue
            if cmd == self.SB:
                j = i + 2
                while j + 1 < len(data) and not (
                        data[j] == self.IAC and data[j + 1] == self.SE):
                    j += 1
                if j + 1 >= len(data):
                    self._iac_tail = data[i:]
                    break
                i = j + 2
                continue
            i += 2  # GA / NOP 等单字节指令
        return bytes(out)

    def expect(self, patterns, timeout=None, flags=re.IGNORECASE):
        """等待任一正则匹配；匹配后的剩余字节保留在内部缓冲区。"""
        timeout = timeout or self.timeout
        buf = b""
        end = time.time() + timeout
        while time.time() < end:
            chunk = self._raw_recv(wait=0.2)
            if chunk:
                buf += self._process(chunk)
                text = buf.decode("utf-8", errors="ignore")
                for pat in patterns:
                    m = re.search(pat, text, flags)
                    if m:
                        self._buf = buf[m.end():]
                        return True, text
        self._buf = buf
        return False, buf.decode("utf-8", errors="ignore")

    def recv_ready(self):
        if self._buf:
            return True
        try:
            ready, _, _ = select.select([self.sock], [], [], 0)
            return bool(ready)
        except Exception:
            return False

    def recv(self, size=65535):
        if self._buf:
            data, self._buf = self._buf[:size], self._buf[size:]
            return data
        chunk = self._raw_recv(wait=0)
        return self._process(chunk) if chunk else b""

    def close(self):
        try:
            if self.sock:
                self.sock.close()
        except Exception:
            pass
        self.sock = None


class DeviceCollector:
    """通过交互式 Shell 采集设备信息（SSH / Telnet）。"""

    def __init__(self, host, username, password, port=22, timeout=10,
                 log_callback=None, stop_check=None, mode="ssh"):
        self.host = host
        self.username = username
        self.password = password
        self.port = port
        self.mode = "telnet" if str(mode or "ssh").lower() in ("telnet", "tel") else "ssh"
        self.timeout = timeout
        self.esn_timeout = timeout
        self.log = log_callback or (lambda m: None)
        self.client = None
        self.shell = None
        self._buf = b""
        self._stop_check = stop_check or (lambda: False)

    def _log(self, msg):
        self.log(msg)

    def connect(self):
        if self.mode == "telnet":
            return self._connect_telnet()
        return self._connect_ssh()

    def _connect_ssh(self):
        self._log(f"[SSH] 正在连接 {self.username}@{self.host}:{self.port} ...")
        try:
            self.client = paramiko.SSHClient()
            self.client.set_missing_host_key_policy(paramiko.AutoAddPolicy())
            self.client.connect(
                hostname=self.host, port=self.port,
                username=self.username, password=self.password,
                timeout=self.timeout, banner_timeout=self.timeout,
                auth_timeout=self.timeout, look_for_keys=False,
                allow_agent=False,
            )
            self.shell = self.client.invoke_shell(width=200, height=50)
            time.sleep(0.8)
            self._drain(timeout=2)
            self._send_and_read("screen-length 0 temporary", 3)
            self._log("[SSH] ✓ 连接成功")
            return True
        except Exception as e:
            self._log(f"[SSH] ✗ 连接失败: {e}")
            self.close()
            return False

    def _connect_telnet(self):
        try:
            self.shell = _TelnetShell(
                self.host, self.port, self.username, self.password,
                timeout=self.timeout, log_callback=self.log)
            self.shell.connect()
            time.sleep(0.3)
            self._drain(timeout=1.5)
            self._send_and_read("screen-length 0 temporary", 3)
            return True
        except Exception as e:
            self._log(f"[TELNET] ✗ 连接失败: {e}")
            self.close()
            return False

    def close(self):
        try:
            if self.shell:
                self.shell.close()
            if self.client:
                self.client.close()
        except Exception:
            pass
        self.shell = None
        self.client = None

    def _drain(self, timeout=1.5):
        start = time.time()
        while time.time() - start < timeout:
            if self.shell and self.shell.recv_ready():
                chunk = self.shell.recv(65535)
                if chunk:
                    self._buf += chunk
                    start = time.time()
            else:
                time.sleep(0.2)
        out = self._buf.decode("utf-8", errors="ignore")
        self._buf = b""
        return out

    def _send_and_read(self, cmd, timeout=None):
        timeout = timeout or self.timeout
        self._buf = b""
        self.shell.send(cmd + "\n")
        self._log(f"  > {cmd}")

        start = time.time()
        prompt_found = False
        while time.time() - start < timeout:
            if self.shell.recv_ready():
                chunk = self.shell.recv(65535)
                if chunk:
                    self._buf += chunk
                    tail = self._buf.decode("utf-8", errors="ignore").splitlines()[-3:]
                    for line in tail:
                        stripped = line.strip()
                        if stripped and re.search(r"[>\]#]$", stripped) \
                                and not stripped.startswith((" ", "\t")) \
                                and cmd not in stripped:
                            prompt_found = True
                            break
                    if prompt_found:
                        break
            else:
                time.sleep(0.2)

        out = self._buf.decode("utf-8", errors="ignore")
        self._log("  | 回显 " + ("OK" if prompt_found else f"TIMEOUT({timeout}s)"))
        return out, prompt_found

    # ---- 解析器 ----
    @staticmethod
    def parse_ne_name(output):
        m = re.search(r"^\s*sysname\s+(\S+)", output, re.MULTILINE)
        if m:
            return m.group(1)
        m = re.search(r"[<\[]([\w\-]+)[>\]]", output)
        if m:
            return m.group(1)
        return ""

    @staticmethod
    def parse_version_info(output):
        """从 display version 输出中提取设备型号、主机版本、补丁版本。"""
        if not output:
            return "", "", ""
        model = host_ver = patch_ver = ""
        for line in output.splitlines():
            s = line.strip()
            m = re.search(r"HUAWEI\s+(.+?)\s+uptime", s, re.IGNORECASE)
            if m:
                model = m.group(1).strip()
            m = re.search(r"\(([^)]*V\d+R\d+[^)]*)\)", s)
            if m:
                inner = m.group(1)
                m2 = re.search(r"(V\d+R\d+[A-Z0-9]*)", inner)
                if m2:
                    host_ver = m2.group(1)
            m = re.search(r"Patch\s+Version[:\s]+(V\d+\w+)", s, re.IGNORECASE)
            if m:
                patch_ver = m.group(1)
        return model, host_ver, patch_ver

    @staticmethod
    def parse_esns(output):
        if not output:
            return []
        found = []
        for m in re.finditer(r"ESN[^\n:]*[:\s]+([A-Z0-9]{6,24})", output, re.IGNORECASE):
            val = m.group(1).strip()
            if val and val not in found:
                found.append(val)
        if not found:
            for m in re.finditer(r"\b([A-Z0-9]{10,24})\b", output):
                val = m.group(1)
                if re.search(r"[A-Z]", val) and re.search(r"\d", val) \
                        and val not in found:
                    found.append(val)
        if not found:
            for m in re.finditer(r"\b(\d{10,20})\b", output):
                val = m.group(1)
                if val not in found:
                    found.append(val)
        return found

    @classmethod
    def finalize_esns(cls, *outputs):
        merged = []
        for out in outputs:
            for e in cls.parse_esns(out):
                if e not in merged:
                    merged.append(e)
        return ", ".join(merged)

    # ---- 采集主流程 ----
    def collect(self, province="", city="", address="", version_callback=None):
        """采集设备信息。version_callback(ne_name, model, host_ver, patch_ver) 在 display version 后回调。"""
        result = {k: "" for k in COL_ORDER}
        result["province"] = province
        result["city"] = city
        result["address"] = address

        self._log("=" * 60)
        self._log(f"开始采集：{self.host}")
        self._log("=" * 60)

        # 1) 网元名称
        out_cfg, _ = self._send_and_read(
            "display current-configuration | include sysname", self.timeout
        )
        ne_name = self.parse_ne_name(out_cfg)
        if not ne_name:
            ne_name = self.host
        result["ne_name"] = ne_name
        self._log(f"  网元名称: {ne_name}")

        # 2) display version → 设备型号、主机版本、补丁版本
        out_ver, _ = self._send_and_read("display version", self.timeout)
        model, host_ver, patch_ver = self.parse_version_info(out_ver)
        result["device_model"] = model
        result["host_ver"] = host_ver
        result["patch_ver"] = patch_ver
        self._log(f"  设备型号: {model or '(未识别)'}")
        self._log(f"  主机版本: {host_ver or '(未识别)'}")
        self._log(f"  补丁版本: {patch_ver or '(未识别)'}")
        if version_callback:
            version_callback(ne_name, model, host_ver, patch_ver)

        # 3) ESN
        self._log("  [ESN] 查询命令 1/2: display esn")
        out_esn1, _ = self._send_and_read("display esn", self.esn_timeout)
        self._log("  [ESN] 查询命令 2/2: display device esn")
        out_esn2, _ = self._send_and_read("display device esn", self.esn_timeout)
        esn = self.finalize_esns(out_esn1, out_esn2)
        result["esn"] = esn
        if esn:
            self._log(f"  ESN: {esn}")
        else:
            self._log("  ESN: (未识别，以上两条命令均无有效回显)")

        self._log(f"采集完成：{self.host}")
        return result

    def collect_esn_only(self, known=None, province="", city="", address=""):
        """仅查询 ESN；型号/版本/补丁等沿用已采集信息，避免重复执行 display version。

        known: 设备列表里已有的 ne_name/device_model/host_ver/patch_ver，
               写入采集记录时一并带上，保证导出的档案信息完整。
        """
        known = known or {}
        result = {k: "" for k in COL_ORDER}
        result["province"] = province
        result["city"] = city
        result["address"] = address
        result["ne_name"] = known.get("ne_name", "") or self.host
        result["device_model"] = known.get("device_model", "") or ""
        result["host_ver"] = known.get("host_ver", "") or ""
        result["patch_ver"] = known.get("patch_ver", "") or ""

        self._log("=" * 60)
        self._log(f"仅查询 ESN（型号/版本沿用已有信息）：{self.host}")
        self._log("=" * 60)
        out_esn1, _ = self._send_and_read("display esn", self.esn_timeout)
        out_esn2, _ = self._send_and_read("display device esn", self.esn_timeout)
        esn = self.finalize_esns(out_esn1, out_esn2)
        result["esn"] = esn
        if esn:
            self._log(f"  ESN: {esn}")
        else:
            self._log("  ESN: (未识别，以上两条命令均无有效回显)")
        self._log(f"采集完成：{self.host}")
        return result

    def probe(self):
        """仅连通性测试 + 读取基础信息（不查 ESN）。"""
        out_cfg, _ = self._send_and_read(
            "display current-configuration | include sysname", self.timeout
        )
        ne_name = self.parse_ne_name(out_cfg) or ""
        out_ver, _ = self._send_and_read("display version", self.timeout)
        model, host_ver, patch_ver = self.parse_version_info(out_ver)
        return {
            "ne_name": ne_name,
            "device_model": model,
            "host_ver": host_ver,
            "patch_ver": patch_ver,
        }

    def export_config(self):
        """导出设备配置文件：display current-configuration，截取从命令行到 return 的内容。
        如果设备不支持 screen-length 0 temporary（分页未关闭），自动模拟空格键翻页直到读到 return。"""
        self._log("=" * 60)
        self._log(f"开始导出配置：{self.host}")
        self._log("=" * 60)

        self._buf = b""
        self.shell.send("display current-configuration\n")
        self._log("  > display current-configuration")
        time.sleep(0.5)

        all_text = ""
        max_pages = 200
        for page in range(max_pages):
            if self._stop_check():
                break
            time.sleep(1.0)
            chunk = self._drain(timeout=2)
            all_text += chunk

            lines_so_far = all_text.splitlines()
            if any(l.strip() == "return" for l in lines_so_far[-10:]):
                break

            tail = all_text[-200:] if len(all_text) > 200 else all_text
            if "More" in tail or "more" in tail or "----" in tail:
                self.shell.send(" ")
                self._log(f"  📄 检测到分页，按空格翻页（第 {page + 1} 次）")
                continue

            last_lines = lines_so_far[-3:]
            for line in last_lines:
                stripped = line.strip()
                if stripped and re.search(r"[>\]#]$", stripped) \
                        and "display current-configuration" not in stripped \
                        and "More" not in stripped:
                    break
            else:
                continue
            break

        out_cfg = all_text

        lines = out_cfg.splitlines()
        start_idx = None
        end_idx = None
        for i, line in enumerate(lines):
            if "display current-configuration" in line and start_idx is None:
                start_idx = i + 1
            if line.strip() == "return" and start_idx is not None:
                end_idx = i
                break

        if start_idx is not None:
            if end_idx is not None:
                config_text = "\n".join(lines[start_idx:end_idx + 1])
            else:
                config_text = "\n".join(lines[start_idx:])
        else:
            config_text = out_cfg.strip()

        ne_name = self.parse_ne_name(out_cfg) or self.host

        self._log(f"  配置长度: {len(config_text)} 字符")
        self._log(f"  设备名称: {ne_name}")
        self._log(f"导出配置完成：{self.host}")
        return ne_name, config_text
