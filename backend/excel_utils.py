# -*- coding: utf-8 -*-
"""Excel 读写工具（从原 Maintenance_Tool.py 移植）。

- 批量设备 IP 模板导入
- 设备档案写入（复制模板 + 追加记录）
- 维保数据（ivyborg.xls）导入并写入「维保信息」sheet
"""

import os
import shutil

import openpyxl

from .collector import COL_ORDER

SHEET_NAME = "设备信息"
WARRANTY_SHEET = "维保信息"
DATA_START_ROW = 2
BATCH_COL_IP = 1
BATCH_COL_USER = 2
BATCH_COL_PWD = 3
BATCH_COL_MODE = 4  # 可选列：登录模式 SSH / Telnet（缺省或留空视为 SSH）


def find_next_empty_row(ws, start_row, col_idx):
    r = start_row
    while ws.cell(row=r, column=col_idx).value not in (None, ""):
        r += 1
    return r


def load_batch_template(path):
    """读取批量设备 IP 登录模板，返回 (devices, errors)。"""
    devices = []
    errors = []
    try:
        wb = openpyxl.load_workbook(path, data_only=True)
    except Exception as e:
        return devices, [f"打开 Excel 失败：{e}"]

    if "Sheet1" in wb.sheetnames:
        ws = wb["Sheet1"]
    else:
        ws = wb[wb.sheetnames[0]]

    for row_idx in range(2, ws.max_row + 1):
        ip = ws.cell(row=row_idx, column=BATCH_COL_IP).value
        user = ws.cell(row=row_idx, column=BATCH_COL_USER).value
        pwd = ws.cell(row=row_idx, column=BATCH_COL_PWD).value
        mode_val = ws.cell(row=row_idx, column=BATCH_COL_MODE).value

        ip = str(ip).strip() if ip is not None else ""
        user = str(user).strip() if user is not None else ""
        pwd = str(pwd).strip() if pwd is not None else ""
        mode = "telnet" if str(mode_val or "").strip().lower() in ("telnet", "tel") else "ssh"

        if not ip and not user and not pwd:
            continue

        missing = []
        if not ip:
            missing.append("设备IP地址")
        if not user:
            missing.append("SSH账号名")
        if not pwd:
            missing.append("SSH密码")
        if missing:
            errors.append(f"第 {row_idx} 行缺少：{', '.join(missing)}")
            continue

        devices.append({
            "ip": ip, "port": 23 if mode == "telnet" else 22,
            "user": user, "pwd": pwd, "mode": mode,
        })

    return devices, errors


def _resolve_device_sheet(wb):
    if SHEET_NAME in wb.sheetnames:
        return wb[SHEET_NAME]
    if len(wb.sheetnames) >= 3:
        return wb[wb.sheetnames[2]]
    raise RuntimeError(f"工作簿中找不到工作表 '{SHEET_NAME}'")


def write_device_record(template_path, record, output_path, append=False):
    """写入一条设备档案记录。append=True 时追加到已有 output_path。"""
    if not append or not os.path.isfile(output_path):
        shutil.copyfile(template_path, output_path)
        wb = openpyxl.load_workbook(output_path)
        ws = _resolve_device_sheet(wb)
        target_row = DATA_START_ROW
    else:
        wb = openpyxl.load_workbook(output_path)
        ws = _resolve_device_sheet(wb)
        target_row = find_next_empty_row(ws, DATA_START_ROW, COL_ORDER["ne_name"])

    prev_seq = ws.cell(row=target_row - 1, column=COL_ORDER["device_seq"]).value
    if target_row == DATA_START_ROW:
        seq = 1
    else:
        try:
            seq = int(prev_seq) + 1
        except (TypeError, ValueError):
            seq = target_row - DATA_START_ROW + 1
    ws.cell(row=target_row, column=COL_ORDER["device_seq"], value=seq)

    for field, col_idx in COL_ORDER.items():
        if field == "device_seq":
            continue
        ws.cell(row=target_row, column=col_idx, value=record.get(field, ""))

    wb.save(output_path)


def write_device_records(template_path, records, output_path, append=False):
    """批量写入设备档案记录。"""
    if append and os.path.isfile(output_path):
        # 已有文件：逐条追加
        for i, rec in enumerate(records):
            write_device_record(template_path, rec, output_path, append=True)
        return
    # 新建：先复制模板，再逐条追加
    shutil.copyfile(template_path, output_path)
    for rec in records:
        write_device_record(template_path, rec, output_path, append=True)


def load_ivyborg(path):
    """读取华为导出的 ivyborg.xls，返回维保数据行（每行为字符串列表）。"""
    try:
        import xlrd
    except ImportError:
        raise RuntimeError("需要 xlrd 库来读取 .xls 文件，请执行：pip install xlrd==1.2.0")

    wb_src = xlrd.open_workbook(path)
    src_ws = None
    for sn in wb_src.sheet_names():
        if "硬件" in sn or "查询" in sn:
            src_ws = wb_src.sheet_by_name(sn)
            break
    if src_ws is None:
        src_ws = wb_src.sheet_by_index(0)

    meta = {"sheet": src_ws.name, "rows": src_ws.nrows, "cols": src_ws.ncols}
    warranty_rows = []
    for r in range(1, src_ws.nrows):
        row = [src_ws.cell_value(r, c) for c in range(min(7, src_ws.ncols))]
        if not any(str(x).strip() for x in row):
            continue
        cleaned = []
        for v in row:
            if isinstance(v, float) and v.is_integer():
                cleaned.append(int(v))
            else:
                cleaned.append(v)
        warranty_rows.append(cleaned)
    return warranty_rows, meta


def _warranty_row_key(values):
    """维保行的去重指纹：取前 6 列，统一转成去空白的字符串。

    两个数相同的行（即使一个读成 float、一个读成 int）应判定为同一条。
    """
    key = []
    for v in list(values)[:6]:
        if isinstance(v, float) and v.is_integer():
            v = int(v)
        if v is None:
            key.append("")
        else:
            key.append(str(v).strip())
    return tuple(key)


def append_warranty_to_excel(excel_path, warranty_rows):
    """把维保数据追加到设备档案「维保信息」sheet（内容级去重）。

    已存在的相同维保行不会重复写入 —— 避免用户多次查询同一批 ESN
    后档案里出现多行完全一样的维保数据。
    """
    wb = openpyxl.load_workbook(excel_path)
    if WARRANTY_SHEET not in wb.sheetnames:
        ws = wb.create_sheet(WARRANTY_SHEET)
        ws.append(["发货条码", "型号", "描述", "服务开始时间", "服务结束时间", "服务包名称"])
    else:
        ws = wb[WARRANTY_SHEET]

    # 收集已有数据行的指纹（跳过表头与空行）
    existing = set()
    for r in range(2, ws.max_row + 1):
        vals = [ws.cell(row=r, column=c).value for c in range(1, 7)]
        if not any(v is not None and str(v).strip() for v in vals):
            continue
        existing.add(_warranty_row_key(vals))

    # 找到第一个空白行作为写入起点
    start_row = 2
    while start_row <= ws.max_row:
        v = ws.cell(row=start_row, column=1).value
        if v is None or str(v).strip() == "":
            break
        start_row += 1

    written = 0
    skipped = 0
    for row in warranty_rows:
        key = _warranty_row_key(row)
        if key in existing:
            skipped += 1
            continue
        existing.add(key)
        for c_idx, val in enumerate(row[:6], 1):
            ws.cell(row=start_row, column=c_idx, value=val)
        start_row += 1
        written += 1

    wb.save(excel_path)
    return written, skipped


def replace_warranty_in_excel(excel_path, warranty_rows):
    """用本次查询结果整体替换「维保信息」sheet（同一批内按内容去重）。

    用于单次查询（ESN ≤20）：多次查询结果应覆盖，而不是累积。
    多批次查询时调用方先把各批结果合并成一份再调用本函数。
    """
    wb = openpyxl.load_workbook(excel_path)
    if WARRANTY_SHEET in wb.sheetnames:
        ws = wb[WARRANTY_SHEET]
        if ws.max_row >= 2:
            ws.delete_rows(2, ws.max_row - 1)
    else:
        ws = wb.create_sheet(WARRANTY_SHEET)
        ws.append(["发货条码", "型号", "描述", "服务开始时间", "服务结束时间", "服务包名称"])

    seen = set()
    written = 0
    row_idx = 2
    for row in warranty_rows:
        key = _warranty_row_key(row)
        if key in seen:
            continue
        seen.add(key)
        for c_idx, val in enumerate(row[:6], 1):
            ws.cell(row=row_idx, column=c_idx, value=val)
        row_idx += 1
        written += 1

    wb.save(excel_path)
    return written
