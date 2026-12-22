#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
美团酒店结算对账单确定性分析引擎 (analyze_meituan.py)

功能：
1. 零第三方依赖（兼容 Python 3.7+），通过标准库解析 .xlsx 原始 XML，
   动态定位各 Sheet 表头，所有订单号/门店ID严格按字符串读取（杜绝 19 位精度丢失）。
2. 三层账实勾稽校验（总表 vs 订单详情、订单详情 vs 商家自促明细、异常表与退款巡检）。
3. 房型名称标准化（剥离半角 [...] 与全角 【...】 营销后缀，识别钟点房）与住客姓名跨周一致脱敏。
4. 四大业务核算：整体与按周趋势（含环比）、分房型与成本余量敏感性矩阵、
   促销归因与叠加高危预警（自动净额冲销退款回冲）、跨周连住/拆单复购客户监测。
"""

import argparse
import hashlib
import json
import os
import re
import sys
import zipfile
from collections import Counter, defaultdict
from datetime import datetime, timedelta
import xml.etree.ElementTree as ET


# =============================================================================
# 1. 零依赖 .xlsx 读取器（严格保真字符串，防止 19 位订单号精度丢失）
# =============================================================================

XLSX_NS = {
    "m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}

BUILTIN_DATE_FMT_IDS = set(range(14, 23)) | set(range(45, 48))


def _col_letters_to_index(col_str):
    idx = 0
    for ch in col_str:
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1


def _parse_date_style_indices(z):
    """解析 xl/styles.xml，识别哪些样式索引对应 Excel 日期格式。"""
    date_style_indices = set()
    if "xl/styles.xml" not in z.namelist():
        return date_style_indices
    try:
        root = ET.fromstring(z.read("xl/styles.xml"))
    except Exception:
        return date_style_indices

    custom_date_fmt_ids = set()
    for nf in root.findall(".//m:numFmts/m:numFmt", XLSX_NS):
        try:
            fid = int(nf.attrib.get("numFmtId", "-1"))
        except ValueError:
            continue
        code = nf.attrib.get("formatCode", "")
        # 剔除引号内的字面量与颜色/条件方括号后再判断是否包含日期字符
        cleaned = re.sub(r'"[^"]*"', "", code)
        cleaned = re.sub(r"\[[^\]]*\]", "", cleaned).lower()
        if any(ch in cleaned for ch in ("y", "d")) or ("m" in cleaned and "s" not in cleaned):
            custom_date_fmt_ids.add(fid)

    cell_xfs = root.find("m:cellXfs", XLSX_NS)
    if cell_xfs is not None:
        for idx, xf in enumerate(cell_xfs.findall("m:xf", XLSX_NS)):
            try:
                fid = int(xf.attrib.get("numFmtId", "0"))
            except ValueError:
                fid = 0
            if fid in BUILTIN_DATE_FMT_IDS or fid in custom_date_fmt_ids:
                date_style_indices.add(idx)
    return date_style_indices


def _excel_serial_to_date_str(serial_str):
    """将 Excel 序列日期转换为 YYYY-MM-DD 字符串。"""
    try:
        val = float(serial_str)
        if 20000 <= val <= 80000:
            dt = datetime(1899, 12, 30) + timedelta(days=int(val))
            return dt.strftime("%Y-%m-%d")
    except Exception:
        pass
    return serial_str


def read_xlsx_sheets(filepath):
    """
    读取 .xlsx 文件的全部 Sheet，返回 dict[sheet_name -> list[list[str]]]。
    所有单元格保留原始字符串形式，不将长数字转为 float。
    """
    sheets = {}
    with zipfile.ZipFile(filepath, "r") as z:
        shared_strings = []
        if "xl/sharedStrings.xml" in z.namelist():
            ss_root = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in ss_root.findall("m:si", XLSX_NS):
                texts = [t.text or "" for t in si.findall(".//m:t", XLSX_NS)]
                shared_strings.append("".join(texts))

        date_styles = _parse_date_style_indices(z)

        wb_root = ET.fromstring(z.read("xl/workbook.xml"))
        rels_root = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        rel_map = {}
        for rel in rels_root:
            rid = rel.attrib.get("Id")
            target = rel.attrib.get("Target", "")
            if rid:
                rel_map[rid] = target

        for sh in wb_root.findall(".//m:sheet", XLSX_NS):
            sheet_name = sh.attrib.get("name", "")
            rid = sh.attrib.get(
                "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
            )
            target = rel_map.get(rid, "")
            if not target:
                continue
            target = target.lstrip("/")
            if not target.startswith("xl/"):
                target = "xl/" + target
            if target not in z.namelist():
                continue

            sroot = ET.fromstring(z.read(target))
            rows = []
            for row_el in sroot.findall(".//m:sheetData/m:row", XLSX_NS):
                rnum_attr = row_el.attrib.get("r")
                rnum = int(rnum_attr) if rnum_attr and rnum_attr.isdigit() else len(rows) + 1
                while len(rows) < rnum - 1:
                    rows.append([])

                cell_map = {}
                max_c = -1
                for c in row_el.findall("m:c", XLSX_NS):
                    ref = c.attrib.get("r", "")
                    m = re.match(r"^([A-Z]+)", ref)
                    ci = _col_letters_to_index(m.group(1)) if m else (max_c + 1)
                    if ci > max_c:
                        max_c = ci

                    ctype = c.attrib.get("t", "")
                    style_attr = c.attrib.get("s", "")
                    v_el = c.find("m:v", XLSX_NS)

                    if ctype == "s" and v_el is not None and v_el.text is not None:
                        sidx = int(v_el.text)
                        val = shared_strings[sidx] if 0 <= sidx < len(shared_strings) else ""
                    elif ctype == "inlineStr":
                        is_el = c.find("m:is", XLSX_NS)
                        if is_el is not None:
                            val = "".join(t.text or "" for t in is_el.findall(".//m:t", XLSX_NS))
                        else:
                            val = ""
                    elif ctype == "b" and v_el is not None and v_el.text is not None:
                        val = "TRUE" if v_el.text == "1" else "FALSE"
                    elif v_el is not None and v_el.text is not None:
                        val = v_el.text
                        if ctype in ("", "n") and style_attr.isdigit() and int(style_attr) in date_styles:
                            val = _excel_serial_to_date_str(val)
                    else:
                        val = ""

                    cell_map[ci] = val

                row_list = [cell_map.get(i, "") for i in range(max_c + 1)]
                rows.append(row_list)

            sheets[sheet_name] = rows
    return sheets


# =============================================================================
# 2. 动态表头定位与字段清洗工具
# =============================================================================

def _norm_cell(val):
    return str(val or "").strip()


def _is_row_empty(row):
    return not any(_norm_cell(x) for x in row)


def find_header_row(rows, required_cols, optional_cols=None, max_scan_rows=30):
    """
    通过特征列名动态定位表头行索引（0-based）。
    返回 (header_row_idx, header_list)；未找到返回 (-1, [])。
    """
    optional_cols = optional_cols or []
    limit = min(len(rows), max_scan_rows)
    for idx in range(limit):
        cleaned = [_norm_cell(c).replace("\n", "").replace("\r", "") for c in rows[idx]]
        col_set = set(cleaned)
        if all(req in col_set for req in required_cols):
            if not optional_cols or any(opt in col_set for opt in optional_cols):
                return idx, cleaned
    return -1, []


def parse_sheet_records(rows, required_cols, optional_cols=None):
    """
    动态定位表头并返回 (header_row_idx, list[dict[col_name -> raw_str]])。
    """
    hidx, headers = find_header_row(rows, required_cols, optional_cols=optional_cols)
    if hidx < 0:
        return -1, []

    records = []
    for row in rows[hidx + 1 :]:
        if _is_row_empty(row):
            continue
        rec = {}
        for i, hname in enumerate(headers):
            if not hname:
                continue
            rec[hname] = _norm_cell(row[i]) if i < len(row) else ""
        if any(v for v in rec.values()):
            records.append(rec)
    return hidx, records


def clean_id(val):
    """
    严格按字符串清洗订单号、门店ID等标识，防止精度丢失。
    仅在字符串形如纯整数加 '.0' 时去掉尾部 '.0'。
    """
    s = _norm_cell(val)
    if s in ("", "-", "--", "None", "null"):
        return ""
    if re.match(r"^\d+\.0+$", s):
        s = s.split(".")[0]
    return s


def parse_money(val):
    """将金额字段清洗为 float；'-'、空值等转为 0.0。"""
    s = _norm_cell(val)
    if s in ("", "-", "--", "—", "None", "null", "N/A", "nan"):
        return 0.0
    s = s.replace(",", "").replace("¥", "").replace("￥", "").strip()
    try:
        return float(s)
    except ValueError:
        return 0.0


def parse_nights(val):
    """清洗间夜数字段。"""
    return parse_money(val)


def normalize_date_str(val):
    """标准化日期字符串为 YYYY-MM-DD（无法解析则返回原清洗串）。"""
    s = _norm_cell(val)
    if not s or s == "-":
        return ""
    # 处理带时间戳的日期，如 "2026-11-02 00:00:00"
    s_date = s.split(" ")[0].strip()
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d", "%Y%m%d"):
        try:
            return datetime.strptime(s_date, fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    return s_date


def round2(val):
    return round(float(val) + 1e-12 if val >= 0 else float(val) - 1e-12, 2)


def round4(val):
    return round(float(val), 4)


def safe_div(num, den, digits=4, default=None):
    if den is None or abs(den) < 1e-9:
        return default
    return round(float(num) / float(den), digits)


# =============================================================================
# 3. 字段标准化（房型清洗、钟点房识别、住客隐私脱敏）
# =============================================================================

def normalize_room_type(raw_room, strip_regex):
    """
    按 config 的 room_type_strip_regex 剥离半角 [...] 营销后缀，
    同时防御性剥离全角 【...】 后缀（真实账单存在混用全角方括号的脏数据）。
    """
    s = _norm_cell(raw_room)
    if not s:
        return "未知房型"
    if strip_regex:
        s = re.sub(strip_regex, "", s)
    # 防御性剥离中文全角方括号营销后缀
    s = re.sub(r"【.*?】", "", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s or _norm_cell(raw_room)


def detect_hourly_room(room_name, check_in, check_out):
    """识别钟点房（房型含小时/钟点，或同日入住同日离店）。"""
    if any(kw in room_name for kw in ("小时", "钟点", "午休")):
        return True
    if check_in and check_out and check_in == check_out:
        return True
    return False


def _mask_single_name(name):
    s = name.strip()
    if not s:
        return "未知住客"
    if len(s) == 1:
        return "*"
    if len(s) == 2:
        return s[0] + "*"
    return s[0] + "*" + s[-1]


def mask_guest_name(raw_name, salt):
    """
    脱敏规则：姓*名 (G_4位固定哈希)。
    - 对多人逗号拼接姓名（如 '住客甲,住客乙,住客丙'）逐个脱敏，避免泄露或拼接错误。
    - 使用 config 中的 privacy_hash_salt，保证同一住客跨周/跨文件匿名 ID 完全一致。
    返回 (masked_guest_id, is_multi_guest)
    """
    cleaned = _norm_cell(raw_name)
    if not cleaned:
        return "未知住客 (G_0000)", False

    parts = [p.strip() for p in re.split(r"[,，、/]+", cleaned) if p.strip()]
    is_multi = len(parts) > 1
    canonical = ",".join(parts)
    masked_display = ", ".join(_mask_single_name(p) for p in parts)

    digest = hashlib.sha256((salt + "|" + canonical).encode("utf-8")).hexdigest()[:4]
    return "{} (G_{})".format(masked_display, digest), is_multi


def classify_promo_activity(activity_name, rules, default_category):
    """按 config.promo_category_rules 归并促销活动大类。"""
    name = _norm_cell(activity_name)
    for rule in rules:
        pat = rule.get("pattern", "")
        cat = rule.get("category", default_category)
        if pat and re.search(pat, name):
            return cat, True
    return default_category, False


# =============================================================================
# 4. 输入发现与单文件解析 + 三层勾稽校验
# =============================================================================

def collect_input_files(input_path):
    """支持单个 .xlsx 文件或文件夹批量读取，跳过 Excel 临时锁文件 (~$)。"""
    if os.path.isfile(input_path):
        if not input_path.lower().endswith(".xlsx"):
            raise ValueError("输入文件不是 .xlsx 格式: {}".format(input_path))
        return [input_path]
    if os.path.isdir(input_path):
        files = []
        for fn in sorted(os.listdir(input_path)):
            if fn.startswith("~$") or not fn.lower().endswith(".xlsx"):
                continue
            files.append(os.path.join(input_path, fn))
        if not files:
            raise ValueError("目录下未找到任何 .xlsx 账单文件: {}".format(input_path))
        return files
    raise FileNotFoundError("输入路径不存在: {}".format(input_path))


def _extract_meta_from_filename(filename):
    """从美团标准文件名中兜底提取结算周期和账单ID。"""
    period_m = re.search(r"结算周期_(\d{8}-\d{8})", filename)
    bill_m = re.search(r"账单ID_(\d+)", filename)
    return (
        period_m.group(1) if period_m else "",
        bill_m.group(1) if bill_m else "",
    )


def parse_single_workbook(filepath, tol=0.02):
    """
    解析单份美团结算账单并执行三层账实勾稽校验。
    返回结构化单文件结果（包含 summary, orders, promos, exceptions, warnings, check_result）。
    """
    filename = os.path.basename(filepath)
    fn_period, fn_bill_id = _extract_meta_from_filename(filename)
    sheets = read_xlsx_sheets(filepath)
    warnings = []

    expected_sheets = ["总表", "订单详情", "商家自促明细", "调整明细", "公益金额明细", "预充值商促明细"]
    missing_sheets = [s for s in expected_sheets if s not in sheets]
    if missing_sheets:
        warnings.append({
            "severity": "HIGH",
            "layer": "SCHEMA",
            "file": filename,
            "period": fn_period,
            "code": "MISSING_SHEETS",
            "message": "文件缺少预期 Sheet: {}".format(", ".join(missing_sheets)),
            "amount_impact": 0.0,
        })

    # --- 1) 解析 总表 ---
    summary_rows = []
    summary_hidx = -1
    if "总表" in sheets:
        summary_hidx, raw_summary = parse_sheet_records(
            sheets["总表"],
            required_cols=["结算周期"],
            optional_cols=["结算金额", "订单底价"],
        )
        # 过滤总表底部的非数据备注行（有效数据行必含结算周期或门店ID）
        for r in raw_summary:
            period_val = _norm_cell(r.get("结算周期", ""))
            store_id_val = clean_id(r.get("门店ID", ""))
            if re.match(r"^\d{8}\s*[-~至]\s*\d{8}$", period_val) or (period_val and store_id_val):
                summary_rows.append(r)

    if summary_rows:
        period = _norm_cell(summary_rows[0].get("结算周期", "")) or fn_period
        summary_info = {
            "period": period,
            "bill_id": fn_bill_id,
            "supplier_name": _norm_cell(summary_rows[0].get("供应商名称", "")),
            "supplier_id": clean_id(summary_rows[0].get("供应商ID", "")),
            "store_name": _norm_cell(summary_rows[0].get("门店名称", "")),
            "store_id": clean_id(summary_rows[0].get("门店ID", "")),
            "currency": _norm_cell(summary_rows[0].get("结算币种", "CNY")) or "CNY",
            "settled_amount": round2(sum(parse_money(r.get("结算金额")) for r in summary_rows)),
            "base_price": round2(sum(parse_money(r.get("订单底价")) for r in summary_rows)),
            "refund_amount": round2(sum(parse_money(r.get("承担退款")) for r in summary_rows)),
            "promo_amount": round2(sum(parse_money(r.get("承担优惠")) for r in summary_rows)),
            "adjust_amount": round2(sum(parse_money(r.get("调整金额")) for r in summary_rows)),
            "charity_amount": round2(sum(parse_money(r.get("公益金额")) for r in summary_rows)),
        }
    else:
        period = fn_period or filename
        summary_info = {
            "period": period,
            "bill_id": fn_bill_id,
            "supplier_name": "",
            "supplier_id": "",
            "store_name": "",
            "store_id": "",
            "currency": "CNY",
            "settled_amount": 0.0,
            "base_price": 0.0,
            "refund_amount": 0.0,
            "promo_amount": 0.0,
            "adjust_amount": 0.0,
            "charity_amount": 0.0,
        }
        warnings.append({
            "severity": "HIGH",
            "layer": "SCHEMA",
            "file": filename,
            "period": period,
            "code": "SUMMARY_HEADER_NOT_FOUND",
            "message": "未能从[总表]动态定位到结算周期汇总行",
            "amount_impact": 0.0,
        })

    # --- 2) 解析 订单详情 ---
    orders = []
    orders_hidx = -1
    if "订单详情" in sheets:
        orders_hidx, raw_orders = parse_sheet_records(
            sheets["订单详情"],
            required_cols=["美团订单号"],
            optional_cols=["订单底价", "结算金额"],
        )
        for r in raw_orders:
            oid = clean_id(r.get("美团订单号", ""))
            if not oid:
                continue
            orders.append({
                "file": filename,
                "period": period,
                "bill_id": fn_bill_id,
                "order_id": oid,
                "order_tag": _norm_cell(r.get("订单标签", "")),
                "hotel_name": _norm_cell(r.get("酒店名称", "")),
                "city_name": _norm_cell(r.get("城市名称", "")),
                "check_in": normalize_date_str(r.get("入住日期", "")),
                "check_out": normalize_date_str(r.get("离店日期", "")),
                "raw_room_type": _norm_cell(r.get("入住房型", "")),
                "raw_guest_name": _norm_cell(r.get("入住姓名", "")),
                "raw_nights": parse_nights(r.get("间夜", "0")),
                "settled_amount": parse_money(r.get("结算金额", "0")),
                "order_type": _norm_cell(r.get("订单类型", "")),
                "other_amount": parse_money(r.get("其他", "0")),
                "raw_base_price": parse_money(r.get("订单底价", "0")),
                "merchant_promo_amount": parse_money(r.get("商家自促金额", "0")),
                "refund_amount": parse_money(r.get("退款金额", "0")),
                "charity_amount": parse_money(r.get("公益金额", "0")),
                "adjust_amount": parse_money(r.get("调整金额", "0")),
                "merchant_id": clean_id(r.get("商家ID", "")),
                "store_id": clean_id(r.get("门店ID", "")),
                "tech_service_fee": parse_money(r.get("技术服务费", "0")),
                "refund_tech_service_fee": parse_money(r.get("退技术服务费", "0")),
                "merchant_invoice": parse_money(r.get("商家应开发票", "0")),
                "meituan_invoice": parse_money(r.get("美团应开发票", "0")),
                "agent_order_id": clean_id(r.get("代理商订单号", "")),
                "hotel_confirm_id": clean_id(r.get("酒店确认号", "")),
                "remark": _norm_cell(r.get("备注", "")),
            })

    # --- 3) 解析 商家自促明细 ---
    promos = []
    promos_hidx = -1
    if "商家自促明细" in sheets:
        promos_hidx, raw_promos = parse_sheet_records(
            sheets["商家自促明细"],
            required_cols=["美团订单号"],
            optional_cols=["商家自促优惠", "活动名称"],
        )
        for r in raw_promos:
            oid = clean_id(r.get("美团订单号", ""))
            if not oid:
                continue
            promos.append({
                "file": filename,
                "period": period,
                "order_id": oid,
                "store_id": clean_id(r.get("门店ID", "")),
                "activity_name": _norm_cell(r.get("活动名称", "")),
                "activity_id": clean_id(r.get("活动ID", "")),
                "promo_amount": parse_money(r.get("商家自促优惠", "0")),
            })

    # --- 4) 解析异常巡检三表：调整明细、公益金额明细、预充值商促明细 ---
    adjust_records = []
    if "调整明细" in sheets:
        _, raw_adj = parse_sheet_records(
            sheets["调整明细"],
            required_cols=["调整类型"],
            optional_cols=["调整结算金额", "订单号"],
        )
        for r in raw_adj:
            if any(_norm_cell(v) not in ("", "-") for v in r.values()):
                adjust_records.append({
                    "adjust_type": _norm_cell(r.get("调整类型", "")),
                    "branch_name": _norm_cell(r.get("分店名称", "")),
                    "amount": parse_money(r.get("调整结算金额", "0")),
                    "reason": _norm_cell(r.get("原因", "")),
                    "order_id": clean_id(r.get("订单号", "")),
                    "remark": _norm_cell(r.get("备注", "")),
                })

    charity_records = []
    if "公益金额明细" in sheets:
        _, raw_ch = parse_sheet_records(
            sheets["公益金额明细"],
            required_cols=["公益订单号"],
            optional_cols=["公益金额", "美团订单号"],
        )
        for r in raw_ch:
            if any(_norm_cell(v) not in ("", "-") for v in r.values()):
                charity_records.append({
                    "charity_order_id": clean_id(r.get("公益订单号", "")),
                    "order_id": clean_id(r.get("美团订单号", "")),
                    "organization": _norm_cell(r.get("公益组织名称", "")),
                    "amount": parse_money(r.get("公益金额", "0")),
                })

    prepaid_records = []
    if "预充值商促明细" in sheets:
        _, raw_pre = parse_sheet_records(
            sheets["预充值商促明细"],
            required_cols=["美团订单号"],
            optional_cols=["商家预充值商促", "活动名称"],
        )
        for r in raw_pre:
            oid = clean_id(r.get("美团订单号", ""))
            amt = parse_money(r.get("商家预充值商促", "0"))
            if oid or abs(amt) > 1e-6:
                prepaid_records.append({
                    "order_id": oid,
                    "activity_name": _norm_cell(r.get("活动名称", "")),
                    "activity_id": clean_id(r.get("活动ID", "")),
                    "amount": amt,
                })

    # =========================================================================
    # 三层账实勾稽校验
    # =========================================================================
    detail_sum_base = round2(sum(o["raw_base_price"] for o in orders))
    detail_sum_promo = round2(sum(o["merchant_promo_amount"] for o in orders))
    detail_sum_refund = round2(sum(o["refund_amount"] for o in orders))
    detail_sum_adjust = round2(sum(o["adjust_amount"] for o in orders))
    detail_sum_charity = round2(sum(o["charity_amount"] for o in orders))
    detail_sum_settled = round2(sum(o["settled_amount"] for o in orders))

    # Layer 1: 总表 vs 订单详情逐行汇总
    layer1_passed = True
    layer1_checks = [
        ("订单底价", summary_info["base_price"], detail_sum_base),
        ("承担优惠/商家自促金额", summary_info["promo_amount"], detail_sum_promo),
        ("承担退款/退款金额", summary_info["refund_amount"], detail_sum_refund),
        ("调整金额", summary_info["adjust_amount"], detail_sum_adjust),
        ("公益金额", summary_info["charity_amount"], detail_sum_charity),
        ("结算金额", summary_info["settled_amount"], detail_sum_settled),
    ]
    for field_label, s_val, d_val in layer1_checks:
        diff = round2(s_val - d_val)
        if abs(diff) > tol:
            layer1_passed = False
            warnings.append({
                "severity": "HIGH",
                "layer": "LAYER1_SUMMARY_VS_DETAIL",
                "file": filename,
                "period": period,
                "code": "SUMMARY_DETAIL_MISMATCH",
                "message": "[{}] 总表与订单详情[{}]不一致：总表={:.2f}，明细合计={:.2f}，差额={:+.2f}元".format(
                    period, field_label, s_val, d_val, diff
                ),
                "amount_impact": diff,
            })

    # Layer 1b: 逐单恒等式校验（底价 + 自促 + 退款 + 公益 + 调整 + 其他 == 结算金额）
    for o in orders:
        calc_settle = round2(
            o["raw_base_price"]
            + o["merchant_promo_amount"]
            + o["refund_amount"]
            + o["charity_amount"]
            + o["adjust_amount"]
            + o["other_amount"]
        )
        diff = round2(calc_settle - o["settled_amount"])
        if abs(diff) > tol:
            layer1_passed = False
            warnings.append({
                "severity": "HIGH",
                "layer": "LAYER1_ROW_IDENTITY",
                "file": filename,
                "period": period,
                "code": "ORDER_FORMULA_MISMATCH",
                "message": "[{}] 订单 {} 行内金额不平：公式推算={:.2f}，账单结算={:.2f}，差额={:+.2f}元".format(
                    period, o["order_id"], calc_settle, o["settled_amount"], diff
                ),
                "amount_impact": diff,
            })

    # Layer 2: 订单详情.商家自促金额 vs 商家自促明细 按订单号汇总
    layer2_passed = True
    promo_sum_by_oid = defaultdict(float)
    for p in promos:
        promo_sum_by_oid[p["order_id"]] += p["promo_amount"]

    order_id_set = set()
    for o in orders:
        oid = o["order_id"]
        order_id_set.add(oid)
        p_sum = round2(promo_sum_by_oid.get(oid, 0.0))
        o_promo = round2(o["merchant_promo_amount"])
        diff = round2(o_promo - p_sum)
        if abs(diff) > tol:
            layer2_passed = False
            warnings.append({
                "severity": "HIGH",
                "layer": "LAYER2_DETAIL_VS_PROMO",
                "file": filename,
                "period": period,
                "code": "ORDER_PROMO_MISMATCH",
                "message": "[{}] 订单 {} 商家自促金额不平：订单详情={:.2f}，商家自促明细汇总={:.2f}，差额={:+.2f}元".format(
                    period, oid, o_promo, p_sum, diff
                ),
                "amount_impact": diff,
            })

    for oid, p_sum in promo_sum_by_oid.items():
        if oid not in order_id_set and abs(p_sum) > tol:
            layer2_passed = False
            warnings.append({
                "severity": "HIGH",
                "layer": "LAYER2_DETAIL_VS_PROMO",
                "file": filename,
                "period": period,
                "code": "ORPHAN_PROMO_ORDER",
                "message": "[{}] 商家自促明细中存在孤立订单 {}（订单详情无此单），涉及金额={:.2f}元".format(
                    period, oid, p_sum
                ),
                "amount_impact": round2(p_sum),
            })

    # Layer 3: 调整明细、公益金额明细、预充值商促明细及退款巡检
    adj_total = round2(sum(r["amount"] for r in adjust_records))
    if adjust_records or abs(summary_info["adjust_amount"]) > tol:
        warnings.append({
            "severity": "MEDIUM",
            "layer": "LAYER3_EXCEPTION_PATROL",
            "file": filename,
            "period": period,
            "code": "NON_EMPTY_ADJUSTMENT_SHEET",
            "message": "[{}] 调整明细非空：共 {} 条记录，涉及调整金额 {:.2f} 元（总表调整金额 {:.2f} 元）".format(
                period, len(adjust_records), adj_total, summary_info["adjust_amount"]
            ),
            "amount_impact": adj_total if adjust_records else summary_info["adjust_amount"],
        })

    charity_total = round2(sum(r["amount"] for r in charity_records))
    if charity_records or abs(summary_info["charity_amount"]) > tol:
        warnings.append({
            "severity": "MEDIUM",
            "layer": "LAYER3_EXCEPTION_PATROL",
            "file": filename,
            "period": period,
            "code": "NON_EMPTY_CHARITY_SHEET",
            "message": "[{}] 公益金额明细非空：共 {} 条记录，涉及公益金额 {:.2f} 元（总表公益金额 {:.2f} 元）".format(
                period, len(charity_records), charity_total, summary_info["charity_amount"]
            ),
            "amount_impact": charity_total if charity_records else summary_info["charity_amount"],
        })

    prepaid_total = round2(sum(r["amount"] for r in prepaid_records))
    if prepaid_records:
        warnings.append({
            "severity": "MEDIUM",
            "layer": "LAYER3_EXCEPTION_PATROL",
            "file": filename,
            "period": period,
            "code": "NON_EMPTY_PREPAID_PROMO_SHEET",
            "message": "[{}] 预充值商促明细非空：共 {} 条记录，涉及预充值扣款 {:.2f} 元（不从结算款直接扣减，需核对营销金池余额）".format(
                period, len(prepaid_records), prepaid_total
            ),
            "amount_impact": prepaid_total,
        })

    refund_orders = [o for o in orders if abs(o["refund_amount"]) > 0.005]
    if refund_orders or abs(summary_info["refund_amount"]) > tol:
        full_ref_cnt = sum(
            1 for o in refund_orders if (o["raw_base_price"] + o["refund_amount"]) <= 0.01
        )
        part_ref_cnt = len(refund_orders) - full_ref_cnt
        warnings.append({
            "severity": "MEDIUM",
            "layer": "LAYER3_REFUND_PATROL",
            "file": filename,
            "period": period,
            "code": "REFUND_ORDERS_DETECTED",
            "message": "[{}] 存在退款订单共 {} 笔（全额退款 {} 笔，部分退款/提前离店 {} 笔），承担退款合计 {:.2f} 元；经营指标已自动剔除全额退款间夜并按净底价折算部分退款有效间夜".format(
                period, len(refund_orders), full_ref_cnt, part_ref_cnt, detail_sum_refund
            ),
            "amount_impact": detail_sum_refund,
        })

    if not orders:
        warnings.append({
            "severity": "INFO",
            "layer": "LAYER3_DATA_QUALITY",
            "file": filename,
            "period": period,
            "code": "EMPTY_SETTLEMENT_WEEK",
            "message": "[{}] 本周期无结算订单（总表金额均为 0.00 元）".format(period),
            "amount_impact": 0.0,
        })

    file_check = {
        "file": filename,
        "period": period,
        "bill_id": fn_bill_id,
        "header_rows_detected_0based": {
            "总表": summary_hidx,
            "订单详情": orders_hidx,
            "商家自促明细": promos_hidx,
        },
        "layer1_summary_vs_detail_passed": layer1_passed,
        "layer2_detail_vs_promo_passed": layer2_passed,
        "order_count": len(orders),
        "promo_row_count": len(promos),
        "summary_totals": {
            "base_price": summary_info["base_price"],
            "promo_amount": summary_info["promo_amount"],
            "refund_amount": summary_info["refund_amount"],
            "adjust_amount": summary_info["adjust_amount"],
            "charity_amount": summary_info["charity_amount"],
            "settled_amount": summary_info["settled_amount"],
        },
        "detail_totals": {
            "base_price": detail_sum_base,
            "promo_amount": detail_sum_promo,
            "refund_amount": detail_sum_refund,
            "adjust_amount": detail_sum_adjust,
            "charity_amount": detail_sum_charity,
            "settled_amount": detail_sum_settled,
        },
        "exception_sheets": {
            "adjust_count": len(adjust_records),
            "adjust_amount": adj_total,
            "charity_count": len(charity_records),
            "charity_amount": charity_total,
            "prepaid_promo_count": len(prepaid_records),
            "prepaid_promo_amount": prepaid_total,
            "refund_order_count": len(refund_orders),
            "refund_amount": detail_sum_refund,
        },
    }

    return {
        "file": filename,
        "period": period,
        "summary": summary_info,
        "orders": orders,
        "promos": promos,
        "adjust_records": adjust_records,
        "charity_records": charity_records,
        "prepaid_records": prepaid_records,
        "warnings": warnings,
        "file_check": file_check,
    }


# =============================================================================
# 5. 核心财务与业务核算引擎
# =============================================================================

def build_cost_model(config):
    """根据 config（含 CLI 覆盖值）计算成本池与全档位出租率单夜分摊模型。"""
    cap = config["store_capacity"]
    costs = config["monthly_operating_costs"]

    total_rooms = int(cap["total_rooms"])
    days_per_month = int(cap["days_per_month"])
    monthly_room_capacity = total_rooms * days_per_month
    baseline_occ = float(cap["baseline_occupancy_rate"])
    sens_rates = [float(r) for r in cap.get("sensitivity_occupancy_rates", [0.40, 0.50, 0.60, 0.70, 0.80])]
    if baseline_occ not in sens_rates:
        sens_rates = sorted(set(sens_rates + [baseline_occ]))

    var_items = {}
    var_monthly_total = 0.0
    cost_audit_flags = []
    for key, item in costs.get("variable_and_semi_variable", {}).items():
        amt = float(item["amount"])
        var_items[key] = {"label": item.get("label", key), "amount": round2(amt)}
        var_monthly_total += amt
        if item.get("audit_flag"):
            cost_audit_flags.append({
                "cost_item": key,
                "label": item.get("label", key),
                "amount": round2(amt),
                "flag": item["audit_flag"],
            })

    fixed_items = {}
    fixed_monthly_total = 0.0
    for key, item in costs.get("fixed_room_ops", {}).items():
        amt = float(item["amount"])
        include = bool(item.get("include_in_full_ops_margin", True))
        fixed_items[key] = {
            "label": item.get("label", key),
            "amount": round2(amt),
            "include_in_full_ops_margin": include,
        }
        if include:
            fixed_monthly_total += amt
        if item.get("audit_flag"):
            cost_audit_flags.append({
                "cost_item": key,
                "label": item.get("label", key),
                "amount": round2(amt),
                "flag": item["audit_flag"],
            })

    override_cfg = costs.get("per_night_extra_consumable_override", {})
    override_enabled = bool(override_cfg.get("enabled", False))
    extra_per_night = float(override_cfg.get("amount_per_night", 0.0)) if override_enabled else 0.0

    def _calc_at_occ(occ):
        sold_nights = monthly_room_capacity * occ
        direct_var = (var_monthly_total / sold_nights) + extra_per_night
        cleaning_pn = fixed_monthly_total / sold_nights
        full_ops = ((var_monthly_total + fixed_monthly_total) / sold_nights) + extra_per_night
        return {
            "occupancy_rate": round4(occ),
            "occupancy_rate_pct": round2(occ * 100.0),
            "monthly_sold_nights": round2(sold_nights),
            "direct_variable_cost_per_night": round2(direct_var),
            "cleaning_cost_per_night": round2(cleaning_pn),
            "full_room_ops_cost_per_night": round2(full_ops),
            "extra_consumable_per_night_included": round2(extra_per_night),
        }

    baseline_alloc = _calc_at_occ(baseline_occ)
    sens_alloc_list = [_calc_at_occ(r) for r in sens_rates]

    return {
        "total_rooms": total_rooms,
        "days_per_month": days_per_month,
        "monthly_room_capacity": monthly_room_capacity,
        "monthly_costs": {
            "variable_and_semi_variable": var_items,
            "variable_and_semi_variable_subtotal": round2(var_monthly_total),
            "fixed_room_ops": fixed_items,
            "fixed_room_ops_subtotal": round2(fixed_monthly_total),
            "total_four_items_monthly": round2(var_monthly_total + fixed_monthly_total),
            "per_night_extra_consumable_override": {
                "enabled": override_enabled,
                "amount_per_night": round2(float(override_cfg.get("amount_per_night", 0.0))),
                "effective_applied_per_night": round2(extra_per_night),
                "notes": override_cfg.get("notes", ""),
            },
            "excluded_costs_note": "当前成本池仅含水电、布草、易耗品及保洁工资，不含房租、前台人力、物业宽带及折旧；严禁将房务经营余量称为全店净利润。",
            "cost_audit_flags": cost_audit_flags,
        },
        "baseline": baseline_alloc,
        "sensitivity_cost_per_night": sens_alloc_list,
    }


def detect_consecutive_stays(guest_orders):
    """
    识别同一住客的跨单/跨周“上一单离店日期 == 下一单入住日期”连续拆单行为。
    返回 (pairs_count, chains_list, has_same_day_multi_room)。
    """
    # 排除钟点房（check_in == check_out），按入住日期、离店日期排序
    overnight = [
        o for o in guest_orders
        if o["check_in"] and o["check_out"] and o["check_in"] < o["check_out"]
    ]
    overnight.sort(key=lambda o: (o["check_in"], o["check_out"], o["order_id"]))

    # 同日多间检测（两个不同订单同一天入住，或单笔订单间夜 > 实际天数差）
    checkin_counts = Counter(o["check_in"] for o in overnight)
    has_same_day_multi_room = any(cnt > 1 for cnt in checkin_counts.values())
    for o in overnight:
        try:
            d1 = datetime.strptime(o["check_in"], "%Y-%m-%d")
            d2 = datetime.strptime(o["check_out"], "%Y-%m-%d")
            date_span = (d2 - d1).days
            if date_span > 0 and o["effective_nights"] > date_span + 0.01:
                has_same_day_multi_room = True
        except Exception:
            pass

    # 寻找精确满足 prev.check_out == curr.check_in 的拆单连接链
    # 为防止同日多单干扰，构建以订单为节点的链条
    used_in_chain = set()
    chains = []
    pairs_count = 0

    # 按顺序贪心连链（同一 checkout->checkin 优先按订单先后配对）
    next_link = {}
    has_prev = set()
    for i in range(len(overnight)):
        for j in range(i + 1, len(overnight)):
            if overnight[i]["check_out"] == overnight[j]["check_in"] and j not in has_prev:
                next_link[i] = j
                has_prev.add(j)
                pairs_count += 1
                break

    for i in range(len(overnight)):
        if i in next_link and i not in has_prev and i not in used_in_chain:
            chain_nodes = []
            cur = i
            while cur is not None and cur not in used_in_chain:
                used_in_chain.add(cur)
                chain_nodes.append(overnight[cur])
                cur = next_link.get(cur)
            if len(chain_nodes) >= 2:
                periods_in_chain = sorted(set(x["period"] for x in chain_nodes))
                chains.append({
                    "start_date": chain_nodes[0]["check_in"],
                    "end_date": chain_nodes[-1]["check_out"],
                    "split_order_count": len(chain_nodes),
                    "total_nights": round2(sum(x["effective_nights"] for x in chain_nodes)),
                    "total_merchant_promo_abs": round2(sum(x["merchant_promo_abs"] for x in chain_nodes)),
                    "is_cross_week_chain": len(periods_in_chain) > 1,
                    "periods": periods_in_chain,
                    "order_ids": [x["order_id"] for x in chain_nodes],
                    "label": "{}~{}（{}单拆单连住，共{}间夜{}）".format(
                        chain_nodes[0]["check_in"],
                        chain_nodes[-1]["check_out"],
                        len(chain_nodes),
                        int(round(sum(x["effective_nights"] for x in chain_nodes)))
                        if abs(sum(x["effective_nights"] for x in chain_nodes) - round(sum(x["effective_nights"] for x in chain_nodes))) < 0.01
                        else round2(sum(x["effective_nights"] for x in chain_nodes)),
                        "，跨周" if len(periods_in_chain) > 1 else "",
                    ),
                })

    return pairs_count, chains, has_same_day_multi_room


def run_audit(input_path, config, tol=0.02):
    """主入口：执行多文件读取、去重合并、三层勾稽及四大业务核算。"""
    files = collect_input_files(input_path)
    parsed_files = [parse_single_workbook(fp, tol=tol) for fp in files]
    # 按结算周期升序排列（保证周趋势与周环比时序准确）
    parsed_files.sort(key=lambda x: (x["period"], x["file"]))

    reconciliation_warnings = []
    per_file_checks = []
    for pf in parsed_files:
        reconciliation_warnings.extend(pf["warnings"])
        per_file_checks.append(pf["file_check"])

    # --- 按美团订单号去重合并 ---
    cleaning_cfg = config["data_cleaning_rules"]
    strip_regex = cleaning_cfg.get("room_type_strip_regex", r"\[.*?\]")
    promo_rules = cleaning_cfg.get("promo_category_rules", [])
    default_promo_cat = cleaning_cfg.get("default_promo_category", "其他自促活动")
    hash_salt = cleaning_cfg.get("privacy_hash_salt", "default_salt")

    thresholds = config["alert_thresholds"]
    high_discount_thr = float(thresholds.get("high_discount_rate", 0.35))
    max_stack_thr = int(thresholds.get("max_allowed_promo_stack", 2))
    low_margin_thr = float(thresholds.get("low_room_margin_per_night", 25.0))
    repeat_min_orders = int(thresholds.get("repeat_guest_min_orders", 2))
    repeat_min_nights = float(thresholds.get("repeat_guest_min_nights", 3))

    merged_orders = []
    seen_order_map = {}
    duplicate_order_ids = []
    merged_promos_by_oid = defaultdict(list)

    # 先按文件将促销行挂载到对应文件，跳过被去重的重复订单促销行
    for pf in parsed_files:
        pf_promos_by_oid = defaultdict(list)
        for p in pf["promos"]:
            pf_promos_by_oid[p["order_id"]].append(p)

        for o in pf["orders"]:
            oid = o["order_id"]
            if oid in seen_order_map:
                duplicate_order_ids.append(oid)
                prev = seen_order_map[oid]
                amt_diff = round2(o["settled_amount"] - prev["settled_amount"])
                reconciliation_warnings.append({
                    "severity": "HIGH" if abs(amt_diff) > tol else "INFO",
                    "layer": "DEDUP",
                    "file": pf["file"],
                    "period": pf["period"],
                    "code": "DUPLICATE_ORDER_ID",
                    "message": "发现重复美团订单号 {}（首次出现于 {}，重复出现于 {}），已按订单号去重保留首次记录{}".format(
                        oid,
                        prev["period"],
                        pf["period"],
                        "（警告：结算金额存在差异 {:+.2f}元）".format(amt_diff) if abs(amt_diff) > tol else "",
                    ),
                    "amount_impact": amt_diff,
                })
                continue

            seen_order_map[oid] = o
            merged_orders.append(o)
            merged_promos_by_oid[oid].extend(pf_promos_by_oid.get(oid, []))

    # --- 逐单标准化、退款口径折算、促销净额聚合与脱敏 ---
    room_raw_variants = defaultdict(set)
    full_width_bracket_orders = []
    hourly_orders = []
    unmapped_activity_totals = defaultdict(lambda: {"amount_abs": 0.0, "order_ids": set()})

    enriched_orders = []
    for o in merged_orders:
        oid = o["order_id"]
        raw_room = o["raw_room_type"]
        if "【" in raw_room and "】" in raw_room:
            full_width_bracket_orders.append(oid)
        norm_room = normalize_room_type(raw_room, strip_regex)
        room_raw_variants[norm_room].add(raw_room)

        is_hourly = detect_hourly_room(norm_room, o["check_in"], o["check_out"])
        if is_hourly:
            hourly_orders.append(oid)

        guest_id, is_multi_guest = mask_guest_name(o["raw_guest_name"], hash_salt)

        raw_base = o["raw_base_price"]
        refund = o["refund_amount"]
        raw_nights = o["raw_nights"]
        effective_base = round2(max(0.0, raw_base + refund))
        is_full_refund = abs(refund) > 0.005 and effective_base <= 0.01
        is_partial_refund = abs(refund) > 0.005 and not is_full_refund

        if is_full_refund:
            effective_nights = 0.0
        elif is_partial_refund and raw_base > 0.01:
            effective_nights = round2(raw_nights * (effective_base / raw_base))
        else:
            effective_nights = round2(raw_nights)

        merchant_promo = round2(o["merchant_promo_amount"])
        merchant_promo_abs = round2(-merchant_promo) if abs(merchant_promo) > 0.001 else 0.0
        discount_rate = (
            round4(merchant_promo_abs / effective_base) if effective_base > 0.01 else 0.0
        )

        # 按活动名称净额归并该订单的商家自促明细（自动冲销退款正数回冲记录）
        net_by_activity = defaultdict(float)
        for p in merged_promos_by_oid.get(oid, []):
            act_name = p["activity_name"] or "未命名活动"
            net_by_activity[act_name] += p["promo_amount"]

        active_promos = []
        for act_name, net_amt in sorted(net_by_activity.items()):
            net_amt_r = round2(net_amt)
            if net_amt_r < -0.005:
                cat, matched = classify_promo_activity(act_name, promo_rules, default_promo_cat)
                amt_abs = round2(-net_amt_r)
                active_promos.append({
                    "activity_name": act_name,
                    "category": cat,
                    "matched_rule": matched,
                    "amount_abs": amt_abs,
                })
                if not matched:
                    unmapped_activity_totals[act_name]["amount_abs"] += amt_abs
                    unmapped_activity_totals[act_name]["order_ids"].add(oid)

        promo_stack_count = len(active_promos)
        promo_categories = sorted(set(x["category"] for x in active_promos))
        promo_activities = [x["activity_name"] for x in active_promos]

        risk_reasons = []
        if not is_full_refund:
            if promo_stack_count > max_stack_thr:
                risk_reasons.append("超限叠加({}项>{}项)".format(promo_stack_count, max_stack_thr))
            if discount_rate > high_discount_thr:
                risk_reasons.append(
                    "折损率超标({:.2f}%>{:.1f}%)".format(discount_rate * 100.0, high_discount_thr * 100.0)
                )

        enriched_orders.append({
            "order_id": oid,
            "period": o["period"],
            "bill_id": o["bill_id"],
            "order_tag": o["order_tag"],
            "check_in": o["check_in"],
            "check_out": o["check_out"],
            "room_type": norm_room,
            "is_hourly_room": is_hourly,
            "guest_id": guest_id,
            "is_multi_guest": is_multi_guest,
            "raw_nights": round2(raw_nights),
            "effective_nights": effective_nights,
            "raw_base_price": round2(raw_base),
            "refund_amount": round2(refund),
            "effective_base_price": effective_base,
            "merchant_promo_amount": merchant_promo,
            "merchant_promo_abs": merchant_promo_abs,
            "settled_amount": round2(o["settled_amount"]),
            "charity_amount": round2(o["charity_amount"]),
            "adjust_amount": round2(o["adjust_amount"]),
            "is_full_refund": is_full_refund,
            "is_partial_refund": is_partial_refund,
            "discount_rate": discount_rate,
            "active_promos": active_promos,
            "promo_stack_count": promo_stack_count,
            "promo_categories": promo_categories,
            "promo_activities": promo_activities,
            "risk_reasons": risk_reasons,
            "is_high_risk": len(risk_reasons) > 0,
        })

    # 补充数据质量提示到 reconciliation_warnings
    if full_width_bracket_orders:
        reconciliation_warnings.append({
            "severity": "INFO",
            "layer": "DATA_CLEANING",
            "file": "ALL",
            "period": "ALL",
            "code": "FULL_WIDTH_BRACKET_ROOM_TYPE",
            "message": "检测到 {} 笔订单房型使用全角方括号【...】（订单号：{}），脚本已兼容剥离并归并至标准房型".format(
                len(full_width_bracket_orders), ", ".join(full_width_bracket_orders[:5])
            ),
            "amount_impact": 0.0,
        })

    if hourly_orders:
        hourly_settled = round2(sum(o["settled_amount"] for o in enriched_orders if o["is_hourly_room"]))
        reconciliation_warnings.append({
            "severity": "INFO",
            "layer": "DATA_QUALITY",
            "file": "ALL",
            "period": "ALL",
            "code": "HOURLY_ROOM_DETECTED",
            "message": "检测到 {} 笔钟点房订单（结算金额合计 {:.2f} 元，美团账单计为 1 间夜但同日入住离店），已在分房型表中标注 is_hourly_room=true 并单独列示".format(
                len(hourly_orders), hourly_settled
            ),
            "amount_impact": hourly_settled,
        })

    if unmapped_activity_totals:
        unmapped_desc = "、".join(
            "{}({}单/{:.2f}元)".format(k, len(v["order_ids"]), v["amount_abs"])
            for k, v in sorted(unmapped_activity_totals.items(), key=lambda kv: -kv[1]["amount_abs"])
        )
        reconciliation_warnings.append({
            "severity": "INFO",
            "layer": "CONFIG_COVERAGE",
            "file": "ALL",
            "period": "ALL",
            "code": "UNMAPPED_PROMO_ACTIVITIES",
            "message": "发现未在 config.promo_category_rules 中映射的新促销活动，当前暂归入[{}]：{}；建议后续在配置文件中补充规则".format(
                default_promo_cat, unmapped_desc
            ),
            "amount_impact": round2(sum(v["amount_abs"] for v in unmapped_activity_totals.values())),
        })

    cost_model = build_cost_model(config)
    for cf in cost_model["monthly_costs"]["cost_audit_flags"]:
        reconciliation_warnings.append({
            "severity": "INFO",
            "layer": "COST_CONFIG_AUDIT",
            "file": "CONFIG",
            "period": "ALL",
            "code": "COST_PARAM_AUDIT_FLAG",
            "message": "成本参数待核实[{}={:.2f}元/月]：{}".format(cf["label"], cf["amount"], cf["flag"]),
            "amount_impact": cf["amount"],
        })

    # =========================================================================
    # 核算模块 1：整体与按周趋势（含周环比）
    # =========================================================================
    def _agg_orders(order_list):
        eff_orders = [o for o in order_list if not o["is_full_refund"]]
        full_ref = sum(1 for o in order_list if o["is_full_refund"])
        part_ref = sum(1 for o in order_list if o["is_partial_refund"])
        hourly_cnt = sum(1 for o in eff_orders if o["is_hourly_room"])
        raw_nights = round2(sum(o["raw_nights"] for o in order_list))
        eff_nights = round2(sum(o["effective_nights"] for o in order_list))
        overnight_eff_nights = round2(
            sum(o["effective_nights"] for o in order_list if not o["is_hourly_room"])
        )
        gross_base = round2(sum(o["raw_base_price"] for o in order_list))
        refund_amt = round2(sum(o["refund_amount"] for o in order_list))
        eff_base = round2(sum(o["effective_base_price"] for o in order_list))
        promo_signed = round2(sum(o["merchant_promo_amount"] for o in order_list))
        promo_abs = round2(sum(o["merchant_promo_abs"] for o in order_list))
        settled = round2(sum(o["settled_amount"] for o in order_list))

        disc_rate = safe_div(promo_abs, eff_base, digits=4, default=0.0)
        avg_base_pn = safe_div(eff_base, eff_nights, digits=2, default=None)
        avg_settled_pn = safe_div(settled, eff_nights, digits=2, default=None)

        return {
            "raw_order_count": len(order_list),
            "effective_order_count": len(eff_orders),
            "full_refund_order_count": full_ref,
            "partial_refund_order_count": part_ref,
            "hourly_room_order_count": hourly_cnt,
            "raw_nights": raw_nights,
            "effective_nights": eff_nights,
            "overnight_effective_nights": overnight_eff_nights,
            "gross_base_price": gross_base,
            "refund_amount": refund_amt,
            "effective_base_price": eff_base,
            "merchant_promo_amount": promo_signed,
            "merchant_promo_abs": promo_abs,
            "settled_amount": settled,
            "discount_rate": disc_rate,
            "discount_rate_pct": round2(disc_rate * 100.0) if disc_rate is not None else 0.0,
            "avg_base_per_night": avg_base_pn,
            "avg_settled_per_night": avg_settled_pn,
        }

    overall_stats = _agg_orders(enriched_orders)
    base_alloc = cost_model["baseline"]
    if overall_stats["avg_settled_per_night"] is not None:
        overall_stats["baseline_direct_room_margin_per_night"] = round2(
            overall_stats["avg_settled_per_night"] - base_alloc["direct_variable_cost_per_night"]
        )
        overall_stats["baseline_room_ops_surplus_per_night"] = round2(
            overall_stats["avg_settled_per_night"] - base_alloc["full_room_ops_cost_per_night"]
        )
        overall_stats["baseline_total_direct_room_margin"] = round2(
            overall_stats["baseline_direct_room_margin_per_night"] * overall_stats["effective_nights"]
        )
        overall_stats["baseline_total_room_ops_surplus"] = round2(
            overall_stats["baseline_room_ops_surplus_per_night"] * overall_stats["effective_nights"]
        )
    else:
        overall_stats["baseline_direct_room_margin_per_night"] = None
        overall_stats["baseline_room_ops_surplus_per_night"] = None
        overall_stats["baseline_total_direct_room_margin"] = 0.0
        overall_stats["baseline_total_room_ops_surplus"] = 0.0

    orders_by_period = defaultdict(list)
    for o in enriched_orders:
        orders_by_period[o["period"]].append(o)

    # 按去重后的结算周期汇总周度趋势（防止同一周账单文件重复放入目录导致周表重复行）
    period_meta = {}
    for pf in parsed_files:
        p = pf["period"]
        if p not in period_meta:
            period_meta[p] = {
                "period": p,
                "bill_ids": [],
            }
        bid = pf["summary"]["bill_id"]
        if bid and bid not in period_meta[p]["bill_ids"]:
            period_meta[p]["bill_ids"].append(bid)

    weekly_trends = []
    prev_week = None
    for period in sorted(period_meta.keys()):
        w_orders = orders_by_period.get(period, [])
        w_stats = _agg_orders(w_orders)
        bill_ids = period_meta[period]["bill_ids"]
        w_entry = {
            "period": period,
            "bill_id": bill_ids[0] if len(bill_ids) == 1 else ",".join(bill_ids),
            "is_empty_week": w_stats["raw_order_count"] == 0,
        }
        w_entry.update(w_stats)

        if prev_week is None:
            wow = {
                "effective_order_count_pct": None,
                "effective_nights_pct": None,
                "effective_base_price_pct": None,
                "settled_amount_pct": None,
                "discount_rate_pp": None,
                "avg_settled_per_night_pct": None,
            }
        else:
            def _wow_pct(curr_v, prev_v):
                if curr_v is None or prev_v is None or abs(prev_v) < 1e-9:
                    return None
                return round2(((curr_v - prev_v) / prev_v) * 100.0)

            disc_pp = (
                round2((w_entry["discount_rate"] - prev_week["discount_rate"]) * 100.0)
                if (w_entry["effective_base_price"] > 0 and prev_week["effective_base_price"] > 0)
                else None
            )
            wow = {
                "effective_order_count_pct": _wow_pct(
                    w_entry["effective_order_count"], prev_week["effective_order_count"]
                ),
                "effective_nights_pct": _wow_pct(
                    w_entry["effective_nights"], prev_week["effective_nights"]
                ),
                "effective_base_price_pct": _wow_pct(
                    w_entry["effective_base_price"], prev_week["effective_base_price"]
                ),
                "settled_amount_pct": _wow_pct(
                    w_entry["settled_amount"], prev_week["settled_amount"]
                ),
                "discount_rate_pp": disc_pp,
                "avg_settled_per_night_pct": _wow_pct(
                    w_entry["avg_settled_per_night"], prev_week["avg_settled_per_night"]
                ),
            }
        w_entry["wow"] = wow
        weekly_trends.append(w_entry)
        prev_week = w_entry

    # =========================================================================
    # 核算模块 2：分房型与成本余量模型（含全档位敏感性矩阵）
    # =========================================================================
    def _build_sensitivity_rows(avg_settled_pn, eff_nights):
        matrix = []
        for alloc in cost_model["sensitivity_cost_per_night"]:
            if avg_settled_pn is None:
                direct_m = None
                ops_s = None
                tot_direct = 0.0
                tot_ops = 0.0
                below_low = False
                neg_surplus = False
            else:
                direct_m = round2(avg_settled_pn - alloc["direct_variable_cost_per_night"])
                ops_s = round2(avg_settled_pn - alloc["full_room_ops_cost_per_night"])
                tot_direct = round2(direct_m * eff_nights)
                tot_ops = round2(ops_s * eff_nights)
                below_low = ops_s < low_margin_thr
                neg_surplus = ops_s < 0.0
            matrix.append({
                "occupancy_rate": alloc["occupancy_rate"],
                "occupancy_rate_pct": alloc["occupancy_rate_pct"],
                "monthly_sold_nights": alloc["monthly_sold_nights"],
                "direct_variable_cost_per_night": alloc["direct_variable_cost_per_night"],
                "full_room_ops_cost_per_night": alloc["full_room_ops_cost_per_night"],
                "direct_room_margin_per_night": direct_m,
                "room_ops_surplus_per_night": ops_s,
                "total_direct_room_margin": tot_direct,
                "total_room_ops_surplus": tot_ops,
                "below_low_margin_threshold": below_low,
                "is_negative_surplus": neg_surplus,
            })
        return matrix

    orders_by_room = defaultdict(list)
    for o in enriched_orders:
        orders_by_room[o["room_type"]].append(o)

    by_room_type = []
    for rname, r_orders in orders_by_room.items():
        r_stats = _agg_orders(r_orders)
        is_hourly_rt = all(o["is_hourly_room"] for o in r_orders)
        eff_r_orders = [o for o in r_orders if not o["is_full_refund"]]
        high_stack_cnt = sum(1 for o in eff_r_orders if o["promo_stack_count"] > max_stack_thr)
        high_disc_cnt = sum(1 for o in eff_r_orders if o["discount_rate"] > high_discount_thr)
        high_risk_cnt = sum(1 for o in eff_r_orders if o["is_high_risk"])

        avg_spn = r_stats["avg_settled_per_night"]
        if avg_spn is not None:
            direct_m = round2(avg_spn - base_alloc["direct_variable_cost_per_night"])
            ops_s = round2(avg_spn - base_alloc["full_room_ops_cost_per_night"])
            tot_direct = round2(direct_m * r_stats["effective_nights"])
            tot_ops = round2(ops_s * r_stats["effective_nights"])
        else:
            direct_m = None
            ops_s = None
            tot_direct = 0.0
            tot_ops = 0.0

        alert_tags = []
        if is_hourly_rt:
            alert_tags.append("钟点房(单独核算)")
        else:
            if ops_s is not None and ops_s < 0:
                alert_tags.append("房务余量倒挂")
            elif ops_s is not None and ops_s < low_margin_thr:
                alert_tags.append("低余量预警(<{:.0f}元)".format(low_margin_thr))
            if r_stats["discount_rate"] > high_discount_thr:
                alert_tags.append("高折损预警(>{:.0f}%)".format(high_discount_thr * 100.0))

        alert_status = " / ".join(alert_tags) if alert_tags else "正常"

        entry = {
            "room_type": rname,
            "is_hourly_room": is_hourly_rt,
            "raw_variants": sorted(room_raw_variants[rname]),
        }
        entry.update(r_stats)
        entry.update({
            "high_stack_order_count": high_stack_cnt,
            "high_discount_order_count": high_disc_cnt,
            "high_risk_order_count": high_risk_cnt,
            "baseline_economics": {
                "occupancy_rate": base_alloc["occupancy_rate"],
                "direct_variable_cost_per_night": base_alloc["direct_variable_cost_per_night"],
                "full_room_ops_cost_per_night": base_alloc["full_room_ops_cost_per_night"],
                "direct_room_margin_per_night": direct_m,
                "room_ops_surplus_per_night": ops_s,
                "total_direct_room_margin": tot_direct,
                "total_room_ops_surplus": tot_ops,
                "alert_status": alert_status,
            },
            "sensitivity_matrix": _build_sensitivity_rows(avg_spn, r_stats["effective_nights"]),
        })
        by_room_type.append(entry)

    by_room_type.sort(key=lambda x: (-x["settled_amount"], -x["effective_nights"]))

    overnight_only_orders = [o for o in enriched_orders if not o["is_hourly_room"]]
    overnight_only_stats = _agg_orders(overnight_only_orders)

    room_type_and_cost_model = {
        "thresholds": {
            "low_room_margin_per_night": low_margin_thr,
        },
        "cost_allocation_model": cost_model,
        "by_room_type": by_room_type,
        "overall_sensitivity_matrix": {
            "all_effective_orders": _build_sensitivity_rows(
                overall_stats["avg_settled_per_night"], overall_stats["effective_nights"]
            ),
            "overnight_only_orders": _build_sensitivity_rows(
                overnight_only_stats["avg_settled_per_night"],
                overnight_only_stats["effective_nights"],
            ),
        },
    }

    # =========================================================================
    # 核算模块 3：促销归因与叠加预警
    # =========================================================================
    cat_agg = defaultdict(lambda: {"amount_abs": 0.0, "order_ids": set(), "raw_activities": defaultdict(float)})
    raw_act_agg = defaultdict(lambda: {"amount_abs": 0.0, "order_ids": set(), "category": default_promo_cat, "matched_rule": False})
    stack_buckets = defaultdict(lambda: {"order_count": 0, "promo_abs": 0.0, "eff_base": 0.0, "settled": 0.0})
    combo_agg = defaultdict(lambda: {"order_count": 0, "promo_abs": 0.0, "eff_base": 0.0, "settled": 0.0})
    room_risk_agg = defaultdict(lambda: {"effective_orders": 0, "over_stack_orders": 0, "high_discount_orders": 0, "union_high_risk_orders": 0})

    effective_orders_all = [o for o in enriched_orders if not o["is_full_refund"]]
    high_risk_orders_list = []

    for o in effective_orders_all:
        oid = o["order_id"]
        rt = o["room_type"]
        room_risk_agg[rt]["effective_orders"] += 1

        sc = o["promo_stack_count"]
        b_key = str(sc) if sc < 4 else "4+"
        stack_buckets[b_key]["order_count"] += 1
        stack_buckets[b_key]["promo_abs"] += o["merchant_promo_abs"]
        stack_buckets[b_key]["eff_base"] += o["effective_base_price"]
        stack_buckets[b_key]["settled"] += o["settled_amount"]

        if sc > 0:
            combo_key = " + ".join(sorted(x["category"] for x in o["active_promos"]))
            combo_agg[combo_key]["order_count"] += 1
            combo_agg[combo_key]["promo_abs"] += o["merchant_promo_abs"]
            combo_agg[combo_key]["eff_base"] += o["effective_base_price"]
            combo_agg[combo_key]["settled"] += o["settled_amount"]

        for ap in o["active_promos"]:
            cat = ap["category"]
            aname = ap["activity_name"]
            amt = ap["amount_abs"]
            cat_agg[cat]["amount_abs"] += amt
            cat_agg[cat]["order_ids"].add(oid)
            cat_agg[cat]["raw_activities"][aname] += amt

            raw_act_agg[aname]["amount_abs"] += amt
            raw_act_agg[aname]["order_ids"].add(oid)
            raw_act_agg[aname]["category"] = cat
            raw_act_agg[aname]["matched_rule"] = ap["matched_rule"]

        is_over_stack = sc > max_stack_thr
        is_high_disc = o["discount_rate"] > high_discount_thr
        if is_over_stack:
            room_risk_agg[rt]["over_stack_orders"] += 1
        if is_high_disc:
            room_risk_agg[rt]["high_discount_orders"] += 1
        if o["is_high_risk"]:
            room_risk_agg[rt]["union_high_risk_orders"] += 1
            high_risk_orders_list.append({
                "order_id": oid,
                "period": o["period"],
                "room_type": rt,
                "guest_id": o["guest_id"],
                "check_in": o["check_in"],
                "check_out": o["check_out"],
                "effective_nights": o["effective_nights"],
                "effective_base_price": o["effective_base_price"],
                "merchant_promo_abs": o["merchant_promo_abs"],
                "settled_amount": o["settled_amount"],
                "discount_rate": o["discount_rate"],
                "discount_rate_pct": round2(o["discount_rate"] * 100.0),
                "promo_stack_count": sc,
                "promo_categories": o["promo_categories"],
                "promo_activities": [
                    {"activity_name": x["activity_name"], "category": x["category"], "amount_abs": x["amount_abs"]}
                    for x in o["active_promos"]
                ],
                "is_partial_refund": o["is_partial_refund"],
                "risk_reasons": o["risk_reasons"],
            })

    total_promo_from_items = round2(sum(v["amount_abs"] for v in cat_agg.values()))
    category_breakdown = []
    for cat, data in sorted(cat_agg.items(), key=lambda kv: -kv[1]["amount_abs"]):
        ocnt = len(data["order_ids"])
        amt = round2(data["amount_abs"])
        share = safe_div(amt, total_promo_from_items, digits=4, default=0.0)
        category_breakdown.append({
            "category": cat,
            "amount_abs": amt,
            "share_of_total_promo": share,
            "share_of_total_promo_pct": round2(share * 100.0),
            "order_count": ocnt,
            "avg_subsidy_per_order": safe_div(amt, ocnt, digits=2, default=0.0),
            "raw_activities": [
                {"activity_name": ak, "amount_abs": round2(av)}
                for ak, av in sorted(data["raw_activities"].items(), key=lambda x: -x[1])
            ],
        })

    raw_activity_breakdown = []
    unmapped_activities = []
    for aname, data in sorted(raw_act_agg.items(), key=lambda kv: -kv[1]["amount_abs"]):
        ocnt = len(data["order_ids"])
        amt = round2(data["amount_abs"])
        share = safe_div(amt, total_promo_from_items, digits=4, default=0.0)
        item = {
            "activity_name": aname,
            "category": data["category"],
            "matched_rule": data["matched_rule"],
            "amount_abs": amt,
            "share_of_total_promo": share,
            "share_of_total_promo_pct": round2(share * 100.0),
            "order_count": ocnt,
            "avg_subsidy_per_order": safe_div(amt, ocnt, digits=2, default=0.0),
        }
        raw_activity_breakdown.append(item)
        if not data["matched_rule"]:
            unmapped_activities.append(item)

    eff_order_total = len(effective_orders_all)
    stacking_distribution = []
    for b_key in ("0", "1", "2", "3", "4+"):
        b = stack_buckets.get(b_key)
        if not b or b["order_count"] == 0:
            continue
        sh = safe_div(b["order_count"], eff_order_total, digits=4, default=0.0)
        dr = safe_div(b["promo_abs"], b["eff_base"], digits=4, default=0.0)
        stacking_distribution.append({
            "stack_count_bucket": b_key,
            "order_count": b["order_count"],
            "share_of_effective_orders": sh,
            "share_of_effective_orders_pct": round2(sh * 100.0),
            "total_promo_abs": round2(b["promo_abs"]),
            "settled_amount": round2(b["settled"]),
            "avg_discount_rate": dr,
            "avg_discount_rate_pct": round2(dr * 100.0),
        })

    top_promo_combinations = []
    for ckey, cdata in sorted(combo_agg.items(), key=lambda kv: (-kv[1]["promo_abs"], -kv[1]["order_count"])):
        dr = safe_div(cdata["promo_abs"], cdata["eff_base"], digits=4, default=0.0)
        top_promo_combinations.append({
            "combination": ckey,
            "order_count": cdata["order_count"],
            "total_promo_abs": round2(cdata["promo_abs"]),
            "settled_amount": round2(cdata["settled"]),
            "avg_discount_rate": dr,
            "avg_discount_rate_pct": round2(dr * 100.0),
        })

    high_risk_orders_list.sort(key=lambda x: (-x["discount_rate"], -x["promo_stack_count"], -x["merchant_promo_abs"]))

    over_stack_cnt = sum(1 for o in effective_orders_all if o["promo_stack_count"] > max_stack_thr)
    high_disc_cnt = sum(1 for o in effective_orders_all if o["discount_rate"] > high_discount_thr)
    union_risk_cnt = len(high_risk_orders_list)
    peak_order = max(effective_orders_all, key=lambda o: o["discount_rate"]) if effective_orders_all else None

    by_room_type_risk = []
    for rt, rdata in sorted(room_risk_agg.items(), key=lambda kv: (-kv[1]["union_high_risk_orders"], -kv[1]["effective_orders"])):
        eo = rdata["effective_orders"]
        by_room_type_risk.append({
            "room_type": rt,
            "effective_orders": eo,
            "over_stack_orders": rdata["over_stack_orders"],
            "over_stack_share_pct": round2((rdata["over_stack_orders"] / eo) * 100.0) if eo else 0.0,
            "high_discount_orders": rdata["high_discount_orders"],
            "high_discount_share_pct": round2((rdata["high_discount_orders"] / eo) * 100.0) if eo else 0.0,
            "union_high_risk_orders": rdata["union_high_risk_orders"],
            "union_high_risk_share_pct": round2((rdata["union_high_risk_orders"] / eo) * 100.0) if eo else 0.0,
        })

    promo_attribution_and_alerts = {
        "total_merchant_promo_abs": total_promo_from_items,
        "category_breakdown": category_breakdown,
        "raw_activity_breakdown": raw_activity_breakdown,
        "unmapped_activities": unmapped_activities,
        "stacking_distribution": stacking_distribution,
        "top_promo_combinations": top_promo_combinations,
        "high_risk_summary": {
            "thresholds": {
                "max_allowed_promo_stack": max_stack_thr,
                "high_discount_rate": high_discount_thr,
            },
            "effective_order_count": eff_order_total,
            "over_stack_order_count": over_stack_cnt,
            "over_stack_order_share": safe_div(over_stack_cnt, eff_order_total, digits=4, default=0.0),
            "over_stack_order_share_pct": round2((over_stack_cnt / eff_order_total) * 100.0) if eff_order_total else 0.0,
            "high_discount_order_count": high_disc_cnt,
            "high_discount_order_share": safe_div(high_disc_cnt, eff_order_total, digits=4, default=0.0),
            "high_discount_order_share_pct": round2((high_disc_cnt / eff_order_total) * 100.0) if eff_order_total else 0.0,
            "union_high_risk_order_count": union_risk_cnt,
            "union_high_risk_order_share": safe_div(union_risk_cnt, eff_order_total, digits=4, default=0.0),
            "union_high_risk_order_share_pct": round2((union_risk_cnt / eff_order_total) * 100.0) if eff_order_total else 0.0,
            "peak_discount_rate": peak_order["discount_rate"] if peak_order else 0.0,
            "peak_discount_rate_pct": round2(peak_order["discount_rate"] * 100.0) if peak_order else 0.0,
            "peak_discount_order_id": peak_order["order_id"] if peak_order else "",
            "peak_discount_room_type": peak_order["room_type"] if peak_order else "",
            "peak_discount_activities": peak_order["promo_activities"] if peak_order else [],
            "by_room_type_risk": by_room_type_risk,
        },
        "high_risk_orders": high_risk_orders_list,
    }

    # =========================================================================
    # 核算模块 4：跨周连住/复购客户监测
    # =========================================================================
    guest_eff_orders = defaultdict(list)
    guest_full_refund_cnt = Counter()
    for o in enriched_orders:
        gid = o["guest_id"]
        if o["is_full_refund"]:
            guest_full_refund_cnt[gid] += 1
        else:
            guest_eff_orders[gid].append(o)

    qualified_guests = []
    for gid, g_orders in guest_eff_orders.items():
        g_orders.sort(key=lambda x: (x["check_in"], x["check_out"], x["order_id"]))
        eff_cnt = len(g_orders)
        eff_nights = round2(sum(x["effective_nights"] for x in g_orders))
        if eff_cnt < repeat_min_orders and eff_nights < repeat_min_nights:
            continue

        periods = sorted(set(x["period"] for x in g_orders))
        is_cross_week = len(periods) > 1
        pairs_cnt, chains, has_same_day_multi = detect_consecutive_stays(g_orders)
        has_consecutive = pairs_cnt > 0

        tot_base = round2(sum(x["effective_base_price"] for x in g_orders))
        tot_settled = round2(sum(x["settled_amount"] for x in g_orders))
        tot_promo = round2(sum(x["merchant_promo_abs"] for x in g_orders))
        avg_dr = safe_div(tot_promo, tot_base, digits=4, default=0.0)

        reasons = []
        if eff_cnt >= repeat_min_orders:
            reasons.append("有效下单{}次>={}次".format(eff_cnt, repeat_min_orders))
        if eff_nights >= repeat_min_nights:
            reasons.append("累计{}间夜>={}间夜".format(eff_nights, repeat_min_nights))
        if is_cross_week:
            reasons.append("跨{}周复购".format(len(periods)))
        if has_consecutive:
            reasons.append("连续拆单连住({}次衔接)".format(pairs_cnt))
        if has_same_day_multi:
            reasons.append("同日多间/多人同行")

        qualified_guests.append({
            "guest_id": gid,
            "is_multi_guest_booking": any(x["is_multi_guest"] for x in g_orders),
            "effective_order_count": eff_cnt,
            "full_refund_order_count": guest_full_refund_cnt.get(gid, 0),
            "effective_nights": eff_nights,
            "periods_covered": periods,
            "week_count": len(periods),
            "is_cross_week": is_cross_week,
            "total_effective_base": tot_base,
            "total_settled": tot_settled,
            "total_merchant_promo_abs": tot_promo,
            "avg_discount_rate": avg_dr,
            "avg_discount_rate_pct": round2(avg_dr * 100.0),
            "has_consecutive_split_stay": has_consecutive,
            "consecutive_split_pairs_count": pairs_cnt,
            "consecutive_chains": chains,
            "has_same_day_multi_room": has_same_day_multi,
            "room_types_used": sorted(set(x["room_type"] for x in g_orders)),
            "qualification_reasons": reasons,
            "stay_timeline": [
                {
                    "period": x["period"],
                    "order_id": x["order_id"],
                    "room_type": x["room_type"],
                    "check_in": x["check_in"],
                    "check_out": x["check_out"],
                    "effective_nights": x["effective_nights"],
                    "settled_amount": x["settled_amount"],
                    "merchant_promo_abs": x["merchant_promo_abs"],
                    "is_partial_refund": x["is_partial_refund"],
                }
                for x in g_orders
            ],
        })

    qualified_guests.sort(
        key=lambda g: (-g["total_merchant_promo_abs"], -g["effective_nights"], -g["effective_order_count"])
    )

    consec_guests = [g for g in qualified_guests if g["has_consecutive_split_stay"]]
    cross_week_guests = [g for g in qualified_guests if g["is_cross_week"]]

    repeat_and_consecutive_guests = {
        "thresholds": {
            "repeat_guest_min_orders": repeat_min_orders,
            "repeat_guest_min_nights": repeat_min_nights,
        },
        "summary": {
            "total_unique_effective_guests": len(guest_eff_orders),
            "qualified_repeat_guest_count": len(qualified_guests),
            "consecutive_split_guest_count": len(consec_guests),
            "cross_week_repeat_guest_count": len(cross_week_guests),
            "qualified_guests_total_orders": sum(g["effective_order_count"] for g in qualified_guests),
            "qualified_guests_total_nights": round2(sum(g["effective_nights"] for g in qualified_guests)),
            "qualified_guests_total_settled": round2(sum(g["total_settled"] for g in qualified_guests)),
            "qualified_guests_total_merchant_promo_abs": round2(
                sum(g["total_merchant_promo_abs"] for g in qualified_guests)
            ),
            "qualified_guests_share_of_total_promo_pct": round2(
                (sum(g["total_merchant_promo_abs"] for g in qualified_guests) / overall_stats["merchant_promo_abs"]) * 100.0
            ) if overall_stats["merchant_promo_abs"] > 0 else 0.0,
            "consecutive_split_guests_total_merchant_promo_abs": round2(
                sum(g["total_merchant_promo_abs"] for g in consec_guests)
            ),
            "full_refund_orders_excluded_from_repeat_count": sum(guest_full_refund_cnt.values()),
        },
        "guests": qualified_guests,
    }

    # =========================================================================
    # 汇总输出结构
    # =========================================================================
    periods_all = [pf["period"] for pf in parsed_files]
    first_start = periods_all[0].split("-")[0] if periods_all else ""
    last_end = periods_all[-1].split("-")[-1] if periods_all else ""
    coverage_str = "{}-{}".format(first_start, last_end) if first_start and last_end else ""

    layer1_all_passed = all(fc["layer1_summary_vs_detail_passed"] for fc in per_file_checks)
    layer2_all_passed = all(fc["layer2_detail_vs_promo_passed"] for fc in per_file_checks)
    has_high_warn = any(w["severity"] == "HIGH" for w in reconciliation_warnings)

    if has_high_warn or not layer1_all_passed or not layer2_all_passed:
        recon_status = "FAILED"
    elif any(w["severity"] == "MEDIUM" for w in reconciliation_warnings):
        recon_status = "PASSED_WITH_WARNINGS"
    else:
        recon_status = "PASSED"

    result = {
        "meta": {
            "store_name": config.get("meta", {}).get("store_name", ""),
            "config_version": config.get("meta", {}).get("config_version", ""),
            "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "input_path": os.path.abspath(input_path),
            "date_coverage": coverage_str,
            "files_count": len(parsed_files),
            "total_weeks_count": len(weekly_trends),
            "active_weeks_count": sum(1 for w in weekly_trends if not w["is_empty_week"]),
            "empty_weeks_count": sum(1 for w in weekly_trends if w["is_empty_week"]),
            "duplicate_order_ids_removed": duplicate_order_ids,
            "files_processed": [
                {"file": pf["file"], "period": pf["period"], "bill_id": pf["summary"]["bill_id"]}
                for pf in parsed_files
            ],
        },
        "reconciliation_warnings": reconciliation_warnings,
        "reconciliation_summary": {
            "status": recon_status,
            "tolerance_yuan": tol,
            "layer1_all_passed": layer1_all_passed,
            "layer2_all_passed": layer2_all_passed,
            "warning_counts_by_severity": dict(Counter(w["severity"] for w in reconciliation_warnings)),
            "exception_sheets_totals": {
                "adjust_records_count": sum(fc["exception_sheets"]["adjust_count"] for fc in per_file_checks),
                "adjust_amount_total": round2(sum(fc["exception_sheets"]["adjust_amount"] for fc in per_file_checks)),
                "charity_records_count": sum(fc["exception_sheets"]["charity_count"] for fc in per_file_checks),
                "charity_amount_total": round2(sum(fc["exception_sheets"]["charity_amount"] for fc in per_file_checks)),
                "prepaid_promo_records_count": sum(fc["exception_sheets"]["prepaid_promo_count"] for fc in per_file_checks),
                "prepaid_promo_amount_total": round2(sum(fc["exception_sheets"]["prepaid_promo_amount"] for fc in per_file_checks)),
                "refund_orders_count": sum(fc["exception_sheets"]["refund_order_count"] for fc in per_file_checks),
                "refund_amount_total": round2(sum(fc["exception_sheets"]["refund_amount"] for fc in per_file_checks)),
            },
            "per_file_checks": per_file_checks,
        },
        "overall_and_weekly_trends": {
            "overall": overall_stats,
            "weekly_trends": weekly_trends,
        },
        "room_type_and_cost_model": room_type_and_cost_model,
        "promo_attribution_and_alerts": promo_attribution_and_alerts,
        "repeat_and_consecutive_guests": repeat_and_consecutive_guests,
    }
    return result


# =============================================================================
# 6. CLI 入口（支持临时命令行覆盖成本/出租率参数，不改写原配置文件）
# =============================================================================

def load_config_with_overrides(args):
    config_path = args.config
    if not config_path:
        script_dir = os.path.dirname(os.path.abspath(__file__))
        config_path = os.path.normpath(os.path.join(script_dir, "..", "config", "cost_and_rules.json"))

    with open(config_path, "r", encoding="utf-8") as f:
        cfg = json.load(f)

    if args.occupancy_rate is not None:
        occ = float(args.occupancy_rate)
        if occ > 1.0:
            occ = occ / 100.0
        cfg["store_capacity"]["baseline_occupancy_rate"] = occ

    if args.total_rooms is not None:
        cfg["store_capacity"]["total_rooms"] = int(args.total_rooms)

    if args.extra_consumable_per_night is not None:
        cfg["monthly_operating_costs"]["per_night_extra_consumable_override"]["enabled"] = True
        cfg["monthly_operating_costs"]["per_night_extra_consumable_override"]["amount_per_night"] = float(
            args.extra_consumable_per_night
        )

    if args.cleaning_salary is not None:
        cfg["monthly_operating_costs"]["fixed_room_ops"]["cleaning_salary"]["amount"] = float(
            args.cleaning_salary
        )
    if args.utilities is not None:
        cfg["monthly_operating_costs"]["variable_and_semi_variable"]["utilities"]["amount"] = float(
            args.utilities
        )
    if args.linen is not None:
        cfg["monthly_operating_costs"]["variable_and_semi_variable"]["linen"]["amount"] = float(
            args.linen
        )
    if args.consumables is not None:
        cfg["monthly_operating_costs"]["variable_and_semi_variable"]["consumables"]["amount"] = float(
            args.consumables
        )

    return cfg


def main():
    parser = argparse.ArgumentParser(
        description="美团酒店结算对账单自动化清洗、三层勾稽、促销漏损与房务余量核算脚本"
    )
    parser.add_argument("--input", required=True, help="单个 .xlsx 文件路径或包含多个账单的文件夹路径")
    parser.add_argument("--config", default="", help="参数配置文件路径 (cost_and_rules.json)")
    parser.add_argument("--output", required=True, help="输出分析结果 JSON 文件路径")
    parser.add_argument("--tolerance", type=float, default=0.02, help="账实勾稽允许误差（默认 0.02 元）")
    # 可选临时参数覆盖（不修改配置文件原文件）
    parser.add_argument("--occupancy-rate", type=float, default=None, help="临时覆盖基准出租率（如 0.65 或 65）")
    parser.add_argument("--total-rooms", type=int, default=None, help="临时覆盖门店总房间数")
    parser.add_argument("--extra-consumable-per-night", type=float, default=None, help="临时启用并覆盖单夜额外耗材（元/间夜）")
    parser.add_argument("--cleaning-salary", type=float, default=None, help="临时覆盖月保洁工资")
    parser.add_argument("--utilities", type=float, default=None, help="临时覆盖月水电费")
    parser.add_argument("--linen", type=float, default=None, help="临时覆盖月布草费")
    parser.add_argument("--consumables", type=float, default=None, help="临时覆盖月易耗品费")

    args = parser.parse_args()
    cfg = load_config_with_overrides(args)
    result = run_audit(args.input, cfg, tol=args.tolerance)

    out_dir = os.path.dirname(os.path.abspath(args.output))
    if out_dir and not os.path.exists(out_dir):
        os.makedirs(out_dir, exist_ok=True)

    with open(args.output, "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=2)

    # 控制台打印简明摘要
    ov = result["overall_and_weekly_trends"]["overall"]
    rs = result["reconciliation_summary"]
    print("Audit completed successfully.")
    print("  Coverage        : {} ({} files, {} active weeks)".format(
        result["meta"]["date_coverage"],
        result["meta"]["total_weeks_count"],
        result["meta"]["active_weeks_count"],
    ))
    print("  Reconciliation  : {} (Layer1={}, Layer2={}, Warnings={})".format(
        rs["status"], rs["layer1_all_passed"], rs["layer2_all_passed"], len(result["reconciliation_warnings"])
    ))
    print("  Orders / Nights : raw={} / eff={} | raw_nights={} / eff_nights={}".format(
        ov["raw_order_count"], ov["effective_order_count"], ov["raw_nights"], ov["effective_nights"]
    ))
    print("  Financials (CNY): gross_base={:.2f}, refund={:.2f}, eff_base={:.2f}, promo={:.2f} ({:.2f}%), settled={:.2f}".format(
        ov["gross_base_price"],
        ov["refund_amount"],
        ov["effective_base_price"],
        ov["merchant_promo_amount"],
        ov["discount_rate_pct"],
        ov["settled_amount"],
    ))
    print("  Output written  : {}".format(os.path.abspath(args.output)))


if __name__ == "__main__":
    main()
