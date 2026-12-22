#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
美团酒店经营诊断看板单文件 HTML 渲染脚本 (render_dashboard.py)

设计原则：
1. 纯 Python 3.7+ 标准库实现，零第三方依赖。
2. 确定性数据（audit_result.json）与定性诊断（insights.json）完全解耦输入。
3. 安全 JSON 注入（转义 </script>、<!-- 及 JS 行分隔符），输出可离线/浏览器直接打开的单文件 HTML。
"""

import argparse
import html
import json
import os
import sys


REQUIRED_INSIGHTS_FIELDS = (
    "executive_summary",
    "key_findings",
    "action_plan",
    "private_domain_script",
)

REQUIRED_ACTION_FIELDS = (
    "priority",
    "tag",
    "title",
    "detail",
    "expected_impact",
)


def safe_json_for_script(obj):
    """
    将 Python 对象序列化为可安全嵌入 HTML <script> 标签的 JSON 字符串，
    防止 </script> 闭合注入、HTML 注释截断及 JS 行分隔符语法异常。
    """
    raw = json.dumps(obj, ensure_ascii=False, separators=(",", ":"))
    return (
        raw.replace("</", "<\\/")
        .replace("<!--", "<\\!--")
        .replace("\u2028", "\\u2028")
        .replace("\u2029", "\\u2029")
    )


def validate_insights(insights):
    """校验 insights.json Schema 完整性。"""
    if not isinstance(insights, dict):
        raise ValueError("insights.json 根节点必须为 JSON Object")

    missing = [k for k in REQUIRED_INSIGHTS_FIELDS if k not in insights]
    if missing:
        raise ValueError("insights.json 缺少必填字段: {}".format(", ".join(missing)))

    if not isinstance(insights["executive_summary"], str) or not insights["executive_summary"].strip():
        raise ValueError("insights.executive_summary 必须为非空字符串")

    if not isinstance(insights["key_findings"], list) or len(insights["key_findings"]) == 0:
        raise ValueError("insights.key_findings 必须为非空数组（建议 3 条核心发现）")

    if not isinstance(insights["action_plan"], list) or len(insights["action_plan"]) == 0:
        raise ValueError("insights.action_plan 必须为非空数组")

    for idx, act in enumerate(insights["action_plan"]):
        if not isinstance(act, dict):
            raise ValueError("insights.action_plan[{}] 必须为对象".format(idx))
        act_missing = [k for k in REQUIRED_ACTION_FIELDS if k not in act]
        if act_missing:
            raise ValueError(
                "insights.action_plan[{}] 缺少必填字段: {}".format(idx, ", ".join(act_missing))
            )

    if not isinstance(insights["private_domain_script"], str) or not insights["private_domain_script"].strip():
        raise ValueError("insights.private_domain_script 必须为非空字符串")


def validate_audit(audit):
    """基础校验 audit_result.json 核心节点。"""
    if not isinstance(audit, dict):
        raise ValueError("audit_result.json 根节点必须为 JSON Object")
    required_nodes = (
        "meta",
        "reconciliation_warnings",
        "reconciliation_summary",
        "overall_and_weekly_trends",
        "room_type_and_cost_model",
        "promo_attribution_and_alerts",
        "repeat_and_consecutive_guests",
    )
    missing = [k for k in required_nodes if k not in audit]
    if missing:
        raise ValueError("audit_result.json 缺少核心节点: {}".format(", ".join(missing)))


def render_dashboard(audit_path, insights_path, output_path, template_path=None):
    if not template_path:
        script_dir = os.path.dirname(os.path.abspath(__file__))
        template_path = os.path.normpath(
            os.path.join(script_dir, "..", "templates", "dashboard_template.html")
        )

    with open(audit_path, "r", encoding="utf-8") as f:
        audit_data = json.load(f)
    with open(insights_path, "r", encoding="utf-8") as f:
        insights_data = json.load(f)
    with open(template_path, "r", encoding="utf-8") as f:
        template_html = f.read()

    validate_audit(audit_data)
    validate_insights(insights_data)

    store_name = audit_data.get("meta", {}).get("store_name", "美团渠道经营诊断")
    coverage = audit_data.get("meta", {}).get("date_coverage", "")
    page_title = "{} · 经营诊断看板 ({})".format(store_name, coverage) if coverage else "{} · 经营诊断看板".format(store_name)

    rendered = template_html.replace("__PAGE_TITLE__", html.escape(page_title, quote=True))
    rendered = rendered.replace("__AUDIT_DATA_JSON__", safe_json_for_script(audit_data))
    rendered = rendered.replace("__INSIGHTS_DATA_JSON__", safe_json_for_script(insights_data))

    out_dir = os.path.dirname(os.path.abspath(output_path))
    if out_dir and not os.path.exists(out_dir):
        os.makedirs(out_dir, exist_ok=True)

    with open(output_path, "w", encoding="utf-8") as f:
        f.write(rendered)

    return os.path.abspath(output_path)


def main():
    parser = argparse.ArgumentParser(
        description="将确定性审计结果 (audit_result.json) 与诊断结论 (insights.json) 渲染为单文件交互式 HTML 看板"
    )
    parser.add_argument("--audit", required=True, help="analyze_meituan.py 输出的 audit_result.json 路径")
    parser.add_argument("--insights", required=True, help="结构化业务诊断 insights.json 路径")
    parser.add_argument("--output", required=True, help="输出单文件 HTML 看板路径")
    parser.add_argument("--template", default="", help="可选自定义 HTML 模板路径（默认使用 templates/dashboard_template.html）")

    args = parser.parse_args()
    out_abs = render_dashboard(
        audit_path=args.audit,
        insights_path=args.insights,
        output_path=args.output,
        template_path=args.template or None,
    )
    print("Dashboard rendered successfully:")
    print("  Output HTML : {}".format(out_abs))
    print("  File Size   : {:.1f} KB".format(os.path.getsize(out_abs) / 1024.0))


if __name__ == "__main__":
    main()
