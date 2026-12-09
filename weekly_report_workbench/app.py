from datetime import date, timedelta
from copy import deepcopy
from pathlib import Path
from io import BytesIO
from html import escape
from hashlib import sha256
import json
import subprocess
from tempfile import TemporaryDirectory
from urllib.parse import urlsplit

import requests

import streamlit as st
import pandas as pd

from report_engine import read_uploads
from app_report_engine import generate_app_report, read_app_uploads, appsflyer_natural_metrics
from total_report_engine import generate_total_report
from ugc_report_engine import generate_ugc_report
from brief_report_engine import generate_monday_friday_brief
from v3_report_engine import generate_v3_reports
from google_ads_api import fetch_google_costs, fetch_google_campaign_performance, google_ads_configured
from bing_ads_api import fetch_bing_costs, bing_ads_configured
from target_store import (
    ALL_CHANNEL_TARGET_METRICS,
    ALL_CHANNEL_TARGET_ROWS,
    SEM_TARGET_METRICS,
    SEM_TARGET_ROWS,
    NATURAL_TARGET_METRICS,
    NATURAL_TARGET_ROWS,
    load_targets,
    save_targets,
)
from rule_store import load_rules, save_rules, validate_rules
from workspace_cache import initialize_workspace, save_workspace


def send_brief_to_dingtalk(filename, content):
    try:
        config = st.secrets["dingtalk_brief"]
        folder = config["folder_url"]
        webhook = config["webhook_url"]
        keyword = config["keyword"]
        cli = config.get("cli_path", "dws")
    except (KeyError, FileNotFoundError):
        st.error("请先在工作台 Secrets 配置钉钉文件夹、流程 Webhook 和触发关键词。")
        return

    endpoint = urlsplit(webhook)
    if endpoint.scheme != "https" or not endpoint.hostname or not keyword.strip():
        st.error("请检查钉钉 Webhook 地址和触发关键词。")
        return

    report_key = sha256(content).hexdigest()
    deliveries = st.session_state.setdefault("dingtalk_brief_deliveries", {})
    delivery = deliveries.setdefault(report_key, {})
    if delivery.get("accepted"):
        st.info("这份简报的钉钉发送流程已提交。")
        return

    if "url" not in delivery:
        try:
            with TemporaryDirectory() as temp_dir:
                Path(temp_dir, filename).write_bytes(content)
                result = subprocess.run(
                    [cli, "sheet", "import", "create", "--file", filename,
                     "--folder-token", folder, "--format", "json"],
                    cwd=temp_dir, capture_output=True, text=True, check=True, timeout=120,
                )
            imported = json.loads(result.stdout)
            document_url = imported.get("documentUrl", "")
            document = urlsplit(document_url)
            if (not imported.get("success") or document.scheme != "https"
                    or document.hostname != "alidocs.dingtalk.com"):
                raise ValueError("钉钉未返回在线表格链接")
        except FileNotFoundError:
            st.error("工作台服务器未安装钉钉 Workspace CLI，或 cli_path 配置不正确。")
            return
        except (subprocess.SubprocessError, OSError, ValueError):
            st.error("导入钉钉在线表格失败。请检查服务器上的 CLI 授权和目标文件夹权限。")
            return
        delivery["url"] = document_url

    st.link_button("打开钉钉在线表格", delivery["url"])
    try:
        response = requests.post(
            webhook,
            json={"keyword": keyword, "report_name": filename, "report_url": delivery["url"]},
            timeout=15, allow_redirects=False,
        )
        if not response.ok or response.is_redirect:
            st.error("在线表格已创建，钉钉流程未接受请求。请核对 Webhook 后重试。")
            return
        result = response.json()
        if (not isinstance(result, dict) or result.get("success") is False
                or result.get("errcode", 0) not in (0, "0")):
            st.error("在线表格已创建。请在钉钉流程的执行记录中核对发送结果。")
            return
    except (requests.RequestException, ValueError):
        st.warning("在线表格已创建，群消息状态未确认。请先查看钉钉执行记录。")
        return

    delivery["accepted"] = True
    st.success("钉钉流程已收到请求。群消息结果可在流程执行记录中查看。")


st.set_page_config(page_title="数据自动化", page_icon="A", layout="wide", initial_sidebar_state="expanded")

# 报告结构升级时清理当前浏览器会话里旧版本生成的结果。
# 否则Streamlit热更新后，页面可能继续显示更新前缓存的4份报告。
REPORT_SCHEMA_VERSION = "2026-11-20-app-meta-retired-v20"
if st.session_state.get("report_schema_version") != REPORT_SCHEMA_VERSION:
    st.session_state.pop("reports", None)
    st.session_state.pop("warnings", None)
    st.session_state.pop("app_report", None)
    st.session_state.pop("app_report_warnings", None)
    st.session_state.pop("web_total_summary", None)
    st.session_state.pop("app_total_summary", None)
    st.session_state.pop("total_report", None)
    st.session_state.pop("ugc_report", None)
    st.session_state.pop("brief_report", None)
    st.session_state.pop("brief_report_warnings", None)
    st.session_state["report_schema_version"] = REPORT_SCHEMA_VERSION


def refresh_total_report():
    """两端报告周期一致时，刷新APP&WEB总数据输出。"""
    web_summary = st.session_state.get("web_total_summary")
    app_summary = st.session_state.get("app_total_summary")
    web_period = st.session_state.get("web_report_period")
    app_period = st.session_state.get("app_report_period")
    if not web_summary or not app_summary or not web_period or web_period != app_period:
        st.session_state.pop("total_report", None)
        return False
    fixed_costs = (
        st.session_state.get("model_fixed_costs")
        or st.session_state.get("app_fixed_costs")
        or {}
    )
    st.session_state["total_report"] = generate_total_report(
        web_summary, app_summary, fixed_costs, web_period[0], web_period[1]
    )
    return True


def invalidate_app_outputs():
    st.session_state.pop("app_report", None)
    st.session_state.pop("app_total_summary", None)
    st.session_state.pop("app_report_period", None)
    st.session_state.pop("total_report", None)


def invalidate_web_outputs():
    st.session_state.pop("reports", None)
    st.session_state.pop("web_total_summary", None)
    st.session_state.pop("web_report_period", None)
    st.session_state.pop("total_report", None)
    st.session_state.pop("ugc_report", None)
admin_mode = str(st.query_params.get("admin", "")) == "1"
active_port = str(st.query_params.get("port", "data")).lower()
if active_port not in {"data", "brief", "web", "app", "ugc"}:
    active_port = "data"
workspace_id = initialize_workspace(st.query_params, st.session_state)


def persist_workspace():
    save_workspace(workspace_id, st.session_state)


def google_api_date_window(report_start: date, report_end: date) -> tuple[date, date]:
    """覆盖本周、上周和报告结束日所在月份MTD。"""
    month_start = report_end.replace(day=1)
    return min(report_start - timedelta(days=7), month_start), report_end


# 刷新页面后如果24小时工作区已恢复两端汇总，立即重建APP&WEB总表。
if st.session_state.get("web_total_summary") and st.session_state.get("app_total_summary"):
    refresh_total_report()

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Noto+Serif+SC:wght@700;900&family=Inter:wght@400;500;600;700&display=swap');
*{box-sizing:border-box}:root{--paper:#f6f5f0;--surface:#fff;--ink:#111;--lime:#e3f85a;--muted:#6b7280;--line:#111;--soft:#ecebe5;--success:#dff8a8}
html{scroll-behavior:smooth}.stApp{background:var(--paper);color:var(--ink);font-family:'Inter','PingFang SC',sans-serif}.block-container{max-width:1480px;padding:34px 42px 80px;min-height:100vh;background:var(--paper)}
[data-testid="stHeader"]{background:transparent}[data-testid="stToolbar"]{right:1rem}[data-testid="stSidebar"]{width:320px!important;min-width:320px!important;background:var(--paper);border-right:1px solid #1112}[data-testid="stSidebar"]>div:first-child{width:320px!important;padding:48px 30px}[data-testid="stSidebarCollapseButton"],[data-testid="collapsedControl"]{display:none}
.brand-mark{width:46px;height:46px;border-radius:14px;background:#111;color:var(--lime);display:grid;place-items:center;font-family:'Noto Serif SC',serif;font-size:21px;font-weight:900;margin:0 auto 10px;box-shadow:3px 3px 0 var(--lime);transform:translate(-1px,-1px)}.brand-caption{text-align:center;font-size:7px;font-weight:800;letter-spacing:1.7px;color:#9ca3af;margin:0 0 25px}.nav-link{width:40px;height:40px;display:grid;place-items:center;margin:10px auto;border-radius:50%;border:1px solid transparent;color:#9ca3af;text-decoration:none!important;font-size:17px;transition:.18s}.nav-link:hover{color:#111;background:#e5e7eb}.nav-link.active{color:#111;background:var(--lime);border-color:#111;box-shadow:2px 2px 0 #111;transform:translate(-1px,-1px)}.port-label{font-size:8px;font-weight:800;letter-spacing:1.2px;text-align:center;color:#9ca3af;margin:13px 0 2px}.port-divider{width:34px;height:1px;background:#1112;margin:15px auto}.nav-space{height:205px}.nav-hint{font-size:9px;color:#9ca3af;text-align:center;line-height:1.35;margin:0 5px}
[data-testid="stSidebar"] .sidebar-section-title{font-family:'Noto Serif SC',serif;font-size:18px;font-weight:700;letter-spacing:1px;color:#a1a7b2;margin:0 10px 28px}
[data-testid="stSidebar"] .stButton{width:100%!important;margin:0 0 14px!important}
[data-testid="stSidebar"] .stButton>button{position:relative!important;justify-content:flex-start!important;width:100%!important;max-width:none!important;height:78px!important;min-height:78px!important;padding:0 30px!important;border:1px solid transparent!important;border-radius:18px!important;background:transparent!important;color:#747b87!important;font-size:21px!important;font-weight:800!important;box-shadow:none!important;letter-spacing:.2px!important}
[data-testid="stSidebar"] .stButton>button p{width:100%!important;text-align:left!important;font-size:21px!important;font-weight:800!important;white-space:nowrap!important}
[data-testid="stSidebar"] .stButton>button:hover{background:#ecece7!important;color:#111!important;transform:none!important;box-shadow:none!important}
.topbar{padding:4px 0 28px;border-bottom:1px solid #1112;margin-bottom:24px}.eyebrow{font-size:11px;color:#6b7280;letter-spacing:2.2px;text-transform:uppercase;margin-bottom:9px}.topbar h1{font-family:'Noto Serif SC',serif;font-size:38px;line-height:1.2;font-weight:900;letter-spacing:-1.5px;margin:0 0 10px;color:#111}.topbar p{font-size:13px;color:#6b7280;margin:0}.steps{display:flex;align-items:center;gap:0;margin-top:28px}.step{display:flex;align-items:center;gap:8px;font-size:12px;color:#9ca3af;white-space:nowrap}.step b{width:25px;height:25px;display:grid;place-items:center;border-radius:50%;border:1px solid #9ca3af;font-size:9px}.step.done{color:#6b7280}.step.on{color:#111;font-weight:700}.step.on b{background:var(--lime);border-color:#111;color:#111}.step-line{width:48px;height:1px;background:#1113;margin:0 14px}
.upload-head{display:flex;justify-content:space-between;align-items:flex-start;padding-bottom:13px;border-bottom:1px solid #1112;margin-bottom:18px}.upload-head h2{font-family:'Noto Serif SC',serif;font-size:21px;margin:0 0 5px;color:#111;font-weight:700}.upload-head h2:before{content:'01';font-family:'Inter',sans-serif;color:#9ca3af;font-size:12px;margin-right:10px}.upload-head p{margin:0;font-size:11px;color:#6b7280}.upload-count{font-size:10px;color:#111;padding:5px 8px;background:#f3f4f6;border:1px solid #d1d5db}
[data-testid="stVerticalBlockBorderWrapper"]{border:1px solid #111!important;border-radius:0!important;padding:22px!important;background:#fff!important;box-shadow:none!important;margin-bottom:20px}[data-testid="stFileUploader"]{background:#fff;border:1px solid #111;border-radius:0;padding:13px 14px 7px;min-height:135px;transition:.18s}[data-testid="stFileUploader"]:hover{background:#e3f85a12}[data-testid="stFileUploader"] label{color:#111;font-weight:700;font-size:12px}[data-testid="stFileUploaderDropzone"]{min-height:64px;border:0;background:transparent;border-radius:0;padding:8px 0}[data-testid="stFileUploaderDropzone"] button{color:#111!important;background:var(--lime)!important;border:1px solid #111!important;border-radius:50%!important;width:35px!important;height:35px!important;min-width:35px!important;padding:0!important;font-size:0!important;box-shadow:none!important}[data-testid="stFileUploaderDropzone"] button:after{content:'＋';font-size:20px;color:#111;position:absolute;inset:0;display:grid;place-items:center}[data-testid="stFileUploaderDropzone"] small{font-size:9px;color:#9ca3af}
.file-status{margin:-6px 0 14px;padding:7px 9px;font-size:9px;letter-spacing:.4px;color:#9ca3af;background:#f7f7f5;border:1px solid #1111}.file-status.ok{color:#111;background:var(--success);border-color:#111}.panel{background:#fff;border:1px solid #111;padding:18px;margin-bottom:18px;box-shadow:none}.panel-title{display:flex;justify-content:space-between;align-items:center;font-size:13px;font-weight:700;padding-bottom:10px;border-bottom:1px solid #1112;margin-bottom:14px}.panel-title span{font-size:9px;font-weight:500;color:#9ca3af}.mini-metrics{display:flex;align-items:end;gap:12px;margin-bottom:14px}.mini-metric{border:0;background:transparent;padding:0}.mini-metric:first-child strong{font-family:'Noto Serif SC',serif;font-size:34px;font-weight:900}.mini-metric strong{display:block;font-size:15px}.mini-metric small{color:#9ca3af;font-size:9px}.progress-track{height:8px;background:#e5e7eb;overflow:hidden}.progress-track i{display:block;height:100%;background:var(--lime);border-right:1px solid #111}.task{display:flex;justify-content:space-between;padding:8px 0;border-bottom:1px solid #1111;font-size:10px}.task:last-child{border:0}.task span{color:#9ca3af}.task .done{color:#111;background:var(--lime);border:1px solid #111;padding:1px 5px}
.cost-card-head{display:flex;align-items:center;justify-content:space-between;margin:0 0 17px}.cost-card-head h3{font-family:'Noto Serif SC','Songti SC','SimSun',serif;font-size:21px;font-weight:700;margin:0;color:#111;letter-spacing:0}.api-badge{display:inline-flex;align-items:center;gap:6px;border:1px solid #9cde69;border-radius:999px;padding:4px 11px;color:#4f9d24;background:#f8fff2;font-size:11px;font-weight:700}.api-badge:before{content:'';width:7px;height:7px;border-radius:50%;background:#64c832}.api-badge.off{border-color:#d1d5db;color:#8b9199;background:#fafafa}.api-badge.off:before{background:#a8adb5}.api-identity{display:flex;gap:13px;align-items:center;padding:11px 13px;margin-bottom:13px;border:1px solid #e5e7eb;border-radius:6px;background:#fafafa;font-size:12px;color:#303238}.api-identity span{color:#909399}.api-read-status{display:flex;align-items:center;gap:7px;margin:13px 2px 0;color:#8a8f96;font-size:11px;font-weight:600}.api-read-status:before{content:'✓';display:grid;place-items:center;width:13px;height:13px;border-radius:50%;background:#67c83b;color:#fff;font-size:9px}.st-key-web_google_cost_card,.st-key-web_bing_cost_card{border:1px solid #d9dce1!important;border-radius:8px!important;padding:24px!important;background:#fff!important}.st-key-web_google_cost_card [data-testid="stRadio"],.st-key-web_bing_cost_card [data-testid="stRadio"]{background:#f0f1f3;border-radius:7px;padding:4px;margin-bottom:4px}.st-key-web_google_cost_card [data-testid="stRadio"]>div,.st-key-web_bing_cost_card [data-testid="stRadio"]>div{display:grid!important;grid-template-columns:1fr 1fr;gap:3px}.st-key-web_google_cost_card [data-testid="stRadio"] label,.st-key-web_bing_cost_card [data-testid="stRadio"] label{justify-content:center;padding:10px 12px;border-radius:6px;margin:0!important;color:#666;font-weight:600}.st-key-web_google_cost_card [data-testid="stRadio"] label:has(input:checked),.st-key-web_bing_cost_card [data-testid="stRadio"] label:has(input:checked){background:#fff;color:#222;box-shadow:0 1px 4px #0001}.st-key-web_google_cost_card [data-testid="stRadio"] [data-testid="stMarkdownContainer"],.st-key-web_bing_cost_card [data-testid="stRadio"] [data-testid="stMarkdownContainer"]{font-size:12px}.st-key-web_google_cost_card [data-testid="stRadio"] [data-baseweb="radio"],.st-key-web_bing_cost_card [data-testid="stRadio"] [data-baseweb="radio"]{display:none}
.st-key-app_google_cost_card{border:1px solid #d9dce1!important;border-radius:8px!important;padding:24px!important;background:#fff!important;box-shadow:none!important}.st-key-app_google_cost_card [data-testid="stRadio"]{background:#f0f1f3;border-radius:7px;padding:4px;margin-bottom:4px}.st-key-app_google_cost_card [data-testid="stRadio"]>div{display:grid!important;grid-template-columns:1fr 1fr;gap:3px}.st-key-app_google_cost_card [data-testid="stRadio"] label{justify-content:center;padding:10px 12px;border-radius:6px;margin:0!important;color:#666;font-weight:600}.st-key-app_google_cost_card [data-testid="stRadio"] label:has(input:checked){background:#fff;color:#222;box-shadow:0 1px 4px #0001}.st-key-app_google_cost_card [data-testid="stRadio"] [data-testid="stMarkdownContainer"]{font-size:12px}.st-key-app_google_cost_card [data-testid="stRadio"] [data-baseweb="radio"]{display:none}
.timeline{border-left:1px solid #d1d5db;margin:5px 0 0 7px;padding-left:16px}.event{position:relative;margin:0 0 17px}.event:last-child{margin-bottom:0}.event:before{content:'';position:absolute;left:-21px;top:4px;width:8px;height:8px;border-radius:50%;background:#fff;border:1px solid #9ca3af}.event:first-child:before{background:var(--lime);border-color:#111}.event b{font-size:10px;display:block;margin-bottom:3px}.event span{font-size:9px;color:#9ca3af}
[data-testid="stExpander"]{border:1px solid #111!important;border-radius:0!important;background:#fff;box-shadow:none}[data-testid="stExpander"] summary{font-family:'Noto Serif SC',serif;font-weight:700}.stNumberInput input,.stDateInput input{border-radius:0!important;background:#fafafa!important}.stButton>button,.stDownloadButton>button{border-radius:0;min-height:43px;font-size:11px;font-weight:700;border:1px solid #111}.stButton>button[kind="primary"],.stDownloadButton>button[kind="primary"]{background:var(--lime);color:#111;border-color:#111;box-shadow:3px 3px 0 #111}.stButton>button[kind="primary"]:hover,.stDownloadButton>button[kind="primary"]:hover{transform:translate(-1px,-1px);box-shadow:4px 4px 0 #111}.stButton>button[kind="primary"]:disabled{background:#e5e7eb;border-color:#c7c7c7;color:#9ca3af;box-shadow:none}
.download-card{background:#fff;border:1px solid #111;padding:14px;margin:5px 0 8px}.download-card b{font-family:'Noto Serif SC',serif;font-size:12px}.download-card span{color:#9ca3af;font-size:9px}.section-label{font-family:'Noto Serif SC',serif;font-size:18px;font-weight:700;margin:28px 0 5px}.section-note{color:#6b7280;font-size:10px;margin-bottom:12px}.fixed-footer{height:52px;margin-top:28px;border-top:1px solid #1112;display:flex;align-items:center;justify-content:space-between}.fixed-footer span,.fixed-footer b{font-size:9px;color:#6b7280}footer{visibility:hidden}
@media(max-width:900px){[data-testid="stSidebar"]{display:none}.block-container{padding:20px 15px 55px}.topbar h1{font-size:30px}.step-line{width:13px;margin:0 6px}.steps{overflow-x:auto}[data-testid="stVerticalBlockBorderWrapper"]{padding:14px!important}}

/* 可读性修正版：收紧超宽屏、放大文字、修复上传按钮重叠 */
html{font-size:17px}
.block-container{max-width:1280px!important;padding:42px 42px 90px!important;margin:0 auto!important}
[data-testid="stSidebar"]{width:320px!important;min-width:320px!important}
[data-testid="stSidebar"]>div:first-child{width:320px!important;padding:48px 30px!important}
.brand-mark{width:44px;height:44px;font-size:19px;margin-bottom:42px}
.nav-link{width:44px;height:44px;font-size:20px;margin:16px auto}
.nav-space{height:270px}.nav-hint{font-size:10px;color:#71717a;line-height:1.45}
.topbar{padding-bottom:32px;margin-bottom:28px}.eyebrow{font-size:13px;margin-bottom:12px}
.topbar h1{font-size:46px;margin-bottom:14px}.topbar p{font-size:15px}
.steps{margin-top:32px}.step{font-size:14px;gap:9px}.step b{width:29px;height:29px;font-size:11px}.step-line{width:52px;margin:0 15px}
.upload-head{padding-bottom:16px;margin-bottom:20px}.upload-head h2{font-size:25px}.upload-head h2:before{font-size:14px}.upload-head p{font-size:13px}.upload-count{font-size:12px;padding:7px 10px}
[data-testid="stVerticalBlockBorderWrapper"]{padding:24px!important;margin-bottom:22px!important}
[data-testid="stFileUploader"]{padding:16px 16px 10px!important;min-height:150px!important}
[data-testid="stFileUploader"] label{font-size:15px!important;line-height:1.45!important}
[data-testid="stFileUploaderDropzone"]{min-height:74px!important;padding:14px 0!important;display:flex!important;align-items:center!important;justify-content:flex-end!important}
[data-testid="stFileUploaderDropzoneInstructions"]{display:none!important}
[data-testid="stFileUploaderDropzone"] svg{display:none!important}
[data-testid="stFileUploaderDropzone"] small{display:none!important}
[data-testid="stFileUploaderDropzone"] button{color:transparent!important;background:var(--lime)!important;border:1px solid #111!important;border-radius:0!important;width:118px!important;min-width:118px!important;height:42px!important;padding:0!important;font-size:0!important;box-shadow:2px 2px 0 #111!important;position:relative!important}
[data-testid="stFileUploaderDropzone"] button:after{content:'上传文件'!important;font-size:14px!important;font-weight:700!important;color:#111!important;position:absolute!important;inset:0!important;display:grid!important;place-items:center!important}
.file-status{padding:9px 11px;font-size:11px;margin-bottom:16px}
.panel{padding:21px;margin-bottom:20px}.panel-title{font-size:16px;padding-bottom:12px;margin-bottom:16px}.panel-title span{font-size:11px;color:#71717a}
.mini-metrics{gap:16px;margin-bottom:16px}.mini-metric:first-child strong{font-size:40px}.mini-metric strong{font-size:18px}.mini-metric small{font-size:11px;color:#71717a}
.task{padding:10px 0;font-size:12px}.task .done{padding:2px 6px}.event b{font-size:13px}.event span{font-size:11px;color:#71717a}
.section-label{font-size:23px;margin-top:32px}.section-note{font-size:12px;margin-bottom:14px}
.download-card{padding:16px}.download-card b{font-size:15px}.download-card span{font-size:11px}
.fixed-footer span,.fixed-footer b{font-size:11px}
.stButton>button,.stDownloadButton>button{font-size:13px;min-height:45px}
@media(min-width:1600px){.block-container{max-width:1340px!important}.topbar h1{font-size:50px}}
@media(max-width:900px){html{font-size:16px}.block-container{padding:22px 16px 60px!important}.topbar h1{font-size:34px}.topbar p{font-size:13px}.step{font-size:12px}.step-line{width:14px;margin:0 6px}[data-testid="stVerticalBlockBorderWrapper"]{padding:15px!important}[data-testid="stFileUploader"]{min-height:132px!important}.panel{padding:16px}}

/* 上传卡片：整卡展示信息，右侧圆形加号触发文件选择 */
[data-testid="stFileUploader"]{position:relative!important;min-height:210px!important;padding:32px 34px!important;overflow:visible!important}
[data-testid="stFileUploader"] label{max-width:72%!important;margin:0!important;padding:0!important}
[data-testid="stFileUploader"] label p{font-size:16px!important;line-height:1.65!important;color:#6b7280!important;font-weight:500!important;margin:0!important}
[data-testid="stFileUploader"] label strong{display:block!important;font-family:'Noto Serif SC',serif!important;font-size:23px!important;line-height:1.35!important;color:#111!important;font-weight:900!important;margin-bottom:7px!important}
[data-testid="stFileUploader"]:after{content:'XLSX, XLSM, CSV · MAX 1GB';position:absolute;left:34px;bottom:30px;color:#9ca3af;font-size:13px;font-weight:600;letter-spacing:.3px}
[data-testid="stFileUploaderDropzone"]{position:absolute!important;right:30px!important;top:31px!important;width:58px!important;height:58px!important;min-height:58px!important;padding:0!important;display:block!important;background:transparent!important;overflow:visible!important}
[data-testid="stFileUploaderDropzone"] button{display:block!important;position:absolute!important;inset:0!important;width:58px!important;min-width:58px!important;height:58px!important;border-radius:50%!important;background:#fff!important;border:1.5px solid #111!important;box-shadow:none!important;padding:0!important}
[data-testid="stFileUploaderDropzone"] button:after{content:'＋'!important;font-family:'Inter',sans-serif!important;font-size:34px!important;line-height:1!important;font-weight:400!important;color:#111!important;position:absolute!important;inset:0!important;display:grid!important;place-items:center!important}
[data-testid="stFileUploader"]:hover [data-testid="stFileUploaderDropzone"] button{background:var(--lime)!important}
/* 上传后的原生文件名/删除按钮会压到右侧加号；状态由下方绿色提示条统一展示 */
[data-testid="stFileUploader"] [data-testid="stFileUploaderFile"]{display:none!important}
[data-testid="stFileUploader"] [data-testid="stFileUploaderFileData"]{display:none!important}
[data-testid="stFileUploader"] [data-testid="stFileUploaderFileName"]{display:none!important}
[data-testid="stFileUploader"] [data-testid="stFileUploaderFileSize"]{display:none!important}
[data-testid="stFileUploader"] [data-testid*="FileUploaderFile"]{display:none!important}
[data-testid="stFileUploader"] [data-testid*="UploadedFile"]{display:none!important}
[data-testid="stFileUploader"] [data-testid*="DeleteBtn"]{display:none!important}
[data-testid="stFileUploader"] [role="list"]{display:none!important}
[data-testid="stFileUploader"] ul{display:none!important}
[data-testid="stFileUploaderDropzone"]{z-index:20!important}
[data-testid="stFileUploaderDropzone"] button{z-index:21!important}
.file-status:not(.ok){display:none!important}.file-status.ok{margin:-8px 0 16px!important;font-size:12px!important;line-height:1.45!important;overflow-wrap:anywhere!important}.file-status.ok span{display:block;margin-top:3px;color:#46501f;font-size:10px;font-weight:500}
.app-shell{background:#fff;border:1px solid #111;padding:34px;margin-top:8px}.app-shell h2{font-family:'Noto Serif SC',serif;font-size:28px;margin:0 0 8px}.app-shell>p{color:#6b7280;font-size:14px;margin:0 0 28px}.app-grid{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:18px}.app-card{min-height:150px;border:1px solid #111;padding:24px;position:relative;background:#fafafa}.app-card b{display:block;font-family:'Noto Serif SC',serif;font-size:20px;margin-bottom:10px}.app-card span{font-size:12px;color:#6b7280}.app-card i{position:absolute;right:18px;top:18px;font-style:normal;font-size:10px;border:1px solid #111;padding:4px 7px;background:var(--lime)}
@media(max-width:900px){[data-testid="stFileUploader"]{min-height:180px!important;padding:25px 22px!important}[data-testid="stFileUploader"] label strong{font-size:19px!important}[data-testid="stFileUploader"]:after{left:22px;bottom:24px;font-size:11px}[data-testid="stFileUploaderDropzone"]{right:20px!important;top:23px!important;width:50px!important;height:50px!important;min-height:50px!important}[data-testid="stFileUploaderDropzone"] button{width:50px!important;min-width:50px!important;height:50px!important}}

/* 2026-11 UI定稿：按Web/App原型统一尺寸，放在最后避免被旧规则覆盖 */
html{font-size:15px!important}
.stApp{background:#f6f5f0!important}
.block-container{max-width:1200px!important;padding:48px 32px 300px!important;margin:0 auto!important}
[data-testid="stSidebar"]{width:224px!important;min-width:224px!important;background:#f6f5f0!important}
[data-testid="stSidebar"]>div:first-child{width:224px!important;padding:40px 20px!important}
[data-testid="stSidebar"] .sidebar-section-title{font-family:'Inter','PingFang SC',sans-serif!important;font-size:11px!important;font-weight:800!important;letter-spacing:1.2px!important;color:#9ca3af!important;margin:0 8px 16px!important}
[data-testid="stSidebar"] .stButton{margin:0 0 12px!important}
[data-testid="stSidebar"] .stButton>button{height:52px!important;min-height:52px!important;padding:0 16px!important;border-radius:8px!important;font-size:15px!important;font-weight:700!important}
[data-testid="stSidebar"] .stButton>button p{font-size:15px!important;font-weight:700!important}
[data-testid="stSidebar"] .sidebar-nav-group{font-size:12px;font-weight:700;color:#9ca3af;margin:8px 8px 10px}
[data-testid="stSidebar"] .sidebar-nav-group.report{margin-top:24px}

.topbar{padding:0 0 24px!important;margin:0 0 26px!important}
.eyebrow{font-size:10px!important;letter-spacing:2px!important;margin-bottom:8px!important}
.topbar h1{font-size:36px!important;line-height:1.25!important;margin:0 0 8px!important;letter-spacing:-1px!important}
.topbar p{font-size:13px!important;margin:0!important}
.steps{margin-top:26px!important}.step{font-size:12px!important;gap:7px!important}.step b{width:22px!important;height:22px!important;font-size:9px!important}.step-line{width:34px!important;margin:0 10px!important}

[data-testid="stVerticalBlockBorderWrapper"]{padding:24px!important;margin-bottom:22px!important;border:1px solid #111!important;box-shadow:4px 4px 0 #111!important}
.upload-head{padding-bottom:15px!important;margin-bottom:20px!important}.upload-head h2{font-size:22px!important}.upload-head h2:before{font-size:13px!important}.upload-head p{font-size:11px!important}.upload-count{font-size:11px!important;padding:6px 9px!important}
[data-testid="stFileUploader"]{min-height:164px!important;padding:26px 28px!important}
[data-testid="stFileUploader"] label{max-width:72%!important}
[data-testid="stFileUploader"] label p{font-size:13px!important;line-height:1.5!important}
[data-testid="stFileUploader"] label strong{font-size:20px!important;line-height:1.35!important;margin-bottom:6px!important}
[data-testid="stFileUploader"]:after{left:28px!important;bottom:25px!important;font-size:10px!important;letter-spacing:1px!important}
[data-testid="stFileUploaderDropzone"]{right:25px!important;top:24px!important;width:44px!important;height:44px!important;min-height:44px!important}
[data-testid="stFileUploaderDropzone"] button{width:44px!important;min-width:44px!important;height:44px!important;border-width:1.5px!important}
[data-testid="stFileUploaderDropzone"] button:after{font-size:27px!important}
.file-status.ok{margin:-8px 0 14px!important;padding:7px 9px!important;font-size:10px!important}.file-status.ok span{font-size:9px!important}

.section-label{font-size:21px!important;margin:28px 0 4px!important}.section-note{font-size:11px!important;margin-bottom:14px!important}
[data-testid="stExpander"]{margin-bottom:12px!important}[data-testid="stExpander"] summary{font-family:'Inter','PingFang SC',sans-serif!important;font-size:13px!important;padding:14px 18px!important}
.panel{padding:20px!important;margin-bottom:22px!important;box-shadow:3px 3px 0 #111!important}.panel-title{font-size:14px!important}.panel-title span{font-size:10px!important}
.mini-metric:first-child strong{font-size:38px!important}.mini-metric strong{font-size:16px!important}.mini-metric small{font-size:10px!important}.task{font-size:11px!important}.event b{font-size:11px!important}.event span{font-size:10px!important}
.download-card{padding:16px!important}.download-card b{font-size:14px!important}.download-card span{font-size:10px!important}

/* 上传后的删除入口保留，但降级为轻量操作，避免破坏卡片网格 */
[class*="st-key-clear_"] .stButton>button{min-height:30px!important;height:30px!important;background:transparent!important;border:0!important;box-shadow:none!important;color:#6b7280!important;font-size:10px!important;padding:0 8px!important}
[class*="st-key-clear_"] .stButton>button:hover{color:#111!important;background:#ecebe5!important;transform:none!important;box-shadow:none!important}

/* 固定底部操作栏；使用真实占位元素扩展滚动区，避免遮住目标、生成和下载区域 */
.fixed-footer{position:fixed!important;left:224px!important;right:0!important;bottom:0!important;height:72px!important;margin:0!important;padding:0 max(32px,calc((100vw - 224px - 1200px)/2 + 32px))!important;background:rgba(246,245,240,.96)!important;backdrop-filter:blur(10px)!important;border-top:1px solid #1112!important;z-index:998!important;display:flex!important;align-items:center!important}
.fixed-footer span{font-size:11px!important;color:#6b7280!important}.fixed-footer b{display:none!important}
.fixed-footer a{color:#111!important;font-weight:700!important;text-decoration:underline!important;margin-left:12px!important}
.st-key-save_web_manual,.st-key-save_app_manual{position:fixed!important;right:max(32px,calc((100vw - 224px - 1200px)/2 + 32px))!important;bottom:15px!important;width:255px!important;z-index:1000!important}
.st-key-save_web_manual .stButton>button,.st-key-save_app_manual .stButton>button{height:42px!important;min-height:42px!important;background:#111!important;color:#e3f85a!important;border:1px solid #111!important;box-shadow:3px 3px 0 #777!important;font-size:13px!important}
.st-key-save_web_manual .stButton>button:before,.st-key-save_app_manual .stButton>button:before{content:'⇩';font-size:16px;margin-right:8px}
.inline-save-status{position:fixed;right:max(307px,calc((100vw - 224px - 1200px)/2 + 307px));bottom:15px;width:390px;height:42px;z-index:1000;display:flex;align-items:center;padding:0 14px;border:1px solid #badb88;background:#edf9e9;color:#245c47;font-size:12px;line-height:1.35}
.target-anchor{height:1px;scroll-margin-top:90px}
.page-bottom-spacer{display:block!important;width:100%!important;height:240px!important;min-height:240px!important;clear:both!important;pointer-events:none!important}
/* 右侧生成按钮随页面保持在固定栏上方，长表单下也能随时操作 */
.st-key-web_generate,.st-key-app_generate{position:sticky!important;bottom:88px!important;z-index:900!important;background:#f6f5f0!important;padding:8px 0 3px!important}

@media(max-width:900px){
  [data-testid="stSidebar"]{display:none!important}.block-container{max-width:100%!important;padding:24px 16px 240px!important}.topbar h1{font-size:31px!important}.steps{overflow-x:auto!important}
  [data-testid="stVerticalBlockBorderWrapper"]{padding:15px!important;box-shadow:3px 3px 0 #111!important}[data-testid="stFileUploader"]{min-height:150px!important;padding:22px!important}
  .fixed-footer{left:0!important;padding:0 16px!important}.fixed-footer span{display:none!important}.st-key-save_web_manual,.st-key-save_app_manual{right:16px!important;width:210px!important}.inline-save-status{display:none!important}.st-key-web_generate,.st-key-app_generate{bottom:84px!important}.page-bottom-spacer{height:210px!important;min-height:210px!important}
}
</style>
""", unsafe_allow_html=True)

if not admin_mode:
    st.markdown("<style>.st-key-admin_settings{display:none!important}</style>", unsafe_allow_html=True)

with st.sidebar:
    st.markdown(
        '<div class="sidebar-nav-group">数据准备</div>',
        unsafe_allow_html=True,
    )
    if st.button("📦  上传与数据连接", key="port_data", help="统一准备所有报表数据", use_container_width=True):
        st.query_params["port"] = "data"
        st.rerun()
    st.markdown('<div class="sidebar-nav-group report">报表生成</div>', unsafe_allow_html=True)
    if st.button("📈  周一/周五数据简报", key="port_brief", help="生成Web与App SEM对比简报", use_container_width=True):
        st.query_params["port"] = "brief"
        st.rerun()
    if st.button("📱  App 周报", key="port_app", help="进入App周报生成", use_container_width=True):
        st.query_params["port"] = "app"
        st.rerun()
    if st.button("🖥️  Web 周报", key="port_web", help="进入Web周报生成", use_container_width=True):
        st.query_params["port"] = "web"
        st.rerun()
    if st.button("📊  UGC 数据", key="port_ugc", help="使用Web订单和注册数据生成UGC监控表", use_container_width=True):
        st.query_params["port"] = "ugc"
        st.rerun()
    st.caption("上传文件和手动数据临时保存24小时；刷新后可恢复。")

active_button_key = {"data": "port_data", "brief": "port_brief", "web": "port_web", "app": "port_app", "ugc": "port_ugc"}[active_port]
st.markdown(
    f"<style>.st-key-{active_button_key} button{{background:#4655dc!important;"
    "color:#fff!important;border-color:#4655dc!important;box-shadow:none!important;"
    "transform:none!important}}</style>",
    unsafe_allow_html=True,
)

if active_port == "data":
    st.markdown(
        """<header class="topbar"><div class="eyebrow">Global Data Console</div>
        <h1>上传与数据连接</h1><p>原始文件和API数据只需准备一次，Web、App和UGC报表自动复用</p>
        <div class="steps"><div class="step on"><b>01</b>选择周期</div>
        <div class="step-line"></div><div class="step on"><b>02</b>准备数据</div>
        <div class="step-line"></div><div class="step"><b>03</b>进入报表页</div></div></header>""",
        unsafe_allow_html=True,
    )
    today = date.today()
    control_end_default = today - timedelta(days=1)
    control_start_default = control_end_default - timedelta(days=6)
    period_box = st.container(border=True, key="global_period_box")
    with period_box:
        st.markdown('<div class="section-label" style="margin-top:0!important">统一报告周期</div>', unsafe_allow_html=True)
        p1, p2 = st.columns(2)
        with p1:
            control_start = st.date_input(
                "开始日期", st.session_state.get("report_start", control_start_default), key="global_report_start"
            )
        with p2:
            control_end = st.date_input(
                "结束日期", st.session_state.get("report_end", control_end_default), key="global_report_end"
            )
        st.session_state["report_start"] = control_start
        st.session_state["report_end"] = control_end
        st.session_state["app_report_start"] = control_start
        st.session_state["app_report_end"] = control_end
        st.session_state["ugc_report_start"] = control_start
        st.session_state["ugc_report_end"] = control_end

    def clear_global_upload(shared_key, widget_key):
        """同时清除上传控件、共享文件、24小时缓存和依赖的旧报告。"""
        st.session_state.pop(shared_key, None)
        version_key = f"{widget_key}_upload_version"
        st.session_state[version_key] = st.session_state.get(version_key, 0) + 1
        invalidate_web_outputs()
        invalidate_app_outputs()
        st.session_state.pop("ugc_report", None)
        st.session_state.pop("brief_report", None)
        st.session_state.pop("brief_report_warnings", None)
        persist_workspace()

    def global_upload(label, description, shared_key, widget_key):
        # 清空后使用新的控件标识，避免浏览器将旧文件追加到下一次选择。
        version = st.session_state.get(f"{widget_key}_upload_version", 0)
        files = st.file_uploader(
            f"**{label}**  \n{description}", type=["xlsx", "xlsm", "csv"],
            accept_multiple_files=True, key=f"{widget_key}_upload_{version}",
        )
        if files:
            st.session_state[shared_key] = list(files)
            persist_workspace()
        else:
            files = st.session_state.get(shared_key, [])
        if files:
            names = "、".join(escape(item.name) for item in files)
            st.markdown(
                f'<div class="file-status ok">✓ 已上传 {len(files)} 个文件<span>{names}</span></div>',
                unsafe_allow_html=True,
            )
            st.button(
                "删除已上传文件",
                key=f"{widget_key}_delete",
                help=f"删除全部{label}并允许重新上传",
                on_click=clear_global_upload,
                args=(shared_key, widget_key),
                use_container_width=True,
            )
        return files

    st.markdown('<div class="section-label">共用数据</div><div class="section-note">Web与UGC共同使用，只需上传一次。</div>', unsafe_allow_html=True)
    common_box = st.container(border=True, key="global_common_box")
    with common_box:
        c1, c2 = st.columns(2)
        with c1:
            global_upload("注册数据", "用户注册与渠道来源", "shared_registration_files", "global_reg_files")
        with c2:
            global_upload("订单数据", "订单及收入相关数据", "shared_order_files", "global_order_files")

    def global_api_source(title, identity, ready, state_key, shared_key, widget_key):
        st.markdown(
            f'<div class="cost-card-head"><h3>{title}</h3>'
            f'<span class="api-badge{"" if ready else " off"}">{"API已连接" if ready else "API未连接"}</span></div>'
            f'<div class="api-identity"><span>{identity}</span><b>自动读取或手动备用</b></div>',
            unsafe_allow_html=True,
        )
        if ready:
            source = st.radio(
                f"{title}数据来源", ["API自动读取", "上传文件备用"],
                format_func=lambda value: "API 自动读取" if value == "API自动读取" else "手动上传文件",
                horizontal=True, key=state_key, label_visibility="collapsed",
            )
        else:
            source = "上传文件备用"
            st.session_state[state_key] = source
        use_api = ready and source == "API自动读取"
        files = st.session_state.get(shared_key, [])
        if use_api:
            st.markdown('<div class="api-read-status">按报告周期自动获取</div>', unsafe_allow_html=True)
        else:
            files = global_upload(title, "API不可用时的手动备用文件", shared_key, widget_key)
        return use_api, files

    st.markdown('<div class="section-label">Web 数据</div><div class="section-note">Google和Bing在这里统一选择API或手动备用文件。</div>', unsafe_allow_html=True)
    web_box = st.container(border=True, key="global_web_box")
    with web_box:
        w1, w2 = st.columns(2)
        with w1:
            google_ready = google_ads_configured(st.secrets)
            web_google_use_api, web_google_files = global_api_source(
                "Google 消耗", "Google Ads API · YM-AIppt-0124", google_ready,
                "web_google_source", "shared_web_google_files", "global_web_google_files",
            )
        with w2:
            bing_ready = bing_ads_configured(st.secrets)
            web_bing_use_api, web_bing_files = global_api_source(
                "Bing 消耗", "Microsoft Advertising API · 用户位置报告", bing_ready,
                "web_bing_source", "shared_web_bing_files", "global_web_bing_files",
            )

    st.markdown('<div class="section-label">App 与UGC数据</div><div class="section-note">App投放及UGC归因所需的数据集中准备。</div>', unsafe_allow_html=True)
    app_box = st.container(border=True, key="global_app_box")
    with app_box:
        a1, a2 = st.columns(2)
        with a1:
            global_upload("APP注册数据", "包含APP渠道来源字段", "shared_ugc_app_reg_files", "global_app_reg_files")
            global_upload("ASA消耗", "ASA分地区分天消耗", "shared_app_asa_files", "global_asa_files")
        with a2:
            global_upload("APP订单数据", "包含APP渠道来源字段", "shared_ugc_app_order_files", "global_app_order_files")
            global_upload("AppsFlyer营收", "分天、地区与媒体渠道数据", "shared_app_appsflyer_files", "global_appsflyer_files")
        st.markdown("**APP Google 消耗**")
        app_google_use_api, app_google_files = global_api_source(
            "APP Google 消耗", "Google Ads API · YM-AiPPT-APP-0508", google_ready,
            "app_google_source", "shared_app_google_files", "global_app_google_files",
        )

    common_ready = bool(st.session_state.get("shared_registration_files")) and bool(st.session_state.get("shared_order_files"))
    web_ready = common_ready and bool(web_google_use_api or web_google_files) and bool(web_bing_use_api or web_bing_files)
    app_ready = bool(app_google_use_api or app_google_files) and bool(st.session_state.get("shared_app_asa_files")) and bool(st.session_state.get("shared_app_appsflyer_files"))
    ugc_ready = bool(st.session_state.get("shared_ugc_app_reg_files")) and bool(st.session_state.get("shared_ugc_app_order_files"))
    ready_count = sum([
        bool(st.session_state.get("shared_registration_files")), bool(st.session_state.get("shared_order_files")),
        bool(web_google_use_api or web_google_files), bool(web_bing_use_api or web_bing_files),
        bool(app_google_use_api or app_google_files),
        bool(st.session_state.get("shared_app_asa_files")), bool(st.session_state.get("shared_app_appsflyer_files")),
        bool(st.session_state.get("shared_ugc_app_reg_files")), bool(st.session_state.get("shared_ugc_app_order_files")),
    ])
    st.markdown(
        f'<div class="panel"><div class="panel-title">数据准备度<span>{ready_count}/9</span></div>'
        f'<div class="progress-track"><i style="width:{ready_count / 9 * 100:.0f}%"></i></div>'
        f'<div class="task"><b>Web周报</b><span>{"数据已就绪" if web_ready else "仍需补充Web数据"}</span></div>'
        f'<div class="task"><b>App周报</b><span>{"数据已就绪" if app_ready else "仍需补充App数据"}</span></div>'
        f'<div class="task"><b>UGC数据</b><span>{"数据已就绪" if web_ready and app_ready and ugc_ready else "仍需补充归因数据"}</span></div></div>',
        unsafe_allow_html=True,
    )
    st.info("数据准备完成后，请从左侧进入对应报表页面补充目标或成本，并生成报表。")
    st.stop()

if active_port == "brief":
    st.markdown(
        """<header class="topbar"><div class="eyebrow">MONDAY / FRIDAY DATA BRIEF</div>
        <h1>周一/周五数据简报</h1>
        <p>对比等长的本期与对比期，生成包含 Web SEM、App SEM 及 Google前后台ROI的 Excel。</p>
        <div class="steps"><div class="step done"><b>✓</b>数据准备</div>
        <div class="step-line"></div><div class="step on"><b>02</b>选择对比期</div>
        <div class="step-line"></div><div class="step"><b>03</b>生成简报</div></div></header>""",
        unsafe_allow_html=True,
    )
    today = date.today()
    brief_end_default = st.session_state.get("report_end", today - timedelta(days=1))
    brief_start_default = st.session_state.get("report_start", brief_end_default - timedelta(days=6))
    default_days = (brief_end_default - brief_start_default).days + 1
    brief_previous_end_default = brief_start_default - timedelta(days=1)
    brief_previous_start_default = brief_previous_end_default - timedelta(days=default_days - 1)

    brief_main, brief_side = st.columns([3.15, 1], gap="large")
    with brief_main:
        with st.container(border=True, key="brief_period_box"):
            st.markdown('<div class="upload-head"><div><h2>对比时间段</h2><p>两个时间段必须天数相同，不计算MTD。</p></div></div>', unsafe_allow_html=True)
            current_col, previous_col = st.columns(2)
            with current_col:
                st.markdown("**本期**")
                brief_current_start = st.date_input("本期开始", brief_start_default, key="brief_current_start")
                brief_current_end = st.date_input("本期结束", brief_end_default, key="brief_current_end")
            with previous_col:
                st.markdown("**对比期**")
                brief_previous_start = st.date_input("对比期开始", brief_previous_start_default, key="brief_previous_start")
                brief_previous_end = st.date_input("对比期结束", brief_previous_end_default, key="brief_previous_end")

        brief_reg_files = st.session_state.get("shared_registration_files", [])
        brief_order_files = st.session_state.get("shared_order_files", [])
        brief_web_google_files = st.session_state.get("shared_web_google_files", [])
        brief_web_bing_files = st.session_state.get("shared_web_bing_files", [])
        brief_app_google_files = st.session_state.get("shared_app_google_files", [])
        brief_appsflyer_files = st.session_state.get("shared_app_appsflyer_files", [])
        brief_google_ready = google_ads_configured(st.secrets)
        brief_bing_ready = bing_ads_configured(st.secrets)
        brief_web_google_api = brief_google_ready and st.session_state.get("web_google_source", "API自动读取") == "API自动读取"
        brief_web_bing_api = brief_bing_ready and st.session_state.get("web_bing_source", "API自动读取") == "API自动读取"
        brief_app_google_api = brief_google_ready and st.session_state.get("app_google_source", "API自动读取") == "API自动读取"
        brief_source_rows = pd.DataFrame([
            {"数据": "Web注册", "状态": "✓ 已就绪" if brief_reg_files else "缺失"},
            {"数据": "Web订单", "状态": "✓ 已就绪" if brief_order_files else "缺失"},
            {"数据": "Web Google", "状态": "✓ API" if brief_web_google_api else ("✓ 文件" if brief_web_google_files else "缺失")},
            {"数据": "Web Bing", "状态": "✓ API" if brief_web_bing_api else ("✓ 文件" if brief_web_bing_files else "缺失")},
            {"数据": "App Google", "状态": "✓ API" if brief_app_google_api else ("✓ 文件" if brief_app_google_files else "缺失")},
            {"数据": "AppsFlyer营收", "状态": "✓ 已就绪" if brief_appsflyer_files else "缺失"},
            {"数据": "Google前台ROI", "状态": "✓ API转化价值÷费用" if brief_google_ready else "需手动文件包含转化价值"},
        ])
        with st.container(border=True, key="brief_source_status"):
            st.markdown('<div class="upload-head"><div><h2>已准备的数据</h2><p>复用“上传与数据连接”中的数据。</p></div></div>', unsafe_allow_html=True)
            st.dataframe(brief_source_rows, hide_index=True, use_container_width=True)
            if st.button("去补充或替换数据", key="brief_go_data", use_container_width=True):
                st.query_params["port"] = "data"
                st.rerun()

    brief_periods_valid = (
        brief_current_start <= brief_current_end
        and brief_previous_start <= brief_previous_end
        and (brief_current_end - brief_current_start).days == (brief_previous_end - brief_previous_start).days
    )
    brief_ready = all((
        brief_reg_files, brief_order_files,
        brief_web_google_api or brief_web_google_files,
        brief_web_bing_api or brief_web_bing_files,
        brief_app_google_api or brief_app_google_files,
        brief_appsflyer_files, brief_periods_valid,
    ))
    with brief_side:
        st.markdown(
            '<div class="panel"><div class="panel-title">本次输出<span>1个Excel</span></div>'
            '<div class="task"><b>Web SEM分地区</b><span>Sheet 1</span></div>'
            '<div class="task"><b>App SEM</b><span>Sheet 2</span></div>'
            '<div class="task"><b>Google前后台ROI</b><span>Sheet 3</span></div>'
            '<div class="task"><b>MTD</b><span>不生成</span></div></div>',
            unsafe_allow_html=True,
        )
        if not brief_periods_valid:
            st.error("本期和对比期需要保持相同天数。")
        brief_generate = st.button(
            "✦ 生成周一/周五数据简报",
            type="primary", disabled=not brief_ready,
            use_container_width=True, key="brief_generate",
        )

    if brief_generate:
        try:
            with brief_main:
                with st.status("正在生成三个Sheet……", expanded=True) as status:
                    query_start = min(brief_previous_start, brief_current_start)
                    query_end = max(brief_previous_end, brief_current_end)
                    brief_reg = read_uploads(brief_reg_files)
                    brief_orders = read_uploads(brief_order_files)
                    brief_web_google = fetch_google_costs(st.secrets, "web", query_start, query_end) if brief_web_google_api else read_uploads(brief_web_google_files)
                    brief_web_bing = fetch_bing_costs(st.secrets, query_start, query_end) if brief_web_bing_api else read_uploads(brief_web_bing_files)
                    brief_app_google = fetch_google_costs(st.secrets, "app", query_start, query_end) if brief_app_google_api else read_app_uploads(brief_app_google_files, "google")
                    brief_appsflyer = read_app_uploads(brief_appsflyer_files, "appsflyer")
                    brief_google_campaign = (
                        fetch_google_campaign_performance(st.secrets, "web", brief_current_start, brief_current_end)
                        if brief_google_ready else read_uploads(brief_web_google_files)
                    )
                    filename, content, warnings = generate_monday_friday_brief(
                        brief_reg, brief_orders, brief_web_google, brief_web_bing,
                        brief_app_google, brief_appsflyer, brief_google_campaign,
                        brief_current_start, brief_current_end,
                        brief_previous_start, brief_previous_end,
                    )
                    st.session_state["brief_report"] = (filename, content)
                    st.session_state["brief_report_warnings"] = warnings
                    persist_workspace()
                    status.update(label="数据简报已生成", state="complete", expanded=False)
        except Exception as exc:
            with brief_main:
                st.exception(exc)

    if st.session_state.get("brief_report"):
        filename, content = st.session_state["brief_report"]
        with brief_main:
            for warning in st.session_state.get("brief_report_warnings", []):
                st.warning(warning)
            st.markdown(
                f'<div class="download-card"><b>周一/周五数据简报</b><br>'
                f'<span>Excel · Web SEM分地区 + App SEM + Google前后台ROI · {len(content)/1024:.1f} KB</span></div>',
                unsafe_allow_html=True,
            )
            st.download_button(
                "下载数据简报", content, filename,
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary", use_container_width=True, key="download_brief_report",
            )
            if st.button("发送到钉钉", use_container_width=True, key="send_brief_to_dingtalk"):
                with st.spinner("正在导入在线表格并提交钉钉发送流程…"):
                    send_brief_to_dingtalk(filename, content)
    st.stop()

if active_port == "ugc":
    st.markdown(
        """<header class="topbar"><div class="eyebrow">UGC Data Monitor</div>
        <h1>UGC数据</h1>
        <p>复用Web注册与订单数据，并单独上传含APP渠道来源的注册表和订单表</p>
        <div class="steps"><div class="step done"><b>✓</b>Web源数据</div>
        <div class="step-line"></div><div class="step on"><b>02</b>APP源数据</div>
        <div class="step-line"></div><div class="step"><b>03</b>生成表格</div></div></header>""",
        unsafe_allow_html=True,
    )
    ugc_reg_files = st.session_state.get("shared_registration_files", [])
    ugc_order_files = st.session_state.get("shared_order_files", [])
    ugc_google_files = st.session_state.get("shared_web_google_files", [])
    ugc_bing_files = st.session_state.get("shared_web_bing_files", [])
    ugc_app_google_files = st.session_state.get("shared_app_google_files", [])
    ugc_app_asa_files = st.session_state.get("shared_app_asa_files", [])
    ugc_app_reg_files = st.session_state.get("shared_ugc_app_reg_files", [])
    ugc_app_order_files = st.session_state.get("shared_ugc_app_order_files", [])
    ugc_google_api_ready = google_ads_configured(st.secrets)
    ugc_bing_api_ready = bing_ads_configured(st.secrets)
    ugc_web_google_use_api = (
        ugc_google_api_ready
        and st.session_state.get("web_google_source", "API自动读取") == "API自动读取"
    )
    ugc_web_bing_use_api = (
        ugc_bing_api_ready
        and st.session_state.get("web_bing_source", "API自动读取") == "API自动读取"
    )
    ugc_app_google_use_api = (
        ugc_google_api_ready
        and st.session_state.get("app_google_source", "API自动读取") == "API自动读取"
    )
    ugc_web_manual = (
        st.session_state.get("web_manual_saved")
        or st.session_state.get("web_manual_current")
        or {}
    )
    today = date.today()
    ugc_default_end = today - timedelta(days=1)
    ugc_default_start = ugc_default_end - timedelta(days=6)
    ugc_main, ugc_side = st.columns([3.15, 1], gap="large")
    def ugc_upload_status(files):
        if not files:
            return '<div class="file-status">待上传</div>'
        names = "、".join(escape(file.name) for file in files)
        return (
            f'<div class="file-status ok">✓ 已上传 {len(files)} 个文件'
            f'<span>{names}</span></div>'
        )
    with ugc_main:
        st.markdown(
            "<style>"
            ".st-key-ugc_app_source_box .upload-head h2:before{content:'01'!important}"
            ".st-key-ugc_web_source_box .upload-head h2:before{content:'02'!important}"
            "</style>",
            unsafe_allow_html=True,
        )
        with st.container(border=True, key="ugc_app_source_box"):
            st.markdown(
                '<div class="upload-head"><div><h2>已准备的数据</h2>'
                '<p>所有原始文件和API来源由“上传与数据连接”统一管理。</p></div></div>',
                unsafe_allow_html=True,
            )
            ugc_source_rows = pd.DataFrame([
                {"已准备数据": "APP注册数据", "状态": "✓ 已就绪" if ugc_app_reg_files else "缺失"},
                {"已准备数据": "APP订单数据", "状态": "✓ 已就绪" if ugc_app_order_files else "缺失"},
            ])
            st.dataframe(ugc_source_rows, hide_index=True, use_container_width=True)
            if st.button("去补充或替换数据", key="ugc_go_data", use_container_width=True):
                st.query_params["port"] = "data"
                st.rerun()
        with st.container(border=True, key="ugc_web_source_box"):
            st.markdown(
                '<div class="upload-head"><div><h2>共享数据状态</h2>'
                '<p>UGC自动复用Web和App数据，本页只需补充UGC专属指标。</p></div></div>',
                unsafe_allow_html=True,
            )
            source_rows = pd.DataFrame([
                {"数据": "Web注册数据", "状态": "已就绪" if ugc_reg_files else "未上传"},
                {"数据": "Web订单数据", "状态": "已就绪" if ugc_order_files else "未上传"},
                {"数据": "Google消耗", "状态": "API自动读取" if ugc_web_google_use_api else ("备用文件已就绪" if ugc_google_files else "未上传")},
                {"数据": "Bing消耗", "状态": "API自动读取" if ugc_web_bing_use_api else ("备用文件已就绪" if ugc_bing_files else "未上传")},
                {
                    "数据": "UGC专项费用",
                    "状态": "已读取" if ugc_web_manual else "未读取Web手动数据",
                },
            ])
            st.dataframe(source_rows, hide_index=True, use_container_width=True)
            if not all((ugc_reg_files, ugc_order_files, ugc_web_google_use_api or ugc_google_files, ugc_web_bing_use_api or ugc_bing_files)):
                st.info(
                    "请先到“上传与数据连接”补齐注册、订单、Google和Bing数据。"
                )
            st.markdown("**复用APP投放页消耗数据**")
            app_cost_source_rows = pd.DataFrame([
                {"数据": "APP Google消耗", "状态": "API自动读取" if ugc_app_google_use_api else ("备用文件已就绪" if ugc_app_google_files else "未上传")},
                {"数据": "APP ASA消耗", "状态": "已就绪" if ugc_app_asa_files else "未上传"},
            ])
            st.dataframe(app_cost_source_rows, hide_index=True, use_container_width=True)
            if not all((ugc_app_google_use_api or ugc_app_google_files, ugc_app_asa_files)):
                st.info("请先到“上传与数据连接”补齐APP Google和ASA消耗。")
    with ugc_side:
        st.markdown('<div class="panel"><div class="panel-title">UGC报告周期<span>自动保存</span></div>', unsafe_allow_html=True)
        ugc_start = st.date_input("开始日期", ugc_default_start, key="ugc_report_start")
        ugc_end = st.date_input("结束日期", ugc_default_end, key="ugc_report_end")
        st.caption(f"当前周期 · {ugc_start:%Y.%m.%d} – {ugc_end:%Y.%m.%d}")
        st.markdown('</div>', unsafe_allow_html=True)
        ugc_ready = bool(
            ugc_reg_files and ugc_order_files
            and (ugc_web_google_use_api or ugc_google_files) and (ugc_web_bing_use_api or ugc_bing_files)
            and ugc_app_reg_files and ugc_app_order_files
            and (ugc_app_google_use_api or ugc_app_google_files) and ugc_app_asa_files
            and ugc_start <= ugc_end
        )
        if not all((ugc_reg_files, ugc_order_files, ugc_web_google_use_api or ugc_google_files, ugc_web_bing_use_api or ugc_bing_files)):
            ugc_button_label = "请先到上传与数据连接补齐Web数据"
        elif not ugc_app_reg_files or not ugc_app_order_files:
            ugc_button_label = "请上传APP注册和订单数据"
        elif not all((ugc_app_google_use_api or ugc_app_google_files, ugc_app_asa_files)):
            ugc_button_label = "请先到上传与数据连接补齐App消耗"
        else:
            ugc_button_label = "✦ 生成UGC数据监控表"
        ugc_generate = st.button(
            ugc_button_label,
            type="primary", disabled=not ugc_ready, use_container_width=True, key="ugc_generate",
        )
    if ugc_start > ugc_end:
        with ugc_side:
            st.error("开始日期不能晚于结束日期。")
    if ugc_generate:
        try:
            with ugc_main:
                with st.status("正在按查询口径生成UGC数据监控表……", expanded=True) as status:
                    api_start, api_end = google_api_date_window(ugc_start, ugc_end)
                    ugc_reg = read_uploads(ugc_reg_files)
                    st.write(f"Web注册数据：{len(ugc_reg):,} 行")
                    ugc_orders = read_uploads(ugc_order_files)
                    st.write(f"Web订单数据：{len(ugc_orders):,} 行")
                    if ugc_web_google_use_api:
                        ugc_google = fetch_google_costs(st.secrets, "web", api_start, api_end)
                        st.write(f"Google消耗（API）：{len(ugc_google):,} 行")
                    else:
                        ugc_google = read_uploads(ugc_google_files)
                        st.write(f"Google消耗：{len(ugc_google):,} 行")
                    if ugc_web_bing_use_api:
                        ugc_bing = fetch_bing_costs(st.secrets, api_start, api_end)
                        st.write(f"Bing消耗（API）：{len(ugc_bing):,} 行")
                    else:
                        ugc_bing = read_uploads(ugc_bing_files)
                        st.write(f"Bing消耗：{len(ugc_bing):,} 行")
                    ugc_app_reg = read_uploads(ugc_app_reg_files)
                    st.write(f"APP注册数据：{len(ugc_app_reg):,} 行")
                    ugc_app_orders = read_uploads(ugc_app_order_files)
                    st.write(f"APP订单数据：{len(ugc_app_orders):,} 行")
                    if ugc_app_google_use_api:
                        ugc_app_google = fetch_google_costs(st.secrets, "app", api_start, api_end)
                        st.write(f"APP Google消耗（API）：{len(ugc_app_google):,} 行")
                    else:
                        ugc_app_google = read_app_uploads(ugc_app_google_files, "google")
                        st.write(f"APP Google消耗：{len(ugc_app_google):,} 行")
                    ugc_app_meta = pd.DataFrame()
                    ugc_app_asa = read_app_uploads(ugc_app_asa_files, "asa")
                    st.write(f"APP ASA消耗：{len(ugc_app_asa):,} 行")
                    st.session_state["ugc_report"] = generate_ugc_report(
                        ugc_reg, ugc_orders, ugc_google, ugc_bing, ugc_web_manual,
                        ugc_app_reg, ugc_app_orders,
                        ugc_app_google, ugc_app_meta, ugc_app_asa,
                        ugc_start, ugc_end
                    )
                    status.update(label="UGC数据监控表已生成", state="complete", expanded=False)
        except Exception as exc:
            with ugc_main:
                st.exception(exc)
    if st.session_state.get("ugc_report"):
        ugc_filename, ugc_content, ugc_warnings = st.session_state["ugc_report"]
        with ugc_main:
            for warning in ugc_warnings:
                st.warning(warning)
            st.markdown(
                f'<div class="download-card"><b>UGC数据监控</b><br>'
                f'<span>Excel · {len(ugc_content)/1024:.1f} KB</span></div>',
                unsafe_allow_html=True,
            )
            st.download_button(
                "下载UGC数据监控表", ugc_content, ugc_filename,
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary", use_container_width=True, key="download_ugc_report",
            )
    st.stop()

if active_port == "app":
    st.markdown(
        """
        <header class="topbar">
          <div class="eyebrow">APP Report Workbench</div>
          <h1>APP数据自动化</h1>
          <p>确认已共享的数据，补充App专属目标后直接生成报表</p>
          <div class="steps">
            <div class="step done"><b>✓</b>数据准备</div><div class="step-line"></div>
            <div class="step on"><b>02</b>确认目标</div><div class="step-line"></div>
            <div class="step"><b>03</b>生成表格</div>
          </div>
        </header>
        """,
        unsafe_allow_html=True,
    )

    today = date.today()
    app_default_end = today - timedelta(days=1)
    app_default_start = app_default_end - timedelta(days=6)
    app_main, app_side = st.columns([3.15, 1], gap="large")

    def app_upload_status(files):
        if not files:
            return '<div class="file-status">待上传</div>'
        names = "、".join(escape(file.name) for file in files)
        return (
            f'<div class="file-status ok">✓ 已上传 {len(files)} 个文件 · 等待格式检查'
            f'<span>{names}</span></div>'
        )

    with app_main:
        app_asa_files = st.session_state.get("shared_app_asa_files", [])
        app_appsflyer_files = st.session_state.get("shared_app_appsflyer_files", [])
        app_google_files = st.session_state.get("shared_app_google_files", [])
        app_google_api_ready = google_ads_configured(st.secrets)
        app_google_use_api = app_google_api_ready and st.session_state.get("app_google_source", "API自动读取") == "API自动读取"
        shared_order_files = st.session_state.get("shared_order_files", [])
        app_uploaded_count = sum(bool(value) for value in (
            app_google_use_api or app_google_files,
            app_asa_files,
            app_appsflyer_files,
        ))
        app_source_rows = pd.DataFrame([
            {"已准备数据": "Google 消耗", "状态": "✓ API自动读取" if app_google_use_api else ("✓ 手动备用文件" if app_google_files else "缺失")},
            {"已准备数据": "ASA 消耗", "状态": "✓ 已就绪" if app_asa_files else "缺失"},
            {"已准备数据": "AppsFlyer营收", "状态": "✓ 已就绪" if app_appsflyer_files else "缺失"},
        ])
        with st.container(border=True, key="app_source_status"):
            st.markdown('<div class="upload-head"><div><h2>已准备的数据</h2><p>以下数据来自“上传与数据连接”，本页不再重复上传。</p></div></div>', unsafe_allow_html=True)
            st.dataframe(app_source_rows, hide_index=True, use_container_width=True)
            if st.button("去补充或替换数据", key="app_go_data", use_container_width=True):
                st.query_params["port"] = "data"
                st.rerun()

        st.markdown(
            '<div class="section-label">02 APP月度目标</div>'
            '<div class="section-note">平台收入、地区收入和自然收入均由AppsFlyer自动计算。</div>',
            unsafe_allow_html=True,
        )
        app_manual = {}

        app_target_defaults = {
            "APP—新老综合ROI": 1.5,
            "APP—新用户综合ROI（D0）": 1.2,
            "APP—投放新用户ROI（D7）": 1.2,
            "APP—应用商店（ASA）新用户ROI（D7）": 0.75,
            "APP—其他地区新老综合ROI": 1.2,
            "APP—英语地区新老综合ROI": 1.2,
            "总收入": 15000.0,
            "APP投放收入": 2000.0,
            "APP自然量收入": 9000.0,
            "老用户收入": 10000.0,
            "总成本": 7500.0,
            "Google—投放新用户 ROI（D7）": 1.2,
            "ASA—新用户ROI": 1.2,
            "APP投放总收入（D7）": 4000.0,
            "Google收入（D7）": 2000.0,
            "ASA收入（D7）": 2000.0,
            "地区收入_台湾": 1000.0,
            "地区收入_韩国": 500.0,
            "地区收入_印度": 500.0,
            "地区收入_印度尼西亚": 500.0,
            "地区收入_其他": 500.0,
            "地区ROI_台湾": 1.0,
            "地区ROI_韩国": 1.0,
            "地区ROI_印度": 1.0,
            "地区ROI_印度尼西亚": 1.0,
        }
        st.markdown('<div id="app-targets" class="target-anchor"></div>', unsafe_allow_html=True)
        with st.expander("APP月度目标", expanded=False):
            st.caption(
                "可以从Excel复制一整列目标，粘贴到下面的批量框后应用；"
                "也可以选中目标列第一格直接粘贴。ROI目标支持120%或1.2两种格式。"
            )
            pasted_app_targets = st.text_area(
                "批量粘贴目标（严格按照下方指标顺序，一行一个）",
                key="app_targets_paste_text", height=110,
            )
            if st.button("应用整列目标", key="apply_app_targets_paste"):
                lines = [line.strip() for line in pasted_app_targets.splitlines() if line.strip()]
                if len(lines) != len(app_target_defaults):
                    st.error(f"需要粘贴 {len(app_target_defaults)} 个目标，当前识别到 {len(lines)} 个。")
                else:
                    parsed = {}
                    try:
                        for key, raw in zip(app_target_defaults, lines):
                            value_text = raw.split("\t")[-1].replace(",", "").replace("$", "").strip()
                            is_percent = value_text.endswith("%")
                            value = float(value_text.rstrip("%"))
                            parsed[key] = value / 100 if is_percent else value
                    except ValueError:
                        st.error("目标列中存在无法识别的内容，请只粘贴数字、金额或百分比。")
                    else:
                        st.session_state["app_pasted_targets"] = parsed
                        st.session_state["app_target_editor_version"] = (
                            st.session_state.get("app_target_editor_version", 0) + 1
                        )
                        st.rerun()
            app_target_values = {
                **app_target_defaults,
                **st.session_state.get("app_pasted_targets", {}),
            }
            target_frame = pd.DataFrame(
                [{"指标": key, "目标": value} for key, value in app_target_values.items()]
            )
            edited_targets = st.data_editor(
                target_frame,
                hide_index=True,
                disabled=["指标"],
                use_container_width=True,
                key=f"app_targets_editor_{st.session_state.get('app_target_editor_version', 0)}",
                column_config={"目标": st.column_config.NumberColumn("目标", min_value=0.0, format="%.2f")},
            )
            app_targets = {
                str(row["指标"]): float(row["目标"] or 0.0)
                for row in edited_targets.to_dict("records")
            }

    with app_side:
        st.markdown('<div class="panel"><div class="panel-title">APP报告周期<span>自动保存</span></div>', unsafe_allow_html=True)
        app_start = st.date_input("开始日期", app_default_start, key="app_report_start")
        app_end = st.date_input("结束日期", app_default_end, key="app_report_end")
        st.caption(f"当前周期 · {app_start:%Y.%m.%d} – {app_end:%Y.%m.%d}")
        st.markdown('</div>', unsafe_allow_html=True)

        app_completed = 1 + app_uploaded_count + int(bool(shared_order_files))
        app_readiness = int(app_completed / 5 * 100)
        app_tasks = (
            ("报告周期", True),
            ("Web订单数据", bool(shared_order_files)),
            ("Google消耗", bool(app_google_use_api or app_google_files)),
            ("ASA消耗", bool(app_asa_files)),
            ("AppsFlyer营收", bool(app_appsflyer_files)),
        )
        app_tasks_html = "".join(
            f'<div class="task"><b>{"✓" if done else "○"} {name}</b>'
            f'<span class="{"done" if done else ""}">{"已完成" if done else "待上传"}</span></div>'
            for name, done in app_tasks
        )
        st.markdown(
            f'<div class="panel"><div class="panel-title">报告准备度<span>{app_readiness}%</span></div>'
            f'<div class="mini-metrics"><div class="mini-metric"><strong>{app_readiness}%</strong><small>当前进度</small></div>'
            f'<div class="mini-metric"><strong>{app_completed} / 5</strong><small>已完成项目</small></div></div>'
            f'<div class="progress-track"><i style="width:{app_readiness}%"></i></div><div style="height:10px"></div>'
            f'{app_tasks_html}</div>',
            unsafe_allow_html=True,
        )
        st.markdown(
            '<div class="panel"><div class="panel-title">本次输出<span>APP工作簿</span></div>'
            '<div class="timeline"><div class="event"><b>自动汇总消耗与收入</b><span>消耗来自广告平台，收入来自AppsFlyer</span></div>'
            '<div class="event"><b>生成Excel</b><span>沿用APP投放表格格式</span></div></div></div>',
            unsafe_allow_html=True,
        )
        app_ready = all((
            shared_order_files, app_google_use_api or app_google_files,
            app_asa_files, app_appsflyer_files,
        )) and app_start <= app_end
        if not shared_order_files:
            app_button_label = "请先到上传与数据连接补齐订单数据"
        elif not all((app_google_use_api or app_google_files, app_asa_files)):
            app_button_label = "请先准备Google和ASA消耗"
        elif not app_appsflyer_files:
            app_button_label = "请上传AppsFlyer营收"
        else:
            app_button_label = "✦ 生成APP工作簿"
        app_generate = st.button(
            app_button_label,
            type="primary", disabled=not app_ready, use_container_width=True,
            key="app_generate",
        )

    if app_start > app_end:
        with app_side:
            st.error("开始日期不能晚于结束日期。")

    if app_generate:
        try:
            with app_main:
                with st.status("正在读取APP消耗并生成表格……", expanded=True) as status:
                    if app_google_use_api:
                        api_start, api_end = google_api_date_window(app_start, app_end)
                        app_google = fetch_google_costs(st.secrets, "app", api_start, api_end)
                        st.write(
                            f"Google消耗（API）：{len(app_google):,} 行 · "
                            f"{api_start:%Y-%m-%d} 至 {api_end:%Y-%m-%d}"
                        )
                    else:
                        app_google = read_app_uploads(app_google_files, "google")
                        st.write(f"Google消耗：{len(app_google):,} 行")
                    app_meta = pd.DataFrame()
                    app_asa = read_app_uploads(app_asa_files, "asa")
                    st.write(f"ASA消耗：{len(app_asa):,} 行")
                    app_appsflyer = read_app_uploads(app_appsflyer_files, "appsflyer")
                    st.write(f"AppsFlyer营收：{len(app_appsflyer):,} 行")
                    app_orders = read_uploads(shared_order_files)
                    st.write(f"Web订单数据：{len(app_orders):,} 行")
                    filename, content, warnings, costs, app_summary = generate_app_report(
                        app_google, app_meta, app_asa, app_appsflyer, app_orders,
                        app_start, app_end, app_manual, app_targets
                    )
                    st.session_state["app_report"] = (filename, content)
                    st.session_state["app_report_warnings"] = warnings
                    st.session_state["app_cost_summary"] = costs
                    st.session_state["app_total_summary"] = app_summary
                    st.session_state["app_report_period"] = (app_start, app_end)
                    refresh_total_report()
                    persist_workspace()
                    status.update(label="APP工作簿已生成", state="complete", expanded=False)
        except Exception as exc:
            with app_main:
                st.exception(exc)

    if st.session_state.get("app_report"):
        filename, content = st.session_state["app_report"]
        st.markdown(
            "<style>.st-key-save_app_manual,.inline-save-status,.fixed-footer,.page-bottom-spacer{display:none!important}</style>",
            unsafe_allow_html=True,
        )
        with app_main:
            for warning in st.session_state.get("app_report_warnings", []):
                st.warning(warning)
            costs = st.session_state.get("app_cost_summary", {})
            if costs:
                st.markdown('<div class="section-label">03 自动汇总消耗</div>', unsafe_allow_html=True)
                cost_table = pd.DataFrame(costs).T.reset_index(names="周期")
                st.dataframe(cost_table, hide_index=True, use_container_width=True)
            st.markdown(
                '<div class="section-label">04 APP表格已就绪</div>'
                '<div class="section-note">工作簿包含APP投放表、APP总数据表和APP分国家表。</div>',
                unsafe_allow_html=True,
            )
            st.markdown(
                f'<div class="download-card"><b>APP投放、总数据与分国家数据</b><br><span>Excel · {len(content)/1024:.1f} KB</span></div>',
                unsafe_allow_html=True,
            )
            st.download_button(
                "下载APP工作簿", content, filename,
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary", use_container_width=True, key="download_app_report",
            )
            if st.session_state.get("total_report"):
                total_filename, total_content = st.session_state["total_report"]
                st.markdown(
                    f'<div class="download-card"><b>APP&WEB总数据</b><br><span>Excel · {len(total_content)/1024:.1f} KB</span></div>',
                    unsafe_allow_html=True,
                )
                st.download_button(
                    "下载APP&WEB总数据", total_content, total_filename,
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True, key="download_total_report_app",
                )
            else:
                web_period = st.session_state.get("web_report_period")
                if web_period and web_period != (app_start, app_end):
                    st.info("Web与App报告周期不一致。请用相同日期重新生成Web报告后再生成总表。")
                else:
                    st.info("请先在Web页面生成相同周期的五份报告，系统随后会自动生成APP&WEB总数据。")

    st.markdown('<div class="page-bottom-spacer" aria-hidden="true"></div>', unsafe_allow_html=True)
    st.markdown(
        '<div class="fixed-footer"><span>APP&WEB总表需两端使用相同报告周期'
        '<a href="#app-targets">跳到APP月度目标</a></span>'
        '<b>DATA AUTOMATION · APP工作台</b></div>',
        unsafe_allow_html=True,
    )
    st.stop()

st.markdown("""<header class="topbar"><div class="eyebrow">WEB Report Workbench</div><h1>WEB数据自动化</h1><p>确认已共享的数据，补充Web专属指标后直接生成周报</p><div class="steps"><div class="step done"><b>✓</b>数据准备</div><div class="step-line"></div><div class="step on"><b>02</b>补充指标</div><div class="step-line"></div><div class="step"><b>03</b>生成报告</div></div></header><div id="upload-data"></div>""", unsafe_allow_html=True)

today = date.today()
default_end = today - timedelta(days=1)
default_start = default_end - timedelta(days=6)
target_month_end = st.session_state.get("report_end", default_end)
web_appsflyer_files = st.session_state.get("shared_app_appsflyer_files", [])

main_col, side_col = st.columns([3.15, 1], gap="large")

def upload_status(files):
    if not files:
        return '<div class="file-status">待上传</div>'
    names = "、".join(escape(file.name) for file in files)
    return (
        f'<div class="file-status ok">✓ 已上传 {len(files)} 个文件 · 等待格式检查'
        f'<span>{names}</span></div>'
    )

with main_col:
    reg_files = st.session_state.get("shared_registration_files", [])
    order_files = st.session_state.get("shared_order_files", [])
    google_files = st.session_state.get("shared_web_google_files", [])
    bing_files = st.session_state.get("shared_web_bing_files", [])
    web_google_api_ready = google_ads_configured(st.secrets)
    web_bing_api_ready = bing_ads_configured(st.secrets)
    web_google_use_api = web_google_api_ready and st.session_state.get("web_google_source", "API自动读取") == "API自动读取"
    web_bing_use_api = web_bing_api_ready and st.session_state.get("web_bing_source", "API自动读取") == "API自动读取"
    uploaded_count = sum(bool(value) for value in (
        reg_files,
        order_files,
        web_google_use_api or google_files,
        web_bing_use_api or bing_files,
        web_appsflyer_files,
    ))
    web_source_rows = pd.DataFrame([
        {"已准备数据": "注册数据", "状态": "✓ 已就绪" if reg_files else "缺失"},
        {"已准备数据": "订单数据", "状态": "✓ 已就绪" if order_files else "缺失"},
        {"已准备数据": "Google 消耗", "状态": "✓ API自动读取" if web_google_use_api else ("✓ 手动备用文件" if google_files else "缺失")},
        {"已准备数据": "Bing 消耗", "状态": "✓ API自动读取" if web_bing_use_api else ("✓ 手动备用文件" if bing_files else "缺失")},
        {"已准备数据": "AppsFlyer营收", "状态": "✓ 已就绪" if web_appsflyer_files else "缺失"},
    ])
    with st.container(border=True, key="web_source_status"):
        st.markdown('<div class="upload-head"><div><h2>已准备的数据</h2><p>以下数据来自“上传与数据连接”，本页不再重复上传。</p></div></div>', unsafe_allow_html=True)
        st.dataframe(web_source_rows, hide_index=True, use_container_width=True)
        if st.button("去补充或替换数据", key="web_go_data", use_container_width=True):
            st.query_params["port"] = "data"
            st.rerun()

    st.markdown('<div id="manual-data"></div><div class="section-label">02 补充手动数据</div><div class="section-note">对应全渠道周报中的成本、流量和退款；没有数据时可保持为0。</div>', unsafe_allow_html=True)
    with st.expander("展开填写成本、流量和退款", expanded=False):
        input_values = {}
        web_saved_manual = {
            **st.session_state.get("app_manual_saved", {}),
            **st.session_state.get("web_manual_saved", {}),
        }
        periods = [("本周","本周"),("上周","上周"),("MTD","累计 / MTD")]
        groups = [
            ("commission","affiliate分佣成本"),
            ("seo","SEO—外链成本"),
            ("model_fixed_cost","模型固定成本（仅计入APP&WEB总表含固定成本口径）"),
            ("pc_flow","PC流量"),
            ("h5_flow","H5流量"),
            ("refund","PC端退款金额"),
        ]
        for prefix, title in groups:
            st.markdown(f"**{title}**")
            cols = st.columns(3)
            for col, (key, label) in zip(cols, periods):
                manual_key = f"{prefix}_{key}"
                input_values[manual_key] = col.number_input(
                    label, min_value=0.0, value=float(web_saved_manual.get(manual_key, 0.0)),
                    key=manual_key,
                )

    with st.expander("自然来源周报补充数据", expanded=False):
        st.caption(
            "APP自然量安装数和收入由App页上传的AppsFlyer表自动计算；"
            "达人数据、UGC费用与品牌词搜索量按本周、上周和MTD手动填写。"
            "达人合作费 + UGC专项费用 + 投流费会作为KOL表成本总计，只加入全渠道ROI分母，不计入表内展示的总成本。"
        )
        if web_appsflyer_files:
            st.success("AppsFlyer数据已就绪：APP自然量注册数和收入将自动计算。")
        else:
            st.warning("请先到“App 周报”上传AppsFlyer营收表；该表用于自动计算APP自然量注册数和收入。")
        natural_groups = [
            ("natural_creators", "已发布达人数量"),
            ("natural_exposure", "曝光量"),
            ("natural_brand_search", "WEB品牌词搜索量"),
            ("natural_creator_cost", "达人合作费"),
            ("natural_ugc_cost", "UGC专项费用"),
            ("natural_boost_cost", "投流费"),
        ]
        for prefix, title in natural_groups:
            st.markdown(f"**{title}**")
            cols = st.columns(3)
            for col, (period_key, label) in zip(cols, periods):
                manual_key = f"{prefix}_{period_key}"
                input_values[manual_key] = col.number_input(
                    label, min_value=0.0, value=float(web_saved_manual.get(manual_key, 0.0)),
                    key=manual_key,
                )
        st.session_state["web_manual_current"] = deepcopy(input_values)
        st.session_state["model_fixed_costs"] = {
            period: float(input_values.get(f"model_fixed_cost_{period}", 0.0) or 0.0)
            for period in ("本周", "上周", "MTD")
        }

    st.markdown('<div id="web-targets" class="target-anchor"></div>', unsafe_allow_html=True)
    with st.expander("月度目标设置（每月填写一次）", expanded=False):
        month_key = target_month_end.strftime("%Y-%m")
        all_targets = load_targets()
        month_targets = all_targets.get(month_key, {})
        st.caption(
            f"当前维护月份：{month_key}。金额、人数直接填数值；百分比目标按百分数填写，"
            "例如75%填写75。保存后所有用户默认使用这组目标。"
        )
        target_tab_all, target_tab_sem, target_tab_natural = st.tabs(
            ["全渠道目标", "SEM目标", "自然来源目标"]
        )

        def target_editor(tab, rows_config, values, key):
            with tab:
                metric_order = [metric_key for metric_key, _ in rows_config if metric_key is not None]
                st.caption(
                    f"共 {len(metric_order)} 个可填写目标；蓝灰色分区行只用于区分模块。"
                    "可从Excel复制一整列，粘贴到批量框后一次应用。"
                )
                paste_text = st.text_area(
                    "批量粘贴目标（严格按照下方指标顺序，一行一个）",
                    key=f"{key}_paste_text", height=95,
                )
                if st.button("应用整列目标", key=f"{key}_apply_paste"):
                    lines = [line.strip() for line in paste_text.splitlines() if line.strip()]
                    if len(lines) != len(metric_order):
                        st.error(f"需要粘贴 {len(metric_order)} 个目标，当前识别到 {len(lines)} 个。")
                    else:
                        parsed = {}
                        try:
                            for metric_key, raw in zip(metric_order, lines):
                                value_text = (
                                    raw.split("\t")[-1].replace(",", "").replace("$", "")
                                    .replace("%", "").strip()
                                )
                                parsed[metric_key] = float(value_text)
                        except ValueError:
                            st.error("目标列中存在无法识别的内容，请只粘贴数字、金额或百分比。")
                        else:
                            st.session_state[f"{key}_pasted_values"] = parsed
                            st.session_state[f"{key}_editor_version"] = (
                                st.session_state.get(f"{key}_editor_version", 0) + 1
                            )
                            st.rerun()
                editor_values = {
                    **values,
                    **st.session_state.get(f"{key}_pasted_values", {}),
                }
                edited_frames = []
                current_rows = []
                section_no = 0

                def render_metrics(metric_rows, editor_key):
                    if not metric_rows:
                        return
                    frame = pd.DataFrame([
                        {
                            "_目标键": metric_key,
                            "指标": label,
                            "目标": editor_values.get(metric_key),
                        }
                        for metric_key, label in metric_rows
                    ])
                    edited_frames.append(st.data_editor(
                        frame,
                        column_config={
                            "_目标键": None,
                            "指标": st.column_config.TextColumn("指标", disabled=True),
                            "目标": st.column_config.NumberColumn(
                                "目标", min_value=0.0, format="%.2f"
                            ),
                        },
                        disabled=["指标"],
                        hide_index=True,
                        use_container_width=True,
                        height=min(360, 38 + 36 * len(metric_rows)),
                        key=f"{editor_key}_{st.session_state.get(f'{key}_editor_version', 0)}",
                    ))

                for metric_key, label in rows_config:
                    if metric_key is None:
                        render_metrics(current_rows, f"{key}_section_{section_no}")
                        current_rows = []
                        section_no += 1
                        st.markdown(
                            "<div style='margin:12px 0 6px;padding:10px 14px;"
                            "background:#d8e8f5;border-left:5px solid #4b78c2;"
                            "font-weight:700;color:#244f75;'>"
                            f"{label}</div>",
                            unsafe_allow_html=True,
                        )
                    else:
                        current_rows.append((metric_key, label))
                render_metrics(current_rows, f"{key}_section_{section_no}")

                if not edited_frames:
                    return pd.DataFrame(columns=["_目标键", "指标", "目标"])
                return pd.concat(edited_frames, ignore_index=True)

        edited_all = target_editor(
            target_tab_all, ALL_CHANNEL_TARGET_ROWS,
            month_targets.get("all_channel", {}), f"all_targets_{month_key}"
        )
        edited_sem = target_editor(
            target_tab_sem, SEM_TARGET_ROWS,
            month_targets.get("sem", {}), f"sem_targets_{month_key}"
        )
        edited_natural = target_editor(
            target_tab_natural, NATURAL_TARGET_ROWS,
            month_targets.get("natural_source", {}), f"natural_targets_{month_key}"
        )

        if st.button("保存本月目标", type="primary", key="save_monthly_targets"):
            def clean(frame):
                result = {}
                for row in frame.to_dict("records"):
                    value = row.get("目标")
                    metric_key = str(row.get("_目标键", "")).strip()
                    if metric_key and value is not None and not pd.isna(value):
                        result[metric_key] = float(value)
                return result

            all_targets[month_key] = {
                "all_channel": clean(edited_all),
                "sem": clean(edited_sem),
                "natural_source": clean(edited_natural),
            }
            try:
                save_targets(all_targets, st.secrets, month_key=month_key)
                st.success(f"{month_key}目标已保存，之后会默认使用。")
            except Exception as exc:
                st.error(str(exc))

    # 所有Web手动数据与月度目标填写完成后，再统一暂存。
    web_save_col, web_save_status_col = st.columns([1, 2.2], gap="small")
    with web_save_col:
        web_saved_now = st.button(
            "暂存当前手动数据", key="save_web_manual", use_container_width=True
        )
    if web_saved_now:
        st.session_state["web_manual_saved"] = deepcopy(input_values)
        persist_workspace()
    with web_save_status_col:
        if web_saved_now:
            st.markdown(
                '<div class="inline-save-status">✓ 已暂存到当前浏览器会话；重新上传文件不会丢失。</div>',
                unsafe_allow_html=True,
            )
        elif st.session_state.get("web_manual_saved"):
            st.markdown(
                '<div class="inline-save-status">✓ 当前手动数据已暂存。</div>',
                unsafe_allow_html=True,
            )

    admin_settings = st.container(key="admin_settings")
    with admin_settings.expander("统计规则设置（口径变更时修改）", expanded=False):
        rules = load_rules()
        st.caption(
            "这里修改的是团队共用统计口径。保存后将写入 GitHub；建议先写清变更说明，"
            "并用同一周期生成新旧报告核对。"
        )

        def csv_text(values):
            return "，".join(str(v) for v in (values or []))

        def csv_values(value, keep_blank=False):
            values = [v.strip() for v in str(value).replace("，", ",").split(",")]
            return values if keep_blank else [v for v in values if v]

        field_tabs = st.tabs(["字段对应", "用户与渠道", "消耗与地区"])
        field_frames = {}
        field_names = {
            "registration": "注册数据", "orders": "订单数据",
            "google": "Google消耗", "bing": "Bing消耗",
        }
        with field_tabs[0]:
            st.info("左列是系统标准字段，不要修改；右列填写上传文件中的真实表头。")
            for group, title in field_names.items():
                st.markdown(f"**{title}**")
                mapping = rules.get("fields", {}).get(group, {})
                frame = pd.DataFrame([
                    {"系统标准字段": canonical, "上传文件字段": source}
                    for canonical, source in mapping.items()
                ])
                field_frames[group] = st.data_editor(
                    frame,
                    disabled=["系统标准字段"], hide_index=True,
                    use_container_width=True, key=f"rule_fields_{group}",
                )

        with field_tabs[1]:
            st.caption("新用户统计口径：注册转化周期 = 0。")
            subscription_values = st.text_input(
                "续费对应的末次来源类型（多个用逗号隔开）",
                csv_text(rules.get("subscription", {}).get("source_values", ["AUTO_RENEWAL"])),
            )
            priorities = rules.get("channels", {}).get("cooperation_priority", [])
            priority_map = {item.get("channel"): item.get("prefix", "") for item in priorities}
            kol_prefix = st.text_input("KOL合作渠道前缀", priority_map.get("KOL", "KOL"))
            affiliate_prefix = st.text_input("Affiliate合作渠道前缀", priority_map.get("Affiliate", "AFFILIATE"))
            source_rules = rules.get("channels", {}).get("blank_cooperation_sources", {})
            source_inputs = {}
            for channel in ["SEM", "KOL", "Affiliate", "Unassigned"]:
                source_inputs[channel] = st.text_input(
                    f"合作渠道为空时，{channel}对应末次来源类型",
                    csv_text(source_rules.get(channel, [])), key=f"source_rule_{channel}",
                )
            default_channel = st.selectbox(
                "其他未匹配来源默认归类",
                ["SEO", "KOL", "SEM", "Affiliate", "Unassigned", "Blank"],
                index=["SEO", "KOL", "SEM", "Affiliate", "Unassigned", "Blank"].index(
                    rules.get("channels", {}).get("default_channel", "SEO")
                ),
            )

        with field_tabs[2]:
            google_excludes = st.text_input(
                "Google广告系列排除词（多个用逗号隔开）",
                csv_text(rules.get("sem_cost", {}).get("google_exclude_contains", ["KOL", "generic"])),
            )
            region_rules = rules.get("regions", {})
            english_regions = st.text_area("英语地区国家", csv_text(region_rules.get("english", [])))
            traditional_regions = st.text_area("繁中地区国家", csv_text(region_rules.get("traditional", [])))
            north_america_regions = st.text_input("北美地区国家", csv_text(region_rules.get("north_america", ["美国", "加拿大"])))

        editor_name = st.text_input("修改人", value=rules.get("updated_by", ""), key="rules_updated_by")
        change_note = st.text_input("本次修改说明（必填）", key="rules_change_note")
        if st.button("保存统计规则", type="primary", key="save_report_rules"):
            updated = deepcopy(rules)
            updated.setdefault("fields", {})
            for group, frame in field_frames.items():
                updated["fields"][group] = {
                    str(row["系统标准字段"]).strip(): str(row["上传文件字段"]).strip()
                    for row in frame.to_dict("records")
                    if str(row.get("系统标准字段", "")).strip()
                    and str(row.get("上传文件字段", "")).strip()
                }
            updated["new_user"] = {"field": "注册转化周期", "value": 0}
            updated["subscription"] = {"source_values": csv_values(subscription_values)}
            updated["channels"] = {
                "cooperation_priority": [
                    {"prefix": kol_prefix.strip(), "channel": "KOL"},
                    {"prefix": affiliate_prefix.strip(), "channel": "Affiliate"},
                ],
                "blank_cooperation_sources": {
                    **{channel: csv_values(value) for channel, value in source_inputs.items()},
                    "Auto_Renewal": csv_values(subscription_values),
                    "Blank": [""],
                },
                "default_channel": default_channel,
            }
            updated["sem_cost"] = {"google_exclude_contains": csv_values(google_excludes)}
            updated["regions"] = {
                "english": csv_values(english_regions),
                "traditional": csv_values(traditional_regions),
                "north_america": csv_values(north_america_regions),
            }
            errors = validate_rules(updated)
            if not change_note.strip():
                errors.append("请填写本次修改说明")
            if errors:
                for error in errors:
                    st.error(error)
            else:
                try:
                    save_rules(updated, st.secrets, editor_name, change_note)
                    st.success("统计规则已保存。后续生成报告将使用新规则。")
                except Exception as exc:
                    st.error(str(exc))

    with admin_settings.expander("当前统计口径说明（团队必读）", expanded=False):
        metric_doc = Path(__file__).resolve().parent / "config" / "统计口径说明.md"
        if metric_doc.exists():
            st.markdown(metric_doc.read_text(encoding="utf-8"))
        else:
            st.warning("未找到统计口径说明文件。")

with side_col:
    st.markdown('<div class="panel"><div class="panel-title">报告信息<span>自动保存</span></div>', unsafe_allow_html=True)
    start = st.date_input("开始日期", default_start, key="report_start")
    end = st.date_input("结束日期", default_end, key="report_end")
    st.caption(f"当前周期 · {start:%Y.%m.%d} – {end:%Y.%m.%d}")
    st.markdown('</div>', unsafe_allow_html=True)

    completed = 1 + uploaded_count; readiness = int(completed / 6 * 100)
    task_rows = [("报告周期",True),("注册数据",bool(reg_files)),("订单数据",bool(order_files)),("Google消耗",bool(web_google_use_api or google_files)),("Bing消耗",bool(web_bing_use_api or bing_files)),("AppsFlyer数据",bool(web_appsflyer_files))]
    tasks_html = "".join(f'<div class="task"><b>{"✓" if done else "○"} {name}</b><span class="{"done" if done else ""}">{"已完成" if done else "待上传"}</span></div>' for name,done in task_rows)
    st.markdown(f'<div class="panel"><div class="panel-title">报告准备度<span>{readiness}%</span></div><div class="mini-metrics"><div class="mini-metric"><strong>{readiness}%</strong><small>当前进度</small></div><div class="mini-metric"><strong>{completed} / 6</strong><small>已完成项目</small></div></div><div class="progress-track"><i style="width:{readiness}%"></i></div><div style="height:10px"></div>{tasks_html}</div>', unsafe_allow_html=True)
    st.markdown('<div class="panel"><div class="panel-title">自动化流程<span>1–3分钟</span></div><div class="timeline"><div class="event"><b>数据文件检查</b><span>上传后自动校验必要字段</span></div><div class="event"><b>字段自动识别</b><span>兼容Google与Bing中文字段</span></div><div class="event"><b>报告生成</b><span>输出全渠道 / SEM / SEM分地区 / 自然来源 / 会员类型</span></div></div></div>', unsafe_allow_html=True)
    ready = all([reg_files, order_files, web_google_use_api or google_files, web_bing_use_api or bing_files, web_appsflyer_files]) and start <= end
    generate_clicked = st.button(
        "✦ 开始生成报告" if ready else "请先上传全部必要数据",
        type="primary", disabled=not ready, use_container_width=True,
        key="web_generate",
    )

if start > end:
    with side_col: st.error("开始日期不能晚于结束日期。")

if generate_clicked:
    try:
        with main_col:
            with st.status("正在读取和检查数据……", expanded=True) as status:
                reg = read_uploads(reg_files); st.write(f"注册数据：{len(reg):,} 行")
                orders = read_uploads(order_files); st.write(f"订单数据：{len(orders):,} 行")
                if web_google_use_api:
                    api_start, api_end = google_api_date_window(start, end)
                    google = fetch_google_costs(st.secrets, "web", api_start, api_end)
                    st.write(
                        f"Google消耗（API）：{len(google):,} 行 · "
                        f"{api_start:%Y-%m-%d} 至 {api_end:%Y-%m-%d}"
                    )
                else:
                    google = read_uploads(google_files)
                    st.write(f"Google消耗：{len(google):,} 行")
                if web_bing_use_api:
                    api_start, api_end = google_api_date_window(start, end)
                    bing = fetch_bing_costs(st.secrets, api_start, api_end)
                    st.write(
                        f"Bing消耗（API）：{len(bing):,} 行 · "
                        f"{api_start:%Y-%m-%d} 至 {api_end:%Y-%m-%d}"
                    )
                else:
                    bing = read_uploads(bing_files)
                    st.write(f"Bing消耗：{len(bing):,} 行")
                web_appsflyer = read_app_uploads(web_appsflyer_files, "appsflyer")
                natural_inputs, natural_warnings = appsflyer_natural_metrics(
                    web_appsflyer, start, end
                )
                input_values.update(natural_inputs)
                st.write(f"AppsFlyer自然量数据：{len(web_appsflyer):,} 行")
                # 直接把当前目标配置交给生成引擎。这样刚在网站保存的目标无需等待
                # Streamlit 重新部署，也会立即写入本次生成的 Excel。
                reports, warnings, web_summary = generate_v3_reports(
                    reg, orders, google, bing, None, start, end, input_values,
                    targets=load_targets(), rules=load_rules(),
                )
                warnings = natural_warnings + warnings
                if len(reports) != 1:
                    raise RuntimeError(f"报告生成数量异常：应生成1份，实际生成{len(reports)}份，请刷新页面后重试。")
                st.session_state["reports"] = reports; st.session_state["warnings"] = warnings
                st.session_state["web_total_summary"] = web_summary
                st.session_state["web_report_period"] = (start, end)
                refresh_total_report()
                persist_workspace()
                status.update(label="WEB周报工作簿已生成", state="complete", expanded=False)
    except Exception as exc:
        with main_col: st.exception(exc)

if st.session_state.get("reports"):
    reports = st.session_state["reports"]
    st.markdown(
        "<style>.st-key-save_web_manual,.inline-save-status,.fixed-footer,.page-bottom-spacer{display:none!important}</style>",
        unsafe_allow_html=True,
    )
    with main_col:
        for warning in st.session_state.get("warnings", []): st.warning(warning)
        st.markdown(
            '<div id="report-result"></div><div class="section-label">03 报告已就绪</div>'
            '<div class="section-note">全渠道、SEM、SEM分地区、自然来源和会员类型已合并到同一Excel的不同Sheet。</div>',
            unsafe_allow_html=True,
        )
        filename, content = next(iter(reports.items()))
        st.markdown(
            f'<div class="download-card"><b>WEB周报工作簿</b><br>'
            f'<span>Excel · {len(content)/1024:.1f} KB</span></div>',
            unsafe_allow_html=True,
        )
        st.download_button(
            "下载WEB周报工作簿", content, filename,
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary", use_container_width=True, key="download_web_workbook",
        )
        if st.session_state.get("total_report"):
            total_filename, total_content = st.session_state["total_report"]
            st.markdown(
                f'<div class="download-card"><b>APP&WEB总数据</b><br><span>Excel · {len(total_content)/1024:.1f} KB</span></div>',
                unsafe_allow_html=True,
            )
            st.download_button(
                "单独下载APP&WEB总数据", total_content, total_filename,
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True, key="download_total_report_web",
            )
        else:
            app_period = st.session_state.get("app_report_period")
            if not st.session_state.get("app_total_summary"):
                st.info("APP&WEB总数据尚未生成：请先到App页面生成APP工作簿。")
            elif app_period != (start, end):
                st.info(
                    "APP&WEB总数据尚未生成：App与Web报告周期不一致，"
                    "请使用相同的开始日期和结束日期重新生成其中一端。"
                )

st.markdown('<div class="page-bottom-spacer" aria-hidden="true"></div>', unsafe_allow_html=True)
st.markdown(
    '<div id="help"></div><div class="fixed-footer"><span>'
    '文件临时保存24小时 · 同一工作区链接刷新后可恢复'
    '<a href="#web-targets">跳到月度目标</a></span>'
    '<b>DATA AUTOMATION · 周报工作台</b></div>',
    unsafe_allow_html=True,
)
