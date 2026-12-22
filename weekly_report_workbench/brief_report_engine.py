from __future__ import annotations

from copy import copy
from datetime import date
from io import BytesIO
from pathlib import Path
import re

import pandas as pd
from openpyxl import load_workbook
from openpyxl.comments import Comment

from report_engine import (
    Period,
    aggregate_metrics,
    prepare_data,
    safe_div,
)
from app_report_engine import (
    APPSFLYER_BUY_CHANNELS,
    APPSFLYER_NATURAL_CHANNELS,
    APPSFLYER_REGION_COUNTRIES,
    REGIONS,
    _sum_appsflyer_revenue,
    _sum_cost,
    prepare_app_costs,
    prepare_appsflyer_revenue,
)


ROOT = Path(__file__).resolve().parent
GOOGLE_YOUTUBE_CAMPAIGN = "YM-DG-TW-register-261027"

BRIEF_TEMPLATE = ROOT / "assets" / "数据监控格式.xlsx"


WEB_TEMPLATE_METRICS = {
    "新增注册": "新增注册",
    "注册单价": "注册单价",
    "新用户客单价": "__new_aov",
    "新老用户（除订阅）注册付费率": "注册付费率",
    "新用户注册付费率": "新用户注册付费率",
    "新老用户（除订阅）付费量": "付费量",
    "新老用户（除订阅）营收": "营收",
    "新用户订单量": "新用户订单量",
    "新用户营收": "新用户营收",
    "消耗": "消耗",
    "SEM新老用户ROI（除订阅）": "ROI",
    "SEM新用户ROI": "新用户ROI",
    "全渠道新用户ROI": "__all_channel_new_roi",
}


def _metric_value(frame: pd.DataFrame, all_channel: pd.DataFrame, region: str, key: str) -> float:
    if region not in frame.index:
        return 0.0
    if key == "__new_aov":
        return safe_div(frame.at[region, "新用户营收"], frame.at[region, "新用户订单量"])
    if key == "__all_channel_new_roi":
        revenue = float(all_channel.at[region, "新用户营收"]) if region in all_channel.index else 0.0
        return safe_div(revenue, frame.at[region, "消耗"])
    return float(frame.at[region, key])


def _write_centered_change(ws, row):
    cell = ws.cell(row, 4, f"=IFERROR((B{row}-C{row})/C{row},0)")
    alignment = copy(cell.alignment)
    alignment.horizontal = "center"
    cell.alignment = alignment
    return cell


def _write_web_template_sheet(ws, current, previous, all_current, all_previous):
    ratio_inputs = {
        "注册单价": ("消耗", "新增注册"),
        "__new_aov": ("新用户营收", "新用户订单量"),
        "注册付费率": ("付费量", "新增注册"),
        "新用户注册付费率": ("新用户订单量", "新增注册"),
        "ROI": ("营收", "消耗"),
        "新用户ROI": ("新用户营收", "消耗"),
    }
    for col, label in (("F", "本期全渠道新用户营收"), ("G", "对比期全渠道新用户营收")):
        ws[f"{col}1"] = label
        ws.column_dimensions[col].hidden = True
    for row in range(1, ws.max_row + 1):
        section = ws.cell(row, 1).value
        if not isinstance(section, str) or not section.startswith("SEM-"):
            continue
        region = section.removeprefix("SEM-").strip()
        metric_rows = {}
        next_row = row + 1
        while next_row <= ws.max_row and ws.cell(next_row, 1).value:
            label = str(ws.cell(next_row, 1).value).strip()
            key = WEB_TEMPLATE_METRICS.get(label)
            if key:
                metric_rows[key] = next_row
                now = _metric_value(current, all_current, region, key)
                before = _metric_value(previous, all_previous, region, key)
                if key == "注册单价":
                    number_format = '"$"#,##0.00'
                elif key in {"__new_aov", "营收", "新用户营收", "消耗"}:
                    number_format = '"$"#,##0'
                elif key in {"注册付费率", "新用户注册付费率"}:
                    number_format = "0.00%"
                elif key in {"ROI", "新用户ROI", "__all_channel_new_roi"}:
                    number_format = "0%"
                else:
                    number_format = "#,##0"
                ws.cell(next_row, 2, now).number_format = number_format
                ws.cell(next_row, 3, before).number_format = number_format
                _write_centered_change(ws, next_row).number_format = "0%"
            next_row += 1

        for col, source_col, source in (("B", "F", all_current), ("C", "G", all_previous)):
            for key, (numerator, denominator) in ratio_inputs.items():
                if {key, numerator, denominator} <= metric_rows.keys():
                    ws[f"{col}{metric_rows[key]}"] = (
                        f"=IFERROR({col}{metric_rows[numerator]}/{col}{metric_rows[denominator]},0)"
                    )
            if {"__all_channel_new_roi", "消耗"} <= metric_rows.keys():
                roi_row = metric_rows["__all_channel_new_roi"]
                ws[f"{source_col}{roi_row}"] = (
                    float(source.at[region, "新用户营收"]) if region in source.index else 0
                )
                ws[f"{col}{roi_row}"] = f"=IFERROR({source_col}{roi_row}/{col}{metric_rows['消耗']},0)"


def _app_template_values(google, asa, appsflyer, start: date, end: date) -> dict[str, float]:
    paid_sources = set(APPSFLYER_BUY_CHANNELS)
    google_cost = _sum_cost(google, start, end)
    asa_cost = _sum_cost(asa, start, end)
    paid_revenue = _sum_appsflyer_revenue(appsflyer, start, end, media_sources=paid_sources)
    natural_revenue = _sum_appsflyer_revenue(
        appsflyer, start, end, media_sources=APPSFLYER_NATURAL_CHANNELS
    )
    google_revenue = _sum_appsflyer_revenue(
        appsflyer, start, end, media_sources={"googleadwords_int"}
    )
    asa_revenue = _sum_appsflyer_revenue(
        appsflyer, start, end, media_sources={"Apple Search Ads"}
    )
    values = {
        "APP投放收入": paid_revenue,
        "APP自然量收入": natural_revenue,
        "Google消耗": google_cost,
        "ASA消耗": asa_cost,
        "Google收入（D7）": google_revenue,
        "ASA收入（D7）": asa_revenue,
    }
    for region in REGIONS:
        revenue = _sum_appsflyer_revenue(
            appsflyer, start, end,
            media_sources=paid_sources,
            country=APPSFLYER_REGION_COUNTRIES[region],
        )
        values[f"地区收入_{region}"] = revenue
        region_cost = _sum_cost(google, start, end, region) + _sum_cost(asa, start, end, region)
        values[f"地区消耗_{region}"] = region_cost
    return values


def _write_app_template_sheet(ws, google, asa, appsflyer, current_range, previous_range):
    current = _app_template_values(google, asa, appsflyer, *current_range)
    previous = _app_template_values(google, asa, appsflyer, *previous_range)
    row_keys = {
        2: "APP投放收入", 3: "APP自然量收入", 13: "Google收入（D7）", 14: "ASA收入（D7）",
        16: "地区收入_印度", 17: "地区收入_印度尼西亚", 18: "地区收入_台湾", 19: "地区收入_韩国",
    }
    formulas = {
        4: "SUM({col}2:{col}3)", 9: "IFERROR({col}12/SUM({cost}10:{cost}11),0)",
        10: "IFERROR({col}13/{cost}10,0)", 11: "IFERROR({col}14/{cost}11,0)", 12: "{col}2",
        20: "{col}12-SUM({col}16:{col}19)",
        **{row: f"IFERROR({{col}}{row-6}/{{cost}}{row},0)" for row in range(22, 26)},
    }
    cost_rows = {10: "Google消耗", 11: "ASA消耗"}
    for row, region in enumerate(("印度", "印度尼西亚", "台湾", "韩国"), 22):
        cost_rows[row] = f"地区消耗_{region}"
    for col, cost, values in (("B", "F", current), ("C", "G", previous)):
        ws.column_dimensions[cost].hidden = True
        ws[f"{cost}8"] = "本期消耗" if col == "B" else "对比期消耗"
        for row, key in cost_rows.items():
            ws[f"{cost}{row}"] = values[key]
        for row, key in row_keys.items():
            ws[f"{col}{row}"] = values[key]
        for row, formula in formulas.items():
            ws[f"{col}{row}"] = "=" + formula.format(col=col, cost=cost)
    for row in row_keys.keys() | formulas.keys():
        _write_centered_change(ws, row)


def _first_column(frame: pd.DataFrame, candidates: tuple[str, ...]) -> str | None:
    return next((column for column in candidates if column in frame.columns), None)


def _normalize_google_campaign(frame: pd.DataFrame) -> pd.DataFrame:
    aliases = {
        "date": ("天", "日期", "Day", "Date"),
        "campaign": ("广告系列", "Campaign", "Campaign name"),
        "ad_group": ("广告单元", "广告组", "Ad group", "Ad group name"),
        "cost": ("费用", "花费", "Cost", "Spend"),
        "conversion_value": ("转化价值", "Conversions value", "Conversion value"),
    }
    result = frame.copy()
    for target, candidates in aliases.items():
        if target in result.columns:
            continue
        source = _first_column(result, candidates)
        if source:
            result = result.rename(columns={source: target})
    required = ["date", "campaign", "cost", "conversion_value"]
    missing = [column for column in required if column not in result.columns]
    if missing:
        raise ValueError(
            "Google前台ROI数据缺少字段：" + "、".join(missing)
            + "。API模式会自动读取；手动文件需包含广告系列、费用和转化价值。"
        )
    if "ad_group" not in result.columns:
        result["ad_group"] = ""
    result["date"] = pd.to_datetime(result["date"], errors="coerce")
    for column in ("cost", "conversion_value"):
        result[column] = pd.to_numeric(
            result[column].astype(str).str.replace(",", "", regex=False).str.replace(r"[^0-9.\-]", "", regex=True),
            errors="coerce",
        ).fillna(0.0)
    result["campaign"] = result["campaign"].fillna("").astype(str).str.strip()
    result["ad_group"] = result["ad_group"].fillna("").astype(str).str.strip()
    return result[result["date"].notna() & result["campaign"].ne("")].copy()


def _source_mask(frame: pd.DataFrame, source_field: str | None, ad_groups: set[str], utm_source: str) -> pd.Series:
    if source_field is None:
        return pd.Series(False, index=frame.index)
    source = frame[source_field].fillna("").astype(str).str.strip().str.casefold()
    accepted = {value.casefold() for value in ad_groups if value}
    if not accepted:
        return pd.Series(False, index=frame.index)
    # Bing's ES keyword is also the suffix of Google's YMES keyword.
    pattern = "|".join(
        r"(?<!ym)eshomepage1" if keyword == "eshomepage1" else re.escape(keyword)
        for keyword in sorted(accepted)
    )
    platform_pattern = rf"(?:^|[?&])utm_source={re.escape(utm_source.casefold())}(?=$|[&#])"
    return source.str.contains(pattern, regex=True) & source.str.contains(platform_pattern, regex=True)


def _campaign_backend_rows(
    reg, orders, google_campaign, campaign_mappings: list[tuple[str, set[str]]],
    start: date, end: date, new_only: bool, utm_source: str,
):
    period_google = google_campaign[google_campaign["date"].dt.date.between(start, end)]
    reg_source = _first_column(reg, ("末次落地页",))
    order_source = _first_column(orders, ("末次落地页",))
    rows = []
    for campaign, ad_groups in campaign_mappings:
        campaign_source = "Youtube" if utm_source == "google_sem" and campaign == GOOGLE_YOUTUBE_CAMPAIGN else utm_source
        campaign_google = period_google[
            period_google["campaign"].fillna("").astype(str).str.strip().eq(campaign)
        ]
        spend = float(campaign_google["cost"].sum())
        conversion_value = float(campaign_google["conversion_value"].sum())
        reg_mask = (
            reg["注册时间"].dt.date.between(start, end)
            & reg["__web"]
            & _source_mask(reg, reg_source, ad_groups, campaign_source)
        )
        order_mask = (
            orders["订单生成时间"].dt.date.between(start, end)
            & orders["__web"]
            & _source_mask(orders, order_source, ad_groups, campaign_source)
        )
        if "合作渠道" in orders.columns:
            order_mask &= orders["合作渠道"].fillna("").astype(str).str.strip().eq("")
        if new_only:
            order_mask &= orders["注册转化周期"].eq(0)
        else:
            if "末次来源类型" in orders.columns:
                order_mask &= ~orders["末次来源类型"].fillna("").astype(str).str.upper().eq("AUTO_RENEWAL")
        backend_orders = orders.loc[order_mask]
        revenue = float(backend_orders["订单金额"].sum())
        rows.append({
            "广告系列": campaign,
            "后台注册": int(reg_mask.sum()),
            "后台订单量": int(order_mask.sum()),
            "消耗": spend,
            "后台营收": revenue,
            "前台转化价值": conversion_value,
            "广告单元": "、".join(sorted(ad_groups)),
        })
    return rows, reg_source, order_source


def _split_ad_groups(value) -> set[str]:
    return {
        item.strip()
        for item in re.split(r"[、,，;/；|\n]+", str(value or ""))
        if item.strip()
    }


def _template_campaign_mappings(ws, start_row: int, end_row: int) -> list[tuple[str, set[str]]]:
    mappings = []
    for row in range(start_row, end_row + 1):
        campaign = str(ws.cell(row, 1).value or "").strip()
        if campaign:
            mappings.append((campaign, _split_ad_groups(ws.cell(row, 8).value)))
    return mappings


def _bing_campaign_roas(bing, start, end):
    column = _first_column(bing, (
        "ReturnOnAdSpend", "广告投资回报率", "Return on ad spend", "ROAS",
    ))
    if column is None:
        return {}
    period = bing.loc[bing["date"].dt.date.between(start, end)].copy()
    raw = period[column].astype("string").str.strip()
    percent = raw.str.endswith(("%", "％"), na=False)
    roas = pd.to_numeric(raw.str.rstrip("%％").str.replace(",", "", regex=False), errors="coerce")
    period["roas"] = roas.astype(float).where(~percent, roas / 100)
    result = {}
    for campaign, rows in period.groupby("campaign"):
        spend = rows["cost"]
        if spend.sum() > 0 and rows.loc[spend.ne(0), "roas"].notna().all():
            result[campaign] = float((spend * rows["roas"]).sum() / spend.sum())
    return result


def _write_front_back_roi_sheet(ws, reg, orders, google_campaign, bing, start: date, end: date):
    # Refresh campaign mappings in the exported sheet using the existing template layout.
    ws.title = "前后台ROI对比"
    for row in (5, 12):
        for target in (row, row + 1):
            for col in (1, 8):
                ws.cell(target, col).value = ws.cell(target + 1, col).value
        ws.cell(row + 2, 1, "YM-es-search-CV-1125homepage系列")
        ws.cell(row + 2, 8, "YMEShomepage1")
        tools_row = row + 3
        for col in range(1, 9):
            ws.cell(tools_row, col)._style = copy(ws.cell(tools_row - 1, col)._style)
        ws.cell(tools_row, 1).value = "YM-CN-search-CT-tail-1218tools系列"
        ws.cell(tools_row, 8).value = "HKtools1、HKtools2"
    for row in range(18, 23):
        for col in range(1, 9):
            source = ws.cell(row + 1, col)
            target = ws.cell(row, col)
            target.value = source.value
            target._style = copy(source._style)
        ws.row_dimensions[row].height = ws.row_dimensions[row + 1].height
    for row in (23, 30):
        for col in range(1, 9):
            ws.cell(row, col)._style = copy(ws.cell(row - 1, col)._style)
        ws.cell(row, 1, "YM-ES-search-TCPA-1204-homepage")
        ws.cell(row, 8, "EShomepage1")
    for row in (24, 31):
        for col in range(1, 9):
            ws.cell(row, col)._style = copy(ws.cell(row - 1, col)._style)
        ws.cell(row, 1, "YM-WW-search-TCPA-1218-tools")
        ws.cell(row, 8, "Globaltools1")

    google_campaign = _normalize_google_campaign(google_campaign)
    bing_campaign = bing.rename(columns={"stat_date": "date", "ad_campaign": "campaign"})
    bing_campaign = bing_campaign.assign(
        campaign=bing_campaign["campaign"].fillna("").astype(str).str.strip(),
        conversion_value=0.0,
    )
    bing_roas = _bing_campaign_roas(bing_campaign, start, end)
    sections = (
        (3, 8, "除订阅", False, google_campaign, "Google"),
        (10, 15, "新用户", True, google_campaign, "Google"),
        (19, 24, "除订阅", False, bing_campaign, "Bing"),
        (26, 31, "新用户", True, bing_campaign, "Bing"),
    )
    headers = ["广告系列", "后台注册", "后台订单量", "消耗", "后台营收", "后台ROI", "Google前台ROI", "广告单元"]
    source_fields = (None, None)
    ws.column_dimensions["I"].hidden = True
    for header_row, last_row, label, new_only, performance, platform in sections:
        first_row = header_row + 1
        mappings = _template_campaign_mappings(ws, first_row, last_row)
        rows, reg_source, order_source = _campaign_backend_rows(
            reg, orders, performance, mappings, start, end, new_only,
            {"Google": "google_sem", "Bing": "Bing_Ads"}[platform],
        )
        source_fields = (reg_source, order_source)
        ws.cell(header_row, 1, f"{start:%m.%d}-{end:%m.%d}({label})")
        ws.cell(header_row, 8, "末次落地页关键词")
        ws.cell(header_row, 7, f"{platform}前台ROI")
        for row, values in zip(range(first_row, last_row + 1), rows):
            for column, key in enumerate(headers[1:5], 2):
                ws.cell(row, column, values[key])
            ws.cell(row, 5).number_format = '"$"#,##0.00'
            ws.cell(row, 6, f"=IFERROR(E{row}/D{row},0)")
            if platform == "Google":
                if values["广告系列"] == GOOGLE_YOUTUBE_CAMPAIGN:
                    ws.cell(row, 8).comment = Comment("该 Google 系列按 utm_source=Youtube 归因。", "周报工作台")
                ws.cell(header_row, 9, "Google前台转化价值")
                ws.cell(row, 9, values["前台转化价值"])
                ws.cell(row, 7, f"=IFERROR(I{row}/D{row},0)")
            else:
                cell = ws.cell(row, 7)
                cell.value = bing_roas.get(values["广告系列"])
                cell.number_format = "0.00%"
    return source_fields


def generate_monday_friday_brief(
    web_reg, web_orders, web_google, web_bing,
    app_google, app_asa, app_appsflyer, web_google_campaign,
    current_start: date, current_end: date,
    previous_start: date, previous_end: date,
):
    if current_start > current_end or previous_start > previous_end:
        raise ValueError("开始日期不能晚于结束日期。")
    if (current_end - current_start).days != (previous_end - previous_start).days:
        raise ValueError("本期与对比期必须保持相同天数。")

    web_reg, web_orders, web_google, web_bing, warnings = prepare_data(
        web_reg, web_orders, web_google, web_bing
    )
    hk_tw_campaigns = {
        "YM-CN-Pmax-CT-1020",
        "YM-CN-search-CV-tail-0907homepage系列",
    }
    web_google = web_google.loc[
        web_google["地区"].ne("港澳台")
        | web_google["广告系列"].astype("string").str.strip().isin(hk_tw_campaigns)
    ]
    non_subscription_orders = web_orders[
        ~web_orders["末次来源类型"].fillna("").astype(str).str.upper().eq("AUTO_RENEWAL")
    ].copy()
    current = aggregate_metrics(
        web_reg, non_subscription_orders, web_google, web_bing,
        Period("本期", current_start, current_end), "SEM",
    )
    previous = aggregate_metrics(
        web_reg, non_subscription_orders, web_google, web_bing,
        Period("对比期", previous_start, previous_end), "SEM",
    )
    all_current = aggregate_metrics(
        web_reg, web_orders, web_google, web_bing,
        Period("本期", current_start, current_end), "全渠道",
    )
    all_previous = aggregate_metrics(
        web_reg, web_orders, web_google, web_bing,
        Period("对比期", previous_start, previous_end), "全渠道",
    )

    app_google, _, app_asa, app_warnings = prepare_app_costs(
        app_google,
        pd.DataFrame(columns=["date", "region", "cost"]),
        app_asa,
    )
    app_appsflyer, revenue_warnings = prepare_appsflyer_revenue(app_appsflyer)
    warnings.extend(app_warnings)
    warnings.extend(revenue_warnings)

    if not BRIEF_TEMPLATE.exists():
        raise FileNotFoundError(f"找不到数据监控模板：{BRIEF_TEMPLATE}")
    # 直接复用业务模板，保留原始工作表结构、字体、颜色、边框和数字格式。
    workbook = load_workbook(BRIEF_TEMPLATE)
    _write_web_template_sheet(
        workbook["Web-分地区"], current, previous, all_current, all_previous
    )
    _write_app_template_sheet(
        workbook["App-SEM"], app_google, app_asa, app_appsflyer,
        (current_start, current_end), (previous_start, previous_end),
    )
    roi_sheet = workbook["Google前后台ROI对比"]
    reg_source, order_source = _write_front_back_roi_sheet(
        roi_sheet,
        web_reg, web_orders, web_google_campaign, web_bing, current_start, current_end,
    )
    if any(roi_sheet.cell(row, 1).value and roi_sheet.cell(row, 7).value is None
           for row in (*range(20, 25), *range(27, 32))):
        warnings.append("部分 Bing 广告系列缺少本期有效的广告投资回报率，前台 ROI 留空。")
    if not reg_source:
        warnings.append("注册表缺少“末次落地页”字段，前后台ROI对比表的后台注册将显示为0。")
    if not order_source:
        warnings.append("订单表缺少“末次落地页”字段，前后台ROI对比表的后台订单和营收将显示为0。")
    output = BytesIO()
    workbook.save(output)
    return (
        f"周一周五数据简报_{current_start:%Y%m%d}-{current_end:%Y%m%d}.xlsx",
        output.getvalue(),
        warnings,
    )
