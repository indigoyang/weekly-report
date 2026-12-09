from __future__ import annotations

from collections import defaultdict
from copy import copy, deepcopy
from datetime import date, timedelta
from importlib.util import module_from_spec, spec_from_file_location
from io import BytesIO
from pathlib import Path
import json

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from report_engine import blank_mask, prepare_data, safe_div, web_mask


ROOT = Path(__file__).resolve().parent
WEEKLY = ROOT / "vendor"
REGION_TEMPLATE = ROOT / "assets" / "周报SEM分地区-新.xlsx"
NATURAL_TEMPLATE = ROOT / "assets" / "自然来源表格.xlsx"
MONTHLY_TARGETS_FILE = ROOT / "config" / "monthly_targets.json"
REPORT_RULES_FILE = ROOT / "config" / "report_rules.json"

ENGLISH = {
    "美国", "英国", "澳大利亚", "加拿大", "印度", "其他", "越南", "沙特", "沙特阿拉伯",
    "阿联酋", "阿拉伯联合酋长国", "荷兰", "缅甸", "土耳其", "埃及", "卡塔尔", "瑞典",
    "科威特", "柬埔寨", "巴基斯坦", "瑞士", "意大利",
}
TRADITIONAL = {"中国香港", "中国澳门", "中国台湾", "香港", "澳门", "台湾", "港澳台"}
CORE_REGIONS = {
    "印度": {"印度"}, "美国": {"美国"}, "港澳台": TRADITIONAL,
    "印度尼西亚": {"印度尼西亚"}, "马来西亚": {"马来西亚"},
}
ACTIVE_RULES = {}


def _configure_rules(rules=None):
    """载入本次生成使用的规则，并刷新依赖地区集合。"""
    global ACTIVE_RULES, ENGLISH, TRADITIONAL, CORE_REGIONS
    if rules is None and REPORT_RULES_FILE.exists():
        with REPORT_RULES_FILE.open("r", encoding="utf-8") as f:
            rules = json.load(f)
    ACTIVE_RULES = rules or {}
    region_rules = ACTIVE_RULES.get("regions", {})
    if region_rules.get("english"):
        ENGLISH = set(region_rules["english"])
    if region_rules.get("traditional"):
        TRADITIONAL = set(region_rules["traditional"])
    north_america = set(region_rules.get("north_america", ["美国", "加拿大"]))
    CORE_REGIONS = {
        "印度": {"印度"}, "美国": {"美国"}, "港澳台": TRADITIONAL,
        "印度尼西亚": {"印度尼西亚"}, "马来西亚": {"马来西亚"},
    }
    return north_america


def _apply_field_mappings(reg, orders, google, bing):
    frames = {"registration": reg.copy(), "orders": orders.copy(), "google": google.copy(), "bing": bing.copy()}
    mappings = ACTIVE_RULES.get("fields", {})
    warnings = []
    for group, frame in frames.items():
        rename = {}
        for canonical, source in mappings.get(group, {}).items():
            source = str(source).strip()
            if canonical not in frame.columns and source in frame.columns:
                rename[source] = canonical
                if source != canonical:
                    warnings.append(f"{group}字段“{source}”已按规则识别为“{canonical}”。")
        frames[group] = frame.rename(columns=rename)
    return frames["registration"], frames["orders"], frames["google"], frames["bing"], warnings


def _new_user_mask(frame):
    return pd.to_numeric(frame["注册转化周期"], errors="coerce").eq(0)
    return frame[field].fillna("").astype(str).str.strip().eq(str(value).strip())


def _source_values(channel):
    values = ACTIVE_RULES.get("channels", {}).get("blank_cooperation_sources", {}).get(channel, [])
    return [str(value).strip().upper() for value in values]


def _load(name: str, filename: str):
    spec = spec_from_file_location(name, WEEKLY / filename)
    module = module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


ALL_MOD = _load("v3_all_original", "v3_weekly_all_report.py")
SEM_MOD = _load("v3_sem_original", "v3_weekly_sem_report.py")
REGION_MOD = _load("v3_region_original", "v3_weekly_sem_by_region.py")


def _dates(start: date, end: date):
    return ALL_MOD.calculate_dates(start, end)


def _between(series, start, end):
    return pd.to_datetime(series, errors="coerce").dt.date.between(start, end)


def _number(series):
    return pd.to_numeric(
        series.astype(str).str.replace(",", "", regex=False).str.replace(r"[^0-9.\-]", "", regex=True),
        errors="coerce",
    ).fillna(0)


def _prepare(reg, orders, google, bing):
    reg, orders, google, bing, warnings = prepare_data(reg, orders, google, bing)
    for field in ("用户注册时间", "支付时间"):
        if field in orders:
            orders[field] = pd.to_datetime(orders[field], errors="coerce")
    if "用户注册时间" not in orders:
        orders["用户注册时间"] = orders["订单生成时间"]
        warnings.append("订单表缺少用户注册时间，D7已临时使用订单生成时间；建议补充该字段。")
    for field in ("末次来源", "末次来源类型", "合作渠道", "渠道类型", "支付位置"):
        if field not in orders:
            orders[field] = ""
    for field in ("渠道类型", "广告来源"):
        if field not in reg:
            reg[field] = ""
    return reg, orders, google, bing, warnings


def _attrib(orders):
    coop = orders["合作渠道"].fillna("").astype(str).str.strip().str.upper()
    source = orders["末次来源类型"].fillna("").astype(str).str.strip().str.upper()
    default_channel = ACTIVE_RULES.get("channels", {}).get("default_channel", "SEO")
    out = pd.Series(default_channel, index=orders.index, dtype="object")
    priorities = ACTIVE_RULES.get("channels", {}).get("cooperation_priority", [
        {"prefix": "KOL", "channel": "KOL"},
        {"prefix": "AFFILIATE", "channel": "Affiliate"},
    ])
    for item in priorities:
        prefix = str(item.get("prefix", "")).strip().upper()
        if prefix:
            out[coop.str.startswith(prefix)] = item.get("channel", default_channel)
    blank = coop.eq("")
    channel_rules = ACTIVE_RULES.get("channels", {}).get("blank_cooperation_sources", {
        "SEM": ["SEM"], "KOL": ["KOL", "DIRECT", "SOCIAL_ORGANIC"],
        "Affiliate": ["AFFILIATE"], "Auto_Renewal": ["AUTO_RENEWAL"],
        "Unassigned": ["UNASSIGNED"], "Blank": [""],
    })
    channel_rules = dict(channel_rules)
    subscription_values = ACTIVE_RULES.get("subscription", {}).get("source_values")
    if subscription_values is not None:
        channel_rules["Auto_Renewal"] = subscription_values
    for channel, values in channel_rules.items():
        normalized = [str(value).strip().upper() for value in values]
        if channel == "Affiliate":
            matched = pd.Series(False, index=orders.index)
            for value in normalized:
                matched |= source.str.startswith(value)
        else:
            matched = source.isin(normalized)
        out[blank & matched] = channel
    return out


def _google_period(google, start, end):
    g = google[_between(google["天"], start, end)].copy()
    campaign = g["广告系列"].fillna("").astype(str)
    excluded = ACTIVE_RULES.get("sem_cost", {}).get("google_exclude_contains", ["KOL", "generic"])
    mask = pd.Series(False, index=g.index)
    for keyword in excluded:
        if str(keyword).strip():
            mask |= campaign.str.contains(str(keyword).strip(), case=False, regex=False)
    return g[~mask]


def _google_total_from_period(g):
    """汇总已按周期和广告系列过滤后的 Google 原始消耗。"""
    total_rows = g["地理位置"].fillna("").astype(str).eq("总计：地理位置")
    if total_rows.any():
        return float(g.loc[total_rows, "费用"].sum())
    return float(g[~g["地理位置"].fillna("").astype(str).str.startswith("总计")]["费用"].sum())


def _google_to_seo_adjustment(start, end):
    """Google 转 SEO 的周调整额按自然日均分，便于处理跨月 MTD。"""
    config = ACTIVE_RULES.get("cost_reclassification", {})
    weekly_amount = float(config.get("google_to_seo_weekly", config.get("google_to_seo", 0)) or 0)
    days = max((end - start).days + 1, 0)
    return weekly_amount * days / 7


def _bing_period(bing, start, end):
    return bing[_between(bing["stat_date"], start, end)].copy()


def _costs(google, bing, start, end):
    g = _google_period(google, start, end)
    b = _bing_period(bing, start, end)
    google_total = _google_total_from_period(g)
    # 固定成本重分类：从 Google/SEM 成本转入 SEO 外链成本。
    # 同一笔金额会在生成全渠道报表时加回 SEO，因此总成本不变。
    google_to_seo = _google_to_seo_adjustment(start, end)
    google_total -= google_to_seo
    bing_total = float(b.loc[b["ad_campaign"].fillna("").astype(str).ne("Search total"), "cost"].sum())
    return g, b, google_total, bing_total


def _mobile_cost(mobile, start, end):
    if mobile is None or mobile.empty:
        return 0.0
    cols = list(mobile.columns)
    date_col = next((c for c in cols if "日期" in str(c) or str(c).lower() in {"date", "day"}), cols[0])
    cost_col = next((c for c in cols if "消耗" in str(c) or "花费" in str(c) or str(c).lower() in {"cost", "spend"}), cols[-1])
    return float(_number(mobile.loc[_between(mobile[date_col], start, end), cost_col]).sum())


def _sem_orders(orders, start, end, date_field="订单生成时间"):
    mask = _between(orders[date_field], start, end) & orders["__web"]
    sem_sources = _source_values("SEM") or ["SEM"]
    return orders[mask & blank_mask(orders["合作渠道"]) & orders["末次来源类型"].fillna("").astype(str).str.strip().str.upper().isin(sem_sources)].copy()


def _sem_period(orders, google, bing, mobile, start, end):
    o = _sem_orders(orders, start, end)
    g, b, gc, bc = _costs(google, bing, start, end)
    mobile_cost = _mobile_cost(mobile, start, end)
    source = o["末次来源"].fillna("").astype(str).str.strip().str.upper()
    new = o[_new_user_mask(o)]
    new_source = new["末次来源"].fillna("").astype(str).str.strip().str.upper()
    d7 = _sem_orders(orders, start, end, "用户注册时间")
    d7 = d7[d7["注册转化周期"].between(0, 7)]
    d7_start, d7_end = start - timedelta(days=7), end - timedelta(days=7)
    _, _, d7_gc, d7_bc = _costs(google, bing, d7_start, d7_end)
    d7_mobile = _mobile_cost(mobile, d7_start, d7_end)
    def rev(frame, countries=None):
        if countries is not None: frame = frame[frame["国家"].isin(countries)]
        return float(frame["订单金额"].sum())
    result = {
        "total_revenue": rev(o), "all_user_non_subscription_revenue": rev(o),
        "mobile_revenue": rev(o[o["支付端口"].fillna("").astype(str).str.contains("移动")]),
        "new_user_revenue": rev(new),
        "mobile_new_user_revenue": rev(new[new["支付端口"].fillna("").astype(str).str.contains("移动")]),
        "bing_revenue": rev(new[new_source.eq("BING_ADS")]),
        "google_revenue": rev(new[new_source.eq("GOOGLE_SEM") | new_source.eq("")]),
        "bing_all_user_revenue": rev(o[source.eq("BING_ADS")]),
        "google_all_user_revenue": rev(o[source.eq("GOOGLE_SEM") | source.eq("")]),
        "d7_revenue": rev(d7),
        "d7_pc_revenue": rev(d7[d7["支付端口"].fillna("").astype(str).str.contains("pc|其他", case=False, regex=True)]),
        "d7_h5_revenue": rev(d7[d7["支付端口"].fillna("").astype(str).str.contains("移动")]),
        "google_cost": gc, "bing_cost": bc, "total_cost": gc + bc,
        "mobile_cost": mobile_cost, "pc_cost": gc + bc - mobile_cost,
        "d7_total_cost": d7_gc + d7_bc, "d7_mobile_cost": d7_mobile,
        "d7_pc_cost": d7_gc + d7_bc - d7_mobile,
    }
    region_keys = {"us": {"美国"}, "in": {"印度"}, "tw": TRADITIONAL, "id": {"印度尼西亚"}, "my": {"马来西亚"}}
    google_geo = {"us": {"美国"}, "in": {"印度"}, "tw": {"台湾", "香港", "澳门"}, "id": {"印度尼西亚"}, "my": {"马来西亚"}}
    bing_geo = {"us": {"United States"}, "in": {"India"}, "tw": {"Taiwan", "Hong Kong SAR", "Macao SAR"}, "id": {"Indonesia"}, "my": {"Malaysia"}}
    b_detail = b[b["ad_campaign"].fillna("").astype(str).ne("Search total")]
    for key, countries in region_keys.items():
        result[f"rev_{key}"] = rev(new, countries)
        result[f"all_rev_{key}"] = rev(o, countries)
        result[f"google_cost_{key}"] = float(g.loc[g["地理位置"].isin(google_geo[key]), "费用"].sum())
        result[f"bing_cost_{key}"] = float(b_detail.loc[b_detail["region"].isin(bing_geo[key]), "cost"].sum())
    return result


def _all_metrics(reg, orders, google, bing, dates, inputs):
    m = defaultdict(float)
    orders = orders.copy(); orders["收入归因"] = _attrib(orders)
    periods = {
        "本周": (dates["this_week_start"], dates["this_week_end"]),
        "上周": (dates["last_week_start"], dates["last_week_end"]),
        "MTD": (dates["month_start"], dates["month_end"]),
    }
    for label, (start, end) in periods.items():
        r = reg[_between(reg["注册时间"], start, end) & reg["__web"]]
        o = orders[_between(orders["订单生成时间"], start, end) & orders["__web"]]
        registered_o = orders[_between(orders["用户注册时间"], start, end) & orders["__web"]]
        new = o[_new_user_mask(o)]
        non_sub = o[o["收入归因"].ne("Auto_Renewal")]
        sub = o[o["收入归因"].eq("Auto_Renewal")]
        pc_o = o["支付端口"].fillna("").astype(str).str.contains("pc|其他", case=False, regex=True)
        h5_o = o["支付端口"].fillna("").astype(str).str.contains("移动")
        pc_r = r["注册端口"].fillna("").astype(str).str.contains("pc|其他", case=False, regex=True)
        h5_r = r["注册端口"].fillna("").astype(str).str.contains("移动")
        m[f"新增注册_{label}"] = len(r); m[f"付费量_{label}"] = len(o)
        m[f"注册PC端_{label}"] = int(pc_r.sum()); m[f"注册移动端_{label}"] = int(h5_r.sum())
        m[f"新用户付费量PC端_{label}"] = int(new["支付端口"].fillna("").astype(str).str.contains("pc|其他", case=False, regex=True).sum())
        m[f"新用户付费量移动端_{label}"] = int(new["支付端口"].fillna("").astype(str).str.contains("移动").sum())
        for prefix, frame in [("营收", new), ("除订阅营收", non_sub), ("订阅营收", sub)]:
            m[f"{prefix}PC端_{label}"] = float(frame.loc[frame["支付端口"].fillna("").astype(str).str.contains("pc|其他", case=False, regex=True), "订单金额"].sum())
            m[f"{prefix}移动端_{label}"] = float(frame.loc[frame["支付端口"].fillna("").astype(str).str.contains("移动"), "订单金额"].sum())
        m[f"总营收_{label}"] = float(new["订单金额"].sum())
        m[f"除订阅总营收_{label}"] = float(non_sub["订单金额"].sum())
        m[f"含订阅总营收_{label}"] = float(o["订单金额"].sum())
        d0 = registered_o[_new_user_mask(registered_o)]
        d7 = registered_o[registered_o["注册转化周期"].between(0, 7)]
        m[f"D0营收_{label}"] = float(d0["订单金额"].sum())
        m[f"D7_SEM营收_{label}"] = float(d7.loc[d7["收入归因"].eq("SEM"), "订单金额"].sum())
        for channel in ["SEM", "KOL", "Affiliate", "SEO", "Unassigned", "Blank"]:
            m[f"{channel}营收_{label}"] = float(new.loc[new["收入归因"].eq(channel), "订单金额"].sum())
            m[f"新老除订阅_{channel}营收_{label}"] = float(non_sub.loc[non_sub["收入归因"].eq(channel), "订单金额"].sum())
        m[f"归因总营收_{label}"] = float(new["订单金额"].sum())
        north_america = set(ACTIVE_RULES.get("regions", {}).get("north_america", ["美国", "加拿大"]))
        for name, countries in [("英语", ENGLISH), ("繁中", TRADITIONAL), ("北美", north_america), ("印度", {"印度"})]:
            m[f"地区营收_{name}_{label}"] = float(new.loc[new["国家"].isin(countries), "订单金额"].sum())
            m[f"新老除订阅地区_{name}_{label}"] = float(non_sub.loc[non_sub["国家"].isin(countries), "订单金额"].sum())
            m[f"订阅地区_{name}_{label}"] = float(sub.loc[sub["国家"].isin(countries), "订单金额"].sum())
        m[f"地区营收_其他地区_{label}"] = m[f"总营收_{label}"]-m[f"地区营收_英语_{label}"]-m[f"地区营收_繁中_{label}"]
        m[f"新老除订阅地区_其他_{label}"] = m[f"除订阅总营收_{label}"]-m[f"新老除订阅地区_英语_{label}"]-m[f"新老除订阅地区_繁中_{label}"]
        m[f"订阅地区_其他_{label}"] = float(sub["订单金额"].sum())-m[f"订阅地区_英语_{label}"]-m[f"订阅地区_繁中_{label}"]
        g, b, gc, bc = _costs(google, bing, start, end)
        m[f"SEM消耗_{label}"] = gc + bc
        # 地区消耗与原脚本一致：英语/繁中/其他。
        g_en = float(g.loc[g["地理位置"].isin(ENGLISH), "费用"].sum())
        g_tc = float(g.loc[g["地理位置"].isin({"香港", "台湾", "澳门"}), "费用"].sum())
        b_en_names = {"United States","Canada","India","Vietnam","United Arab Emirates","Myanmar","Türkiye","State of Qatar","Sweden","Kuwait","Kingdom of Cambodia","Switzerland"}
        b_tc_names = {"Hong Kong SAR","Macao SAR","Taiwan"}
        b_en = float(b.loc[b["region"].isin(b_en_names), "cost"].sum()); b_tc = float(b.loc[b["region"].isin(b_tc_names), "cost"].sum())
        m[f"SEM消耗_英语_{label}"] = g_en+b_en; m[f"SEM消耗_繁中_{label}"] = g_tc+b_tc
        # 地区ROI使用重分类前的真实广告消耗。Google转SEO的金额只影响
        # 总表成本分类，不能全部落到“其他地区”并压低其ROI分母。
        raw_google_total = _google_total_from_period(g)
        m[f"SEM消耗_其他_{label}"] = raw_google_total+bc-g_en-b_en-g_tc-b_tc
        m[f"PC流量_{label}"] = inputs.get(f"pc_flow_{label}", 0); m[f"H5流量_{label}"] = inputs.get(f"h5_flow_{label}", 0)
        m[f"流量_{label}"] = m[f"PC流量_{label}"] + m[f"H5流量_{label}"]
    return m


def _natural_metrics(reg, orders, dates, inputs):
    """KOL周报：WEB按KOL口径自动统计，其余数据由页面手动补充。"""
    if "末次来源类型" not in reg.columns:
        raise ValueError("自然来源周报需要注册数据字段：末次来源类型")

    result = defaultdict(float)
    attributed = orders.copy()
    attributed["收入归因"] = _attrib(attributed)
    kol_sources = {"KOL", "DIRECT", "SOCIAL_ORGANIC"}
    periods = {
        "本周": (dates["this_week_start"], dates["this_week_end"]),
        "上周": (dates["last_week_start"], dates["last_week_end"]),
        "MTD": (dates["month_start"], dates["month_end"]),
    }
    for label, (period_start, period_end) in periods.items():
        period_reg = reg[_between(reg["注册时间"], period_start, period_end) & reg["__web"]]
        last_source = period_reg["末次来源类型"].fillna("").astype(str).str.strip().str.upper()
        web_kol_reg = int(last_source.isin(kol_sources).sum())

        period_orders = attributed[
            _between(attributed["订单生成时间"], period_start, period_end)
            & attributed["__web"]
        ]
        new_orders = period_orders[_new_user_mask(period_orders)]
        kol_new = new_orders[new_orders["收入归因"].eq("KOL")]
        kol_orders = period_orders[period_orders["收入归因"].eq("KOL")]
        subscription_values = ACTIVE_RULES.get("subscription", {}).get(
            "payment_location_contains", ["订阅"]
        )
        payment_location = kol_orders["支付位置"].fillna("").astype(str)
        subscription_mask = pd.Series(False, index=kol_orders.index)
        for value in subscription_values:
            subscription_mask |= payment_location.str.contains(str(value), case=False, na=False)
        kol_non_subscription = kol_orders[~subscription_mask]

        creators = float(inputs.get(f"natural_creators_{label}", 0))
        exposure = float(inputs.get(f"natural_exposure_{label}", 0))
        brand_search = float(inputs.get(f"natural_brand_search_{label}", 0))
        app_reg = float(inputs.get(f"natural_app_reg_{label}", 0))
        app_revenue = float(inputs.get(f"natural_app_revenue_{label}", 0))
        creator_cost = float(inputs.get(f"natural_creator_cost_{label}", 0))
        ugc_cost = float(inputs.get(f"natural_ugc_cost_{label}", 0))
        boost_cost = float(inputs.get(f"natural_boost_cost_{label}", 0))
        total_cost = creator_cost + ugc_cost + boost_cost

        result[f"已发布达人数量_{label}"] = creators
        result[f"当周曝光_{label}"] = exposure
        result[f"CPM_{label}"] = safe_div(total_cost * 1000, exposure) if exposure else None
        result[f"WEB（品牌词搜索量）_{label}"] = brand_search
        result[f"WEB-KOL注册量（KOL：KOL+Direct +Social_Organic）_{label}"] = web_kol_reg
        result[f"APP自然量注册量_{label}"] = app_reg
        result[f"注册总计_{label}"] = web_kol_reg + app_reg
        result[f"WEB-KOL新用户收入_{label}"] = float(kol_new["订单金额"].sum())
        result[f"WEB-KOL新老用户收入（除订阅）_{label}"] = float(
            kol_non_subscription["订单金额"].sum()
        )
        result[f"APP自然量收入（没办法拆分新用户）_{label}"] = app_revenue
        result[f"达人合作费_{label}"] = creator_cost
        result[f"UGC专项费用_{label}"] = ugc_cost
        result[f"投流费_{label}"] = boost_cost
        result[f"成本总计_{label}"] = total_cost
        result[f"新用户ROI_{label}"] = (
            safe_div(float(kol_new["订单金额"].sum()) + app_revenue, total_cost)
            if total_cost else None
        )
    return result


def _natural_ratio(creator_cost, boost_cost):
    total = creator_cost + boost_cost
    if not total:
        return "/"
    left = creator_cost / total * 10
    right = boost_cost / total * 10
    def display(value):
        return str(int(round(value))) if abs(value - round(value)) < 0.05 else f"{value:.1f}"
    return f"{display(left)}:{display(right)}"


def _natural_report(dates, metrics, monthly_targets):
    if not NATURAL_TEMPLATE.exists():
        raise FileNotFoundError(f"找不到自然来源模板：{NATURAL_TEMPLATE}")
    wb = load_workbook(NATURAL_TEMPLATE)
    ws = wb["Sheet2"] if "Sheet2" in wb.sheetnames else wb.active
    for other_ws in list(wb.worksheets):
        if other_ws is not ws:
            wb.remove(other_ws)
    fallback_targets = {
        str(ws.cell(row, 1).value).strip(): ws.cell(row, 6).value
        for row in range(2, 18)
        if ws.cell(row, 1).value is not None
    }
    row_map = {
        2: "已发布达人数量", 3: "当周曝光", 4: "CPM",
        5: "WEB（品牌词搜索量）", 6: "注册总计",
        7: "WEB-KOL注册量（KOL：KOL+Direct +Social_Organic）",
        8: "APP自然量注册量", 9: "WEB-KOL新用户收入",
        10: "WEB-KOL新老用户收入（除订阅）",
        11: "APP自然量收入（没办法拆分新用户）", 12: "成本总计",
        13: "达人合作费", 14: "UGC专项费用", 15: "投流费", 17: "新用户ROI",
    }
    count_metrics = {
        "已发布达人数量", "当周曝光", "WEB（品牌词搜索量）",
        "注册总计", "WEB-KOL注册量（KOL：KOL+Direct +Social_Organic）", "APP自然量注册量",
    }
    integer_currency_metrics = {
        "CPM", "WEB-KOL新用户收入", "WEB-KOL新老用户收入（除订阅）",
        "APP自然量收入（没办法拆分新用户）",
    }
    currency_metrics = {"成本总计", "达人合作费", "UGC专项费用", "投流费"}

    for row, metric in row_map.items():
        values = [metrics.get(f"{metric}_本周"), metrics.get(f"{metric}_上周"), metrics.get(f"{metric}_MTD")]
        current, previous, mtd = values
        mom = (current - previous) / previous if previous not in (None, 0) and current is not None else None
        target = monthly_targets.get(metric, fallback_targets.get(metric))
        if metric == "新用户ROI" and target not in (None, "", "/"):
            target = float(target) / 100 if float(target) > 10 else float(target)
        completion = mtd / float(target) if mtd is not None and target not in (None, "", "/", 0) else None
        for col, value in zip((2, 3, 4, 5, 6, 7), (current, previous, mom, mtd, target, completion)):
            cell = ws.cell(row, col)
            cell.value = "/" if value is None else value
        if metric in count_metrics:
            for col in (2, 3, 5, 6): ws.cell(row, col).number_format = "#,##0"
        if metric in currency_metrics:
            for col in (2, 3, 5, 6): ws.cell(row, col).number_format = '"$"#,##0'
        if metric in integer_currency_metrics:
            for col in (2, 3, 5, 6): ws.cell(row, col).number_format = '"$"#,##0'
        if metric == "新用户ROI":
            for col in (2, 3, 5, 6): ws.cell(row, col).number_format = "0%"
        for col in (4, 7): ws.cell(row, col).number_format = "0%"

    ws["A1"] = "KOL表"
    ws["E1"] = f"{dates['month_end'].month}月MTD"
    ws["B16"] = _natural_ratio(metrics["达人合作费_本周"], metrics["投流费_本周"])
    ws["C16"] = _natural_ratio(metrics["达人合作费_上周"], metrics["投流费_上周"])
    ws["D16"] = "/"
    ws["E16"] = _natural_ratio(metrics["达人合作费_MTD"], metrics["投流费_MTD"])
    ws["F16"] = "7:3"
    ws["G16"] = "/"
    # H列只用于模板维护时记录统计口径，最终下载表不展示。
    if ws.max_column >= 8:
        ws.delete_cols(8, ws.max_column - 7)
    # 模板曾给表格下方的空白行也设置蓝色填充。对外文件只保留
    # A1:G17 的正式报表区域，避免打开 Excel 时四周出现大片蓝底。
    if ws.max_row > 17:
        ws.delete_rows(18, ws.max_row - 17)
    # Clear the template's wide notes column and mark the report boundary explicitly.
    ws.column_dimensions.pop("H", None)
    ws.sheet_view.showGridLines = False
    white_fill = PatternFill("solid", fgColor="FFFFFF")
    for row in range(1, 19):
        ws.cell(row, 8).fill = white_fill
        ws.cell(row, 8).border = Border()
    for column in range(1, 8):
        ws.cell(18, column).fill = white_fill
        ws.cell(18, column).border = Border()
    ws.print_area = "A1:G17"
    # Sheet2 的H列维护说明很长，源文件保存时把数据列和行高一并撑大；
    # 下载表移除说明列后恢复成适合周报阅读的一页宽版式。
    ws.column_dimensions["A"].width = 58
    for column in ("B", "C", "D", "E", "F", "G"):
        ws.column_dimensions[column].width = 16
    for row in range(1, 18):
        ws.row_dimensions[row].height = 22
    ws.row_dimensions[7].height = 34
    ws.row_dimensions[9].height = 26
    ws.row_dimensions[10].height = 26
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    # 对外输出统一使用宋体11号，保留模板原有加粗、颜色等层级样式。
    for row in ws.iter_rows(min_row=1, max_row=17, min_col=1, max_col=7):
        for cell in row:
            font = copy(cell.font)
            font.name = "宋体"
            font.sz = 11
            cell.font = font
    ws.title = "自然来源周报"
    return wb


MEMBER_TYPES = [
    ("total", "总计", None, None),
    ("monthly_plus", "月卡-plus", "monthly", "plus"),
    ("monthly_pro", "月卡-pro", "monthly", "pro"),
    ("yearly_plus", "年卡-plus", "yearly", "plus"),
    ("yearly_pro", "年卡-pro", "yearly", "pro"),
    ("lifetime_plus", "终身卡-plus", "lifetime", "plus"),
    ("lifetime_pro", "终身卡-pro", "lifetime", "pro"),
]


def _member_period(orders, start, end):
    """按原 member_weekly_report.py 口径统计会员类型订单量与付费额。"""
    period = orders[_between(orders["订单生成时间"], start, end) & orders["__web"]].copy()
    vip = period["VIP种类"].fillna("").astype(str).str.lower()
    level = period["会员等级"].fillna("").astype(str).str.lower()
    result = {}
    for key, _name, vip_word, level_word in MEMBER_TYPES:
        if key == "total":
            frame = period
        else:
            frame = period[vip.str.contains(vip_word, regex=False) & level.str.contains(level_word, regex=False)]
        result[f"{key}_orders"] = int(len(frame))
        result[f"{key}_revenue"] = float(frame["订单金额"].sum())
    return result


def _member_share(value, total):
    return value / total if total else None


def _member_change(current, previous):
    return (current - previous) / previous if previous else None


def _member_report(dates, orders):
    missing = [field for field in ("VIP种类", "会员等级") if field not in orders.columns]
    if missing:
        raise ValueError(f"会员类型周报需要订单数据字段：{', '.join(missing)}")

    periods = {
        "this_week": _member_period(orders, dates["this_week_start"], dates["this_week_end"]),
        "last_week": _member_period(orders, dates["last_week_start"], dates["last_week_end"]),
        "mtd": _member_period(orders, dates["month_start"], dates["month_end"]),
    }
    wb = Workbook()
    ws = wb.active
    ws.title = "会员类型周报"

    blue = PatternFill("solid", fgColor="4472C4")
    white_bold = Font(name="宋体", size=12, bold=True, color="FFFFFF")
    title_font = Font(name="宋体", size=16, bold=True)
    body_font = Font(name="宋体", size=11)
    label_font = Font(name="宋体", size=11, bold=True)
    thin = Side(style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center")

    ws.merge_cells("A1:H1")
    ws["A1"] = f"商业化效率-全渠道（自定义：{dates['this_week_start']:%Y.%m.%d}-{dates['this_week_end']:%Y.%m.%d}）"
    ws["A1"].font = title_font
    ws["A1"].alignment = center
    ws.merge_cells("A2:H2")
    ws["A2"] = (
        f"统计周期：{dates['this_week_start']:%Y.%m.%d}-{dates['this_week_end']:%Y.%m.%d}  |  "
        f"对比周期：{dates['last_week_start']:%Y.%m.%d}-{dates['last_week_end']:%Y.%m.%d}  |  "
        f"MTD：{dates['month_start']:%Y.%m.%d}-{dates['month_end']:%Y.%m.%d}"
    )
    ws["A2"].font = body_font
    ws["A2"].alignment = center

    headers = ["指标", "本周", "本周占比", "上周", "上周占比", "环比", "MTD", "MTD占比"]
    for col, header in enumerate(headers, 1):
        cell = ws.cell(3, col, header)
        cell.fill = blue; cell.font = white_bold; cell.border = border; cell.alignment = center

    rows = []
    for metric_type, suffix in (("orders", "订单量"), ("revenue", "付费额")):
        totals = {period: periods[period][f"total_{metric_type}"] for period in periods}
        for key, name, _vip, _level in MEMBER_TYPES:
            current = periods["this_week"][f"{key}_{metric_type}"]
            previous = periods["last_week"][f"{key}_{metric_type}"]
            mtd = periods["mtd"][f"{key}_{metric_type}"]
            label = f"总{suffix}" if key == "total" else f"{name}{suffix}"
            rows.append([
                label, current, _member_share(current, totals["this_week"]),
                previous, _member_share(previous, totals["last_week"]),
                _member_change(current, previous), mtd, _member_share(mtd, totals["mtd"]),
                metric_type,
            ])

    for row_index, row in enumerate(rows, 4):
        metric_type = row[-1]
        for col, value in enumerate(row[:-1], 1):
            cell = ws.cell(row_index, col, "-" if value is None else value)
            cell.border = border; cell.alignment = center
            cell.font = label_font if col == 1 else body_font
        for col in (3, 5, 6, 8):
            ws.cell(row_index, col).number_format = "0.0%"
        if metric_type == "orders":
            for col in (2, 4, 7): ws.cell(row_index, col).number_format = "#,##0"
        else:
            for col in (2, 4, 7): ws.cell(row_index, col).number_format = '"$"#,##0'

    for col, width in enumerate((22, 13, 13, 13, 13, 11, 13, 13), 1):
        ws.column_dimensions[get_column_letter(col)].width = width

    # 会员类型表下方增加全渠道分地区MTD结构。
    mtd_orders = orders[
        _between(orders["订单生成时间"], dates["month_start"], dates["month_end"])
        & orders["__web"]
    ].copy()
    mtd_orders["国家"] = mtd_orders["国家"].fillna("").astype(str).str.strip()
    region_summary = (
        mtd_orders.groupby("国家", dropna=False)
        .agg(订单量=("订单金额", "size"), 付费额=("订单金额", "sum"))
        .reset_index()
    )
    total_orders = int(len(mtd_orders))
    total_revenue = float(mtd_orders["订单金额"].sum())
    other_row = region_summary[region_summary["国家"].eq("其他")]
    other_orders = int(other_row["订单量"].sum()) if not other_row.empty else 0
    other_revenue = float(other_row["付费额"].sum()) if not other_row.empty else 0.0
    top_regions = (
        region_summary[~region_summary["国家"].isin(["", "其他"])]
        .sort_values(["付费额", "订单量", "国家"], ascending=[False, False, True])
        .head(13)
    )
    top_regions = top_regions.copy()
    top_regions["展示付费额"] = top_regions["付费额"].round().astype(int)

    # 先生成最终写入Excel的13条明细，再直接对这些展示明细求和。
    # 不再让“核心地区总计”和明细各走一套聚合，保证订单量、付费额严格相等。
    detail_rows = [
        (row["国家"], int(row["订单量"]), _member_share(int(row["订单量"]), total_orders),
         int(row["展示付费额"]), _member_share(int(row["展示付费额"]), total_revenue))
        for _, row in top_regions.iterrows()
    ]
    core_orders = sum(row[1] for row in detail_rows)
    core_revenue = sum(row[3] for row in detail_rows)

    start_row = 21
    region_headers = ["全渠道", "本月MTD订单量", "MTD占比", "本月MTD付费额", "MTD占比"]
    for col, header in enumerate(region_headers, 1):
        cell = ws.cell(start_row, col, header)
        cell.fill = blue; cell.font = white_bold; cell.border = border; cell.alignment = center

    summary_rows = [
        ("所有地区总计", total_orders, None, total_revenue, None),
        ("以下核心地区总计", core_orders, _member_share(core_orders, total_orders), core_revenue, _member_share(core_revenue, total_revenue)),
        ('"其他"地区', other_orders, _member_share(other_orders, total_orders), other_revenue, _member_share(other_revenue, total_revenue)),
    ]
    for row_index, values in enumerate(summary_rows + detail_rows, start_row + 1):
        for col, value in enumerate(values, 1):
            cell = ws.cell(row_index, col, "/" if value is None else value)
            cell.border = border; cell.alignment = center
            cell.font = label_font if col == 1 else body_font
        ws.cell(row_index, 2).number_format = "#,##0"
        ws.cell(row_index, 3).number_format = "0.00%"
        ws.cell(row_index, 4).number_format = '"$"#,##0'
        ws.cell(row_index, 5).number_format = "0.00%"

    ws.row_dimensions[1].height = 30
    ws.row_dimensions[2].height = 24
    ws.freeze_panes = "A4"
    ws.sheet_view.showGridLines = False
    return wb


def _region_metrics(reg, orders, google, bing, start, end, region):
    countries = CORE_REGIONS[region]
    r = reg[_between(reg["注册时间"], start, end) & reg["__web"] & reg["地区"].isin(countries)]
    r = r[r["渠道类型"].fillna("").astype(str).str.upper().eq("SEM") & ~r["广告来源"].fillna("").astype(str).str.contains("FB", case=False)]
    o = _sem_orders(orders, start, end); o = o[o["地区"].isin(countries)]
    new = o[_new_user_mask(o)]
    g, b, _, _ = _costs(google, bing, start, end)
    google_names = {"港澳台": {"香港","台湾","澳门"}}.get(region, countries)
    bing_names = {"美国":{"United States"},"印度":{"India"},"港澳台":{"Taiwan","Hong Kong SAR","Macao SAR"},"印度尼西亚":{"Indonesia"},"马来西亚":{"Malaysia"}}[region]
    region_google = g[g["地理位置"].isin(google_names)].copy()
    if region == "港澳台":
        allowed_campaigns = ACTIVE_RULES.get("sem_cost", {}).get("hkmt_google_campaign_contains", [])
        if allowed_campaigns:
            campaign = region_google["广告系列"].fillna("").astype(str)
            allowed = pd.Series(False, index=region_google.index)
            for keyword in allowed_campaigns:
                if str(keyword).strip():
                    allowed |= campaign.str.contains(str(keyword).strip(), case=False, regex=False)
            region_google = region_google[allowed]
    cost = float(region_google["费用"].sum()) + float(b.loc[b["ad_campaign"].fillna("").astype(str).ne("Search total") & b["region"].isin(bing_names), "cost"].sum())
    reg_count, paid, revenue, new_paid, new_rev = len(r), len(o), float(o["订单金额"].sum()), len(new), float(new["订单金额"].sum())
    base_all_new = orders[_between(orders["订单生成时间"], start, end) & orders["__web"] & orders["地区"].isin(countries)]
    all_new = base_all_new[_new_user_mask(base_all_new)]
    return {"新增注册":reg_count,"注册单价":safe_div(cost,reg_count),"客单价":safe_div(revenue,paid),"新老用户注册付费率":safe_div(paid,reg_count),"新用户注册付费率":safe_div(new_paid,reg_count),"新老用户付费量":paid,"新老用户营收":revenue,"新用户订单量":new_paid,"新用户营收":new_rev,"消耗":cost,"新老用户ROI（除订阅）":safe_div(revenue,cost),"SEM新用户ROI":safe_div(new_rev,cost),"全渠道新用户ROI":safe_div(float(all_new["订单金额"].sum()),cost)}


def _country_metrics(reg, orders, google, bing, start, end, country):
    r = reg[_between(reg["注册时间"], start, end) & reg["__web"] & reg["地区"].eq(country)]
    r = r[r["渠道类型"].fillna("").astype(str).str.upper().eq("SEM") & ~r["广告来源"].fillna("").astype(str).str.contains("FB", case=False)]
    o = _sem_orders(orders, start, end); o = o[o["地区"].eq(country)]
    new = o[_new_user_mask(o)]
    g, b, _, _ = _costs(google, bing, start, end)
    google_names, bing_names = REGION_MOD.OTHER_COUNTRY_AD_MAP.get(country, ([country], [country]))
    b_detail = b[b["ad_campaign"].fillna("").astype(str).ne("Search total")]
    cost = float(g.loc[g["地理位置"].isin(google_names), "费用"].sum()) + float(b_detail.loc[b_detail["region"].isin(bing_names), "cost"].sum())
    reg_count, paid, revenue, new_paid, new_rev = len(r), len(o), float(o["订单金额"].sum()), len(new), float(new["订单金额"].sum())
    return {"新增注册":reg_count,"注册单价":safe_div(cost,reg_count),"客单价":safe_div(revenue,paid),"新老用户注册付费率":safe_div(paid,reg_count),"新用户注册付费率":safe_div(new_paid,reg_count),"新老用户付费量":paid,"新老用户营收":revenue,"新用户订单量":new_paid,"新用户营收":new_rev,"消耗":cost,"新老用户ROI（除订阅）":safe_div(revenue,cost),"SEM新用户ROI":safe_div(new_rev,cost)}


def _wb_bytes(wb):
    bio = BytesIO(); wb.save(bio); bio.seek(0); return bio.getvalue()


def _copy_sheet(source, destination, title):
    """跨工作簿复制工作表，保留单元格格式、合并、尺寸和打印设置。"""
    target = destination.create_sheet(title=title)
    target.sheet_format = copy(source.sheet_format)
    target.sheet_properties = copy(source.sheet_properties)
    target.page_margins = copy(source.page_margins)
    target.page_setup = copy(source.page_setup)
    target.print_options = copy(source.print_options)
    target.freeze_panes = source.freeze_panes
    target.sheet_state = source.sheet_state
    target.sheet_view.showGridLines = source.sheet_view.showGridLines
    target.sheet_view.zoomScale = source.sheet_view.zoomScale
    target.auto_filter.ref = source.auto_filter.ref
    if source.print_area:
        target.print_area = source.print_area
    for source_dimensions, target_dimensions in (
        (source.row_dimensions, target.row_dimensions),
        (source.column_dimensions, target.column_dimensions),
    ):
        for key, dimension in source_dimensions.items():
            copied = copy(dimension)
            copied.parent = target
            copied._style = None
            if dimension.has_style:
                for field in ("font", "fill", "border", "alignment", "protection", "number_format"):
                    setattr(copied, field, copy(getattr(dimension, field)))
            target_dimensions[key] = copied
    for row in source.iter_rows():
        for cell in row:
            copied = target[cell.coordinate]
            copied.value = cell.value
            if cell.has_style:
                # 不可跨工作簿直接复制_style：其中的样式索引只属于源工作簿，
                # 在目标工作簿遇到合并单元格边框时会导致IndexError。
                copied.font = copy(cell.font)
                copied.fill = copy(cell.fill)
                copied.border = copy(cell.border)
                copied.alignment = copy(cell.alignment)
                copied.protection = copy(cell.protection)
                copied.number_format = cell.number_format
            if cell.hyperlink:
                copied._hyperlink = copy(cell.hyperlink)
            if cell.comment:
                copied.comment = copy(cell.comment)
    for merged in source.merged_cells.ranges:
        target.merge_cells(str(merged))
    target.conditional_formatting = copy(source.conditional_formatting)
    target.data_validations = copy(source.data_validations)
    target.sheet_properties.pageSetUpPr = copy(source.sheet_properties.pageSetUpPr)
    target.oddHeader = copy(source.oddHeader)
    target.oddFooter = copy(source.oddFooter)
    target.evenHeader = copy(source.evenHeader)
    target.evenFooter = copy(source.evenFooter)
    target.firstHeader = copy(source.firstHeader)
    target.firstFooter = copy(source.firstFooter)
    for chart in source._charts:
        target.add_chart(deepcopy(chart), deepcopy(chart.anchor))
    for image in source._images:
        target.add_image(deepcopy(image), deepcopy(image.anchor))
    return target


def _combined_web_workbook(groups):
    workbook = Workbook()
    workbook.remove(workbook.active)
    used_titles = set()
    for group_name, source_workbook in groups:
        for index, source_sheet in enumerate(source_workbook.worksheets, 1):
            if len(source_workbook.worksheets) == 1:
                base_title = group_name
            elif source_sheet.title.lower() in {"sheet", "sheet1", "sheet2"}:
                base_title = f"{group_name}-{index}"
            else:
                base_title = source_sheet.title
            title = base_title[:31]
            suffix = 2
            while title in used_titles:
                tail = f"-{suffix}"
                title = f"{base_title[:31-len(tail)]}{tail}"
                suffix += 1
            used_titles.add(title)
            _copy_sheet(source_sheet, workbook, title)
    workbook.active = 0
    return workbook


def _remove_metric_rows(ws, labels):
    """删除指定指标行，并重建H列时间进度合并区域。"""
    time_progress = ws["H4"].value
    for merged in list(ws.merged_cells.ranges):
        if merged.min_col == merged.max_col == 8 and merged.min_row <= 4 <= merged.max_row:
            ws.unmerge_cells(str(merged))
    rows = [
        row for row in range(4, ws.max_row + 1)
        if str(ws.cell(row, 1).value or "").strip() in labels
    ]
    for row in reversed(rows):
        ws.delete_rows(row, 1)
    ws.merge_cells(start_row=4, start_column=8, end_row=ws.max_row, end_column=8)
    ws["H4"] = time_progress
    ws["H4"].alignment = copy(ws["G4"].alignment)
    return ws


def _normalize_integer_percent_targets(ws):
    """全渠道目标列统一显示整百分比，兼容旧代码生成的100.0%文本。"""
    for row in range(1, ws.max_row + 1):
        cell = ws.cell(row, 6)
        value = cell.value
        if isinstance(value, str) and value.strip().endswith("%"):
            raw = value.strip()[:-1].replace(",", "")
            try:
                number = float(raw)
            except ValueError:
                continue
            cell.value = f"{int(round(number))}%"
    return ws


def _simplify_region_main_sheet(ws):
    """地区主表只保留A:E，累计付费率指标作为无边框的表外信息。"""
    for merged in list(ws.merged_cells.ranges):
        if merged.max_col >= 6:
            ws.unmerge_cells(str(merged))
    ws.delete_cols(6, 3)
    for row in range(1, ws.max_row + 1):
        label = str(ws.cell(row, 1).value or "").strip()
        if label.startswith("26年"):
            for col in range(1, 6):
                cell = ws.cell(row, col)
                cell.border = Border()
                cell.fill = PatternFill(fill_type=None)
            ws.cell(row, 1).alignment = copy(ws.cell(row, 1).alignment)
    return ws


def generate_v3_reports(reg, orders, google, bing, mobile, start, end, inputs, targets=None, rules=None):
    _configure_rules(rules)
    reg, orders, google, bing, mapping_warnings = _apply_field_mappings(reg, orders, google, bing)
    reg, orders, google, bing, warnings = _prepare(reg, orders, google, bing)
    warnings = mapping_warnings + warnings
    dates = _dates(start, end)
    month_key = end.strftime("%Y-%m")
    monthly_all = dict(ALL_MOD.MONTHLY_TARGETS.get(month_key, {}))
    monthly_sem = dict(SEM_MOD.MONTHLY_TARGETS.get(month_key, {}))
    monthly_natural = {}
    if MONTHLY_TARGETS_FILE.exists():
        with MONTHLY_TARGETS_FILE.open("r", encoding="utf-8") as f:
            configured_targets = json.load(f).get(month_key, {})
        monthly_all.update(configured_targets.get("all_channel", {}))
        monthly_sem.update(configured_targets.get("sem", {}))
        monthly_natural.update(configured_targets.get("natural_source", {}))
    # 网站保存后的目标配置优先级最高，保证保存后立即生成即可生效。
    if targets:
        current_targets = targets.get(month_key, {})
        monthly_all.update(current_targets.get("all_channel", {}))
        monthly_sem.update(current_targets.get("sem", {}))
        monthly_natural.update(current_targets.get("natural_source", {}))

    # 自然来源成本总计（达人合作费 + 投流费）只参与全渠道ROI分母。
    # 表内“总成本”仍只展示SEM + affiliate + SEO外链成本。
    natural_metrics = _natural_metrics(reg, orders, dates, inputs)
    natural_cost_tw = natural_metrics.get("成本总计_本周", 0) or 0
    natural_cost_lw = natural_metrics.get("成本总计_上周", 0) or 0
    natural_cost_mtd = natural_metrics.get("成本总计_MTD", 0) or 0

    all_metrics = _all_metrics(reg, orders, google, bing, dates, inputs)
    google_to_seo_tw = _google_to_seo_adjustment(dates["this_week_start"], dates["this_week_end"])
    google_to_seo_lw = _google_to_seo_adjustment(dates["last_week_start"], dates["last_week_end"])
    google_to_seo_mtd = _google_to_seo_adjustment(dates["month_start"], dates["month_end"])
    all_wb = ALL_MOD.create_report(
        dates, all_metrics,
        inputs.get("commission_本周",0), inputs.get("commission_上周",0), inputs.get("commission_MTD",0),
        inputs.get("seo_本周",0) + google_to_seo_tw,
        inputs.get("seo_上周",0) + google_to_seo_lw,
        inputs.get("seo_MTD",0) + google_to_seo_mtd,
        0, 0, 0,
        inputs.get("refund_本周",0), inputs.get("refund_上周",0), inputs.get("refund_MTD",0), monthly_all,
        roi_extra_cost_this_week=natural_cost_tw,
        roi_extra_cost_last_week=natural_cost_lw,
        roi_extra_cost_mtd=natural_cost_mtd,
    )
    _remove_metric_rows(all_wb["全渠道周报"], {"WEB—SEM投放新用户ROI（D7）"})
    _normalize_integer_percent_targets(all_wb["全渠道周报"])

    period_map = {"本周":(dates["this_week_start"],dates["this_week_end"]),"上周":(dates["last_week_start"],dates["last_week_end"]),"MTD":(dates["month_start"],dates["month_end"])}
    sem_data = {k:_sem_period(orders,google,bing,mobile,*v) for k,v in period_map.items()}
    sem_wb = SEM_MOD.create_report(dates, sem_data["本周"], sem_data["上周"], sem_data["MTD"], monthly_sem)
    _remove_metric_rows(
        sem_wb["SEM周报"],
        {"PC端", "H5端", "SEM—新用户ROI（D7）"},
    )

    if not REGION_TEMPLATE.exists():
        raise FileNotFoundError(f"找不到分地区模板：{REGION_TEMPLATE}")
    region_wb = load_workbook(REGION_TEMPLATE)
    region_wb = REGION_MOD.extend_region_template(region_wb)
    region_sets = {label:{region:_region_metrics(reg,orders,google,bing,*period,region) for region in REGION_MOD.REGIONS} for label,period in period_map.items()}
    cumulative = {}
    for region in REGION_MOD.REGIONS:
        countries = CORE_REGIONS[region]
        cr = reg[_between(reg["注册时间"], date(2026,1,1), end) & reg["__web"] & reg["地区"].isin(countries)]
        sem_cr = cr[cr["渠道类型"].fillna("").astype(str).str.upper().eq("SEM")]
        co = orders[_between(orders["支付时间"] if "支付时间" in orders else orders["订单生成时间"], date(2026,1,1), end) & orders["__web"] & orders["地区"].isin(countries)]
        sem_co = co[blank_mask(co["合作渠道"]) & co["渠道类型"].fillna("").astype(str).str.upper().eq("SEM")]
        non_sub = sem_co[~sem_co["支付位置"].fillna("").astype(str).str.contains("订阅")]
        registered_paid = sem_co[_new_user_mask(sem_co)]
        cumulative[region] = {"reg":len(sem_cr),"paid":len(non_sub),"rate":safe_div(len(non_sub),len(sem_cr)),"registered_user_paid":len(registered_paid),"registered_user_rate":safe_div(len(registered_paid),len(sem_cr))}
        if region in {"印度","美国","港澳台"}:
            all_new = co[_new_user_mask(co)]
            cumulative[region].update({"all_channel_reg":len(cr),"all_channel_new_user_orders":len(all_new),"all_channel_new_user_rate":safe_div(len(all_new),len(cr))})
    region_wb = REGION_MOD.fill_report(region_wb, dates, region_sets["本周"], region_sets["上周"], region_sets["MTD"], cumulative)
    # 新版格式.xlsx 已把累计付费率放回蓝色表格区域，保留模板原有填充和边框。
    # 其他国家页固定顺序，只展示业务要求的六个地区。
    countries = REGION_MOD.OTHER_COUNTRIES
    other = {
        country: _country_metrics(reg, orders, google, bing, dates["this_week_start"], dates["this_week_end"], country)
        for country in countries
    }
    region_wb = REGION_MOD.fill_other_countries_sheet(region_wb, dates, other)

    natural_wb = _natural_report(dates, natural_metrics, monthly_natural)
    member_wb = _member_report(dates, orders)

    web_summary = {}
    for label in ("本周", "上周", "MTD"):
        web_cost = (
            float(all_metrics[f"SEM消耗_{label}"])
            + float(inputs.get(f"commission_{label}", 0) or 0)
            + float(inputs.get(f"seo_{label}", 0) or 0)
            + {"本周": google_to_seo_tw, "上周": google_to_seo_lw, "MTD": google_to_seo_mtd}[label]
        )
        web_summary[label] = {
            # APP&WEB总表应与Web周报展示的“新用户总收入”保持一致：
            # 按订单生成日期汇总注册转化周期为 0 的营收。
            "new_user_revenue": float(all_metrics[f"总营收_{label}"]),
            "all_user_non_subscription_revenue": float(all_metrics[f"除订阅总营收_{label}"]),
            "all_user_revenue": float(all_metrics[f"含订阅总营收_{label}"]),
            "web_cost": web_cost,
            "kol_cost": float(natural_metrics.get(f"成本总计_{label}", 0) or 0),
        }

    combined_wb = _combined_web_workbook([
        ("全渠道", all_wb),
        ("SEM", sem_wb),
        ("SEM分地区", region_wb),
        ("自然来源", natural_wb),
        ("会员类型", member_wb),
    ])
    stamp = f"{start:%Y.%m.%d}-{end:%Y.%m.%d}"
    return {
        f"WEB周报_末次归因_{stamp}.xlsx": _wb_bytes(combined_wb),
    }, warnings, web_summary
