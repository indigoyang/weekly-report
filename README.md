# 周报数据自动化工作台

基于 Python 和 Streamlit 的报表工具，用于准备 Web、App 和 UGC 数据，生成可下载的 Excel 周报与监控简报。

## 主要功能

- **Web 周报**汇总全渠道及 SEM 的注册、订单、营收、消耗和 ROI，并按端口和地区拆分。
- **App 周报**汇总投放、自然来源和订单数据，支持使用 AppsFlyer 营收及 ASA 消耗数据。
- **周一／周五数据简报**对比两个等长的报告周期，导出 Web 分地区、App SEM，以及 Google 和 Bing 前后台 ROI 对比。
- **UGC 监控**追踪港澳台 WEB-KOL 和 APP-自然来源表现。APP&WEB 汇总页展示除订阅收入、成本、ROI、注册数和去重付费人数，并与手填周均目标对比。

## 使用方式

1. 在「上传与数据连接」选择报告周期，按页面提示上传对应的注册、订单或渠道数据。
2. Google Ads 和 Microsoft Advertising 消耗可通过已配置的 API 读取，也可按页面提示上传报表文件。
3. 在左侧选择所需报表，补充该报表所需的目标或成本，生成并下载 Excel。

## 本地运行

从克隆后的仓库根目录执行：

```bash
cd weekly_report_workbench
python3 -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
python -m streamlit run app.py
```

## 项目结构

```text
weekly_report_workbench/
├── app.py              # Streamlit 入口
├── requirements.txt    # Python 依赖
├── assets/             # Excel 报表模板
├── config/             # 统计规则与目标配置
├── vendor/             # 周报计算模块
└── *_report_engine.py  # 报表生成逻辑
```

## 部署与数据

Streamlit 部署入口为 `weekly_report_workbench/app.py`。通过部署平台的 Secrets 配置广告 API 凭据。本地配置可使用 `weekly_report_workbench/.streamlit/secrets.toml`，请勿将凭据或业务原始数据提交到公开仓库。
