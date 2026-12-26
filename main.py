# -*- coding: utf-8 -*-
"""
A股涨停猎手 LimitUp Hunter
说明：
- 每个交易日建议 09:26:30 执行，避开 09:25:00 最终撮合瞬间的数据刷新延迟。
- 使用 AKShare 东方财富沪深京 A 股快照；该数据源可能调整字段或限流。
- 本程序只做候选排序，不构成买卖建议，也不保证涨停。
"""
from __future__ import annotations

import logging
import re
import sys
import time
from datetime import datetime
from pathlib import Path

import akshare as ak
import pandas as pd
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

BASE_DIR = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
OUTPUT_DIR = BASE_DIR / "output"
LOG_DIR = BASE_DIR / "logs"
OUTPUT_DIR.mkdir(exist_ok=True)
LOG_DIR.mkdir(exist_ok=True)

TODAY = datetime.now().strftime("%Y%m%d")
NOW = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
OUT_FILE = OUTPUT_DIR / f"A股涨停猎手_{TODAY}.xlsx"
HISTORY_FILE = OUTPUT_DIR / "每日候选历史.csv"

logging.basicConfig(
    filename=LOG_DIR / f"run_{TODAY}.log",
    level=logging.INFO,
    format="%(asctime)s %(levelname)s %(message)s",
    encoding="utf-8",
)
console = logging.StreamHandler(sys.stdout)
console.setLevel(logging.INFO)
logging.getLogger().addHandler(console)

# 可按自己的风格调整。注意：所有分值是初始启发式评分，不是统计概率。
WEIGHTS = {
    "竞价涨幅": 25,
    "竞价成交额": 20,
    "量比": 15,
    "换手率": 10,
    "中期趋势": 10,
    "价格位置/涨速": 10,
    "流动性": 10,
}

def norm_col(df: pd.DataFrame, candidates: list[str], required=False):
    for c in candidates:
        if c in df.columns:
            return c
    if required:
        raise ValueError(f"行情数据缺少字段，候选字段：{candidates}；实际字段：{list(df.columns)}")
    return None

def to_num(s):
    return pd.to_numeric(s, errors="coerce")

def pct_score(series: pd.Series, low: float, high: float) -> pd.Series:
    """把数值映射为 0-100 分，超出范围截断。"""
    x = (to_num(series) - low) / (high - low) * 100
    return x.clip(0, 100).fillna(0)

def score_frame(df: pd.DataFrame) -> pd.DataFrame:
    x = df.copy()

    # 竞价涨幅：偏好小幅高开到强势高开，过高时不继续加分，避免盲目追高。
    x["S_竞价涨幅"] = pct_score(x["涨跌幅"], 0, 5.5)
    # 竞价成交额按对数打分，避免大盘股成交额压制小盘股。
    amount = to_num(x["成交额"]).clip(lower=0)
    import numpy as np
    x["S_竞价成交额"] = pct_score(np.log10(amount + 1), 4.5, 8.5)
    x["S_量比"] = pct_score(x["量比"], 1, 6)
    x["S_换手率"] = pct_score(x["换手率"], 0.5, 12)
    # 60日涨幅作为趋势代理；并非完整技术形态。
    trend_col = "60日涨幅" if "60日涨幅" in x.columns else None
    x["S_中期趋势"] = pct_score(x[trend_col], -10, 35) if trend_col else 0
    # 涨速/5分钟涨幅字段若存在则使用；没有时用涨跌幅作为弱代理。
    speed_col = "涨速" if "涨速" in x.columns else ("5分钟涨幅" if "5分钟涨幅" in x.columns else None)
    x["S_价格位置"] = pct_score(x[speed_col], -0.5, 2.5) if speed_col else pct_score(x["涨跌幅"], 0, 4)
    # 成交额至少达到一定水平，避免过度偏好极低流动性标的。
    x["S_流动性"] = pct_score(x["成交额"], 3_000_000, 100_000_000)

    x["综合评分"] = (
        x["S_竞价涨幅"] * 0.25
        + x["S_竞价成交额"] * 0.20
        + x["S_量比"] * 0.15
        + x["S_换手率"] * 0.10
        + x["S_中期趋势"] * 0.10
        + x["S_价格位置"] * 0.10
        + x["S_流动性"] * 0.10
    ).round(2)

    def reason(row):
        tags = []
        if row.get("涨跌幅", 0) >= 2:
            tags.append("竞价偏强")
        if row.get("成交额", 0) >= 10_000_000:
            tags.append("竞价成交活跃")
        if row.get("量比", 0) >= 2:
            tags.append("量比放大")
        if row.get("换手率", 0) >= 2:
            tags.append("换手较活跃")
        if row.get("60日涨幅", 0) > 10:
            tags.append("中期趋势较强")
        return "、".join(tags) if tags else "综合指标进入候选区"

    x["入选理由"] = x.apply(reason, axis=1)
    x["观察级别"] = pd.cut(
        x["综合评分"],
        bins=[-0.01, 69.99, 79.99, 89.99, 100.01],
        labels=["普通观察", "备选观察", "重点观察", "强势观察"],
    ).astype(str)
    return x.sort_values(["综合评分", "成交额"], ascending=False)

def fetch_market() -> pd.DataFrame:
    logging.info("开始获取沪深京 A 股实时行情快照...")
    df = ak.stock_zh_a_spot_em()
    if df is None or df.empty:
        raise RuntimeError("行情接口返回空数据。")
    logging.info("行情原始行数：%s", len(df))

    cols = {
        "代码": norm_col(df, ["代码"], True),
        "名称": norm_col(df, ["名称"], True),
        "最新价": norm_col(df, ["最新价"], True),
        "涨跌幅": norm_col(df, ["涨跌幅"], True),
        "成交额": norm_col(df, ["成交额"], True),
        "量比": norm_col(df, ["量比"]),
        "换手率": norm_col(df, ["换手率"]),
        "昨收": norm_col(df, ["昨收"]),
        "涨速": norm_col(df, ["涨速"]),
        "60日涨幅": norm_col(df, ["60日涨幅", "60日涨跌幅"]),
        "振幅": norm_col(df, ["振幅"]),
        "流通市值": norm_col(df, ["流通市值"]),
        "成交量": norm_col(df, ["成交量"]),
    }

    out = pd.DataFrame()
    for target, source in cols.items():
        if source:
            out[target] = df[source]
        else:
            out[target] = pd.NA

    for c in ["最新价", "涨跌幅", "成交额", "量比", "换手率", "昨收",
              "涨速", "60日涨幅", "振幅", "流通市值", "成交量"]:
        out[c] = to_num(out[c])

    # 名称排除 ST、*ST、退市、退 等风险标签；代码排除非普通A股常见代码段。
    name = out["名称"].astype(str).str.upper()
    risk = name.str.contains(r"ST|退市|退", regex=True, na=False)
    # 仅保留沪深京A股常见代码；排除基金、债券等非股票品种。
    code = out["代码"].astype(str).str.zfill(6)
    valid_prefix = code.str.startswith(("000", "001", "002", "003", "300",
                                        "301", "600", "601", "603", "605",
                                        "688", "689", "430", "830", "831",
                                        "832", "833", "834", "835", "836",
                                        "837", "838", "839", "870", "871",
                                        "872", "873", "920"))
    out["代码"] = code
    out = out[~risk & valid_prefix].copy()

    # 过滤停牌/无报价/无成交快照。9:26运行时若数据源尚未刷新，稍后重试。
    out = out[(out["最新价"].fillna(0) > 0) & (out["昨收"].fillna(0) > 0)]
    out = out.drop_duplicates("代码")
    if len(out) < 1000:
        raise RuntimeError(f"有效股票数量异常（{len(out)}只），可能行情未刷新或接口不完整；不生成误导性结果。")
    return out

def main():
    logging.info("========== A股涨停猎手启动 ==========")
    logging.info("系统时间：%s", NOW)
    # 允许在任务计划启动过早时等到 09:26:20，尽量读取最终竞价快照。
    now = datetime.now()
    target = now.replace(hour=9, minute=26, second=20, microsecond=0)
    if now < target:
        wait_seconds = (target - now).total_seconds()
        logging.info("等待至 09:26:20，约 %.0f 秒", wait_seconds)
        time.sleep(wait_seconds)

    last_error = None
    market = None
    for attempt in range(1, 4):
        try:
            market = fetch_market()
            break
        except Exception as e:
            last_error = e
            logging.exception("行情获取失败，第 %s 次重试", attempt)
            time.sleep(8)
    if market is None:
        raise RuntimeError(f"连续获取行情失败：{last_error}")

    # 竞价快照的成交额、成交量和价格以数据源返回为准。
    # 注意：部分数据源在开盘前字段刷新存在延迟；报告中明确提示。
    ranked = score_frame(market)
    ranked.insert(0, "排名", range(1, len(ranked) + 1))
    ranked.insert(1, "筛选日期", TODAY)
    ranked.insert(2, "数据采集时间", datetime.now().strftime("%H:%M:%S"))

    # 高分名单仅为观察池，不代表涨停概率。
    picks = ranked.head(30).copy()
    picks = picks[picks["综合评分"] >= 60].head(10)

    columns = ["排名", "代码", "名称", "最新价", "涨跌幅", "成交额", "量比",
               "换手率", "60日涨幅", "涨速", "综合评分", "观察级别", "入选理由"]
    available = [c for c in columns if c in picks.columns]
    detail_cols = [c for c in ranked.columns if c.startswith("S_")]
    detail = ranked[["排名", "代码", "名称", "涨跌幅", "成交额", "量比",
                     "换手率", "60日涨幅", "综合评分", "观察级别", "入选理由"] + detail_cols].copy()

    note = pd.DataFrame({
        "说明": [
            "本表为量化候选观察名单，不构成投资建议，不保证涨停。",
            "建议在 09:26:20 后运行；交易所开盘集合竞价结束时间为 09:25。",
            "行情源为 AKShare 东方财富快照，接口字段、刷新时点和可用性可能变化。",
            "评分是待回测校准的启发式分数，不是经过统计验证的涨停概率。",
            "本版本未接入逐笔委托队列、真实未匹配买单、板块实时强度及新闻事件。",
            "不要仅凭评分买入；需结合开盘后承接、封单变化、市场环境和个人风险控制。",
        ]
    })

    with pd.ExcelWriter(OUT_FILE, engine="openpyxl") as writer:
        picks[available].to_excel(writer, sheet_name="今日候选", index=False)
        detail.to_excel(writer, sheet_name="全市场评分", index=False)
        note.to_excel(writer, sheet_name="使用说明", index=False)

        for ws in writer.book.worksheets:
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for cell in ws[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="1F4E78")
                cell.alignment = Alignment(horizontal="center")
            for col_cells in ws.columns:
                max_len = max(len(str(c.value)) if c.value is not None else 0 for c in col_cells)
                ws.column_dimensions[get_column_letter(col_cells[0].column)].width = min(max(max_len + 2, 12), 42)

    # 保存逐日候选，后续可人工补充次日是否涨停，构建训练集。
    hist = picks[available].copy()
    hist["运行时间"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    if HISTORY_FILE.exists():
        hist.to_csv(HISTORY_FILE, mode="a", header=False, index=False, encoding="utf-8-sig")
    else:
        hist.to_csv(HISTORY_FILE, index=False, encoding="utf-8-sig")

    logging.info("完成：有效股票 %s 只；候选 %s 只；Excel：%s",
                 len(ranked), len(picks), OUT_FILE)
    print(f"\n筛选完成！Excel 文件：{OUT_FILE}")
    print(f"今日候选数量：{len(picks)}")

if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        logging.exception("程序异常退出：%s", exc)
        print(f"\n程序运行失败：{exc}")
        input("按回车键退出...")
        sys.exit(1)
