# -*- coding: utf-8 -*-
"""LimitUpHunter 多行情源版（代码格式兼容修复）。仅供研究，不构成投资建议。"""
from __future__ import annotations
import logging, re, sys, time, math
from datetime import datetime
from pathlib import Path

import akshare as ak
import numpy as np
import pandas as pd
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

BASE = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
OUT, LOG = BASE / "output", BASE / "logs"
OUT.mkdir(exist_ok=True); LOG.mkdir(exist_ok=True)
TODAY = datetime.now().strftime("%Y%m%d")
REPORT = OUT / f"A股涨停猎手_{TODAY}.xlsx"
HISTORY = OUT / "每日候选历史.csv"
logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s",
    handlers=[logging.FileHandler(LOG / f"run_{TODAY}.log", encoding="utf-8"), logging.StreamHandler(sys.stdout)])

# 免费公开快照源。接口可用性、字段和频率由上游平台决定，故逐源独立熔断。
def sina_spot():
    # AKShare 新版接口名调整过，兼容新旧版本。
    fn = getattr(ak, "stock_zh_a_spot_sina", None) or getattr(ak, "stock_zh_a_spot", None)
    if fn is None:
        raise RuntimeError("当前 AKShare 版本没有新浪 A 股快照接口")
    return fn()

def tencent_spot():
    fn = getattr(ak, "stock_zh_a_spot_tx", None)
    if fn is None:
        raise RuntimeError("当前 AKShare 版本没有腾讯 A 股快照接口，请升级 AKShare")
    return fn()

SOURCES = [
    ("东方财富", lambda: ak.stock_zh_a_spot_em()),
    ("新浪财经", sina_spot),
    ("腾讯证券", tencent_spot),
]

ALIASES = {
    "代码": ["代码", "股票代码", "symbol", "code"],
    "名称": ["名称", "股票名称", "name", "stock_name"],
    "最新价": ["最新价", "现价", "最新", "price", "now", "last", "last_price", "tradePrice"],
    "涨跌幅": ["涨跌幅", "涨幅", "涨跌幅(%)", "percent", "changepercent", "change_rate", "changeRate", "zdf"],
    "成交额": ["成交额", "成交金额", "amount", "成交额(元)", "turnover"],
    "昨收": ["昨收", "昨日收盘", "昨收价", "pre_close", "preclose", "close_yesterday"],
    "量比": ["量比", "vol_ratio"],
    "换手率": ["换手率", "换手率(%)", "turnover_rate", "turnoverRate"],
    "涨速": ["涨速", "涨速(%)", "speed"],
    "振幅": ["振幅", "振幅(%)", "amplitude"],
    "60日涨幅": ["60日涨幅", "60日涨跌幅"],
}

def clean_code(v):
    """统一股票代码；特别处理腾讯接口可能返回的 600000.0 数值型代码。"""
    if pd.isna(v):
        return ""
    raw = str(v).strip()
    # pandas/接口把代码读成浮点数时，不能直接抽取数字：600000.0 会变成 000000。
    if re.fullmatch(r"\d+\.0+", raw):
        raw = raw.split(".", 1)[0]
    # 科学计数法代码也尝试按整数还原。
    if re.fullmatch(r"\d+(?:\.\d+)?[eE][+-]?\d+", raw):
        try:
            raw = str(int(float(raw)))
        except (ValueError, OverflowError):
            return ""
    digits = re.sub(r"\D", "", raw)
    if not digits:
        return ""
    return digits[-6:].zfill(6)

def as_num(s):
    return pd.to_numeric(s.astype(str).str.replace("%", "", regex=False).str.replace(",", "", regex=False), errors="coerce")

def standardize(raw, source):
    if not isinstance(raw, pd.DataFrame) or raw.empty:
        raise RuntimeError("接口返回空表")
    # 清理列名，兼容上游接口偶发的空格、BOM 等变化。
    raw = raw.copy()
    raw.columns = [str(c).replace("\ufeff", "").strip() for c in raw.columns]
    # 重新按清理后的列名映射，避免列名带不可见字符时整列变成空值。
    out = pd.DataFrame(index=raw.index)
    for target, candidates in ALIASES.items():
        col = next((c for c in candidates if c in raw.columns), None)
        out[target] = raw[col] if col else np.nan
    out["代码"] = out["代码"].map(clean_code)
    out["名称"] = out["名称"].astype(str).str.strip()
    for c in out.columns:
        if c not in ("代码", "名称"):
            out[c] = as_num(out[c])
    # 覆盖沪深主板、创业板、科创板及北交所（含 920 新代码段）。
    code_mask = out["代码"].str.match(r"^(000|001|002|003|300|301|600|601|603|605|688|689|430|8|9)", na=False)
    code_count = int(code_mask.sum())
    out = out[code_mask]
    out = out[~out["名称"].str.contains(r"ST|退市|退", case=False, na=False)]
    out = out[(out["最新价"] > 0) & out["代码"].ne("")]
    out = out.drop_duplicates("代码").reset_index(drop=True)
    if len(out) < 500:
        raise RuntimeError(f"有效A股数量异常：{len(out)}（识别到符合A股代码规则{code_count}条；请检查代码列/最新价列格式），拒绝使用不完整快照")
    out["数据源"] = source
    return out

def is_rate_limited(err):
    s = str(err).lower()
    return any(k in s for k in ["push2_ban", "rate limit", "too many requests", "频率限制", "被临时限流", "访问过于频繁", "429"])

def fetch_all_sources():
    valid = []
    errors = []
    for name, fn in SOURCES:
        try:
            logging.info("正在获取：%s", name)
            raw = fn()
            df = standardize(raw, name)
            logging.info("%s成功：%s只，字段可用：%s", name, len(df),
                         ",".join(c for c in ["最新价","涨跌幅","成交额","昨收","量比","换手率"] if df[c].notna().sum()))
            valid.append((name, df))
        except Exception as e:
            errors.append((name, str(e)))
            if is_rate_limited(e):
                logging.warning("%s触发限流，停止本次对该源的调用：%s", name, e)
            else:
                logging.warning("%s不可用：%s", name, e)

    if not valid:
        detail = "；".join(f"{n}: {e[:180]}" for n,e in errors)
        raise RuntimeError("所有行情源均失败。请检查网络、AkShare版本及日志。"+detail)

    # 按股票代码合并：逐字段取可用值的中位数，避免简单拼接造成重复。
    merged = pd.concat([df for _, df in valid], ignore_index=True)
    fields = ["最新价","涨跌幅","成交额","昨收","量比","换手率","涨速","振幅","60日涨幅"]
    rows = []
    for code, group in merged.groupby("代码", sort=False):
        row = {"代码": code, "名称": group["名称"].dropna().iloc[0] if group["名称"].notna().any() else ""}
        for field in fields:
            vals = group[field].dropna()
            row[field] = float(vals.median()) if len(vals) else np.nan
        row["行情源数量"] = int(group["数据源"].nunique())
        row["行情源"] = "、".join(dict.fromkeys(group["数据源"].tolist()))
        # 关键字段跨源差异过大时标记，后续不纳入候选。
        prices = group["最新价"].dropna()
        row["价格偏差"] = (prices.max()-prices.min())/prices.median()*100 if len(prices)>1 and prices.median() else 0
        rows.append(row)
    result = pd.DataFrame(rows)
    result = result[(result["最新价"] > 0) & (result["价格偏差"] <= 1.0)].copy()
    if len(result) < 500:
        raise RuntimeError(f"交叉校验后仅剩{len(result)}只，数据质量不足，停止生成候选")
    logging.info("融合完成：%s只股票；可用行情源：%s", len(result), "、".join(name for name, _ in valid))
    return result.reset_index(drop=True), [name for name, _ in valid], errors

def scale(series, lo, hi):
    return ((pd.to_numeric(series, errors="coerce")-lo)/(hi-lo)*100).clip(0,100)

def weighted_available(df, parts):
    numerator = sum(df[col].fillna(0)*weight for col,weight in parts)
    denominator = sum(df[col].notna().astype(float)*weight for col,weight in parts)
    return numerator / denominator.replace(0, np.nan)

def build_scores(df):
    x = df.copy()
    x["竞价表现分"] = weighted_available(x, [("涨跌幅", .6), ("成交额", .4)])
    x["竞价表现分"] = weighted_available(pd.DataFrame({
        "a": scale(x["涨跌幅"], -1, 5.5), "b": scale(np.log10(x["成交额"].clip(lower=0)+1), 4.5, 8.5)
    }), [("a", .6), ("b", .4)])
    x["资金表现分"] = weighted_available(pd.DataFrame({
        "a": scale(np.log10(x["成交额"].clip(lower=0)+1), 5, 9), "b": scale(x["换手率"], .5, 12)
    }), [("a", .6), ("b", .4)])
    x["技术指标分"] = scale(x["60日涨幅"], -20, 40)
    x["市场情绪分"] = weighted_available(pd.DataFrame({
        "a": scale(x["涨速"], -.5, 2.5), "b": scale(x["振幅"], 0, 8), "c": scale(x["量比"], .8, 5)
    }), [("a", .5), ("b", .25), ("c", .25)])
    # 无可靠实时行业涨幅源时不伪造板块分；评分权重仅在可用项之间归一化。
    x["板块表现分"] = np.nan
    weights = [("竞价表现分",30),("资金表现分",25),("板块表现分",15),("技术指标分",15),("市场情绪分",15)]
    nume = sum(x[c].fillna(0)*w for c,w in weights)
    deno = sum(x[c].notna().astype(float)*w for c,w in weights)
    x["综合评分"] = (nume / deno.replace(0,np.nan)).round(2)
    x["数据完整度"] = (deno / sum(w for _,w in weights)*100).round(0)
    x["入选理由"] = x.apply(lambda r: "、".join(
        [t for cond,t in [
            (pd.notna(r["涨跌幅"]) and r["涨跌幅"]>=2,"当日涨幅较强"),
            (pd.notna(r["成交额"]) and r["成交额"]>=1e8,"成交活跃"),
            (pd.notna(r["量比"]) and r["量比"]>=2,"量比放大"),
            (pd.notna(r["换手率"]) and r["换手率"]>=2,"换手活跃"),
            (pd.notna(r["60日涨幅"]) and r["60日涨幅"]>10,"中期趋势较强")
        ] if cond]) or "综合指标进入观察范围", axis=1)
    # 严格数据门槛：关键字段必须齐全，至少两个独立行情源，偏差已在融合时过滤。
    x["可用候选"] = (
        x["最新价"].notna() & x["涨跌幅"].notna() & x["成交额"].notna() &
        (x["数据完整度"] >= 55) & (x["行情源数量"] >= 2)
    )
    x["观察级别"] = pd.cut(x["综合评分"], [-.01,59.99,69.99,79.99,89.99,100.01],
        labels=["一般观察","普通观察","备选观察","重点观察","强势观察"]).astype("string")
    return x.sort_values(["可用候选","综合评分","成交额"], ascending=[False,False,False])

def export(df, sources, errors):
    x = df.copy()
    x.insert(0, "排名", range(1, len(x)+1))
    x.insert(1, "筛选日期", TODAY)
    x.insert(2, "数据采集时间", datetime.now().strftime("%H:%M:%S"))
    candidates = x[x["可用候选"] & (x["综合评分"] >= 50)].head(10).copy()
    columns = ["排名","代码","名称","最新价","涨跌幅","成交额","量比","换手率","60日涨幅",
               "综合评分","数据完整度","观察级别","行情源数量","行情源","入选理由"]
    detail = ["排名","代码","名称","最新价","涨跌幅","成交额","昨收","量比","换手率","涨速","振幅",
              "60日涨幅","竞价表现分","资金表现分","板块表现分","技术指标分","市场情绪分",
              "综合评分","数据完整度","可用候选","价格偏差","行情源数量","行情源"]
    notes = [
        "本工具仅用于研究观察，不构成投资建议，不保证涨停，不自动下单。",
        "自动逐个尝试东方财富、新浪、腾讯公开快照接口；不可用的源会记录日志并跳过。通达信/同花顺未安装或未配置授权接口时不参与采集。",
        "当前实际接入东方财富、新浪、腾讯三路公开快照；通达信与同花顺尚未接入，不能将其计为可用行情源。三方字段不完全一致，未通过字段校验的来源会被跳过。",
        "候选必须有至少2个可用源、价格偏差不超过1%、关键字段齐全且数据完整度不低于55%。",
        "板块表现分暂不参与：当前免费源组合没有可靠统一的实时行业强度字段，避免伪造板块数据。",
        "部分接口字段不一致；缺失指标不会伪造。动态归一化分数只适合观察排序，不是涨停概率。",
        "可用行情源："+("、".join(sources) if sources else "无"),
        "失败源："+("；".join(f"{n}: {e[:250]}" for n,e in errors) if errors else "无")
    ]
    with pd.ExcelWriter(REPORT, engine="openpyxl") as writer:
        candidates[columns].to_excel(writer, sheet_name="今日候选", index=False)
        x[detail].to_excel(writer, sheet_name="全市场评分", index=False)
        pd.DataFrame({"使用说明":notes}).to_excel(writer, sheet_name="使用说明", index=False)
        for ws in writer.book.worksheets:
            ws.freeze_panes = "A2"; ws.auto_filter.ref = ws.dimensions
            for cell in ws[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="1F4E78")
                cell.alignment = Alignment(horizontal="center")
            for col in ws.columns:
                width = max(len(str(c.value)) if c.value is not None else 0 for c in col)
                ws.column_dimensions[get_column_letter(col[0].column)].width = min(max(width+2,12),42)
    if not candidates.empty:
        hist = candidates[columns].copy()
        hist["运行时间"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        hist.to_csv(HISTORY, mode="a" if HISTORY.exists() else "w", header=not HISTORY.exists(),
                    index=False, encoding="utf-8-sig")
    return len(candidates)

def main():
    logging.info("LimitUpHunter 多行情源版启动")
    # 如需开盘前自动等待，保留09:26:20；盘后手动测试时可在配置里关闭等待。
    if "--wait" in sys.argv:
        target = datetime.now().replace(hour=9, minute=26, second=20, microsecond=0)
        if datetime.now() < target:
            seconds = (target-datetime.now()).total_seconds()
            logging.info("等待至09:26:20：%.0f秒", seconds); time.sleep(seconds)
    data, sources, errors = fetch_all_sources()
    ranked = build_scores(data)
    count = export(ranked, sources, errors)
    print(f"完成：{REPORT}\n融合后股票数：{len(ranked)}；候选数：{count}\n行情源：{'、'.join(sources)}")

if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        logging.exception("运行失败：%s", exc)
        print(f"程序运行失败：{exc}\n请查看 logs 文件夹。")
        try: input("按回车退出...")
        except EOFError: pass
        sys.exit(1)
