import bisect
import csv
import json
import math
import statistics
from datetime import datetime
from pathlib import Path
import openpyxl

SOURCE = Path(r"C:/Users/Owner/Desktop/多维数据比较1211.xlsx")  # 源表文件名1211，数据截面cell(1,1)=2026-12-11
HOLDINGS_Q3_SOURCE = Path(r"C:/Users/Owner/Desktop/周报/重仓持股26Q3.xlsx")
HOLDINGS_Q2_SOURCE = Path(r"C:/Users/Owner/Desktop/每周更新/二季度机构重仓股持仓汇总.xlsx")  # 原重仓持股26Q2.xlsx已删除，此为同源替代（2026二季，表头结构一致）
HOLDINGS_DATABASE = Path(r"C:/Users/Owner/Desktop/周报/主动偏股基金数据库_2026Q3.xlsx")
RECENT_IPO_SOURCE = Path(r"C:/Users/Owner/WorkBuddy/2026-10-26-13-16-06/recent_ipos_20261209.csv")
OUTPUT = Path(r"C:/Users/Owner/Desktop/周报/行业比较与个股筛选模型_20261211.html")
ASOF = datetime(2026, 12, 11)
PB_INDUSTRIES = {"银行", "非银金融", "房地产"}


def num(v):
    return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) and math.isfinite(float(v)) else None


def pct(v):
    v = num(v)
    if v is None:
        return None
    return v * 100 if abs(v) <= 1.5 else v


def parse_date(v):
    if isinstance(v, datetime):
        return v
    if isinstance(v, str) and v.strip():
        try:
            return datetime.strptime(v.strip()[:10], "%Y-%m-%d")
        except ValueError:
            return None
    return None


def add_two_months(d):
    m = d.month + 2
    return datetime(d.year + (1 if m > 12 else 0), m - 12 if m > 12 else m, min(d.day, 28))


def clamp(v):
    return max(0, min(100, v))


def cross_scores(items, key, higher=True, missing=50):
    values = sorted(x[key] for x in items if x.get(key) is not None)
    n = len(values)
    for x in items:
        v = x.get(key)
        if v is None or n == 0:
            x[key + "Score"] = missing
            continue
        if n == 1:
            x[key + "Score"] = 50
            continue
        left = bisect.bisect_left(values, v)
        right = bisect.bisect_right(values, v)
        rank = (left + right - 1) / 2
        score = 100 * rank / (n - 1)
        x[key + "Score"] = score if higher else 100 - score


def minmax_scores(items, key, missing=0):
    # 层级内线性缩放0—100：最大值100、最小值0，不做排名分位，保留原始差距。
    values = [x[key] for x in items if x.get(key) is not None]
    lo, hi = (min(values), max(values)) if values else (0.0, 0.0)
    for x in items:
        v = x.get(key)
        if v is None or hi <= lo:
            x[key + "Score"] = missing
        else:
            x[key + "Score"] = (v - lo) / (hi - lo) * 100


def own_level_score(values, current):
    vals = [num(v) for v in values if num(v) is not None]
    if current is None or len(vals) < 2:
        return 50
    less = sum(v < current for v in vals)
    equal = sum(v == current for v in vals)
    return clamp(100 * (less + (equal - 1) / 2) / (len(vals) - 1))


def roe_cycle(values):
    vals = [num(x) for x in values]
    r25, r26, r27 = vals[4], vals[5], vals[6]
    if r26 is None or r27 is None:
        return "数据不足", None
    delta = r27 - r26
    valid = [x for x in vals if x is not None]
    if delta < -0.1:
        label = "拐头向下"
    elif delta > 0.1:
        history = [x for x in vals[:6] if x is not None]
        trough = min(history) if history else r26
        if abs(r26 - trough) <= 0.5 or (r25 is not None and abs(r25 - trough) <= 0.5):
            label = "底部反弹"
        elif r25 is not None and r26 > r25 + 0.1:
            label = "持续向上"
        else:
            label = "修复向上"
    else:
        label = "高位平稳" if valid and r27 >= statistics.median(valid) else "低位平稳"
    return label, delta


def revision(cur, prev):
    cur, prev = num(cur), num(prev)
    if cur is None or prev is None:
        return None
    return (cur - prev) / abs(prev) * 100 if abs(prev) > 1e-12 else None


def weekly_streak(latest, wk1, wk2, wk3):
    # 尾部连续周度上修次数：最新>上周计1，再上周>上上周计2，再上上周>上上上周计3；任一缺失即中断。
    vals = [num(latest), num(wk1), num(wk2), num(wk3)]
    if any(v is None for v in vals):
        return 0
    streak = 0
    for a, b in ((0, 1), (1, 2), (2, 3)):
        if vals[a] > vals[b]:
            streak += 1
        else:
            break
    return streak


def digest(pe26, pe27, pe28):
    pes = [pe26, pe27, pe28]
    if all(v is None or v <= 0 for v in pes):
        return {"digestYear": None, "digestScore": 0, "digestLabel": "PE不适用", "digestRisk": "高"}
    for year, v, score, risk in zip((2026, 2027, 2028), pes, (100, 70, 30), ("低", "中", "高")):
        if v is not None and 0 < v < 30:
            return {"digestYear": year, "digestScore": score, "digestLabel": f"{str(year)[2:]}E已≤30x", "digestRisk": risk}
    return {"digestYear": None, "digestScore": 0, "digestLabel": "28E仍未消化", "digestRisk": "高"}


wb = openpyxl.load_workbook(SOURCE, data_only=True, read_only=True)
ws = wb["多维比较"]
# 只读流式读取，避免非只读模式下工作簿对象图占用过多内存。
head_rows = []
for row in ws.iter_rows(min_row=1, max_row=184, max_col=68, values_only=True):
    head_rows.append(row)
assert len(head_rows[0]) >= 68 and parse_date(head_rows[0][0]) == ASOF, "源表列数或数据截面与模型日期不一致"
assert head_rows[2][19] == "27E EPS（最新）" and head_rows[2][30] == "当前PE分位数"


def unpack(row, level, parent=None):
    code, name = str(row[0] or ""), str(row[1] or "")
    industry = parent or (str(row[2] or "") if level == "stock" else name)
    # 68列周度结构（1031版起）：EPS/ROE均为周度序列（最新/上周/上上周/上上上周），上修口径=周度（最新 vs 上周）。
    eps = [num(row[i]) for i in (10, 11, 12, 13, 14, 15, 19, 23)]
    roe = [num(row[i]) for i in (34, 35, 36, 37, 38, 39, 41, 45)]
    cycle, roe_delta = roe_cycle(roe[:7])
    method = "PB" if industry in PB_INDUSTRIES else "PE"
    pe_pct, pb_pct = num(row[30]), num(row[49])
    val_pct = pb_pct if method == "PB" else pe_pct
    pe26, pe27, pe28 = num(row[27]), num(row[28]), num(row[29])
    val_multiple = num(row[47]) if method == "PB" else pe27
    unlock_date = parse_date(row[65])
    unlock_ratio = num(row[67])
    unlock_amount = num(row[66]) * num(row[5]) / 10000 if num(row[66]) is not None and num(row[5]) is not None else None
    growth27 = num(row[25]) if num(row[15]) is not None and num(row[15]) > 0 else None
    growth_all = [num(row[24]) if num(row[14]) is not None and num(row[14]) > 0 else None,
                  growth27,
                  num(row[26]) if num(row[16]) is not None and num(row[16]) > 0 else None]
    _rh = [v for v in roe[:5] if v is not None]
    roe_z = None
    if roe[6] is not None and len(_rh) >= 3:
        _m = sum(_rh) / len(_rh)
        _sd = (sum((v - _m) ** 2 for v in _rh) / len(_rh)) ** 0.5
        roe_z = (roe[6] - _m) / _sd if _sd > 1e-9 else None
    item = {
        "code": code, "name": name, "level": level, "industry": industry, "subindustry": str(row[3] or ""),
        "roeZ": roe_z, "dps25": num(row[54]), "price": num(row[5]),
        "marketCap": num(row[4]), "week": num(row[6]), "month": num(row[7]), "ytd": num(row[8]), "since924": num(row[9]),
        "eps": eps, "eps27": eps[6], "epsGrowth": growth27, "epsGrowthAll": growth_all, "epsRev": revision(row[19], row[20]),
        "epsStreak": weekly_streak(row[19], row[20], row[21], row[22]),
        "epsLevelRaw": own_level_score(eps[:7], eps[6]),
        "roe": roe, "roe26": roe[5], "roe27": roe[6], "roeDelta": roe_delta,
        "roeRev": roe[6] - num(row[42]) if roe[6] is not None and num(row[42]) is not None else None,
        "roeStreak": weekly_streak(row[41], row[42], row[43], row[44]),
        "cycle": cycle, "method": method, "valPct": val_pct, "pePct": pe_pct, "pbPct": pb_pct,
        "pe26": pe26, "pe27": pe27, "pe28": pe28, "pb27": num(row[47]), "valMultiple": val_multiple,
        "valPass": ((pe_pct is not None and 0 <= pe_pct < 50) or (pb_pct is not None and 0 <= pb_pct < 50)) if (pe_pct is not None or pb_pct is not None) else False,
        "staticYield": num(row[53]), "yield27": pct(row[62]), "payouts": [pct(row[55]), pct(row[56]), pct(row[57])],
        "stable": str(row[60] or ""), "coverage": num(row[64]), "unlockDate": unlock_date.strftime("%Y-%m-%d") if unlock_date else "",
        "unlockRatio": unlock_ratio, "unlockAmount": unlock_amount,
        "unlockAlert": bool(unlock_date and ASOF <= unlock_date <= add_two_months(ASOF) and unlock_ratio is not None and unlock_ratio > 10)
    }
    item["coverage"] = item["coverage"] * 100 if item["coverage"] is not None else None
    item.update(digest(pe26, pe27, pe28))
    return item


industries = [unpack(list(head_rows[r - 1]), "L1" if r <= 50 else "L2") for r in range(20, 185)]
# 剔除一级"综合"行业：行业间可比性差（成分混杂），不参与任何行业口径评分与展示
industries = [x for x in industries if not (x["level"] == "L1" and x["name"] == "综合")]
# 2026-12-07用户指定：数据完全缺失（ROE路径八点全为0/空）的行业直接剔除（多为成分股清空后的空壳二级行业）
_ind_before = len(industries)
industries = [x for x in industries if not all(v is None or abs(v) < 1e-9 for v in x["roe"])]
print(f"[universe] 数据全缺失行业剔除{_ind_before - len(industries)}个，剩余{len(industries)}个")
stocks = []
for row in ws.iter_rows(min_row=185, max_col=68, values_only=True):
    if str(row[0] or "").endswith((".SH", ".SZ", ".BJ")):
        stocks.append(unpack(list(row), "stock"))
del head_rows
wb.close()

# 2026-12-07用户指定：总市值50亿元以下标的全部剔除，不参与任何评分、统计与展示
_cap_before = len(stocks)
stocks = [s for s in stocks if (s["marketCap"] or 0) >= 50]
_cap_removed = _cap_before - len(stocks)
# 2026-12-07用户指定：盈利数据完全缺失（ROE路径2021—2028E八点全为0/空，即无历史也无预测）的标的直接剔除
_nodata_before = len(stocks)
stocks = [s for s in stocks if not all(v is None or abs(v) < 1e-9 for v in s["roe"])]
print(f"[universe] 市值<50亿剔除{_cap_removed}只，盈利数据全缺失剔除{_nodata_before - len(stocks)}只，剩余{len(stocks)}只")
print(f"[cap-filter] 总市值≥50亿：{_cap_before}→{len(stocks)}只（剔除{_cap_before - len(stocks)}只）")

# ---------- 价格分重构：长期底部四因子（2026-12-07用户指定，未经回测）----------
# 40%牛市记忆（前复权月线最高点落在2015/2018H1/2021牛市窗口）+20%距历史高点回撤（越深越好）
# +20%近5年复权累计收益（越低越好，上市不足5年计中性50）+20%924以来涨跌幅（仅负收益计跌幅分位）
# 数据源：东方财富/腾讯公开行情（前复权；北交所不复权日线），月收盘价截至数据截面日
BOTTOM_CACHE = Path(__file__).parent / "bottomprice_20261211.csv"
bottom_map = {}
with BOTTOM_CACHE.open("r", encoding="utf-8-sig", newline="") as f:
    for row in csv.DictReader(f):
        _dd, _r5 = row["drawdownPct"], row["ret5yPct"]
        bottom_map[row["code"].split(".")[0]] = (row["peakDate"],
                                                 abs(float(_dd)) if _dd else None,
                                                 float(_r5) if _r5 else None)
for s in stocks:
    pk, dd, r5 = bottom_map.get(s["code"].split(".")[0], ("", None, None))
    s["peakDate"] = pk
    s["drawdown"] = dd
    s["ret5y"] = r5
    s["bullTop"] = 100 if (pk[:4] in ("2015", "2021") or "2018-01" <= pk <= "2018-06-30") else 0
_bottom_miss = sum(1 for s in stocks if s["peakDate"] == "" and (s["marketCap"] or 0) >= 50)
print(f"[bottom] 行情覆盖缺失（计中性）{_bottom_miss}只")

# ---------- 盈利质量：ROE历史位置(60%) + 现金分红覆盖(40%)（2026-12-07用户指定，未经回测）----------
# 覆盖 = TTM经营现金流(FCF=OCF−购建固定资产等资本开支) ÷ 分红总额（25年DPS×总股本，总股本=总市值/股价）
# 数据源：东方财富 F10 现金流量表（G/B/I/S 专用报表回落），TTM=本期累计+上年年报−上年同期累计
OCF_CACHE = Path(__file__).parent / "ocf_fcf_20261211.csv"
ocf_map = {}
with OCF_CACHE.open("r", encoding="utf-8-sig", newline="") as f:
    for row in csv.DictReader(f):
        _o = float(row["ttmOCF"]) if row["ttmOCF"] else None
        _c = float(row["ttmCapex"]) if row["ttmCapex"] else None
        ocf_map[row["code"]] = (_o, _c)
for s in stocks:
    _o, _c = ocf_map.get(s["code"].split(".")[0], (None, None))
    s["ttmOCF"], s["ttmCapex"] = _o, _c
    s["ocfDiv"] = s["fcfDiv"] = None
    s["coverageEff"] = None  # 红利硬门槛用的有效分红覆盖（%）：优先FCF/分红、缺失回退OCF/分红；源表coverage列金融股为0不可用
    if _o is not None and s["dps25"] and s["dps25"] > 0 and s["marketCap"] and s["price"]:
        _div = s["dps25"] * (s["marketCap"] / s["price"])  # 亿元
        if _div > 0:
            s["ocfDiv"] = _o / _div
            s["fcfDiv"] = (_o - _c) / _div if _c is not None else None
            _eff = s["fcfDiv"] if s["fcfDiv"] is not None else s["ocfDiv"]
            s["coverageEff"] = _eff * 100 if _eff is not None else None
_ocf_miss = sum(1 for s in stocks if s["level"] == "stock" and s["ocfDiv"] is None)
_fcf_miss = sum(1 for s in stocks if s["level"] == "stock" and s["fcfDiv"] is None)
print(f"[quality] OCF/分红覆盖缺失{_ocf_miss}只、FCF/分红覆盖缺失{_fcf_miss}只（均计中性50）")

# ---------- 盈利稳定性（2026-12-07用户指定，未经回测）：近7年净利润为正年数 + 变异系数 ----------
# 数据源：东方财富F10利润表（G/B/I/S回落），2019-2025年报归母净利润；年数<4计中性
NP_CACHE = Path(__file__).parent / "np_hist_20261211.csv"
np_map = {}
with NP_CACHE.open("r", encoding="utf-8-sig", newline="") as f:
    for row in csv.DictReader(f):
        _cv = float(row["npCv"]) if row["npCv"] else None
        np_map[row["code"]] = (int(row["posYears"]), _cv)
for s in stocks:
    pos, cv = np_map.get(s["code"].split(".")[0], (None, None))
    if pos is not None and pos == 0 and cv is None:
        pos = pos  # 全亏样本：年数有效，cv缺失中性
    s["npPosYears"], s["npCv"] = pos, cv

# 行业层面四因子：成分股总市值加权聚合（牛市记忆=成分股占比%）
_ind_agg = {}
for s in stocks:
    dd, r5, mc = s["drawdown"], s["ret5y"], (s["marketCap"] or 0)
    for lv, nm in (("L1", s["industry"]), ("L2", s["subindustry"])):
        if not nm:
            continue
        a = _ind_agg.setdefault((lv, nm), [0.0, 0.0, 0.0, 0.0, 0.0, 0.0])  # ddW ddS r5W r5S bullMc totMc
        a[5] += mc
        if s["bullTop"]:
            a[4] += mc
        if dd is not None and mc:
            a[0] += mc
            a[1] += dd * mc
        if r5 is not None and mc:
            a[2] += mc
            a[3] += r5 * mc
for x in industries:
    a = _ind_agg.get((x["level"], x["name"]))
    if a and a[5] > 0:
        x["drawdown"] = round(a[1] / a[0], 2) if a[0] > 0 else None
        x["ret5y"] = round(a[3] / a[2], 2) if a[2] > 0 else None
        x["bullTop"] = round(a[4] / a[5] * 100, 1)
    else:
        x["drawdown"], x["ret5y"], x["bullTop"] = None, None, 0.0
    x["peakDate"] = ""
print("[bottom] 行业四因子聚合完成")

# iFinD新股上市日期：剔除截至数据截面日上市未满一年的标的，避免短历史估值分位失真。
recent_ipos = {}
with RECENT_IPO_SOURCE.open("r", encoding="utf-8-sig", newline="") as f:
    for row in csv.DictReader(f):
        d = datetime.strptime(row["新股上市日期"], "%Y%m%d")
        if ASOF.replace(year=ASOF.year - 1) < d <= ASOF:
            recent_ipos[row["股票代码"]] = d
for s in stocks:
    d = recent_ipos.get(s["code"])
    s["listingDate"] = d.strftime("%Y-%m-%d") if d else ""
    s["recentIPO"] = d is not None

sub_parent = {s["subindustry"]: s["industry"] for s in stocks if s["subindustry"]}
for x in industries:
    if x["level"] == "L2":
        parent = sub_parent.get(x["name"], "")
        x["parent"] = parent
        x["industry"] = parent or x["name"]
        x["method"] = "PB" if x["industry"] in PB_INDUSTRIES else "PE"
        x["valPct"] = x["pbPct"] if x["method"] == "PB" else x["pePct"]
        x["valMultiple"] = x["pb27"] if x["method"] == "PB" else x["pe27"]
        x["valPass"] = x["valPct"] is not None and 0 <= x["valPct"] < 50 and x["valMultiple"] is not None and x["valMultiple"] > 0
    else:
        x["parent"] = x["name"]

industry_yield = {x["name"]: x["staticYield"] for x in industries if x["level"] == "L1"}
for s in stocks:
    # 红利硬门槛（2026-12-07简化框架）：静态股息率>3% + 总市值≥100亿；通过=有效分红覆盖≥100%（FCF优先、OCF回退）
    trig = s["staticYield"] is not None and s["staticYield"] > 3 and (s["marketCap"] or 0) >= 100
    s["divTrigger"] = trig
    s["stablePass"] = s["stable"] == "稳定"
    s["coveragePass"] = s["coverageEff"] >= 100 if s["coverageEff"] is not None else None
    s["yieldPass"] = s["staticYield"] is not None and s["staticYield"] > 3
    s["divPass"] = (s["yieldPass"] and s["coveragePass"] is True) if trig else True
    s["divStatus"] = "非红利约束" if not trig else ("通过" if s["divPass"] else ("未通过" if not s["yieldPass"] else ("待补数据" if s["coveragePass"] is None else "未通过")))


def pct_rank(vals, v):
    """v 在 vals 中的横截面分位(0-100)；vals 需已剔除 None。"""
    clean = [x for x in vals if x is not None]
    if not clean or v is None:
        return None
    return 100.0 * sum(1 for x in clean if x <= v) / len(clean)

# 红利资产策略（2026-12-07简化框架）依赖拥挤度安全分/长期底部分/ROE z等个股得分，
# 因此移至 score_group 之后构建；原三阶段DDM估值走廊框架废弃。

# 2026Q3主动偏股基金前十大重仓：Q3决定最新得分，Q2仅作同口径环比。
# 个股取重仓持股表；行业取数据库的配置与超配汇总，不与26H1全持仓混比。
sub_map = {s["code"]: s["subindustry"] for s in stocks if s["subindustry"]}
stock_industry_map = {s["code"]: s["industry"] for s in stocks}


def load_heavy_holdings(path):
    book = openpyxl.load_workbook(path, data_only=True, read_only=True)
    sheet = book["sheet1"]
    header_rows = list(sheet.iter_rows(min_row=2, max_row=2, max_col=12, values_only=True))
    headers = {str(v): i for i, v in enumerate(header_rows[0]) if v is not None}
    required = ["代码", "持有基金数", "持有公司家数", "持股占流通股比(%)", "持股总市值(万元)", "持股市值占基金股票投资市值比(%)"]
    assert all(k in headers for k in required), (path, headers)
    holdings = {}
    for row in sheet.iter_rows(min_row=3, max_col=12, values_only=True):
        code = str(row[headers["代码"]] or "")
        if not code.endswith((".SH", ".SZ", ".BJ")):
            continue
        value_wan = num(row[headers["持股总市值(万元)"]])
        float_pct = num(row[headers["持股占流通股比(%)"]])
        holdings[code] = {
            "fundCount": num(row[headers["持有基金数"]]) or 0.0,
            "fundCompanies": num(row[headers["持有公司家数"]]) or 0.0,
            "freeFloat": float_pct or 0.0,
            "holdingValue": (value_wan or 0.0) / 10000,
            "fundWeight": num(row[headers["持股市值占基金股票投资市值比(%)"]]) or 0.0,
            "floatMarketCap": value_wan / (float_pct / 100) / 10000 if value_wan is not None and float_pct is not None and float_pct > 0 else None,
            "l1": str(row[headers["所属行业"]] or "") or stock_industry_map.get(code, ""),
            "l2": sub_map.get(code, ""),
        }
    return holdings


def build_stock_overweight(holdings):
    rows = [(code, h) for code, h in holdings.items() if h.get("floatMarketCap") is not None and h["floatMarketCap"] > 0]
    total_weight = sum(h["fundWeight"] for _, h in rows)
    total_cap = sum(h["floatMarketCap"] for _, h in rows)
    for _, h in rows:
        h["fundWeightA"] = 100 * h["fundWeight"] / total_weight if total_weight > 0 else None
        h["marketCapPct"] = 100 * h["floatMarketCap"] / total_cap if total_cap > 0 else None
        h["overweight"] = h["fundWeightA"] - h["marketCapPct"] if h["fundWeightA"] is not None and h["marketCapPct"] is not None else None


current_holdings = load_heavy_holdings(HOLDINGS_Q3_SOURCE)
previous_holdings = load_heavy_holdings(HOLDINGS_Q2_SOURCE)
build_stock_overweight(current_holdings)
build_stock_overweight(previous_holdings)

# 数据库直接提供一级、二级行业的配置比例和超配比例；单位由小数转换为百分点。
dwb = openpyxl.load_workbook(HOLDINGS_DATABASE, data_only=True, read_only=True)


def read_industry_holdings(sheet_name, level):
    rows = list(dwb[sheet_name].iter_rows(values_only=True))
    headers = rows[0]
    q2_col = headers.index(datetime(2026, 6, 30))
    q3_col = headers.index(datetime(2026, 9, 30))
    names = {x["name"] for x in industries if x["level"] == level}
    result = {name: {} for name in names}
    marker_col = 2 if level == "L1" else 1
    for metric, marker in (("fundWeightA", "配置比例"), ("overweight", "超配比例")):
        start = next(i for i, row in enumerate(rows) if row[marker_col] == marker)
        seen = set()
        for row in rows[start + 1:]:
            name = row[2]
            if name not in names or name in seen:
                continue
            q3, q2 = num(row[q3_col]), num(row[q2_col])
            result[name][metric] = q3 * 100 if q3 is not None else None
            result[name]["prev" + metric[0].upper() + metric[1:]] = q2 * 100 if q2 is not None else None
            if metric == "fundWeightA":
                # 配置比例季度历史（2004Q1起，数据库一/二级行业sheet前段），用于2010年以来历史分位
                result[name]["allocHistDates"] = [str(headers[i])[:10] for i in range(3, q3_col + 1)]
                result[name]["allocHistVals"] = [num(v) * 100 if num(v) is not None else None for v in row[3:q3_col + 1]]
                assert len(result[name]["allocHistDates"]) == len(result[name]["allocHistVals"])
            seen.add(name)
            if len(seen) == len(names):
                break
        assert seen == names, (sheet_name, metric, names - seen)
    return result


def hist_percentile(hist, cur, start="2010-03-31", end=None):
    """配置比例在2010(可配)年以来序列中的分位（0-100，平均秩法）"""
    dates, vals = hist
    pts = [v for d, v in zip(dates, vals) if v is not None and d >= start and (end is None or d <= end)]
    if cur is None or len(pts) < 10:
        return None
    below = sum(1 for v in pts if v < cur)
    equal = sum(1 for v in pts if v == cur)
    return round(100 * (below + 0.5 * equal) / len(pts), 1)


industry_db = {"L1": read_industry_holdings("一级行业", "L1"), "L2": read_industry_holdings("二级行业", "L2")}

# ---------- 拥挤度v3（2026-12-07用户指定重构，未经回测）----------
# 40%超配z值 + 20%峰值回撤（撤离越多越安全）+ 20%日均换手率 + 20%历史持仓峰值（明星记忆，越高越安全）
def _zscore(pts, cur):
    if cur is None or len(pts) < 10:
        return None
    m = sum(pts) / len(pts)
    sd = (sum((v - m) ** 2 for v in pts) / len(pts)) ** 0.5
    return (cur - m) / sd if sd > 1e-9 else None


def _peak_drop(pts, cur):
    if cur is None or not pts or max(pts) <= 0:
        return None
    return max(pts) - cur


TURNOVER_CACHE = Path(__file__).parent / "turnover_20261211.csv"
turnover_map = {}
with TURNOVER_CACHE.open("r", encoding="utf-8-sig", newline="") as f:
    for row in csv.DictReader(f):
        turnover_map[row["stock_code"]] = float(row["turnover3m"])  # 日均成交额（亿元）

# 个股季度持仓（兴证数据库·A股持仓明细）：持仓市值/当季全部重仓股合计 → 占比序列（2004Q1起91季）
det_rows = list(dwb["A股持仓明细"].iter_rows(values_only=True))
hdr_det = det_rows[0]
date_cols = [i for i, v in enumerate(hdr_det) if isinstance(v, datetime)]
i2_abs = max(i for i in date_cols if hdr_det[i] <= datetime(2026, 6, 30))
k2 = date_cols.index(i2_abs) + 1
col_sums = [0.0] * len(date_cols)
for r in det_rows[1:]:
    if r[0] is None:
        continue
    for j, i in enumerate(date_cols):
        v = num(r[i])
        if v:
            col_sums[j] += v
stock_crowd = {}
for r in det_rows[1:]:
    code = r[0]
    if code is None:
        continue
    pcts = [num(r[i]) / col_sums[j] * 100 if num(r[i]) is not None and col_sums[j] > 0 else None
            for j, i in enumerate(date_cols)]
    pts = [p for p in pcts if p is not None]
    q3p, q2p = pcts[-1], pcts[-2]
    pts2n = [p for p in pcts[:k2] if p is not None]
    peak = max(pts) if pts and max(pts) > 0 else 0.0
    peak_prev = max(pts2n) if pts2n and max(pts2n) > 0 else 0.0
    stock_crowd[code] = (_zscore(pts, q3p), _peak_drop(pts, q3p),
                         _zscore(pts2n, q2p), _peak_drop(pts2n, q2p), peak, peak_prev)
print(f"[crowd-v3] 个股持仓序列 {len(stock_crowd)} 只，窗口 {hdr_det[date_cols[0]]:%Y-%m-%d}~{hdr_det[date_cols[-1]]:%Y-%m-%d}")

# 行业日均换手率代理：行业内日均成交额合计/总市值合计（近63个交易日）
ind_amt, ind_mcap = {}, {}
for s in stocks:
    a = turnover_map.get(s["code"])
    mc = s["marketCap"]
    if a is None or not mc:
        continue
    for lv, nm in (("L1", s.get("industry")), ("L2", s.get("subindustry"))):
        if nm:
            key = (lv, nm)
            ind_amt[key] = ind_amt.get(key, 0) + a
            ind_mcap[key] = ind_mcap.get(key, 0) + mc
industry_turnover = {k: ind_amt[k] / ind_mcap[k] * 100 for k in ind_amt if ind_mcap[k] > 0}

# 仓位周报动态数据（来源：公募基金仓位周报2026-12-11，占已披露A股前十大重仓股市值比例；主动变化为模型估算）
# 2026-12-13用户指定：一级行业拥挤度的"当前仓位"锚点改用周报最新测算仓位（勾稽验证：周报current−oct_total≡26Q3重仓披露配置，偏差全部为0，同口径可直接拼接）
POS_WEEK_SOURCE = Path(__file__).parent / "posweek_20261211.json"
pos_week = {}
if POS_WEEK_SOURCE.exists():
    import json as _json
    _pw = _json.loads(POS_WEEK_SOURCE.read_text(encoding="utf-8"))
    pos_week = {w["name"]: {"posCurrent": round(w["current"], 2), "posActive": round(w["active_delta"], 2),
                            "posWeek": round(w["week_active"], 2),
                            "posOW": round(w["current_overweight"], 2), "posQ4": round(w["oct_total"], 2),
                            "curRaw": w["current"]}
                for w in _pw["weekly"]}


for s in stocks:
    s.update({"fundCount": 0.0, "fundCompanies": 0.0, "freeFloat": 0.0, "holdingValue": 0.0, "fundWeight": 0.0, "fundWeightA": None, "marketCapPct": None, "overweight": None})
    s.update(current_holdings.get(s["code"], {}))
    s["hasFundHolding"] = s["code"] in current_holdings
    prev = previous_holdings.get(s["code"], {})
    s["hasPrevFundHolding"] = s["code"] in previous_holdings
    s["prevFundCount"] = prev.get("fundCount", 0.0)
    s["prevFreeFloat"] = prev.get("freeFloat", 0.0)
    s["prevFundWeightA"] = prev.get("fundWeightA")
    s["prevMarketCapPct"] = prev.get("marketCapPct")
    s["prevOverweight"] = prev.get("overweight")
# 个股拥挤度v3四因子（全A横截面分位后加权；子项缺失计中性50）
for s in stocks:
    z, drop, z_prev, drop_prev, peak, peak_prev = stock_crowd.get(s["code"], (None,) * 6)
    s["owZ"], s["peakDrop"], s["owZPrev"], s["peakDropPrev"] = z, drop, z_prev, drop_prev
    s["peakShare"], s["peakSharePrev"] = peak, peak_prev
    amt_yi = turnover_map.get(s["code"])
    s["turnover3m"] = round(amt_yi / s["marketCap"] * 100, 3) if amt_yi is not None and s["marketCap"] else None
for key, hi in (("owZ", True), ("peakDrop", False), ("turnover3m", True), ("peakShare", True),
                ("owZPrev", True), ("peakDropPrev", False), ("peakSharePrev", True)):
    cross_scores(stocks, key, higher=hi, missing=50)
for s in stocks:
    s["crowdRaw"] = 0.40 * s["owZScore"] + 0.20 * s["peakDropScore"] + 0.20 * s["turnover3mScore"] + 0.20 * s["peakShareScore"]
    s["crowdScore"] = 100 - s["crowdRaw"]
    s["prevCrowdRaw"] = round(0.40 * s["owZPrevScore"] + 0.20 * s["peakDropPrevScore"] + 0.20 * s["turnover3mScore"] + 0.20 * s["peakSharePrevScore"], 2)

for level in ("L1", "L2"):
    group = [x for x in industries if x["level"] == level]
    for x in group:
        values = industry_db[level].get(x["name"], {})
        x["fundWeightA"] = values.get("fundWeightA")
        x["overweight"] = values.get("overweight")
        x["marketCapPct"] = x["fundWeightA"] - x["overweight"] if x["fundWeightA"] is not None and x["overweight"] is not None else None
        x["prevFundWeightA"] = values.get("prevFundWeightA")
        x["prevOverweight"] = values.get("prevOverweight")
        x["prevMarketCapPct"] = x["prevFundWeightA"] - x["prevOverweight"] if x["prevFundWeightA"] is not None and x["prevOverweight"] is not None else None
        # 因子2：配置比例2010年以来历史分位（超配历史缺流通市值序列，配置分位为其代理，兴证同口径）
        hist = (values.get("allocHistDates"), values.get("allocHistVals"))
        # 2026-12-13用户指定：一级行业的"当前"锚点改用周报最新测算仓位（与季度序列同口径，勾稽偏差0）；
        # 二级行业周报未覆盖，仍用26Q3披露口径
        pw_item = pos_week.get(x["name"]) if level == "L1" else None
        if pw_item is not None:
            x.update(pw_item)
        _anchor = pw_item["curRaw"] if pw_item is not None else x["fundWeightA"]
        x["histPct"] = hist_percentile(hist, _anchor)
        x["prevHistPct"] = hist_percentile(hist, x["prevFundWeightA"], end="2026-06-30")
        hd, hv = values.get("allocHistDates") or [], values.get("allocHistVals") or []
        vals10 = [v for d, v in zip(hd, hv) if v is not None and d >= "2010-03-31"]
        vals10_prev = [v for d, v in zip(hd, hv) if v is not None and "2010-03-31" <= d <= "2026-06-30"]
        x["owZ"] = _zscore(vals10, _anchor)
        x["peakDrop"] = _peak_drop(vals10, _anchor)
        x["peakShare"] = max(vals10) if vals10 else None
        x["owZPrev"] = _zscore(vals10_prev, x["prevFundWeightA"])
        x["peakDropPrev"] = _peak_drop(vals10_prev, x["prevFundWeightA"])
        x["peakSharePrev"] = max(vals10_prev) if vals10_prev else None
        x["turnover3m"] = industry_turnover.get((level, x["name"]))
    # 拥挤度v3四因子（同层级内横截面分位后加权）
    for key, hi in (("owZ", True), ("peakDrop", False), ("turnover3m", True), ("peakShare", True),
                    ("owZPrev", True), ("peakDropPrev", False), ("peakSharePrev", True)):
        cross_scores(group, key, higher=hi, missing=50)
    for x in group:
        x["crowdRaw"] = 0.40 * x["owZScore"] + 0.20 * x["peakDropScore"] + 0.20 * x["turnover3mScore"] + 0.20 * x["peakShareScore"]
        x["crowdScore"] = 100 - x["crowdRaw"]
        x["prevCrowdRaw"] = round(0.40 * x["owZPrevScore"] + 0.20 * x["peakDropPrevScore"] + 0.20 * x["turnover3mScore"] + 0.20 * x["peakSharePrevScore"], 2)
for x in stocks + industries:
    x["crowdRaw"] = round(x["crowdRaw"], 2)
    x["crowdScore"] = round(x["crowdScore"], 2)
    x["crowdChange"] = round(x["crowdRaw"] - x["prevCrowdRaw"], 2)
    x["overweightChange"] = round(x["overweight"] - x["prevOverweight"], 6) if x["overweight"] is not None and x["prevOverweight"] is not None else None
    x["fundWeightChange"] = round(x["fundWeightA"] - x["prevFundWeightA"], 6) if x["fundWeightA"] is not None and x["prevFundWeightA"] is not None else None
    x["crowdRisk"] = "极高" if x["crowdRaw"] >= 80 else ("高" if x["crowdRaw"] >= 60 else ("中" if x["crowdRaw"] >= 40 else ("低" if x["crowdRaw"] >= 20 else "极低")))


def score_group(items, is_stock=False):
    for horizon in ("month", "ytd", "since924"):
        negative = [x for x in items if x.get(horizon) is not None and x[horizon] < 0]
        for x in negative:
            x[horizon + "Loss"] = -x[horizon]
        cross_scores(negative, horizon + "Loss", higher=True, missing=0)
        for x in items:
            x[horizon + "Score"] = x.get(horizon + "LossScore", 0)
    if is_stock:
        # 牛市记忆为二值因子：见顶于牛市窗口直接计100，否则0（不做分位平摊）
        for x in items:
            x["bullTopScore"] = float(x["bullTop"])
    else:
        cross_scores(items, "bullTop", higher=True, missing=0)
    cross_scores(items, "drawdown", higher=True, missing=50)
    cross_scores(items, "ret5y", higher=False, missing=50)
    cross_scores(items, "epsGrowth", higher=True, missing=50)
    cross_scores(items, "epsRev", higher=True, missing=50)
    cross_scores(items, "roeZ", higher=True, missing=50)
    cross_scores(items, "fcfDiv", higher=True, missing=50)
    cross_scores(items, "ocfDiv", higher=True, missing=50)
    cross_scores(items, "npPosYears", higher=True, missing=50)
    cross_scores(items, "npCv", higher=False, missing=50)
    for x in items:
        # 长期底部价格分（2026-12-07用户指定）：牛市记忆40%＋距高点回撤20%＋近5年收益20%＋924以来20%
        x["priceScore"] = 0.40 * x["bullTopScore"] + 0.20 * x["drawdownScore"] + 0.20 * x["ret5yScore"] + 0.20 * x["since924Score"]
        # 盈利动能（2026-12-07用户指定重构，未经回测）：40% 27E同比增速 + 20% 周度上修
        # + 20% 近7年净利润为正年数 + 20% 近7年净利润变异系数（越低越稳；行业后两项计中性50）
        _stab = (0.20 * x["npPosYearsScore"] + 0.20 * x["npCvScore"]) if level == "stock" else 20.0
        x["profitScore"] = 0.40 * x["epsGrowthScore"] + 0.20 * x["epsRevScore"] + _stab
        # 盈利质量（2026-12-07用户指定，未经回测）：60% ROE历史位置z值 + 40%现金分红覆盖
        # 个股优先FCF/分红覆盖（TTM OCF−Capex），缺失回退OCF/分红；行业不适用计中性50
        _cov = (x["fcfDivScore"] if x["fcfDiv"] is not None else x["ocfDivScore"]) if level == "stock" else 50.0
        x["covKind"] = "FCF" if (level == "stock" and x["fcfDiv"] is not None) else "OCF"
        x["roeScore"] = clamp(0.60 * x["roeZScore"] + 0.40 * _cov)
        # 连续周度上修加分：尾部连续≥2次+3分、连续3次+5分，仅适用盈利动能分，上限100。
        x["profitBonus"] = 5 if x["epsStreak"] >= 3 else (3 if x["epsStreak"] == 2 else 0)
        x["profitScore"] = clamp(x["profitScore"] + x["profitBonus"])
        x["roeBonus"] = 0
        x["fundamentalScore"] = (x["profitScore"] + x["roeScore"]) / 2
        # 估值性价比：40% PE分位便宜 + 40% PB分位便宜 + 20% 利润消化
        # （28E仍未首次PE<30x计0、28E消化30、27E消化70、26E即消化100；行业计中性50）
        _pe_cheap = clamp(100 - x["pePct"]) if x["pePct"] is not None else 50.0
        _pb_cheap = clamp(100 - x["pbPct"]) if x["pbPct"] is not None else 50.0
        _digest = x["digestScore"] if is_stock else 50.0
        x["cheapScore"] = clamp(0.5 * _pe_cheap + 0.5 * _pb_cheap)
        x["matchScore"] = None
        x["valuationScore"] = clamp(0.40 * _pe_cheap + 0.40 * _pb_cheap + 0.20 * _digest)
        # 2026-12-07用户指定权重（未经回测）：盈利动能10 / 盈利质量20 / 估值20 / 长期底部20 / 拥挤度30
        x["totalScore"] = 0.10 * x["profitScore"] + 0.20 * x["roeScore"] + 0.20 * x["valuationScore"] + 0.20 * x["priceScore"] + 0.30 * x["crowdScore"]
        for k in ("priceScore", "profitScore", "roeScore", "fundamentalScore", "cheapScore", "valuationScore", "totalScore"):
            x[k] = round(x[k], 2)
        if x["matchScore"] is not None:
            x["matchScore"] = round(x["matchScore"], 2)


score_group(stocks, True)
for level in ("L1", "L2"):
    score_group([x for x in industries if x["level"] == level], False)


# ---------- 红利资产简化框架（2026-12-07用户指定重构，未经回测） ----------
def build_dividend_strategy(stocks):
    """红利分 = 30%拥挤度安全分 + 20% ROE与盈利稳定 + 20% 长期底部 + 30% 股息率（股息率替代估值性价比）。
    硬性门槛：总市值≥100亿 + 静态股息率>3% + 有效分红覆盖≥100%（FCF/分红优先、缺失回退OCF/分红）；
    并剔除上市未满一年。ROE与盈利稳定 = 50% ROE z（全A分位）+ 25% 近7年净利为正年数 + 25% 近7年净利CV；
    拥挤度安全分与长期底部分直接复用主模型个股得分；股息率分 = 池内静态股息率横截面分位；
    子项缺失计中性50。原三阶段DDM估值走廊框架（理论PB/应有股息率/红马标签）废弃。"""
    pool = []
    for s in stocks:
        if s["recentIPO"] or (s["marketCap"] or 0) < 100:
            continue
        y = s["staticYield"]
        cov = s["coverageEff"]  # 有效分红覆盖（%）：FCF/分红优先，缺失回退OCF/分红
        if not (y is not None and y > 3):
            continue
        if cov is None or cov < 100:
            continue
        _roe = s.get("roeZScore")
        _stab = 0.5 * (s.get("npPosYearsScore") or 50.0) + 0.5 * (s.get("npCvScore") or 50.0)
        pool.append({
            "code": s["code"], "name": s["name"], "industry": s["industry"],
            "marketCap": s["marketCap"],
            "staticYield": round(y, 2),
            "yield27": round(s["yield27"], 2) if s["yield27"] is not None else None,
            "crowdScore": s["crowdScore"], "crowdRisk": s.get("crowdRisk"),
            "priceScore": s["priceScore"], "bullTop": s["bullTop"],
            "qualScore": round(0.5 * (_roe if _roe is not None else 50.0) + 0.5 * _stab, 1),
            "roe27": s.get("roe27"), "roeZ": s.get("roeZ"),
            "npPosYears": s.get("npPosYears"), "npCv": s.get("npCv"),
            "coverage": cov,
            "chinext": s["code"].startswith(("300", "301", "302")),
        })
    if pool:
        ylds = [x["staticYield"] for x in pool]
        for x in pool:
            x["yieldScore"] = round(pct_rank(ylds, x["staticYield"]), 1)
            x["score"] = round(0.30 * x["crowdScore"] + 0.20 * x["qualScore"] + 0.20 * x["priceScore"] + 0.30 * x["yieldScore"], 1)
        pool.sort(key=lambda z: (-z["score"], z["code"]))
        for i, x in enumerate(pool, 1):
            x["rank"] = i
    return {
        "params": {"yieldMin": 3.0, "mcapMin": 100, "covMin": 100,
                    "weights": {"crowd": 0.30, "quality": 0.20, "price": 0.20, "yield": 0.30}},
        "poolCount": len(pool),
        "score70": sum(1 for x in pool if x["score"] >= 70),
        "avgYield": round(sum(x["staticYield"] for x in pool) / len(pool), 2) if pool else None,
        "bullTopN": sum(1 for x in pool if x["bullTop"]),
        "chinextN": sum(1 for x in pool if x["chinext"]),
        "industries": len(set(x["industry"] for x in pool)),
        "list": pool,
    }


DIV_STRATEGY = build_dividend_strategy(stocks)


# ---------- TOP50组合（2026-12-07新增）：综合分优先＋估值硬筛的组合画像 ----------
def build_top50(stocks):
    """选股标准（2026-12-07用户指定）：总市值≥100亿强制线＋剔除上市未满一年，不做估值分位硬筛，
    按综合分（盈利动能10%＋盈利质量20%＋估值20%＋长期底部20%＋拥挤度安全30%）降序取前50。"""
    cand = [s for s in stocks if not s["recentIPO"] and (s["marketCap"] or 0) >= 100]
    cand.sort(key=lambda z: (-z["totalScore"], z["code"]))
    top = cand[:50]
    def med(vals):
        v = sorted(x for x in vals if x is not None)
        return round(v[len(v) // 2], 2) if v else None
    def avg(vals):
        v = [x for x in vals if x is not None]
        return round(sum(v) / len(v), 2) if v else None
    yrs = {"2015": 0, "2018": 0, "2021": 0}
    for x in top:
        if x["peakDate"] and x["peakDate"][:4] in yrs:
            yrs[x["peakDate"][:4]] += 1
    stats = {
        "industries": len(set(x["industry"] for x in top)),
        "bullTopN": sum(1 for x in top if x["bullTop"]),
        "peak2015": yrs["2015"], "peak2018": yrs["2018"], "peak2021": yrs["2021"],
        "avgDrawdown": avg([x["drawdown"] for x in top]),
        "avgPeakShare": avg([x["peakShare"] for x in top]),
        "avgFundWeightA": avg([x["fundWeightA"] for x in top]),
        "medTurnover": med([x["turnover3m"] for x in top]),
        "medMcap": med([x["marketCap"] for x in top]),
        "medPB": med([x["pb27"] for x in top]),
        "medPE": med([x["pe27"] for x in top]),
        "medTotal": med([x["totalScore"] for x in top]),
        "medProfit": med([x["profitScore"] for x in top]),
        "medRoe": med([x["roeScore"] for x in top]),
        "medVal": med([x["valuationScore"] for x in top]),
        "medPrice": med([x["priceScore"] for x in top]),
        "medCrowd": med([x["crowdScore"] for x in top]),
        "candCount": len(cand),
        # 全A对照（未剔除次新的模型样本，供TOP50池对比）
        "allA": {"n": len(stocks),
                  "medPE": med([x["pe27"] for x in stocks]),
                  "medPB": med([x["pb27"] for x in stocks]),
                  "medMcap": med([x["marketCap"] for x in stocks]),
                  "medTurnover": med([x["turnover3m"] for x in stocks]),
                  "avgDrawdown": avg([x["drawdown"] for x in stocks]),
                  "medCrowd": med([x["crowdScore"] for x in stocks]),
                  "bullPct": round(100 * sum(1 for x in stocks if x["bullTop"]) / len(stocks), 1)},
    }
    stats["evacuation"] = round(stats["avgPeakShare"] - stats["avgFundWeightA"], 2) if stats["avgPeakShare"] is not None and stats["avgFundWeightA"] is not None else None
    lst = [{"rank": i, "code": x["code"], "name": x["name"], "industry": x["industry"],
            "totalScore": x["totalScore"], "profitScore": x["profitScore"], "roeScore": x["roeScore"],
            "valuationScore": x["valuationScore"], "priceScore": x["priceScore"], "crowdScore": x["crowdScore"],
            "pe27": x["pe27"], "pb27": x["pb27"], "marketCap": x["marketCap"], "staticYield": x["staticYield"],
            "drawdown": x["drawdown"], "peakDate": x["peakDate"], "bullTop": bool(x["bullTop"])}
           for i, x in enumerate(top, 1)]
    return {"stats": stats, "list": lst}


TOP50 = build_top50(stocks)

for level in ("L1", "L2"):
    for x in [z for z in industries if z["level"] == level]:
        children = [s for s in stocks if (s["industry"] == x["name"] if level == "L1" else s["subindustry"] == x["name"])]
        eligible_children = [s for s in children if not s["recentIPO"]]
        dividend = [s for s in eligible_children if s["divTrigger"] and (s["marketCap"] or 0) >= 100]
        x["stockCount"] = len(eligible_children)
        x["recentIPOCount"] = len(children) - len(eligible_children)
        x["highScoreCount"] = sum(1 for s in eligible_children if s["totalScore"] >= 70 and s["valPass"])
        x["unlockCount"] = sum(1 for s in eligible_children if s["unlockAlert"])
        x["dividendQualityPct"] = 100 * sum(1 for s in dividend if s["divPass"]) / len(dividend) if dividend else None
        x["divTrigger"] = x["staticYield"] is not None and x["staticYield"] > 4

for group in (stocks, [x for x in industries if x["level"] == "L1"], [x for x in industries if x["level"] == "L2"]):
    for rank, x in enumerate(sorted(group, key=lambda z: z["totalScore"], reverse=True), 1):
        x["rank"] = rank

_asof_s = ASOF.strftime("%Y-%m-%d")
payload = {"asof": _asof_s, "monthStart": _asof_s, "unlockEnd": add_two_months(ASOF).strftime("%Y-%m-%d"), "industries": industries, "stocks": stocks, "divStrategy": DIV_STRATEGY, "top50": TOP50}
summary = {
    "stocks": sum(not s["recentIPO"] for s in stocks), "recentIPOs": sum(s["recentIPO"] for s in stocks), "l1": 31, "l2": 134,
    "highIndustries": sum(x["level"] == "L1" and x["totalScore"] >= 60 for x in industries),
    "highStocks": sum(s["totalScore"] >= 70 and s["valPass"] and not s["recentIPO"] for s in stocks),
    "divPass": sum(s["divTrigger"] and s["divPass"] and not s["recentIPO"] and (s["marketCap"] or 0) >= 100 for s in stocks), "unlock": sum(s["unlockAlert"] and not s["recentIPO"] for s in stocks),
    "heldStocks": sum(s["hasFundHolding"] and not s["recentIPO"] for s in stocks),
    "crowdedL1": sum(x["level"] == "L1" and x["crowdRaw"] >= 60 for x in industries),
    "crowdedStocks": sum(s["crowdRaw"] >= 60 and not s["recentIPO"] for s in stocks),
    "topIndustries": [(x["name"], round(x["totalScore"], 1)) for x in sorted([z for z in industries if z["level"] == "L1"], key=lambda z: z["totalScore"], reverse=True)[:8]],
    "topStocks": [(s["name"], s["code"], round(s["totalScore"], 1), s["digestLabel"]) for s in sorted([z for z in stocks if z["valPass"] and not z["recentIPO"]], key=lambda z: z["totalScore"], reverse=True)[:10]]
}
DATA_JSON = json.dumps(payload, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
SUMMARY_JSON = json.dumps(summary, ensure_ascii=False)

HTML = r'''<!DOCTYPE html><html lang="zh-CN"><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>行业与个股性价比评分 · 2026-11-13</title>
<style>
:root{--ink:#18243a;--muted:#6b7688;--line:#e4e8ef;--bg:#f5f6f8;--navy:#162a49;--red:#c83c45;--green:#14806a;--blue:#3467c9;--amber:#a66716}*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--ink);font:14px/1.55 -apple-system,BlinkMacSystemFont,"Segoe UI","Microsoft YaHei",sans-serif}button,input,select{font:inherit}.wrap{max-width:1440px;margin:auto;padding:0 26px 42px}.hero{background:linear-gradient(120deg,#14243e,#24446d);color:#fff;padding:28px 0 0}.hero .wrap{padding-bottom:0}.eyebrow{font-size:11px;letter-spacing:2px;color:#b7c9e4}.hero h1{font-size:28px;margin:6px 0}.hero p{margin:0;color:#d5e0ee}.heroLine{display:flex;justify-content:space-between;align-items:center}.date{text-align:right;color:#c5d3e6;font-size:12px}.date b{display:block;color:#fff;font-size:19px}.nav{display:flex;gap:5px;margin-top:22px;overflow:auto}.nav button{border:0;background:transparent;color:#cfdbec;padding:11px 17px;cursor:pointer;border-radius:7px 7px 0 0;white-space:nowrap}.nav button.active{background:var(--bg);color:var(--navy);font-weight:700}.page{display:none;padding-top:18px}.page.active{display:block}.cards{display:grid;grid-template-columns:repeat(6,1fr);gap:11px;margin-bottom:16px}.card,.panel{background:#fff;border:1px solid var(--line);border-radius:10px}.card{padding:15px}.label,.sub{font-size:12px;color:var(--muted)}.metric{font-size:27px;font-weight:750;line-height:1.2;margin:4px 0}.panel{padding:19px;margin-bottom:15px}.panel h2{font-size:16px;margin:0 0 3px}.panelHead{display:flex;justify-content:space-between;gap:12px;align-items:flex-start;margin-bottom:13px}.weights{display:grid;grid-template-columns:repeat(5,1fr);gap:10px;margin-bottom:16px}.weight{background:#fff;border:1px solid var(--line);border-radius:9px;padding:13px 15px}.weight b{font-size:14px}.weight span{float:right;color:var(--red);font-weight:750}.weight p{margin:4px 0 0;font-size:12px;color:var(--muted)}.grid2{display:grid;grid-template-columns:1.55fr 1fr;gap:15px}.toolbar{display:flex;gap:8px;flex-wrap:wrap;margin:11px 0}.toolbar input,.toolbar select,.btn{border:1px solid #d5dce6;background:#fff;border-radius:7px;padding:8px 10px;color:var(--ink)}.toolbar input{min-width:200px}.btn{cursor:pointer}.btn.primary{background:var(--navy);color:#fff;border-color:var(--navy)}.tableWrap{overflow:auto;border:1px solid var(--line);border-radius:8px}table{width:100%;border-collapse:collapse;white-space:nowrap;font-size:13px}th{background:#f6f8fb;color:#5c687a;font-weight:600;text-align:right;padding:10px;position:sticky;top:0;z-index:1}td{padding:10px;text-align:right;border-top:1px solid #edf0f4}th:first-child,td:first-child,th:nth-child(2),td:nth-child(2){text-align:left}tbody tr:hover{background:#fafbfc}.click{cursor:pointer}.click:hover{color:var(--blue);text-decoration:underline}.score{font-weight:800;font-size:15px}.score.high{color:var(--red)}.score.mid{color:var(--blue)}.miniScore{display:inline-block;width:42px;height:5px;background:#edf0f4;border-radius:4px;margin-left:6px;vertical-align:middle;overflow:hidden}.miniScore i{display:block;height:100%;background:var(--blue)}.tag{display:inline-block;border-radius:5px;padding:2px 7px;font-size:12px;background:#eff2f5;color:#5d697a;white-space:nowrap}.tag.red{background:#fff0f1;color:var(--red)}.tag.green{background:#ecf8f4;color:var(--green)}.tag.amber{background:#fff6e8;color:var(--amber)}.tag.blue{background:#eef4ff;color:var(--blue)}.tag.purple{background:#f5f0ff;color:#8b5cf6}.up{color:var(--red)}.down{color:var(--green)}.scatter{width:100%;height:385px}.scatter text{font-size:11px;fill:#748094}.scatter .grid{stroke:#e2e7ed;stroke-dasharray:3 4}.scatter .axis{stroke:#b9c3d0}.scatter circle{cursor:pointer;stroke:#fff;stroke-width:1.5}.topList{display:grid;gap:3px}.topItem{display:grid;grid-template-columns:28px 1fr auto;align-items:center;gap:9px;padding:9px 0;border-bottom:1px solid #edf0f4}.rank{width:23px;height:23px;border-radius:6px;background:#eff2f6;text-align:center;line-height:23px;color:#657186}.topScore{font-size:18px;font-weight:800;color:var(--red)}.legend{font-size:12px;color:var(--muted)}.note{padding:11px 14px;border:1px solid #eadfc8;background:#fff9ed;color:#72531f;border-radius:8px;margin-bottom:15px;font-size:13px}.empty{text-align:center;padding:30px;color:var(--muted)}.pager{display:flex;justify-content:flex-end;gap:8px;align-items:center;margin-top:11px}.drawer{position:fixed;right:-540px;top:0;width:520px;max-width:96vw;height:100vh;background:#fff;box-shadow:-12px 0 35px #17233b20;z-index:10;padding:24px;overflow:auto;transition:right .2s}.drawer.open{right:0}.overlay{display:none;position:fixed;inset:0;background:#14243f45;z-index:9}.overlay.open{display:block}.close{float:right;border:0;background:#eef1f5;border-radius:50%;width:30px;height:30px;cursor:pointer}.detailGrid{display:grid;grid-template-columns:repeat(4,1fr);gap:8px;margin:16px 0}.detailGrid .card{padding:10px}.detailGrid .metric{font-size:20px}.dim{margin:10px 0}.dimHead{display:flex;justify-content:space-between;font-size:12px}.track{height:7px;background:#edf0f4;border-radius:6px;overflow:hidden;margin-top:4px}.track i{display:block;height:100%;background:var(--blue)}.miniChart{width:100%;height:190px}.rules{display:grid;grid-template-columns:1fr 1fr;gap:12px}.rule{border:1px solid var(--line);border-radius:8px;padding:14px}.rule b{font-size:14px}.rule p{margin:5px 0 0;color:var(--muted);font-size:13px}.unlockGrid{display:grid;grid-template-columns:repeat(3,1fr);gap:10px}.unlockItem{border:1px solid var(--line);border-radius:8px;padding:13px}.foot{font-size:12px;color:var(--muted);margin-top:15px}@media(max-width:1000px){.cards{grid-template-columns:repeat(3,1fr)}.grid2{grid-template-columns:1fr}.unlockGrid{grid-template-columns:repeat(2,1fr)}}@media(max-width:650px){.wrap{padding:0 13px 30px}.hero h1{font-size:23px}.heroLine{display:block}.date{text-align:left;margin-top:10px}.cards{grid-template-columns:repeat(2,1fr)}.weights{grid-template-columns:1fr 1fr}.rules{grid-template-columns:1fr}.unlockGrid{grid-template-columns:1fr}.panel{padding:13px}.detailGrid{grid-template-columns:repeat(2,1fr)}}
.scatter{height:auto;background:#fff;border:1px solid #edf0f4;border-radius:8px}.scatter svg{display:block}.scatter text{font-family:-apple-system,BlinkMacSystemFont,"Segoe UI","Microsoft YaHei",sans-serif;fill:#4b586b}.scatter .tick{font-size:12px;fill:#697586}.scatter .axis{stroke:#8d99aa;stroke-width:1.2}.scatter .grid{stroke:#cbd3de;stroke-width:1;stroke-dasharray:4 4}.scatter .axisTitle{font-size:12px;font-weight:600;fill:#556174}.scatter .indLabel{font-size:12px;font-weight:650;fill:#243754;paint-order:stroke;stroke:#fff;stroke-width:4px;stroke-linejoin:round}.scatter .otherLabel{font-size:11px;font-weight:500;fill:#536174}.scatter circle{cursor:pointer;transition:fill-opacity .15s}.scatter circle:hover{fill-opacity:1;stroke:#14243e;stroke-width:2}.scatter .leader{stroke:#9aa7b8;stroke-width:1}.chartFoot{display:flex;justify-content:space-between;gap:12px;margin-top:8px;font-size:12px;color:#697586}.chartKey{display:flex;gap:14px;flex-wrap:wrap}.chartKey i{display:inline-block;width:8px;height:8px;border-radius:50%;margin-right:5px}.panelHead .btn{white-space:nowrap;padding:6px 10px;font-size:12px}
.metricPill{display:inline-flex;align-items:center;justify-content:center;min-width:52px;height:27px;padding:0 9px;border:1px solid transparent;border-radius:6px;font-size:12px;font-weight:750;font-variant-numeric:tabular-nums}.toneGood{background:#e8f5f0;color:#14715e;border-color:#cce8dd}.toneMid{background:#edf3fd;color:#3467a9;border-color:#dce7f7}.toneWatch{background:#fff5df;color:#9a6713;border-color:#f3e3bb}.toneRisk{background:#fff0f0;color:#b84a52;border-color:#f2d4d6}.cycleTag{display:inline-flex;align-items:center;min-height:25px;padding:2px 9px;border:1px solid transparent;border-radius:6px;font-size:12px;font-weight:650}.valuationTag{display:inline-flex;align-items:center;min-height:25px;padding:2px 8px;border:1px solid transparent;border-radius:6px;font-size:12px;font-weight:650;font-variant-numeric:tabular-nums}.scoreLegend{display:flex;gap:13px;align-items:center;flex-wrap:wrap;margin:-3px 0 12px;font-size:11px;color:#707c8d}.scoreLegend span{display:inline-flex;align-items:center;gap:5px}.scoreLegend i{width:8px;height:8px;border-radius:2px;display:inline-block}
</style></head><body>
<header class="hero"><div class="wrap"><div class="heroLine"><div><div class="eyebrow">MULTI-FACTOR VALUATION SCORE</div><h1>行业与个股性价比评分</h1><p>盈利动能 × 盈利质量 × 估值性价比 × 长期底部 × 拥挤度安全分</p></div><div class="date">数据截面<b>2026-11-13</b>公募持仓截至2026Q3</div></div><nav class="nav"><button class="active" data-page="overview">行业评分</button><button data-page="stocks">个股评分</button><button data-page="crowding">拥挤度</button><button data-page="dividends">红利资产</button><button data-page="top50">TOP50组合</button><button data-page="unlocks">解禁预警</button><button data-page="method">评分口径</button></nav></div></header>
<main class="wrap"><section id="overview" class="page active">
<div class="weights"><div class="weight"><b>盈利动能</b><span>10%</span><p>27E增速40% / 周度上修20%＋连续加分 / 净利正年数20% / 净利CV20%</p></div><div class="weight"><b>盈利质量</b><span>20%</span><p>ROE历史位置(σ)60% / 现金分红覆盖40%（个股）</p></div><div class="weight"><b>估值性价比</b><span>20%</span><p>PE分位40% / PB分位40% / 28E消化30x 20%</p></div><div class="weight"><b>长期底部</b><span>20%</span><p>牛市记忆40% / 距高点回撤20% / 近5年收益20% / 924以来20%</p></div><div class="weight"><b>拥挤度安全分</b><span>30%</span><p>超配z值 / 峰值回撤 / 换手率 / 持仓峰值 · 越拥挤越低</p></div></div>
<div class="grid2"><div class="panel"><div class="panelHead"><div><h2>一级行业：估值分位与综合评分</h2><div class="sub">横轴越左越便宜 · 纵轴越上综合分越高 · 行业估值仅采用历史分位</div></div><button class="btn" id="toggleLabels">显示全部标签</button></div><div id="industryScatter" class="scatter"></div><div class="chartFoot"><div class="chartKey"><span><i style="background:#3467c9"></i>重点行业</span><span><i style="background:#a6b0bf"></i>其他行业</span></div><span>点击圆点查看行业详情</span></div></div><div class="panel"><h2>综合评分领先行业</h2><div class="sub">不再以各指标前1/3取交集</div><div id="topIndustries" class="topList" style="margin-top:12px"></div></div></div>
<div class="panel"><div class="panelHead"><div><h2>行业评分明细</h2><div class="sub">点击行业名称查看详细分解；“成分股”按钮跳转个股｜综合分 = 10%盈利动能 + 20%盈利质量 + 20%估值性价比 + 20%长期底部 + 30%拥挤度安全分</div></div></div><div class="toolbar"><select id="indLevel"><option value="L1">申万一级</option><option value="L2">申万二级</option></select><select id="indMin"><option value="0">全部评分</option><option value="60">综合分≥60</option><option value="70">综合分≥70</option><option value="80">综合分≥80</option></select><input id="indSearch" placeholder="搜索行业 / 代码"><button class="btn" id="exportInd">导出行业CSV</button></div><div class="scoreLegend"><span><i style="background:#14715e"></i>优势 / 向上</span><span><i style="background:#3467a9"></i>中性 / 平稳</span><span><i style="background:#9a6713"></i>偏弱 / 关注</span><span><i style="background:#b84a52"></i>向下 / 高风险</span><span>拥挤度与估值分位按风险反向着色</span></div><div class="tableWrap"><table><thead><tr><th>排名</th><th>行业</th><th>综合分</th><th>价格</th><th>盈利</th><th>盈利质量</th><th>估值分</th><th>拥挤</th><th>估值法/分位</th><th>ROE周期</th><th>高分股</th><th>风险</th></tr></thead><tbody id="indBody"></tbody></table></div></div></section>
<section id="stocks" class="page"><div class="panel"><div class="panelHead"><div><h2>个股综合评分</h2><div class="sub">按估值状态与利润消化分类；默认显示低估值A股，红利质量仅在独立页签判断</div></div><span class="tag blue" id="resultCount"></span></div><div class="toolbar"><input id="stockSearch" placeholder="搜索代码 / 简称 / 行业"><select id="stockIndustry"><option value="">全部一级行业</option></select><select id="stockMode"><option value="low">低估值（分位＜50%）</option><option value="all">全部A股</option><option value="mid">估值中性（50%—80%）</option><option value="high">高估值（分位≥80%）</option><option value="digest">远期利润透支（28E及以后）</option></select><select id="marketCapFilter"><option value="">全部市值</option><option value="small">0—100亿</option><option value="mid">100—500亿</option><option value="large">500亿以上</option></select><select id="listingFilter"><option value="">上市满一年（默认）</option><option value="all">包含上市未满一年</option><option value="recent">仅上市未满一年</option></select><select id="stockMin"><option value="0">全部评分</option><option value="60">综合分≥60</option><option value="70">综合分≥70</option><option value="80">综合分≥80</option></select><select id="cycleFilter"><option value="">全部ROE周期</option><option>底部反弹</option><option>持续向上</option><option>修复向上</option><option>高位平稳</option><option>低位平稳</option><option>拐头向下</option></select><button class="btn primary" id="exportStocks">导出CSV</button></div><div class="tableWrap"><table><thead><tr><th>排名</th><th>股票</th><th>行业</th><th>综合分</th><th>价格</th><th>盈利</th><th>盈利质量</th><th>估值分位</th><th>利润消化</th><th>27E PE</th><th>拥挤</th><th>解禁</th></tr></thead><tbody id="stockBody"></tbody></table></div><div class="pager"><button class="btn" id="prevPage">上一页</button><span class="sub" id="pageLabel"></span><button class="btn" id="nextPage">下一页</button></div></div></section>
<section id="crowding" class="page"><div class="cards" style="grid-template-columns:repeat(4,1fr)" id="crowdCards"></div><div class="panel"><div class="panelHead"><div><h2>行业公募持仓拥挤度</h2><div class="sub">行业拥挤度＝40%超配z值＋20%峰值回撤＋20%日均换手率＋20%配置峰值｜z值=周报最新测算仓位（截至2026-12-04_TOKEN_PW）较2010以来均值偏离（σ）；峰值回撤=配置峰值−周报最新测算仓位（撤离越多越安全）；换手率=近63交易日行业成交额/总市值；配置峰值=2010以来最高配置比例（明星记忆）；二级行业周报未覆盖，锚点仍用26Q3披露口径</div></div></div><div class="toolbar"><select id="crowdIndLevel"><option value="L1">申万一级</option><option value="L2">申万二级</option></select><input id="crowdIndSearch" placeholder="搜索行业"></div><div class="tableWrap" style="max-height:520px"><table><thead><tr><th>行业</th><th>公募配置占比</th><th>流通市值占比</th><th>超配(pct)</th><th>超配环比<br>26Q3-26Q2</th><th>超配z值<br>权重40%</th><th>峰值回撤<br>权重20%</th><th>换手率<br>权重20%</th><th>持仓峰值<br>权重20%</th><th>当前仓位*<br>周报</th><th>最新测算超配*<br>周报口径pct</th><th>Q4以来超配变化*<br>pct·括号内主动</th><th>拥挤度</th><th>风险</th><th>安全得分</th></tr></thead><tbody id="crowdIndBody"></tbody></table></div></div><div class="panel"><div class="panelHead"><div><h2>个股公募持仓拥挤度</h2><div class="sub">拥挤度＝40%超配z值＋20%峰值回撤＋20%日均换手率＋20%持仓峰值｜持仓序列来自兴证数据库《A股持仓明细》（2004Q1起91季），撤离越多越安全，换手率为成交额/总市值代理；数值越高越拥挤</div></div><span class="tag blue" id="crowdStockCount"></span></div><div class="toolbar"><input id="crowdStockSearch" placeholder="搜索代码 / 简称 / 行业"><select id="crowdRiskFilter"><option value="">全部风险等级</option><option>极高</option><option>高</option><option>中</option><option>低</option><option>极低</option></select></div><div class="tableWrap" style="max-height:620px"><table><thead><tr><th>股票</th><th>行业</th><th>持有基金数</th><th>公募配置占比</th><th>流通市值占比</th><th>超配(pct)</th><th>超配环比<br>26Q3-26Q2</th><th>超配z值<br>权重40%</th><th>峰值回撤<br>权重20%</th><th>换手率<br>权重20%</th><th>持仓峰值<br>权重20%</th><th>拥挤度</th><th>风险</th></tr></thead><tbody id="crowdStockBody"></tbody></table></div></div><div class="note">口径：2026Q3主动偏股基金A股前十大重仓，截至2026-09-30；2026Q2仅用于同口径环比。个股配置占比按当季重仓股合计归一为100%；超配＝公募配置占比－流通市值占比，正值为超配、负值为低配。拥挤度＝40%超配z值（配置较2010年以来均值的偏离σ，越大越拥挤）＋20%峰值回撤（持仓峰值−当前，撤离越多越安全）＋20%换手率（近63个交易日成交额/总市值）＋20%历史持仓峰值（越高越安全——“明星记忆”），各因子转横截面分位（个股全A、行业同层级）后加权；子项缺失计中性50，从未被重仓的个股持仓峰值计0。带*列（当前仓位/最新测算超配/Q4以来变化）仅展示不参与打分；一级行业的超配z值与峰值回撤自2026-12-13起改以周报最新测算仓位为"当前"锚点（截至2026-12-04_TOKEN_PW，经勾稽与26Q3披露口径同基座、偏差为0），二级行业仍以26Q3披露值为锚点；拥挤度环比=周报锚点值较26Q2口径值。</div></section>
<section id="dividends" class="page"><div class="panel"><h2>红利资产筛选（简化框架）</h2><div class="sub">红利分＝30%拥挤度安全分＋20%ROE与盈利稳定＋20%长期底部＋30%股息率（股息率替代估值性价比）；硬门槛：市值≥100亿＋静态股息率＞3%＋分红覆盖≥100%（FCF/分红优先、缺失回退OCF/分红）；剔除上市未满一年；创业板个股以紫色标签标注</div><div class="cards" style="grid-template-columns:repeat(5,1fr);max-width:1100px" id="divCards"></div><div class="toolbar"><select id="divFilter"><option value="all">全部红利池</option><option value="s70">红利综合分≥70</option><option value="c60">拥挤安全分≥60</option><option value="bull">牛市记忆票</option><option value="chinext">创业板</option></select><button class="btn" id="exportDiv">导出CSV</button></div><div class="tableWrap"><table><thead><tr><th>排名</th><th>股票</th><th>行业</th><th>红利综合分</th><th>股息率(静态)</th><th>股息率分</th><th>拥挤安全分</th><th>ROE稳定分</th><th>长期底部分</th><th>27E股息率</th><th>市值(亿)</th><th>分红覆盖</th></tr></thead><tbody id="divBody"></tbody></table></div></div></section>
<section id="top50" class="page"><div class="panel"><h2>核心结论</h2><div id="topConclusions" style="display:grid;gap:8px"></div></div><div class="panel"><h2>组合画像统计</h2><div class="sub">TOP50组合特征 · 数据截面2026-11-13</div><div class="tableWrap"><table><thead><tr><th style="width:42%">维度</th><th>数值</th></tr></thead><tbody id="topStatsBody"></tbody></table></div></div><div class="panel"><div class="panelHead"><div><h2>选股名单 TOP50</h2><div class="sub">总市值≥100亿元强制线（不做估值分位硬筛）；按综合分（10%动能＋20%质量＋20%估值＋20%底部＋30%拥挤安全）降序；默认剔除上市未满一年</div></div><button class="btn" id="exportTop50">导出CSV</button></div><div class="tableWrap"><table><thead><tr><th>排名</th><th>股票</th><th>行业</th><th>综合分</th><th>盈利动能</th><th>盈利质量</th><th>估值</th><th>长期底部</th><th>拥挤安全</th><th>27E PE</th><th>27E PB</th><th>市值(亿)</th></tr></thead><tbody id="top50Body"></tbody></table></div></div></section>
<section id="unlocks" class="page"><div class="panel"><h2>解禁预警</h2><div class="sub">按解禁日期由近至远｜2026-11-13至2027-01-02，解禁比例＞10%｜金额按2026-11-13股价估算，仅预警、不影响评分</div><div class="unlockGrid" id="unlockList" style="margin-top:14px"></div></div></section>
<section id="method" class="page"><div class="note">综合分＝盈利动能10%＋盈利质量20%＋估值性价比20%＋长期底部20%＋拥挤度安全分30%。所有子分均转换为0—100的横截面分位，缺失子项计中性50。样本剔除：总市值50亿元以下、上市未满一年、盈利数据完全缺失。</div><div class="rules"><div class="rule"><b>盈利动能分 · 10%</b><p>衡量盈利的成长性与边际改善。</p><p>子项：40% 27E EPS同比增速；20% 周度上修（27E最新值较上周，另加连续上修加分：连续≥2周+3分、≥3周+5分）；20% 近7年净利润为正年数（越多越稳）；20% 近7年净利润变异系数（标准差/均值，越低越稳，不足4份年报或均值≤0计中性）。行业不适用净利润稳定性两项（按中性计）。</p></div><div class="rule"><b>盈利质量分 · 20%</b><p>衡量盈利水平与分红保障能力。</p><p>子项：60% ROE历史位置（27E ROE相对自身2021—2025年均值偏离的标准差个数，越高越好，历史点不足3个计中性）；40% 分红覆盖（优先FCF/分红＝TTM经营现金流减资本开支后÷分红总额，缺失回退OCF/分红；分红为0或缺失计中性）。行业不适用分红覆盖（计中性）。</p></div><div class="rule"><b>估值性价比 · 20%</b><p>行业与个股统一口径。</p><p>子项：40% PE便宜分（100－PE历史分位）；40% PB便宜分（100－PB历史分位）；20% 利润消化（26E/27E/28E首次降至PE 30x以下分别计100/70/30分，28E仍未消化计0；行业计中性）。估值硬筛：PE或PB任一历史分位＜50%。</p></div><div class="rule"><b>长期底部分 · 20%</b><p>衡量股价在历史周期中的位置，越接近长期底部得分越高。</p><p>子项：40% 牛市记忆（前复权月线最高价见于2015年、2018上半年或2021年计100，否则0；行业为成分股市值加权占比的分位）；20% 距历史高点回撤（越深越好）；20% 近5年复权累计收益（越低越好，上市不足5年计中性）；20% 924以来涨跌幅（仅负收益计入跌幅分位，非负计0）。行业层面回撤与5年收益按成分股总市值加权。</p></div><div class="rule"><b>拥挤度安全分 · 30%</b><p>衡量机构持仓与交易的拥挤程度，安全分＝100－拥挤度，越拥挤得分越低。</p><p>子项：40% 超配z值（2026Q3配置较2010年以来均值的偏离σ，越大越拥挤）；20% 峰值回撤（持仓峰值－当前值，撤离越多越安全）；20% 换手率（近63个交易日日均成交额/总市值）；20% 历史持仓峰值（2004Q1以来最高配置占比，越高越安全）。个股取全A分位、行业取同层级分位后加权；从未被重仓个股的持仓峰值计0。报告期2026Q3，季报披露有滞后。</p></div><div class="rule"><b>上市历史要求</b><p>默认剔除上市未满一年的股票，避免短历史PE/PB分位失真。个股页可通过“包含/仅看上市未满一年”切换查看，次新股不参与默认高分股统计。</p></div><div class="rule"><b>红利资产筛选</b><p>红利分＝30%拥挤度安全分＋20%ROE与盈利稳定＋20%长期底部＋30%股息率（股息率直接替代估值性价比）。其中ROE与盈利稳定＝50% ROE z值＋25% 近7年净利为正年数＋25% 净利变异系数；拥挤安全分与长期底部分复用主模型个股得分；股息率分为池内横截面分位。</p><p>硬性门槛：总市值≥100亿元、静态股息率＞3%、分红覆盖≥100%（FCF优先、回退OCF），并剔除上市未满一年。创业板入选个股以紫色标签标注。</p></div></div></section><div class="foot">数据源：多维数据比较1113.xlsx · 多维比较（2026-11-13）；重仓持股26Q3.xlsx、重仓持股26Q2.xlsx、主动偏股基金数据库_2026Q3.xlsx（2026Q3/Q2前十大重仓）；同花顺iFinD上市日期（2026-10-30查询、2026-11-17复核）｜评分为相对比较工具，不构成投资建议</div></main>
<div class="overlay" id="overlay"></div><aside class="drawer" id="drawer"></aside><script id="modelData" type="application/json">__DATA__</script><script>
const DATA=JSON.parse(document.getElementById('modelData').textContent),SUMMARY=__SUMMARY__,$=id=>document.getElementById(id);
const fmt=(v,d=1)=>v===null||v===undefined||Number.isNaN(v)?'—':Number(v).toFixed(d),esc=s=>String(s??'').replace(/[&<>"']/g,m=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[m]));
const tag=(s,t='')=>`<span class="tag ${t}">${esc(s)}</span>`,score=v=>`<span class="score ${v>=70?'high':v>=50?'mid':''}">${fmt(v)}</span>`,bar=v=>`<span class="miniScore"><i style="width:${v||0}%"></i></span>`;
const metricPill=(v,risk=false)=>{const n=Number(v)||0,tone=risk?(n>=80?'toneRisk':n>=60?'toneWatch':n>=40?'toneMid':'toneGood'):(n>=70?'toneGood':n>=40?'toneMid':'toneWatch');return `<span class="metricPill ${tone}" title="${risk?'拥挤度越高，风险越大':'分数越高，表现越优'}">${fmt(v)}</span>`};
const cyclePill=c=>{const tone=c==='拐头向下'?'toneRisk':c==='低位平稳'?'toneWatch':c==='高位平稳'?'toneMid':'toneGood';return `<span class="cycleTag ${tone}">${esc(c)}</span>`};
const valuationPill=(method,pct)=>{const n=Number(pct),tone=pct===null?'toneMid':n>=80?'toneRisk':n>=60?'toneWatch':n>=30?'toneMid':'toneGood';return `<span class="valuationTag ${tone}">${method} ${fmt(pct)}%</span>`};
const signed=(v,d=2)=>v===null||v===undefined||Number.isNaN(v)?'—':(v>0?'+':'')+fmt(v,d);
let stockPage=1,pageSize=60,currentStocks=[],showAllLabels=false;
function init(){
 $('stockIndustry').innerHTML+=[...new Set(DATA.stocks.map(x=>x.industry))].sort().map(x=>`<option>${esc(x)}</option>`).join('');
 const l1=DATA.industries.filter(x=>x.level==='L1');renderScatter(l1);renderTop(l1);renderIndustries();renderStocks();renderCrowding();renderRisks();renderTop50Page();
 document.querySelectorAll('.nav button').forEach(b=>b.onclick=()=>{document.querySelectorAll('.nav button,.page').forEach(x=>x.classList.remove('active'));b.classList.add('active');$(b.dataset.page).classList.add('active')});
 ['indLevel','indMin','indSearch'].forEach(id=>$(id).oninput=renderIndustries);['stockSearch','stockIndustry','stockMode','marketCapFilter','listingFilter','stockMin','cycleFilter'].forEach(id=>$(id).oninput=()=>{stockPage=1;renderStocks()});
 $('prevPage').onclick=()=>{if(stockPage>1){stockPage--;renderStocks()}};$('nextPage').onclick=()=>{if(stockPage*pageSize<currentStocks.length){stockPage++;renderStocks()}};$('exportStocks').onclick=exportStocks;$('exportInd').onclick=exportIndustries;$('divFilter').oninput=renderRisks;$('overlay').onclick=closeDrawer;
 $('toggleLabels').onclick=()=>{showAllLabels=!showAllLabels;$('toggleLabels').textContent=showAllLabels?'仅显示重点标签':'显示全部标签';renderScatter(DATA.industries.filter(x=>x.level==='L1'))};
 ['crowdIndLevel','crowdIndSearch','crowdStockSearch','crowdRiskFilter'].forEach(id=>$(id).oninput=renderCrowding);
}
function renderTop(items){$('topIndustries').innerHTML=[...items].sort((a,b)=>b.totalScore-a.totalScore).slice(0,9).map((x,i)=>`<div class="topItem"><span class="rank">${i+1}</span><div><b class="click" onclick="openIndustry('${esc(x.name)}')">${esc(x.name)}</b><div class="sub">盈利 ${fmt(x.profitScore)} · 估值 ${fmt(x.valuationScore)} · 拥挤 ${fmt(x.crowdRaw)}</div></div><span class="topScore">${fmt(x.totalScore)}</span></div>`).join('')}
function renderScatter(items){
 const W=820,H=455,L=58,R=24,T=24,B=52,pw=W-L-R,ph=H-T-B,x=v=>L+v/100*pw,y=v=>T+(100-v)/100*ph;
 const visible=items.filter(d=>d.valPct!==null),topNames=new Set([...items].sort((a,b)=>b.totalScore-a.totalScore).slice(0,8).map(d=>d.name));
 let s=`<svg viewBox="0 0 ${W} ${H}" width="100%" role="img" aria-label="一级行业估值分位与综合评分散点图"><rect x="${L}" y="${T}" width="${x(50)-L}" height="${y(50)-T}" fill="#fff7f6"/><rect x="${x(50)}" y="${T}" width="${W-R-x(50)}" height="${y(50)-T}" fill="#f7f9fc"/><line class="grid" x1="${x(50)}" y1="${T}" x2="${x(50)}" y2="${H-B}"/><line class="grid" x1="${L}" y1="${y(50)}" x2="${W-R}" y2="${y(50)}"/><line class="axis" x1="${L}" y1="${H-B}" x2="${W-R}" y2="${H-B}"/><line class="axis" x1="${L}" y1="${T}" x2="${L}" y2="${H-B}"/>`;
 [0,25,50,75,100].forEach(v=>{s+=`<line x1="${x(v)}" y1="${H-B}" x2="${x(v)}" y2="${H-B+5}" stroke="#8d99aa"/><text class="tick" x="${x(v)}" y="${H-B+23}" text-anchor="middle">${v}</text><line x1="${L-5}" y1="${y(v)}" x2="${L}" y2="${y(v)}" stroke="#8d99aa"/><text class="tick" x="${L-10}" y="${y(v)+4}" text-anchor="end">${v}</text>`});
 visible.forEach(d=>{const cx=x(d.valPct),cy=y(d.totalScore),r=5+d.totalScore/16,top=topNames.has(d.name);s+=`<circle cx="${cx}" cy="${cy}" r="${r}" fill="${top?'#3467c9':'#a6b0bf'}" fill-opacity="${top?'.9':'.72'}" onclick="openIndustry('${esc(d.name)}')"><title>${esc(d.name)}｜综合 ${fmt(d.totalScore)}｜估值分位 ${fmt(d.valPct)}%｜估值得分 ${fmt(d.valuationScore)}</title></circle>`});
 const placed=[],labels=visible.filter(d=>showAllLabels||topNames.has(d.name)).sort((a,b)=>b.totalScore-a.totalScore);
 labels.forEach(d=>{const cx=x(d.valPct),cy=y(d.totalScore),r=5+d.totalScore/16,w=d.name.length*(showAllLabels?11:12)+8,h=19,cands=[[cx+r+8,cy-r-h],[cx+r+8,cy+r+2],[cx-w-r-8,cy-r-h],[cx-w-r-8,cy+r+2],[cx-w/2,cy-r-h-9],[cx-w/2,cy+r+9],[cx+r+14,cy-h/2],[cx-w-r-14,cy-h/2]];[22,40,58,76].forEach(dy=>{cands.push([cx+r+8,cy-r-h-dy],[cx+r+8,cy+r+dy],[cx-w-r-8,cy-r-h-dy],[cx-w-r-8,cy+r+dy],[cx-w/2,cy-r-h-dy],[cx-w/2,cy+r+dy])});let best=null;
  cands.forEach((c,i)=>{const bx=Math.max(L+3,Math.min(W-R-w-3,c[0])),by=Math.max(T+2,Math.min(H-B-h-2,c[1])),rect={x:bx,y:by,w:w,h:h};let overlap=0;placed.forEach(p=>{const ox=Math.max(0,Math.min(bx+w+6,p.x+p.w+6)-Math.max(bx-6,p.x-6)),oy=Math.max(0,Math.min(by+h+4,p.y+p.h+4)-Math.max(by-4,p.y-4));overlap+=ox*oy});const score=overlap*100+i*.08+Math.hypot(bx+w/2-cx,by+h/2-cy)*.015;if(!best||score<best.score)best={bx,by,w,h,score}});
  placed.push(best);const tx=best.bx+4,ty=best.by+14,near=Math.abs(best.bx+4-cx)<r+12&&Math.abs(ty-cy)<r+12;if(!near)s+=`<line class="leader" x1="${cx}" y1="${cy}" x2="${Math.max(best.bx,Math.min(best.bx+best.w,cx))}" y2="${best.by+best.h/2}"/>`;s+=`<text class="${topNames.has(d.name)?'indLabel':'otherLabel'}" x="${tx}" y="${ty}" onclick="openIndustry('${esc(d.name)}')" style="cursor:pointer">${esc(d.name)}</text>`;
 });
 s+=`<text class="axisTitle" x="${W-R}" y="${H-8}" text-anchor="end">PE/PB历史分位（%）→</text><text class="axisTitle" x="16" y="${T}" transform="rotate(-90 16 ${T})" text-anchor="end">综合评分 →</text></svg>`;$('industryScatter').innerHTML=s;
}
function filteredIndustries(){let q=$('indSearch').value.trim().toLowerCase(),m=Number($('indMin').value);return DATA.industries.filter(x=>x.level===$('indLevel').value&&x.totalScore>=m&&(!q||(x.name+x.code).toLowerCase().includes(q))).sort((a,b)=>b.totalScore-a.totalScore)}
function renderIndustries(){let rows=filteredIndustries();$('indBody').innerHTML=rows.map(x=>`<tr><td>${x.rank}</td><td><b class="click" onclick="openIndustry('${esc(x.name)}')">${esc(x.name)}</b><div><button class="btn" style="padding:2px 7px;font-size:11px;margin-top:4px" onclick="openIndustryStocks('${esc(x.name)}')">成分股</button></div></td><td>${score(x.totalScore)}</td><td>${metricPill(x.priceScore)}</td><td>${metricPill(x.profitScore)}</td><td>${metricPill(x.roeScore)}</td><td>${metricPill(x.valuationScore)}</td><td>${metricPill(x.crowdRaw,true)}</td><td>${valuationPill(x.method,x.valPct)}</td><td>${cyclePill(x.cycle)}</td><td>${x.highScoreCount}/${x.stockCount}</td><td>${x.unlockCount?tag(x.unlockCount+'解禁','amber'):'—'}</td></tr>`).join('')||'<tr><td colspan="12" class="empty">无匹配行业</td></tr>'}
function filteredStocks(){let q=$('stockSearch').value.trim().toLowerCase(),ind=$('stockIndustry').value,cy=$('cycleFilter').value,mode=$('stockMode').value,cap=$('marketCapFilter').value,listing=$('listingFilter').value,m=Number($('stockMin').value);return DATA.stocks.filter(x=>{const validVal=x.valPct!==null&&x.valMultiple!==null&&x.valMultiple>0,modePass=mode==='all'||mode==='low'&&x.valPass||mode==='mid'&&validVal&&x.valPct>=50&&x.valPct<80||mode==='high'&&validVal&&x.valPct>=80||mode==='digest'&&(x.digestYear===2028||x.digestLabel==='28E仍未消化'),capPass=!cap||x.marketCap!==null&&(cap==='small'&&x.marketCap>=0&&x.marketCap<100||cap==='mid'&&x.marketCap>=100&&x.marketCap<500||cap==='large'&&x.marketCap>=500),listingPass=listing==='all'||listing==='recent'&&x.recentIPO||!listing&&!x.recentIPO;return x.totalScore>=m&&modePass&&capPass&&listingPass&&(!q||(x.code+x.name+x.industry+x.subindustry).toLowerCase().includes(q))&&(!ind||x.industry===ind)&&(!cy||x.cycle===cy)}).sort((a,b)=>b.totalScore-a.totalScore)}
function renderStocks(){currentStocks=filteredStocks();let pages=Math.max(1,Math.ceil(currentStocks.length/pageSize));if(stockPage>pages)stockPage=pages;let rows=currentStocks.slice((stockPage-1)*pageSize,stockPage*pageSize);$('resultCount').textContent=currentStocks.length+' 只';$('pageLabel').textContent=`${stockPage} / ${pages} 页`;$('stockBody').innerHTML=rows.map((x,i)=>`<tr><td>${(stockPage-1)*pageSize+i+1}</td><td><b class="click" onclick="openStock('${x.code}')">${esc(x.name)}</b><div class="sub">${x.code}${x.recentIPO?' · 上市未满一年':''}</div></td><td>${esc(x.industry)}</td><td>${score(x.totalScore)}</td><td>${fmt(x.priceScore)}</td><td>${fmt(x.profitScore)}</td><td>${fmt(x.roeScore)}</td><td>${x.method} ${fmt(x.valPct)}%</td><td>${tag(x.digestLabel,x.digestRisk==='低'?'green':x.digestRisk==='中'?'blue':'amber')}</td><td>${fmt(x.pe27)}x</td><td>${tag(fmt(x.crowdRaw)+' · '+x.crowdRisk,x.crowdRaw>=60?'amber':'blue')}</td><td>${x.unlockAlert?tag(fmt(x.unlockRatio)+'%','amber'):'—'}</td></tr>`).join('')||'<tr><td colspan="12" class="empty">当前条件下无匹配股票</td></tr>'}
function renderCrowding(){
 $('crowdCards').innerHTML=[['报告期','2026Q3','截至2026-09-30 · 环比26Q2'],['有公募持仓',SUMMARY.heldStocks,'模型A股样本'],['高/极高拥挤行业',SUMMARY.crowdedL1,'申万一级'],['高/极高拥挤个股',SUMMARY.crowdedStocks,'拥挤度≥60']].map(x=>`<div class="card"><div class="label">${x[0]}</div><div class="metric">${x[1]}</div><div class="sub">${x[2]}</div></div>`).join('');
 const iq=$('crowdIndSearch').value.trim(),inds=DATA.industries.filter(x=>x.level===$('crowdIndLevel').value&&(!iq||x.name.includes(iq))).sort((a,b)=>b.crowdRaw-a.crowdRaw);
 $('crowdIndBody').innerHTML=inds.map(x=>`<tr><td><b>${esc(x.name)}</b><div class="sub">${esc(x.code)}</div></td><td>${fmt(x.fundWeightA,2)}%</td><td>${fmt(x.marketCapPct,2)}%</td><td class="${x.overweight>0?'up':'down'}"><b>${signed(x.overweight)}</b></td><td class="${x.overweightChange>0?'up':'down'}">${signed(x.overweightChange)}</td><td>${x.owZ!=null?signed(x.owZ,2)+'σ':'—'}</td><td>${x.peakDrop!=null?fmt(x.peakDrop,2):'—'}</td><td>${x.turnover3m!=null?fmt(x.turnover3m,2)+'%':'—'}</td><td>${x.peakShare!=null?fmt(x.peakShare,2)+'%':'—'}</td><td>${x.posCurrent!=null?fmt(x.posCurrent,2)+'%':'<span class="sub">—</span>'}</td><td>${x.posOW!=null?`<b class="${x.posOW>=8?'up':x.posOW>=0?'':'down'}">${signed(x.posOW)}</b>`:'<span class="sub">—</span>'}</td><td class="${(x.posQ4||0)<0?'down':'up'}">${x.posQ4!=null?`<b>${signed(x.posQ4)}</b>（${signed(x.posActive)}）`:'<span class="sub">—</span>'}</td><td><b>${fmt(x.crowdRaw)}</b>${bar(x.crowdRaw)}</td><td>${tag(x.crowdRisk,x.crowdRaw>=60?'amber':'blue')}</td><td>${fmt(x.crowdScore)}</td></tr>`).join('')||'<tr><td colspan="15" class="empty">无匹配行业</td></tr>';
 const q=$('crowdStockSearch').value.trim().toLowerCase(),risk=$('crowdRiskFilter').value,rows=DATA.stocks.filter(x=>!x.recentIPO&&(!risk||x.crowdRisk===risk)&&(!q||(x.code+x.name+x.industry+x.subindustry).toLowerCase().includes(q))).sort((a,b)=>b.crowdRaw-a.crowdRaw);
 const dist=['极高','高','中','低','极低'].map(k=>k+(rows.filter(x=>x.crowdRisk===k).length)).join(' / ');$('crowdStockCount').textContent=rows.length+' 只｜'+dist;$('crowdStockBody').innerHTML=rows.map(x=>`<tr><td><b class="click" onclick="openStock('${x.code}')">${esc(x.name)}</b><div class="sub">${x.code}</div></td><td>${esc(x.industry)}</td><td>${fmt(x.fundCount,0)}</td><td>${fmt(x.fundWeightA,3)}%</td><td>${fmt(x.marketCapPct,3)}%</td><td class="${x.overweight>0?'up':'down'}"><b>${signed(x.overweight,3)}</b></td><td class="${x.overweightChange>0?'up':'down'}">${x.hasFundHolding&&!x.hasPrevFundHolding?'新进':signed(x.overweightChange,3)}</td><td>${x.owZ!=null?signed(x.owZ,2)+'σ':'—'}</td><td>${x.peakDrop!=null?fmt(x.peakDrop,2):'—'}</td><td>${x.turnover3m!=null?fmt(x.turnover3m,2)+'%':'—'}</td><td>${x.peakShare!=null?fmt(x.peakShare,2)+'%':'—'}</td><td><b>${fmt(x.crowdRaw)}</b></td><td>${tag(x.crowdRisk,x.crowdRaw>=60?'amber':'blue')}</td></tr>`).join('')||'<tr><td colspan="13" class="empty">无匹配股票</td></tr>';
}
function renderTop50Page(){const T=DATA.top50,st=T.stats,list=T.list||[];const evac=st.evacuation!=null?st.evacuation.toFixed(2):'—';const pc=y=>st['peak'+y];
$('topConclusions').innerHTML=['① <b>选股标准：</b>剔除上市未满一年，总市值≥100亿元强制线（不做估值分位硬筛），按综合分（盈利动能10%＋盈利质量20%＋估值性价比20%＋长期底部20%＋拥挤度安全分30%）降序取前50。','② <b>组合画像：</b>覆盖申万一级 '+st.industries+' 个行业；牛市记忆票 '+st.bullTopN+' 只（见顶2015年'+st.peak2015+'只 / 2018上半年'+st.peak2018+'只 / 2021年'+st.peak2021+'只）；平均距高点回撤 '+(st.avgDrawdown!=null?st.avgDrawdown.toFixed(1)+'%':'—')+'，深回撤＋牛市记忆是入榜的重要特征。','③ <b>拥挤度视角：</b>公募配置峰值均值 '+(st.avgPeakShare!=null?st.avgPeakShare.toFixed(2)+'%':'—')+' → 当前 '+(st.avgFundWeightA!=null?st.avgFundWeightA.toFixed(2)+'%':'—')+'（撤离 '+evac+' pct）；近三月日均换手率中位数约 '+(st.medTurnover!=null?st.medTurnover.toFixed(2)+'%':'—')+'——组合整体处于公募低配、成交降温状态，拥挤度安全分（权重30%）贡献主要超额。','④ <b>估值与体量（vs 全A）：</b>TOP50池 27E PE中位数 '+(st.medPE!=null?st.medPE.toFixed(1)+'倍':'—')+'、PB中位数 '+(st.medPB!=null?st.medPB.toFixed(2)+'倍':'—')+'、市值中位数约 '+(st.medMcap!=null?Math.round(st.medMcap).toLocaleString()+'亿元':'—')+'；全A样本 '+st.allA.n+'只对应 '+(st.allA.medPE!=null?st.allA.medPE.toFixed(1)+'倍':'—')+' / '+(st.allA.medPB!=null?st.allA.medPB.toFixed(2)+'倍':'—')+' / '+(st.allA.medMcap!=null?Math.round(st.allA.medMcap).toLocaleString()+'亿元':'—')+'——TOP50池PE较全A '+(st.medPE/st.allA.medPE*100-1>=0?'溢价':'折价 ')+Math.abs(st.medPE/st.allA.medPE*100-1).toFixed(0)+'%、拥挤安全分中位 '+fmt(st.medCrowd,0)+' vs 全A '+fmt(st.allA.medCrowd,0)+'、牛市记忆占比 '+st.bullTopN*2+'% vs 全A '+st.allA.bullPct+'%。','⑤ <b>五维中位分：</b>盈利动能 '+fmt(st.medProfit,0)+' / 盈利质量 '+fmt(st.medRoe,0)+' / 估值 '+fmt(st.medVal,0)+' / 长期底部 '+fmt(st.medPrice,0)+' / 拥挤安全 '+fmt(st.medCrowd,0)+'（综合分中位 '+fmt(st.medTotal,1)+'）；红利资产页'+DATA.divStrategy.poolCount+'只红利池（覆盖'+DATA.divStrategy.industries+'个行业）可作低波动叠加。'].map(t=>`<p style="margin:0;font-size:13.5px;line-height:1.75">${t}</p>`).join('');
$('topStatsBody').innerHTML=[['覆盖申万一级行业',st.industries+' 个'],['见顶年份分布（牛市记忆）',st.bullTopN+' 只：2015年'+st.peak2015+' / 2018H1 '+st.peak2018+' / 2021年'+st.peak2021],['平均距高点回撤',st.avgDrawdown!=null?st.avgDrawdown.toFixed(1)+'%':'—'],['基金持仓峰值均值→当前均值',(st.avgPeakShare!=null?st.avgPeakShare.toFixed(2)+'%':'—')+' → '+(st.avgFundWeightA!=null?st.avgFundWeightA.toFixed(2)+'%':'—')+'（撤离 '+evac+' pct）'],['近三月日均换手率中位数','约 '+(st.medTurnover!=null?st.medTurnover.toFixed(2)+'%':'—')],['市值中位数','约 '+(st.medMcap!=null?Math.round(st.medMcap).toLocaleString():'—')+' 亿元'],['PB(27E)中位数',st.medPB!=null?st.medPB.toFixed(2)+' 倍':'—'],['PE(27E)中位数',st.medPE!=null?st.medPE.toFixed(1)+' 倍':'—'],['综合分中位数',fmt(st.medTotal,1)],['五维中位分（动能/质量/估值/底部/拥挤）',fmt(st.medProfit,0)+' / '+fmt(st.medRoe,0)+' / '+fmt(st.medVal,0)+' / '+fmt(st.medPrice,0)+' / '+fmt(st.medCrowd,0)],['市值强制线','总市值≥100亿元（候选池 '+st.candCount+' 只，不做估值分位硬筛）'],['全A对照中位数（PE/PB/市值）',(st.allA.medPE!=null?st.allA.medPE.toFixed(1):'—')+'倍 / '+(st.allA.medPB!=null?st.allA.medPB.toFixed(2):'—')+'倍 / '+(st.allA.medMcap!=null?Math.round(st.allA.medMcap).toLocaleString():'—')+'亿元']].map(x=>`<tr><td><b>${x[0]}</b></td><td>${x[1]}</td></tr>`).join('');
$('top50Body').innerHTML=list.map(x=>`<tr><td>${x.rank}</td><td><b class="click" onclick="openStock('${x.code}')">${esc(x.name)}</b>${x.bullTop?' '+tag('牛市记忆','green'):''}</td><td>${esc(x.industry)}</td><td><b class="${x.totalScore>=70?'up':''}">${fmt(x.totalScore,1)}</b></td><td>${fmt(x.profitScore,0)}</td><td>${fmt(x.roeScore,0)}</td><td>${fmt(x.valuationScore,0)}</td><td>${fmt(x.priceScore,0)}</td><td>${fmt(x.crowdScore,0)}</td><td>${fmt(x.pe27,1)}x</td><td>${fmt(x.pb27,2)}</td><td>${fmt(x.marketCap,0)}</td></tr>`).join('')||'<tr><td colspan="12" class="empty">无匹配股票</td></tr>';
$('exportTop50').onclick=()=>csvDownload('TOP50组合_20261113.csv',[['排名','代码','简称','行业','综合分','盈利动能','盈利质量','估值','长期底部','拥挤安全','27E PE','27E PB','总市值(亿)','静态股息率%','距高点回撤%','见顶日期','牛市记忆'],...list.map(x=>[x.rank,x.code,x.name,x.industry,fmt(x.totalScore,1),fmt(x.profitScore,0),fmt(x.roeScore,0),fmt(x.valuationScore,0),fmt(x.priceScore,0),fmt(x.crowdScore,0),fmt(x.pe27,1),fmt(x.pb27,2),fmt(x.marketCap,0),x.staticYield!=null?fmt(x.staticYield,2):'',x.drawdown!=null?fmt(x.drawdown,1):'',x.peakDate||'',x.bullTop?'是':'否'])]);}
function renderRisks(){const DS=DATA.divStrategy,list=DS.list||[];$('divCards').innerHTML=[['红利资产池',DS.poolCount,'三道硬门槛'],['红利综合分≥70',DS.score70,'30%拥挤+20%质量+20%底部+30%股息'],['平均静态股息率',DS.avgYield!=null?DS.avgYield.toFixed(2)+'%':'—','硬门槛＞3%'],['牛市记忆票',DS.bullTopN,'高点落2015/2018H1/2021'],['覆盖一级行业',DS.industries,'非传统红利来源']].map(x=>`<div class="card"><div class="label">${x[0]}</div><div class="metric">${x[1]}</div><div class="sub">${x[2]}</div></div>`).join('');const f=$('divFilter').value,rows=list.filter(x=>f==='all'||f==='s70'&&x.score>=70||f==='c60'&&x.crowdScore>=60||f==='bull'&&x.bullTop||f==='chinext'&&x.chinext);$('divBody').innerHTML=rows.map(x=>`<tr><td>${x.rank}</td><td><b class="click" onclick="openStock('${x.code}')">${esc(x.name)}</b>${x.chinext?' '+tag('创业板','purple'):''}</td><td>${esc(x.industry)}</td><td><b class="${x.score>=70?'up':''}">${fmt(x.score,1)}</b></td><td class="up"><b>${fmt(x.staticYield,2)}%</b></td><td>${fmt(x.yieldScore,0)}</td><td>${fmt(x.crowdScore,1)}</td><td>${fmt(x.qualScore,1)}</td><td>${fmt(x.priceScore,1)}</td><td>${x.yield27!=null?fmt(x.yield27,2)+'%':'—'}</td><td>${fmt(x.marketCap,0)}</td><td>${x.coverage!=null?fmt(x.coverage,0)+'%':'—'}</td></tr>`).join('')||'<tr><td colspan="12" class="empty">无匹配股票</td></tr>';$('exportDiv').onclick=()=>csvDownload('红利资产池_20261120.csv',[['排名','代码','简称','行业','红利综合分','静态股息率%','股息率分','拥挤安全分','ROE稳定分','长期底部分','27E股息率%','ROE27E%','ROE z(σ)','净利为正年数(近7年)','净利CV','总市值(亿)','有效分红覆盖%','牛市记忆','创业板'],...rows.map(x=>[x.rank,x.code,x.name,x.industry,fmt(x.score,1),fmt(x.staticYield,2),fmt(x.yieldScore,1),fmt(x.crowdScore,2),fmt(x.qualScore,1),fmt(x.priceScore,2),x.yield27!=null?fmt(x.yield27,2):'',x.roe27!=null?fmt(x.roe27,1):'',x.roeZ!=null?signed(x.roeZ,2):'',x.npPosYears!=null?x.npPosYears:'',x.npCv!=null?fmt(x.npCv,2):'',fmt(x.marketCap,0),x.coverage!=null?fmt(x.coverage,0):'',x.bullTop?'是':'否',x.chinext?'是':'否'])]);$('unlockList').innerHTML=DATA.stocks.filter(x=>x.unlockAlert&&!x.recentIPO).sort((a,b)=>a.unlockDate.localeCompare(b.unlockDate)||b.unlockRatio-a.unlockRatio).map(x=>`<div class="unlockItem"><b class="click" onclick="openStock('${x.code}')">${esc(x.name)}</b><span style="float:right">${tag(fmt(x.unlockRatio,2)+'%','amber')}</span><div class="sub">${x.code} · ${esc(x.industry)}</div><div style="display:flex;justify-content:space-between;align-items:flex-end;gap:8px;margin-top:8px"><b>${x.unlockDate}</b><span class="sub">解禁金额 <b style="color:#a66716">${fmt(x.unlockAmount,1)}亿元</b></span></div></div>`).join('')}
function openIndustryStocks(name){closeDrawer();document.querySelector('[data-page="stocks"]').click();let isL1=DATA.stocks.some(s=>s.industry===name);$('stockIndustry').value=isL1?name:'';$('stockSearch').value=isL1?'':name;$('stockMode').value='all';$('listingFilter').value='';stockPage=1;renderStocks()}
function openIndustry(name){
 const x=DATA.industries.find(d=>d.name===name);if(!x)return;
 const level=x.level==='L1'?'申万一级':'申万二级',parent=x.level==='L2'&&x.parent?` · 所属 ${esc(x.parent)}`:'';
 $('drawer').innerHTML=`<button class="close" onclick="closeDrawer()">×</button><div class="eyebrow" style="color:#748094">INDUSTRY SCORE</div><h2>${esc(x.name)} <span class="sub">${esc(x.code)}</span></h2><div>${tag(level,'blue')} ${tag(x.cycle,'blue')} ${tag('拥挤'+x.crowdRisk,x.crowdRaw>=60?'amber':'blue')}</div><p class="sub">行业综合评分第 ${x.rank} 名${parent}</p><button class="btn primary" onclick="openIndustryStocks('${esc(x.name)}')">查看成分股（${x.stockCount}只）</button><div class="detailGrid" style="margin-top:14px"><div class="card"><div class="label">综合分</div><div class="metric up">${fmt(x.totalScore)}</div></div><div class="card"><div class="label">${x.method}估值分位</div><div class="metric">${fmt(x.valPct)}%</div></div><div class="card"><div class="label">拥挤度</div><div class="metric">${fmt(x.crowdRaw)}</div></div><div class="card"><div class="label">低估值高分股</div><div class="metric">${x.highScoreCount}/${x.stockCount}</div></div></div>${dimensions(x)}<h3>ROE周期路径（%）</h3><div class="miniChart">${roeChart(x)}</div><div class="panel" style="padding:13px"><b>盈利质量分解 · ${fmt(x.roeScore)}分</b><p class="sub">27E ROE ${fmt(x.roe27)}%；较2021—2025实际年度均值 <b class="${(x.roeZ||0)>0?'up':'down'}">${x.roeZ!=null?signed(x.roeZ,2)+'σ':'—'}</b>（得分 ${fmt(x.roeZScore)}）×60%＋现金分红覆盖 ${fmt(x.ocfDivScore)} ×40%（行业不适用，计中性50）。</p><p class="sub">ROE z＝27E较2021—2025实际年度均值/标准差偏离，历史点不足3个计中性；分红覆盖仅个股适用。</p></div><div class="panel" style="padding:13px"><b>盈利动能分解 · ${fmt(x.profitScore)}分</b><p class="sub">27E同比增速：${signed(x.epsGrowth)}%（得分 ${fmt(x.epsGrowthScore)}）×40%＋周度上修 ${signed(x.epsRev)}%（得分 ${fmt(x.epsRevScore)}）×20%${x.npPosYears!=null?'＋近7年净利为正 '+x.npPosYears+'/7 年（得分 '+fmt(x.npPosYearsScore)+'）×20%＋净利CV '+(x.npCv!=null?fmt(x.npCv,2):'—')+'（得分 '+fmt(x.npCvScore)+'）×20%':'＋净利稳定性（行业不适用）计中性 ×40%'}；连续上修加分 +${fmt(x.profitBonus,0)}（连续≥2次+3分、3次+5分）。</p><p class="sub">净利稳定性＝2019—2025年报归母净利润：为正年数（越多越稳）与变异系数（越低越稳）各占一半。</p></div><div class="panel" style="padding:13px"><b>估值详情 · ${fmt(x.valuationScore)}分</b><p class="sub">PE分位 ${fmt(x.pePct)}%（便宜分 ${fmt(x.pePct!=null?fmt(100-x.pePct,1):'50')}）×30%＋PB分位 ${fmt(x.pbPct)}%（便宜分 ${fmt(x.pbPct!=null?fmt(100-x.pbPct,1):'50')}）×30%＋利润消化得分 ${fmt(x.method==='PE'||true?(x.digestScore!=null?fmt(x.digestScore):'50'):'50')} ×20%（合计80分归一化）。</p><p class="sub">不再区分PE/PB适用方法，两项分位并用；消化=26E/27E/28E首次PE<30x分别计100/70/30，28E仍未消化计0（行业计中性50）。</p></div><div class="panel" style="padding:13px"><b>长期底部分解 · ${fmt(x.priceScore)}分</b><p class="sub">牛市记忆成分占比 ${fmt(x.bullTop,1)}%（得分 ${fmt(x.bullTopScore)}）×40%＋距高点回撤 ${x.drawdown!=null?fmt(x.drawdown,2)+'%':'—'}（得分 ${fmt(x.drawdownScore)}）×20%＋近5年收益 ${x.ret5y!=null?signed(x.ret5y)+'%':'—'}（得分 ${fmt(x.ret5yScore)}）×20%＋924以来 ${signed(x.since924)}%（得分 ${fmt(x.since924Score)}）×20%。</p><p class="sub">行业回撤与5年收益为成分股总市值加权；牛市记忆=见顶于2015/2018H1/2021牛市窗口的成分股市值占比；924以来仅负收益参与分位。</p></div><div class="panel" style="padding:13px"><b>2026Q3拥挤度</b><p class="sub">公募A股配置占比 ${fmt(x.fundWeightA,2)}%；流通市值占比 ${fmt(x.marketCapPct,2)}%；超配 <b class="${x.overweight>0?'up':'down'}">${signed(x.overweight)}pct</b>。</p><p class="sub">较26Q2：配置 ${signed(x.fundWeightChange)}pct；超配 ${signed(x.overweightChange)}pct；拥挤度 ${signed(x.crowdChange)}（26Q2为 ${fmt(x.prevCrowdRaw)}）。</p><p class="sub">拥挤度 ${fmt(x.crowdRaw)}＝40%×超配z值 ${x.owZ!=null?signed(x.owZ,2)+'σ':'—'}（周报最新测算仓位较2010年以来均值偏离，越大越拥挤）＋20%×峰值回撤 ${x.peakDrop!=null?fmt(x.peakDrop,2):'—'}pp（配置峰值−周报最新测算仓位，撤离越多越安全）＋20%×日均换手率 ${x.turnover3m!=null?fmt(x.turnover3m,2)+'%':'—'}（近63交易日成交额/总市值）＋20%×配置峰值 ${x.peakShare!=null?fmt(x.peakShare,2)+'%':'—'}（历史最高配置，明星记忆）；安全得分 ${fmt(x.crowdScore)}。</p>${x.posCurrent!=null?`<p class="sub">仓位周报动态：当前仓位 ${fmt(x.posCurrent,2)}%（周报最新测算，已作为拥挤度z值与峰值回撤的"当前"锚点，与26Q3披露口径同基座）；最新测算超配 ${signed(x.posOW)}pct（周报基准口径）；Q4以来仓位/超配变化 ${signed(x.posQ4)}pct，其中主动 ${signed(x.posActive)}pct、本周主动 ${signed(x.posWeek)}pct。来源：公募基金行业仓位周报（2026-12-04_TOKEN_PW）。</p>`:'<p class="sub">仓位周报未覆盖本行业（周报仅测算申万一级行业），拥挤度z值与峰值回撤锚点仍用26Q3披露配置。</p>'}</div><div class="panel" style="padding:13px"><b>成分股与风险统计</b><p class="sub">上市满一年成分股 ${x.stockCount}只；综合分≥70且PE或PB分位＜50%的低估值高分股 ${x.highScoreCount}只；未来两个月解禁预警 ${x.unlockCount}只；另剔除上市未满一年 ${x.recentIPOCount}只。</p></div>`;
 $('drawer').classList.add('open');$('overlay').classList.add('open')
}
function dimensions(x){return[['长期底部',x.priceScore],['盈利动能',x.profitScore],['盈利质量',x.roeScore],['估值性价比',x.valuationScore],['拥挤度安全分',x.crowdScore]].map(d=>`<div class="dim"><div class="dimHead"><span>${d[0]}</span><b>${fmt(d[1])}</b></div><div class="track"><i style="width:${d[1]}%"></i></div></div>`).join('')}
function roeChart(x){const years=['21','22','23','24','25','26E','27E','28E'],vals=x.roe,valid=vals.filter(v=>v!==null),min=Math.min(...valid,0),max=Math.max(...valid,1),W=450,H=175,P=27,y=v=>H-P-(v-min)/(max-min)*(H-2*P);let s=`<svg viewBox="0 0 ${W} ${H}" width="100%" height="100%"><line x1="${P}" y1="${y(0)}" x2="${W-P}" y2="${y(0)}" stroke="#ccd3dd"/>`;let pts=vals.map((v,i)=>v===null?null:`${P+i*(W-2*P)/7},${y(v)}`).filter(Boolean).join(' ');s+=`<polyline points="${pts}" fill="none" stroke="#3467c9" stroke-width="2.5"/>`;vals.forEach((v,i)=>{if(v===null)return;let cx=P+i*(W-2*P)/7;s+=`<circle cx="${cx}" cy="${y(v)}" r="4" fill="${i===6?'#c83c45':'#3467c9'}"/><text x="${cx}" y="${y(v)-8}" text-anchor="middle" font-size="10" fill="#596579">${fmt(v)}</text><text x="${cx}" y="${H-6}" text-anchor="middle" font-size="10" fill="#596579">${years[i]}</text>`});return s+'</svg>'}
function openStock(code){const x=DATA.stocks.find(s=>s.code===code);if(!x)return;$('drawer').innerHTML=`<button class="close" onclick="closeDrawer()">×</button><div class="eyebrow" style="color:#748094">STOCK SCORE</div><h2>${esc(x.name)} <span class="sub">${x.code}</span></h2><div>${tag(x.cycle,'blue')} ${tag(x.digestLabel,x.digestRisk==='低'?'green':'amber')} ${tag('拥挤'+x.crowdRisk,x.crowdRaw>=60?'amber':'blue')} ${x.recentIPO?tag('上市未满一年 '+x.listingDate,'amber'):''}</div><div class="detailGrid"><div class="card"><div class="label">综合分</div><div class="metric up">${fmt(x.totalScore)}</div></div><div class="card"><div class="label">估值分位</div><div class="metric">${fmt(x.valPct)}%</div></div><div class="card"><div class="label">27E PE</div><div class="metric">${fmt(x.pe27)}x</div></div><div class="card"><div class="label">28E PE</div><div class="metric">${fmt(x.pe28)}x</div></div></div>${dimensions(x)}<div class="panel" style="padding:13px"><b>利润消化路径</b><p class="sub">26E / 27E / 28E PE：${fmt(x.pe26)}x / ${fmt(x.pe27)}x / ${fmt(x.pe28)}x</p><p class="sub">首次低于30x：${x.digestYear||'28E仍未消化'}；消化分 ${fmt(x.digestScore)}。估值分=50%估值分位+50%利润消化；源表仅有年度EPS，不推算月份。</p></div><div class="panel" style="padding:13px"><b>周度上修与连续性加分</b><p class="sub">27E EPS较上周 <b class="${x.epsRev>0?'up':'down'}">${signed(x.epsRev)}%</b>；尾部连续周度上修 ${x.epsStreak||0} 次 → 盈利分加分 +${fmt(x.profitBonus,0)}（连续≥2次+3分、3次+5分）。</p><p class="sub">周度上修加分自2026-12-07起仅适用盈利动能分，盈利质量分不再计入。</p></div><div class="panel" style="padding:13px"><b>盈利质量分解 · ${fmt(x.roeScore)}分</b><p class="sub">27E ROE ${fmt(x.roe27)}%；较2021—2025实际年度均值 <b class="${(x.roeZ||0)>0?'up':'down'}">${x.roeZ!=null?signed(x.roeZ,2)+'σ':'—'}</b>（得分 ${fmt(x.roeZScore)}）×60%＋${x.covKind}/分红覆盖 ${fmt(x.covKind==='FCF'?x.fcfDiv:x.ocfDiv,1)}x（得分 ${fmt(x.covKind==='FCF'?x.fcfDivScore:x.ocfDivScore)}）×40%。</p><p class="sub">${x.covKind}/分红＝TTM经营现金流${x.covKind==='FCF'?'−购建固定资产等资本开支':''}÷分红总额（25年DPS×总股本）；FCF缺失回退OCF，分红为0或缺失计中性50。</p></div><div class="panel" style="padding:13px"><b>长期底部分解 · ${fmt(x.priceScore)}分</b><p class="sub">历史最高点 ${x.peakDate||'—'}；牛市记忆 <b class="${x.bullTop?'up':''}">${x.bullTop?'是（100分）':'否（0分）'}</b> ×40%＋距高点回撤 ${x.drawdown!=null?fmt(x.drawdown,2)+'%':'—'}（得分 ${fmt(x.drawdownScore)}）×20%＋近5年收益 ${x.ret5y!=null?signed(x.ret5y)+'%':'—'}（得分 ${fmt(x.ret5yScore)}）×20%＋924以来 ${signed(x.since924)}%（得分 ${fmt(x.since924Score)}）×20%。</p><p class="sub">牛市记忆=前复权月线最高收盘价落在2015/2018H1/2021牛市窗口；近5年收益上市不足5年计中性50。</p></div><div class="panel" style="padding:13px"><b>2026Q3拥挤度</b><p class="sub">持有基金 ${fmt(x.fundCount,0)}只；公募A股配置占比 ${fmt(x.fundWeightA,3)}%；流通市值占比 ${fmt(x.marketCapPct,3)}%</p><p class="sub">公募超配 <b class="${x.overweight>0?'up':'down'}">${signed(x.overweight,3)}pct</b>＝配置占比－流通市值占比；占流通股 ${fmt(x.freeFloat,2)}%</p><p class="sub">四因子（全A分位加权）：超配z值 ${x.owZ!=null?signed(x.owZ,2)+'σ':'—'} × 40%＋峰值回撤 ${x.peakDrop!=null?fmt(x.peakDrop,2):'—'}pp × 20%＋日均换手率 ${x.turnover3m!=null?fmt(x.turnover3m,2)+'%':'—'} × 20%＋历史持仓峰值 ${x.peakShare!=null?fmt(x.peakShare,2)+'%':'—'} × 20%。</p><p class="sub">较26Q2：持有基金数 ${fmt(x.prevFundCount,0)} → ${fmt(x.fundCount,0)}只；配置 ${signed(x.fundWeightChange,3)}pct；超配 ${signed(x.overweightChange,3)}pct；拥挤度 ${signed(x.crowdChange)}（26Q2为 ${fmt(x.prevCrowdRaw)}）。</p><p class="sub">拥挤度 ${fmt(x.crowdRaw)}（${x.crowdRisk}）；安全得分 ${fmt(x.crowdScore)}＝100－拥挤度。</p></div><h3>ROE周期路径（%）</h3><div class="miniChart">${roeChart(x)}</div><div class="panel" style="padding:13px"><b>风险检查</b><p>红利：${tag(x.divStatus,x.divPass?'green':'amber')}　27E股息率 ${fmt(x.yield27,2)}%</p><p>分红覆盖(FCF/OCF)：${x.coveragePass===null?'待补':fmt(x.coverageEff,0)+'%'}；分红：${esc(x.stable||'待补')}</p><p>解禁：${x.unlockDate||'无日期'}；比例 ${fmt(x.unlockRatio,2)}%；金额 ${fmt(x.unlockAmount,1)}亿元</p></div>`;$('drawer').classList.add('open');$('overlay').classList.add('open')}
function closeDrawer(){$('drawer').classList.remove('open');$('overlay').classList.remove('open')}
function csvDownload(name,rows){let csv='\ufeff'+rows.map(r=>r.map(v=>'"'+String(v??'').replace(/"/g,'""')+'"').join(',')).join('\n'),a=document.createElement('a');a.href=URL.createObjectURL(new Blob([csv],{type:'text/csv;charset=utf-8'}));a.download=name;a.click();URL.revokeObjectURL(a.href)}
function exportStocks(){csvDownload('个股性价比评分_20261113.csv',[['代码','简称','行业','总市值(亿元)','上市日期','上市未满一年','综合分','价格分','牛市见顶日','距高点回撤(%)','近5年收益(%)','盈利分','盈利加分','EPS连续上修(次)','盈利质量分','ROE z(σ)','FCF/分红(x)','OCF/分红(x)','EPS周度上修(%)','27E EPS较上周(元)','估值分','拥挤度','26Q2拥挤度','拥挤度环比','拥挤风险','公募配置环比(pct)','公募超配环比(pct)','持有基金数','公募原口径持仓权重','公募A股配置占比','流通市值占比','公募超配(pct)','超配z值(σ)','峰值回撤(pp)','日均换手率(%)','历史持仓峰值(%)','PE分位','PB分位','利润消化分','净利为正年数(近7年)','净利CV','26PE','27PE','28PE','红利状态','解禁日期','解禁比例','解禁金额(亿元)'],...currentStocks.map(x=>[x.code,x.name,x.industry,fmt(x.marketCap),x.listingDate,x.recentIPO?'是':'否',fmt(x.totalScore),fmt(x.priceScore),x.peakDate||'',x.drawdown!=null?fmt(x.drawdown,2):'',x.ret5y!=null?signed(x.ret5y):'',fmt(x.profitScore),fmt(x.profitBonus,0),x.epsStreak||0,fmt(x.roeScore),signed(x.roeZ,2),x.fcfDiv!=null?fmt(x.fcfDiv,1):'',x.ocfDiv!=null?fmt(x.ocfDiv,1):'',signed(x.epsRev),fmt(x.eps27,3),fmt(x.valuationScore),fmt(x.crowdRaw),fmt(x.prevCrowdRaw),fmt(x.crowdChange),x.crowdRisk,fmt(x.fundWeightChange),fmt(x.overweightChange),fmt(x.fundCount),fmt(x.fundWeight),fmt(x.fundWeightA),fmt(x.marketCapPct),fmt(x.overweight),signed(x.owZ,2),fmt(x.peakDrop,2),fmt(x.turnover3m,2),fmt(x.peakShare,2),fmt(x.pePct),fmt(x.pbPct),fmt(x.digestScore),x.npPosYears!=null?x.npPosYears:'',x.npCv!=null?fmt(x.npCv,2):'',fmt(x.pe26),fmt(x.pe27),fmt(x.pe28),x.divStatus,x.unlockDate,fmt(x.unlockRatio),fmt(x.unlockAmount)])])}
function exportIndustries(){csvDownload('行业性价比评分_20261113.csv',[['行业','代码','综合分','价格分','牛市记忆占比(%)','距高点回撤(%)','近5年收益(%)','盈利分','盈利加分','EPS连续上修(次)','盈利质量分','ROE z(σ)','FCF/分红(x)','OCF/分红(x)','EPS周度上修(%)','估值分','拥挤度','26Q2拥挤度','拥挤度环比','拥挤风险','公募配置环比(pct)','公募超配环比(pct)','公募A股配置占比','流通市值占比','公募超配(pct)','超配z值(σ)','峰值回撤(pp)','日均换手率(%)','持仓配置峰值(%)','当前仓位%(周报)','最新测算超配pct(周报口径)','Q4以来超配变化pct(主动)','估值法','估值分位','ROE周期'],...filteredIndustries().map(x=>[x.name,x.code,fmt(x.totalScore),fmt(x.priceScore),fmt(x.bullTop,1),x.drawdown!=null?fmt(x.drawdown,2):'',x.ret5y!=null?signed(x.ret5y):'',fmt(x.profitScore),fmt(x.profitBonus,0),x.epsStreak||0,fmt(x.roeScore),signed(x.roeZ,2),x.fcfDiv!=null?fmt(x.fcfDiv,1):'',x.ocfDiv!=null?fmt(x.ocfDiv,1):'',signed(x.epsRev),fmt(x.valuationScore),fmt(x.crowdRaw),fmt(x.prevCrowdRaw),fmt(x.crowdChange),x.crowdRisk,fmt(x.fundWeightChange),fmt(x.overweightChange),fmt(x.fundWeightA),fmt(x.marketCapPct),fmt(x.overweight),signed(x.owZ,2),fmt(x.peakDrop,2),fmt(x.turnover3m,2),fmt(x.peakShare,2),x.posCurrent!=null?fmt(x.posCurrent,2):'',x.posOW!=null?signed(x.posOW):'',x.posQ4!=null?signed(x.posQ4)+'('+signed(x.posActive)+')':'',x.method,fmt(x.valPct),x.cycle])])}
init();</script></body></html>'''
# 模板日期令牌：全部由 ASOF/源文件名/posweek 文件名派生，换数据源无需手改
_posweek_s = POS_WEEK_SOURCE.stem.replace("posweek_", "")
_posweek_s = f"{_posweek_s[:4]}-{_posweek_s[4:6]}-{_posweek_s[6:]}"
_cutoff_s = (ASOF.replace(year=ASOF.year - 1)).strftime("%Y-%m-%d")
_unlock_s = add_two_months(ASOF).strftime("%Y-%m-%d")
_asof_c = ASOF.strftime("%Y%m%d")
HTML = (HTML
    .replace("行业性价比评分_20261113.csv", f"行业性价比评分_{_asof_c}.csv")
    .replace("个股性价比评分_20261113.csv", f"个股性价比评分_{_asof_c}.csv")
    .replace("红利资产池_20261120.csv", f"红利资产池_{_asof_c}.csv")
    .replace("TOP50组合_20261113.csv", f"TOP50组合_{_asof_c}.csv")
    .replace("公募基金行业仓位周报2026-11-13", f"公募基金行业仓位周报{_posweek_s}")
    .replace("公募基金行业仓位周报（2026-11-13）", f"公募基金行业仓位周报（{_posweek_s}）")
    .replace("多维数据比较1120.xlsx", SOURCE.name)
    .replace("多维数据比较1113.xlsx", SOURCE.name)
    .replace("2026-12-04_TOKEN_PW", _posweek_s)
    .replace("2026-11-13", _asof_s)
    .replace("2025-11-13", _cutoff_s)
    .replace("2027-01-02", _unlock_s))
assert "2026-11-13" not in HTML and "2025-11-13" not in HTML and "20261113" not in HTML and "20261120" not in HTML and "2026-11-20" not in HTML and "1113.xlsx" not in HTML and "2026-12-04" not in HTML and "20261204" not in HTML
OUTPUT.write_text(HTML.replace("__DATA__", DATA_JSON).replace("__SUMMARY__", SUMMARY_JSON), encoding="utf-8")
print(json.dumps(summary, ensure_ascii=False, indent=2))
print(OUTPUT)
