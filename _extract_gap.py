# -*- coding: utf-8 -*-
"""抽取 GAP 模具产能 + 原料需求 + 外壳库存 + 库存水位饼图 + 入库/年度汇总，输出 EMBEDDED_GAP 数据"""
import openpyxl, json, os, re
from datetime import datetime, date

SRC = r"D:\WorkBuddy工作资料\injection_dashboard\最新排程产能分析-公式模板-最新.xlsm"
OUT = r"D:\WorkBuddy工作资料\injection_dashboard\gap_material_data.json"

wbf = openpyxl.load_workbook(SRC, read_only=True, data_only=False)
wbv = openpyxl.load_workbook(SRC, read_only=True, data_only=True)

def s(v):
    if v is None: return ""
    if isinstance(v,(datetime,date)): return v.strftime("%Y-%m-%d")
    return str(v).strip()

def num(v):
    if v is None: return 0
    if isinstance(v,(int,float)): return v
    sv=str(v).strip()
    if sv in ("","#N/A","#VALUE!","None"): return 0
    try: return float(sv.replace(",",""))
    except: return 0

# GAP 表：值（read_only + iter_rows）
wsv = wbv["注塑模具产能问题GAP（王力预算）"]
gap_rows = list(wsv.iter_rows(values_only=True))

# 周表头（R4，D列 idx3 起）
hdr4 = [s(v) for v in gap_rows[3]]
weeks = []
for c in range(3, len(hdr4)):
    m = re.match(r'^(\d{4})WK(\d{1,2})', hdr4[c])
    if m: weeks.append(m.group(1)+'WK'+str(int(m.group(2))))
    elif weeks: break

workdays = [num(gap_rows[1][c]) for c in range(3, 3+len(weeks))]

# 公式（周期套数）—— data_only=False read_only
wsf = wbf["注塑模具产能问题GAP（王力预算）"]
gap_formula_rows = list(wsf.iter_rows(values_only=True))

molds = []
for i in range(4, 166):
    a = s(gap_rows[i][0])
    b = s(gap_rows[i][1])
    if not a or b != "实单": continue
    cap = ''
    for c in range(0, len(gap_formula_rows[i+3]) if i+3 < len(gap_formula_rows) else 0):
        v = gap_formula_rows[i+3][c]
        if isinstance(v, str) and v.startswith('=3600'):
            cap = v; break
    m = re.match(r'=3600/(\d+)\*22\*(\d+)', cap)
    cycle = int(m.group(1)) if m else 0
    sets = int(m.group(2)) if m else 0
    real = [num(gap_rows[i][c]) for c in range(3, 3+len(weeks))]
    budget = [num(gap_rows[i+1][c]) for c in range(3, 3+len(weeks))]
    molds.append({"mold": a.replace("\n"," ").strip(), "cycle": cycle, "sets": sets, "real": real, "budget": budget})

# 分析4（新表名）：原料需求 + 外壳库存水位 + 入库汇总 + 年度汇总
ws4v = wbv["分析4-原料需求-库存水位-入库产值统计"]
ws4f = wbf["分析4-原料需求-库存水位-入库产值统计"]
rows4v = list(ws4v.iter_rows(values_only=True))
rows4f = list(ws4f.iter_rows(values_only=True))

hdr4a = [s(v) for v in rows4v[3]]
mat_weeks = []
for c in range(5, 43):
    if c < len(hdr4a):
        m = re.match(r'^(\d{4})WK(\d{1,2})', hdr4a[c])
        if m: mat_weeks.append(m.group(1)+'WK'+str(int(m.group(2))))

materials = []
for i in range(4, 36):
    if i >= len(rows4v): break
    r = rows4v[i]
    code = s(r[1]); name = s(r[2])
    if not code or not name: break
    materials.append({
        "code": code, "name": name,
        "usage": s(r[0]), "desc": s(r[3]),
        "weekly": [num(r[c]) for c in range(5, 5+len(mat_weeks)) if c < len(r)],
    })

# 注塑外壳库存水位（分析4 新框架 E65:H74：E65 表头 / E66:E73 八档 / E74 合计；F=数量PCS G=金额RMB H=占比）
# 动态解析：从表头行（1-based 65，0-based 64）下一行起逐行读 E/F/G/H，
# 遇 E 列为「合计/总计」（或包含「合计」「总计」字样）时作为 total/totalAmount/totalLabel 并停止，其余行为 items。
# 这样未来档数变化（5 档/8 档/N 档）都能自适应，无需改代码。
stockWaterLevel = {
    "headers": [s(rows4v[64][4]), s(rows4v[64][5]), s(rows4v[64][6])] if len(rows4v) > 64 else ["", "", ""],
    "total": 0,
    "totalAmount": 0,
    "totalLabel": "合计",
    "items": [],
}
for i in range(65, len(rows4v)):  # Excel 66..（0-based 65..），从表头下一行起遍历
    r = rows4v[i]
    nm = s(r[4]) if len(r) > 4 else ""
    if not nm: continue
    if ("合计" in nm) or ("总计" in nm):
        stockWaterLevel["total"] = num(r[5]) if len(r) > 5 else 0
        stockWaterLevel["totalAmount"] = num(r[6]) if len(r) > 6 else 0
        stockWaterLevel["totalLabel"] = nm
        break
    stockWaterLevel["items"].append({
        "name": nm,
        "qty": num(r[5]) if len(r) > 5 else 0,
        "amount": num(r[6]) if len(r) > 6 else 0,
        "ratio": num(r[7]) if len(r) > 7 else 0,
    })

# 通用块抽取：defs=[(row_idx, 值起始列, 值结束列)]，读取 B列 label + 值区间；
# group 取 A列（分组头），达成率/目标KPI 行用自身 label 作 group。
def collect_block(rows, defs):
    out = []
    current_group = ""
    for ridx, c0, c1 in defs:
        if ridx >= len(rows): break
        r = rows[ridx]
        a = s(r[0])
        label = s(r[1])
        if not label: continue
        if a:
            current_group = a
        if "达成率" in label or "Rate" in label:
            group = "达成率(Rate)"
        elif "目标KPI" in label:
            group = "目标KPI"
        else:
            group = current_group
        values = [num(r[c]) for c in range(c0, c1)]
        out.append({"group": group, "label": label, "values": values})
    return out

# 入库汇总（新框架 A39:A47）：D40 起 30 天日期（行40 idx39）/ 数据行 41..47（idx 40..46）
inbound = {
    "dates": [s(rows4v[39][c]) for c in range(3, 33)] if len(rows4v) > 39 else [],
    "rows": collect_block(rows4v, [
        (40, 3, 33), (41, 3, 33), (42, 3, 33),
        (43, 3, 33), (44, 3, 33), (45, 3, 33),
        (46, 3, 33),
    ]),
}

# 年度汇总（新框架 A49:A60）：D50 起 12 月（行50 idx49）/ 数据行 51..60（idx 50..59，跳过空行 54/55 idx53/54）
# C50 单元格 = "YYYY年度"（如 "2026年度"），剥掉"年度"后作为标题年份
annual_year = ""
if len(rows4v) > 49:
    _y = s(rows4v[49][2])
    annual_year = _y.replace("年度", "").strip()
annual = {
    "year": annual_year,
    "months": [s(rows4v[49][c]) for c in range(3, 15)] if len(rows4v) > 49 else [],
    "rows": collect_block(rows4v, [
        (50, 3, 15), (51, 3, 15), (52, 3, 15),
        (55, 3, 15), (56, 3, 15), (57, 3, 15),
        (58, 3, 15), (59, 3, 15),
    ]),
}

# 数量前十外壳（新框架 A65:C75，新增模块）：A65 表头 / A66:C75 十行；C 列为 datetime 最近上线日期
top10Shell = {
    "headers": [s(rows4v[64][0]), s(rows4v[64][1]), s(rows4v[64][2])] if len(rows4v) > 64 else ["", "", ""],
    "rows": [],
}
for i in range(65, 75):  # Excel 66..75（0-based 65..74）
    if i >= len(rows4v): break
    r = rows4v[i]
    nm = s(r[0])
    if not nm: continue
    top10Shell["rows"].append({
        "name": nm,
        "qty": num(r[1]),
        "date": s(r[2]),   # datetime → "YYYY-MM-DD"（s() 已处理）
    })

# 分析5（新增表）：本月换模换色频率透视（两个分组柱状图，clustered bar）
# 图表0（本月换模换色频率透视图）：行22-27
#   行22 日期(2026-09-01~09-17)、行23 白夜班换模频率、行24 白夜班换颜色频率
#   行25 日期(2026-09-17~10-01)、行26 白夜班换模频率、行27 白夜班换颜色频率（末尾含「日平均/月合计」列，跳过）
# 图表1（本月累计机台换模换色透视）：行57-59
#   行57 机台号(18/17/.../1，末尾「月合计」跳过)、行58 白夜班-换模次数、行59 白夜班-换色次数
ws5v = wbv["分析5-本月换模换色频率透视"]
rows5 = list(ws5v.iter_rows(values_only=True))

def _row_dates(row):
    out = []
    year = None
    for v in row[1:]:
        if isinstance(v, (datetime, date)):
            out.append(v.strftime("%Y-%m-%d"))
            if year is None:
                year = v.year
        elif isinstance(v, str) and year is not None:
            m = re.match(r"^(\d{1,2})/(\d{1,2})[A-Za-z]?$", v.strip())
            if m:
                out.append(f"{year}-{int(m.group(1)):02d}-{int(m.group(2)):02d}")
                continue
            if out:
                break
        elif out:
            break
    return out

def _row_nums(row, n):
    out = []
    for v in row[1:1 + n]:
        if isinstance(v, bool):
            out.append(0)
        elif isinstance(v, (int, float)):
            out.append(float(v))
        elif v is None:
            out.append(0)
        else:
            try:
                out.append(float(str(v).replace(",", "")))
            except Exception:
                out.append(0)
    # 不足 n 个时补 0（兼容末行缺值）
    while len(out) < n:
        out.append(0)
    return out[:n]

def _row_ints(row):
    out = []
    for v in row[1:]:
        if isinstance(v, bool):
            break
        if isinstance(v, (int, float)):
            out.append(int(v))
        elif out:
            break
    return out

dates22 = _row_dates(rows5[21]) if len(rows5) > 21 else []
mold23 = _row_nums(rows5[22], len(dates22)) if len(rows5) > 22 else []
color24 = _row_nums(rows5[23], len(dates22)) if len(rows5) > 23 else []
dates25 = _row_dates(rows5[24]) if len(rows5) > 24 else []
mold26 = _row_nums(rows5[25], len(dates25)) if len(rows5) > 25 else []
color27 = _row_nums(rows5[26], len(dates25)) if len(rows5) > 26 else []
machines = _row_ints(rows5[56]) if len(rows5) > 56 else []
changeFrequency = {
    "daily": {
        "dates": dates22 + dates25,
        "moldFreq": mold23 + mold26,
        "colorFreq": color24 + color27,
    },
    "machine": {
        "machines": machines,
        "moldCount": _row_nums(rows5[57], len(machines)) if len(rows5) > 57 else [],
        "colorCount": _row_nums(rows5[58], len(machines)) if len(rows5) > 58 else [],
    },
}

# 原始数据9：外壳库存明细（旧 141 件来源已消失，改从原始数据9 抽取）
ws9v = wbv["原始数据9（注塑半成品原料库存水位）"]
rows9 = list(ws9v.iter_rows(values_only=True))
stock = []
seen = set()
stock_total = 0
for r in rows9[2:]:  # 跳过 更新日期 行 + 表头行
    if s(r[2]) != "塑胶外壳类": continue
    code = s(r[1])
    if not code: continue
    stock_total += num(r[9])          # J列 库存量
    if code in seen: continue
    seen.add(code)
    stock.append({"code": code, "name": s(r[2]), "spec": s(r[3])})

result = {
    "gap": {"weeks": weeks, "workdays": workdays, "molds": molds},
    "material": {"weeks": mat_weeks, "items": materials},
    "stock": stock,
    "stockTotal": stock_total,
    "stockWaterLevel": stockWaterLevel,
    "inbound": inbound,
    "annual": annual,
    "top10Shell": top10Shell,
    "changeFrequency": changeFrequency,
}
os.makedirs(os.path.dirname(OUT), exist_ok=True)
with open(OUT, "w", encoding="utf-8") as f:
    json.dump(result, f, ensure_ascii=False)

print("OK weeks=%d molds=%d materials=%d stock=%d stockTotal=%s stockWaterLevel=%d inbound_rows=%d annual_rows=%d annual_year=%s top10Shell=%d changeFreq_daily=%d changeFreq_machine=%d bytes=%d" % (
    len(weeks), len(molds), len(materials), len(stock), stock_total,
    len(stockWaterLevel["items"]), len(inbound["rows"]), len(annual["rows"]),
    annual_year, len(top10Shell["rows"]),
    len(changeFrequency["daily"]["dates"]), len(changeFrequency["machine"]["machines"]),
    os.path.getsize(OUT)))
