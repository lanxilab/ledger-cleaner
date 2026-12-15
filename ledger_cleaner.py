# -*- coding: utf-8 -*-
"""
台账清洗器 v1.0
把一堆 Excel 台账合成一张干净的明细表，再出一张按月的汇总。
用法：
  python 台账清洗器.py <文件夹或文件...> [--out 结果.xlsx]
特点：
  - 多个文件、多个 sheet 全收
  - 表头自动认：去空格、全半角统一、同义列名归一
  - 日期、金额规范化
  - 整行重复的自动去重
  - 输出：明细 + 按月汇总 + 问题清单
"""
import os, sys, re, datetime
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

ALIAS = {
    "日期": ["日期", "date", "时间", "发生日期", "单据日期"],
    "单号": ["单号", "单据号", "订单号", "编号", "no", "order"],
    "品名": ["品名", "名称", "商品", "项目", "货物名称"],
    "规格": ["规格", "型号", "规格型号", "单位规格"],
    "数量": ["数量", "qty", "件数"],
    "单价": ["单价", "price", "价格"],
    "金额": ["金额", "amount", "总额", "合计金额", "价税合计"],
    "供应商": ["供应商", "单位", "客户", "往来单位", "卖方"],
    "备注": ["备注", "说明", "remark", "note"],
}
CANON = {}
for k, vs in ALIAS.items():
    for v in vs:
        CANON[str(v).strip().lower()] = k

def norm_text(s):
    if s is None: return ""
    s = str(s).replace("\u3000", " ").strip()
    s = s.replace("（", "(").replace("）", ")").replace("：", ":")
    s = re.sub(r"\s+", " ", s)
    return s

def norm_head(s):
    t = norm_text(s).lower()
    t = re.sub(r"[()\s:._-]", "", t)
    return CANON.get(t, CANON.get(t.rstrip("数"), norm_text(s)))

def to_date(v):
    if isinstance(v, datetime.datetime): return v.date().isoformat()
    if isinstance(v, datetime.date): return v.isoformat()
    s = norm_text(v)
    if not s: return ""
    m = re.match(r"^(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})", s)
    if m:
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        try: return datetime.date(y, mo, d).isoformat()
        except Exception: return s
    m2 = re.match(r"^(\d{1,2})[-/.](\d{1,2})$", s)
    if m2:
        y = datetime.date.today().year
        try: return datetime.date(y, int(m2.group(1)), int(m2.group(2))).isoformat()
        except Exception: return s
    m = re.match(r"^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})$", s)
    if m:
        y = int(m.group(3)); y = y + 2000 if y < 100 else y
        try: return datetime.date(y, int(m.group(1)), int(m.group(2))).isoformat()
        except Exception: return s
    if re.fullmatch(r"\d{5}", s):  # Excel 序列日
        try:
            return (datetime.date(1899,12,30) + datetime.timedelta(days=int(s))).isoformat()
        except Exception: pass
    return s

def to_num(v):
    if isinstance(v, (int, float)): return float(v)
    s = norm_text(v)
    if not s: return None
    s = s.replace(",", "").replace("¥", "").replace("$", "").replace("元", "")
    m = re.search(r"-?\d+(\.\d+)?", s)
    return float(m.group(0)) if m else None

def iter_rows(path):
    wb = load_workbook(path, data_only=True, read_only=True)
    for ws in wb.worksheets:
        rows = list(ws.iter_rows(values_only=True))
        if not rows: continue
        hdr_i = None
        for i, r in enumerate(rows[:8]):
            hits = sum(1 for c in r if c and norm_head(c) in ALIAS)
            if hits >= 2:
                hdr_i = i; break
        if hdr_i is None: continue
        heads = [norm_head(c) for c in rows[hdr_i]]
        for r in rows[hdr_i+1:]:
            if not any(c not in (None, "") for c in r): continue
            rec = {}
            for h, c in zip(heads, r):
                if h: rec[h] = c
            if rec: yield os.path.basename(path), ws.title, rec
    wb.close()

def main():
    out = "清洗结果.xlsx"
    rest = []
    i = 1
    while i < len(sys.argv):
        a = sys.argv[i]
        if a.startswith("--out="):
            out = a.split("=", 1)[1]
        elif a == "--out" and i + 1 < len(sys.argv):
            out = sys.argv[i + 1]; i += 1
        elif not a.startswith("--"):
            rest.append(a)
        i += 1
    args = rest
    files = []
    for a in args:
        if os.path.isdir(a):
            for n in os.listdir(a):
                if n.lower().endswith((".xlsx", ".xlsm")):
                    files.append(os.path.join(a, n))
        elif a.lower().endswith((".xlsx", ".xlsm")):
            files.append(a)
    if not files:
        print("没找到 Excel 文件")
        return
    rows, seen, dup = [], set(), 0
    for f in files:
        for src, sh, rec in iter_rows(f):
            rec["日期"] = to_date(rec.get("日期"))
            for k in ("数量", "单价", "金额"):
                if k in rec: rec[k] = to_num(rec.get(k))
            if rec.get("金额") is None and rec.get("数量") and rec.get("单价"):
                rec["金额"] = round(rec["数量"] * rec["单价"], 2)
            key = json_key(rec)
            if key in seen:
                dup += 1; continue
            seen.add(key)
            rec["来源文件"] = src
            rows.append(rec)
    cols = ["日期", "单号", "品名", "规格", "数量", "单价", "金额", "供应商", "备注", "来源文件"]
    wb = Workbook()
    ws = wb.active; ws.title = "明细"
    ws.append(cols)
    for r in sorted(rows, key=lambda x: (x.get("日期") or "", x.get("单号") or "")):
        ws.append([r.get(c, "") for c in cols])
    style_sheet(ws, cols)
    # 按月汇总
    ws2 = wb.create_sheet("按月汇总")
    ws2.append(["月份", "单数", "金额合计"])
    agg = {}
    for r in rows:
        m = (r.get("日期") or "")[:7] or "未知"
        a = agg.setdefault(m, [0, 0.0])
        a[0] += 1; a[1] += r.get("金额") or 0
    for m in sorted(agg):
        ws2.append([m, agg[m][0], round(agg[m][1], 2)])
    ws2.append(["合计", len(rows), round(sum((r.get("金额") or 0) for r in rows), 2)])
    style_sheet(ws2, ["月份", "单数", "金额合计"])
    # 问题清单
    ws3 = wb.create_sheet("问题清单")
    ws3.append(["问题", "条数"])
    bad = sum(1 for r in rows if not r.get("日期"))
    ws3.append(["缺日期的行", bad])
    ws3.append(["整行重复被去掉", dup])
    ws3.append(["识别到的总行数", len(rows)])
    style_sheet(ws3, ["问题", "条数"])
    wb.save(out)
    print("完成：", os.path.abspath(out), "共", len(rows), "行，去掉重复", dup)

def json_key(rec):
    return "|".join(str(rec.get(k) or "") for k in ("日期", "单号", "品名", "规格", "数量", "金额"))

def style_sheet(ws, cols):
    thin = Side(style="thin", color="D0D0D0")
    bd = Border(left=thin, right=thin, top=thin, bottom=thin)
    for c in ws[1]:
        c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="EEF3FA")
        c.alignment = Alignment(horizontal="center")
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=len(cols)):
        for c in row: c.border = bd
    for i, h in enumerate(cols, start=1):
        w = 20 if h in ("品名", "规格", "供应商", "来源文件", "问题") else 12
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"

if __name__ == "__main__":
    main()
