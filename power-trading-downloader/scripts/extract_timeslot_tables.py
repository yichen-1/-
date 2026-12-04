#!/usr/bin/env python3
"""从「月度分时段电力交易成交情况」PDF 中提取表格并按月汇总为 Excel。

这些 PDF 看起来像图片版，但实际是文字版（含 Font/ToUnicode），
用 pdfplumber 可直接精确提取表格，比 OCR 更准确。

用法：
  python extract_timeslot_tables.py \
      --pdf-dir "D:/下载/山西" \
      --out "D:/下载/山西/月度分时段汇总.xlsx" \
      [--years 2024 2025 2026]

依赖：pip install pdfplumber openpyxl
"""
import argparse
import glob
import os
import re
import sys
from pathlib import Path

try:
    import pdfplumber
except ImportError:
    print("缺少依赖，请先运行: python -m pip install pdfplumber", file=sys.stderr)
    sys.exit(2)


def parse_number(s):
    if s is None:
        return None
    s = str(s).replace(",", "").replace(" ", "").strip()
    s = s.replace("—", "").replace("-", "")
    if not s or s in ("/", "None"):
        return None
    try:
        return float(s)
    except ValueError:
        return None


def clean_name(s):
    return re.sub(r"\s+", "", s or "")


def extract_one(pdf_path):
    """返回 (集中竞价行, 滚动撮合行, 合计行)，每行为 (电量,均价,最低价,最高价)。"""
    with pdfplumber.open(pdf_path) as pdf:
        tables = []
        for page in pdf.pages:
            tables.extend(page.extract_tables())
    if not tables:
        return None

    rows = {}
    for table in tables:
        for row in table:
            if not row or len(row) < 5:
                continue
            name = clean_name(row[0])
            if not name or "交易名称" in name:
                continue
            vals = tuple(parse_number(x) for x in row[1:5])
            if "集中竞价" in name:
                rows["集中竞价"] = vals
            elif "滚动撮合" in name:
                rows["滚动撮合"] = vals
            elif "合计" in name:
                rows["合计"] = vals
    return rows


def main():
    ap = argparse.ArgumentParser(description="分时段电力交易 PDF 表格提取与按月汇总")
    ap.add_argument("--pdf-dir", required=True, help="PDF 所在目录")
    ap.add_argument("--out", required=True, help="输出 Excel 路径")
    ap.add_argument("--years", nargs="*", type=int, default=None, help="只汇总指定年份，如 2024 2025 2026")
    ap.add_argument("--csv", default=None, help="同时输出 CSV（可选）")
    args = ap.parse_args()

    try:
        import openpyxl
    except ImportError:
        print("缺少依赖，请先运行: python -m pip install openpyxl", file=sys.stderr)
        sys.exit(2)

    pdf_dir = Path(args.pdf_dir)
    files = sorted(glob.glob(str(pdf_dir / "*.pdf")))

    records = []
    skipped = []
    for f in files:
        base = os.path.basename(f)
        m = re.match(r"(20\d{2})年(\d{1,2})月", base)
        if not m:
            skipped.append((base, "无法解析年月"))
            continue
        year, month = int(m.group(1)), int(m.group(2))
        if args.years and year not in args.years:
            continue
        # 跳过同名 _2 副本
        if re.search(r"_\d+\.pdf$", base):
            continue

        try:
            data = extract_one(f)
        except Exception as e:
            skipped.append((base, f"PDF 解析失败: {e}"))
            continue
        if not data or "合计" not in data:
            skipped.append((base, "未找到合计行"))
            continue

        jz = data.get("集中竞价", (None, None, None, None))
        gd = data.get("滚动撮合", (None, None, None, None))
        hj = data["合计"]
        records.append({
            "year": year, "month": month,
            "jz_vol": jz[0], "jz_price": jz[1],
            "gd_vol": gd[0], "gd_price": gd[1],
            "total_vol": hj[0], "total_price": hj[1],
            "min_price": hj[2], "max_price": hj[3],
            "source": base,
        })

    records.sort(key=lambda r: (r["year"], r["month"]))

    headers = ["年月", "集中竞价电量(亿千瓦时)", "集中竞价均价(元/兆瓦时)",
               "滚动撮合电量(亿千瓦时)", "滚动撮合均价(元/兆瓦时)",
               "合计电量(亿千瓦时)", "合计均价(元/兆瓦时)",
               "最低价(元/兆瓦时)", "最高价(元/兆瓦时)", "来源文件"]

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "月度分时段汇总"
    ws.append(headers)
    for r in records:
        ws.append([
            f"{r['year']}年{r['month']}月",
            r["jz_vol"], r["jz_price"], r["gd_vol"], r["gd_price"],
            r["total_vol"], r["total_price"], r["min_price"], r["max_price"],
            r["source"],
        ])
    ws.freeze_panes = "A2"
    for col, width in zip("ABCDEFGHIJ", [14, 22, 22, 22, 22, 20, 20, 20, 20, 48]):
        ws.column_dimensions[col].width = width

    out = Path(args.out)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)

    if args.csv:
        import csv
        with open(args.csv, "w", newline="", encoding="utf-8-sig") as fh:
            w = csv.writer(fh)
            w.writerow(headers)
            for r in records:
                w.writerow([f"{r['year']}年{r['month']}月", r["jz_vol"], r["jz_price"],
                            r["gd_vol"], r["gd_price"], r["total_vol"], r["total_price"],
                            r["min_price"], r["max_price"], r["source"]])

    print(f"汇总完成: {len(records)} 条记录 -> {out}")
    if skipped:
        print(f"跳过 {len(skipped)} 个文件:")
        for name, why in skipped[:10]:
            print(f"  {name}: {why}")


if __name__ == "__main__":
    main()
