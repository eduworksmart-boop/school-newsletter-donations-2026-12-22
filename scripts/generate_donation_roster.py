from collections import defaultdict
from pathlib import Path
import json
import re
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

VERSION = "v4.0"
GENERATED_DATE = "2026-12-29"
PERIOD_START = "1150505"
PERIOD_END = "1151231"
PERIOD_LABEL = "115年5月5日至115年12月31日"

BASE_DIR = Path(__file__).resolve().parent.parent
SOURCE_XLSX = BASE_DIR / "115年度全部捐款彙整表_1150504至1151231.xlsx"
OUTPUT_DIR = BASE_DIR / "output"
OUTPUT_XLSX = OUTPUT_DIR / f"校刊捐款芳名錄_{PERIOD_START}至{PERIOD_END}_{VERSION}.xlsx"

# 本期順延清單是本機資料，不納入公開版控。
DEFERRED_CONFIG = BASE_DIR / "publication_rules.local.json"

# 資料夾內額外 .txt 檔標示的補助項目
TXT_SUPPLEMENTS = [
    {
        "source": "財團法人吳修齊紀念雙親文教公益基金會 115 學年度補助課後輔導計畫，金額 404,890 元.txt",
        "date": "115學年度",
        "receipt_no": "-",
        "donor": "財團法人吳修齊紀念雙親文教公益基金會",
        "item_name": "115學年度補助課後輔導計畫",
        "raw_category": "民間基金會及公益團體補助（獨立TXT紀錄）",
        "receipt_type": "計畫補助（TXT檔案）",
        "amount": 404890,
        "note": "來源：資料夾 TXT 檔",
    },
    {
        "source": "115年度國民中小學閱讀推動實施計畫教育部補助2萬元.txt",
        "date": "115年度",
        "receipt_no": "-",
        "donor": "教育部",
        "item_name": "115年度國民中小學閱讀推動實施計畫補助",
        "raw_category": "政府補助（獨立TXT紀錄）",
        "receipt_type": "計畫補助（TXT檔案）",
        "amount": 20000,
        "note": "來源：資料夾 TXT 檔（已確認保留）",
    },
]

# 照片版型中項目名稱簡化對照（移除 00029 等會計代碼前綴）
CLEAN_ITEM_MAP = {
    "00029 校務捐款": "校務捐款",
    "00002 捐助教學活動經費": "捐助教學活動經費",
    "0004 獎助學金": "獎助學金",
    "00014 課後照顧": "課後照顧",
    "00008 發展社團經費": "發展社團經費",
    "民間基金會及公益團體補助": "民間基金會及公益團體補助",
}


def parse_source_workbook(xlsx_path: Path):
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    ws = wb["同項目同捐贈者加總"]

    grouped_items = []
    raw_items = []

    current_cat_raw = ""
    current_receipt_type = ""

    for r in range(4, ws.max_row + 1):
        vals = [ws.cell(r, c).value for c in range(1, 7)]
        first = vals[0]
        if isinstance(first, str) and first.startswith("【"):
            m = re.match(r"【\d+】([^（]+)（([^，]+)", first)
            if m:
                current_cat_raw = m.group(1).strip()
                current_receipt_type = m.group(2).strip()
            else:
                current_cat_raw = first
                current_receipt_type = ""
        elif isinstance(first, int):
            donor = str(vals[1]).strip()
            cnt = int(vals[2])
            amt = int(vals[3])
            detail = str(vals[4]).strip()
            clean_item = CLEAN_ITEM_MAP.get(current_cat_raw, current_cat_raw)

            grouped_items.append(
                {
                    "source": xlsx_path.name,
                    "donor": donor,
                    "count": cnt,
                    "amount": amt,
                    "item_name": clean_item,
                    "raw_category": current_cat_raw,
                    "receipt_type": current_receipt_type,
                    "detail": detail,
                    "note": f"原彙整表 {cnt} 筆：{detail}" if cnt > 1 else f"單據：{detail}",
                }
            )

            for part in detail.split("、"):
                m = re.match(r"(\d+)\s*\(([^,]+),\s*([\d,]+)元\)", part.strip())
                if not m:
                    raise ValueError(f"無法解析明細：{part}")
                raw_date, receipt_no, raw_amt = m.group(1), m.group(2).strip(), int(m.group(3).replace(",", ""))
                raw_items.append(
                    {
                        "source": xlsx_path.name,
                        "date": raw_date,
                        "receipt_no": receipt_no,
                        "donor": donor,
                        "item_name": clean_item,
                        "raw_category": current_cat_raw,
                        "receipt_type": current_receipt_type,
                        "amount": raw_amt,
                    }
                )

    return grouped_items, raw_items


def select_current_period(raw_items, deferred_receipts):
    """依原始收據日期及本期順延清單篩選，再依項目及捐贈者重建彙整。"""
    current_rows = [
        row for row in raw_items
        if PERIOD_START <= row["date"] <= PERIOD_END
        and row["receipt_no"] not in deferred_receipts
    ]
    groups = {}
    for row in current_rows:
        key = (row["source"], row["raw_category"], row["receipt_type"], row["donor"])
        group = groups.setdefault(key, {**row, "count": 0, "amount": 0, "details": []})
        group["count"] += 1
        group["amount"] += row["amount"]
        group["details"].append(f"{row['date']} ({row['receipt_no']}, {row['amount']:,}元)")
    for group in groups.values():
        detail = "、".join(group["details"])
        group["note"] = f"原彙整表 {group['count']} 筆：{detail}" if group["count"] > 1 else f"單據：{detail}"
    return list(groups.values()), current_rows


def aggregate_by_donor(grouped_items, supplements):
    """跨項目同單位累計加總，依總金額由高至低排序。"""
    by_donor = defaultdict(lambda: {"amount": 0, "items": [], "count": 0, "notes": []})
    for g in grouped_items:
        d = by_donor[g["donor"]]
        d["amount"] += g["amount"]
        d["count"] += g["count"]
        if g["item_name"] not in d["items"]:
            d["items"].append(g["item_name"])
        d["notes"].append(f"{g['item_name']} {g['amount']:,}元（{g['note']}）")

    for t in supplements:
        d = by_donor[t["donor"]]
        d["amount"] += t["amount"]
        d["count"] += 1
        if t["item_name"] not in d["items"]:
            d["items"].append(t["item_name"])
        d["notes"].append(t["note"])

    result = []
    for donor, info in by_donor.items():
        result.append(
            {
                "donor": donor,
                "amount": info["amount"],
                "item_name": "、".join(info["items"]),
                "count": info["count"],
                "note": "；".join(info["notes"]),
            }
        )
    result.sort(key=lambda x: (-x["amount"], x["donor"]))
    return result


def style_range(ws, min_col, min_row, max_col, max_row, font=None, fill=None, border=None, alignment=None):
    for row in ws.iter_rows(min_row=min_row, max_row=max_row, min_col=min_col, max_col=max_col):
        for cell in row:
            if font:
                cell.font = font
            if fill:
                cell.fill = fill
            if border:
                cell.border = border
            if alignment:
                cell.alignment = alignment


def build_output_workbook(donor_totals, raw_items, supplements, output_path: Path):
    wb = openpyxl.Workbook()

    thin_side = Side(border_style="thin", color="2F75B5")
    gray_side = Side(border_style="thin", color="BFBFBF")
    blue_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    grid_border = Border(left=gray_side, right=gray_side, top=gray_side, bottom=gray_side)

    title_fill = PatternFill("solid", fgColor="1F4E78")
    subtitle_fill = PatternFill("solid", fgColor="D9E1F2")
    header_fill = PatternFill("solid", fgColor="2F75B5")
    zebra_fill = PatternFill("solid", fgColor="F5F9FD")
    total_fill = PatternFill("solid", fgColor="E9EDF4")
    under_fill = PatternFill("solid", fgColor="F2F4F8")

    font_title = Font(name="微軟正黑體", size=14, bold=True, color="FFFFFF")
    font_subtitle = Font(name="微軟正黑體", size=10, bold=True, color="1F4E78")
    font_header = Font(name="微軟正黑體", size=11, bold=True, color="FFFFFF")
    font_body = Font(name="微軟正黑體", size=10, color="000000")
    font_bold = Font(name="微軟正黑體", size=10, bold=True, color="000000")
    font_note = Font(name="微軟正黑體", size=9, color="595959")

    over_10k = [d for d in donor_totals if d["amount"] >= 10000]
    under_10k = [d for d in donor_totals if d["amount"] < 10000]
    under_10k_sum = sum(d["amount"] for d in under_10k)

    # =========================================================
    # Sheet 0 (最前面): 各界補助捐贈經費列印版（純三欄、無版本字樣、無備註欄）
    # =========================================================
    ws_print = wb.active
    ws_print.title = "各界補助捐贈經費列印版"

    ws_print.merge_cells("A1:C1")
    ws_print["A1"] = "各界補助捐贈經費"
    ws_print["A1"].font = font_title
    ws_print["A1"].fill = title_fill
    ws_print["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws_print.row_dimensions[1].height = 28

    ws_print.merge_cells("A2:C2")
    ws_print["A2"] = PERIOD_LABEL
    ws_print["A2"].font = font_subtitle
    ws_print["A2"].fill = subtitle_fill
    ws_print["A2"].alignment = Alignment(horizontal="center", vertical="center")
    ws_print.row_dimensions[2].height = 22

    ws_print.append(["補助單位", "金額", "項目名稱"])
    style_range(
        ws_print, 1, 3, 3, 3,
        font=font_header,
        fill=header_fill,
        border=blue_border,
        alignment=Alignment(horizontal="center", vertical="center"),
    )
    ws_print.row_dimensions[3].height = 24

    p_start = 4
    for idx, item in enumerate(over_10k, start=p_start):
        ws_print.append([item["donor"], item["amount"], item["item_name"]])
        row_fill = zebra_fill if idx % 2 == 1 else None
        style_range(ws_print, 1, idx, 3, idx, font=font_body, fill=row_fill, border=blue_border)
        ws_print.cell(idx, 1).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws_print.cell(idx, 2).alignment = Alignment(horizontal="right", vertical="center")
        ws_print.cell(idx, 2).number_format = "#,##0"
        ws_print.cell(idx, 3).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws_print.row_dimensions[idx].height = 22

    p_end = p_start + len(over_10k) - 1
    p_subtotal = p_end + 1
    ws_print.cell(p_subtotal, 1, f"1萬元以上小計（共 {len(over_10k)} 位／家）")
    ws_print.cell(p_subtotal, 2, f"=SUM(B{p_start}:B{p_end})")
    ws_print.cell(p_subtotal, 3, "")
    style_range(ws_print, 1, p_subtotal, 3, p_subtotal, font=font_bold, fill=total_fill, border=blue_border)
    ws_print.cell(p_subtotal, 2).number_format = "#,##0"
    ws_print.cell(p_subtotal, 2).alignment = Alignment(horizontal="right", vertical="center")
    ws_print.row_dimensions[p_subtotal].height = 22

    p_under = p_subtotal + 1
    under_text_parts = [f"{d['donor']}（{d['amount']:,}元，{d['item_name']}）" for d in under_10k]
    under_block_text = (
        f"【1萬元以下捐款芳名錄（共 {len(under_10k)} 筆，合計 {under_10k_sum:,} 元）】"
        + "、".join(under_text_parts)
        + "。"
    )
    ws_print.merge_cells(start_row=p_under, start_column=1, end_row=p_under, end_column=3)
    ws_print.cell(p_under, 1, under_block_text)
    style_range(ws_print, 1, p_under, 3, p_under, font=font_body, fill=under_fill, border=blue_border)
    ws_print.cell(p_under, 1).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws_print.row_dimensions[p_under].height = 58

    p_grand = p_under + 1
    ws_print.cell(p_grand, 1, f"全案捐款與補助總計（共 {len(donor_totals)} 位／家）")
    ws_print.cell(p_grand, 2, f"=B{p_subtotal}+{under_10k_sum}")
    ws_print.cell(p_grand, 3, "1萬元以上＋1萬元以下合計")
    style_range(ws_print, 1, p_grand, 3, p_grand, font=font_bold, fill=subtitle_fill, border=blue_border)
    ws_print.cell(p_grand, 2).number_format = "#,##0"
    ws_print.cell(p_grand, 2).alignment = Alignment(horizontal="right", vertical="center")
    ws_print.cell(p_grand, 3).font = font_note
    ws_print.row_dimensions[p_grand].height = 24

    ws_print.column_dimensions["A"].width = 46
    ws_print.column_dimensions["B"].width = 14
    ws_print.column_dimensions["C"].width = 38
    ws_print.freeze_panes = "A4"
    ws_print.page_setup.fitToWidth = 1
    ws_print.page_setup.fitToHeight = 0
    ws_print.sheet_properties.pageSetUpPr.fitToPage = True

    # =========================================================
    # Sheet 1: 各界補助捐贈經費（芳名錄） — 方案 C
    # =========================================================
    ws1 = wb.create_sheet("各界補助捐贈經費（芳名錄）")

    ws1.merge_cells("A1:D1")
    ws1["A1"] = f"各界補助捐贈經費（{VERSION}）"
    ws1["A1"].font = font_title
    ws1["A1"].fill = title_fill
    ws1["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws1.row_dimensions[1].height = 28

    ws1.merge_cells("A2:D2")
    ws1["A2"] = f"{PERIOD_LABEL}（跨項目累計1萬元以上為主表，未滿1萬元合併列於表尾）｜產出日期：{GENERATED_DATE}"
    ws1["A2"].font = font_subtitle
    ws1["A2"].fill = subtitle_fill
    ws1["A2"].alignment = Alignment(horizontal="center", vertical="center")
    ws1.row_dimensions[2].height = 22

    headers1 = ["補助單位", "金額", "項目名稱", "備註（跨項目／單據明細）"]
    ws1.append(headers1)
    style_range(
        ws1, 1, 3, 4, 3,
        font=font_header,
        fill=header_fill,
        border=blue_border,
        alignment=Alignment(horizontal="center", vertical="center"),
    )
    ws1.row_dimensions[3].height = 24

    start_row = 4
    for idx, item in enumerate(over_10k, start=start_row):
        ws1.append([item["donor"], item["amount"], item["item_name"], item["note"]])
        row_fill = zebra_fill if idx % 2 == 1 else None
        style_range(ws1, 1, idx, 4, idx, font=font_body, fill=row_fill, border=blue_border)
        ws1.cell(idx, 1).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws1.cell(idx, 2).alignment = Alignment(horizontal="right", vertical="center")
        ws1.cell(idx, 2).number_format = "#,##0"
        ws1.cell(idx, 3).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws1.cell(idx, 4).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws1.cell(idx, 4).font = font_note
        ws1.row_dimensions[idx].height = 22

    end_row = start_row + len(over_10k) - 1
    subtotal_row = end_row + 1
    ws1.cell(subtotal_row, 1, f"1萬元以上小計（共 {len(over_10k)} 位／家）")
    ws1.cell(subtotal_row, 2, f"=SUM(B{start_row}:B{end_row})")
    ws1.cell(subtotal_row, 3, "含跨項目累計達1萬元及教育部補助")
    ws1.cell(subtotal_row, 4, "")
    style_range(ws1, 1, subtotal_row, 4, subtotal_row, font=font_bold, fill=total_fill, border=blue_border)
    ws1.cell(subtotal_row, 2).number_format = "#,##0"
    ws1.cell(subtotal_row, 2).alignment = Alignment(horizontal="right", vertical="center")
    ws1.cell(subtotal_row, 3).font = font_note
    ws1.row_dimensions[subtotal_row].height = 22

    # 方案 C：表尾跨欄合併區塊（保留每位個別金額與項目）
    under_row = subtotal_row + 1
    under_text_parts = [f"{d['donor']}（{d['amount']:,}元，{d['item_name']}）" for d in under_10k]
    under_block_text = (
        f"【1萬元以下捐款芳名錄（共 {len(under_10k)} 筆，合計 {under_10k_sum:,} 元）】"
        + "、".join(under_text_parts)
        + "。"
    )
    ws1.merge_cells(start_row=under_row, start_column=1, end_row=under_row, end_column=3)
    ws1.cell(under_row, 1, under_block_text)
    ws1.cell(under_row, 4, under_10k_sum)
    style_range(ws1, 1, under_row, 4, under_row, font=font_body, fill=under_fill, border=blue_border)
    ws1.cell(under_row, 1).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws1.cell(under_row, 4).alignment = Alignment(horizontal="right", vertical="center")
    ws1.cell(under_row, 4).number_format = "#,##0"
    ws1.cell(under_row, 4).font = font_note
    ws1.row_dimensions[under_row].height = 54

    # 全案總計列
    grand_row = under_row + 1
    ws1.cell(grand_row, 1, f"全案捐款與補助總計（共 {len(donor_totals)} 位／家）")
    ws1.cell(grand_row, 2, f"=B{subtotal_row}+D{under_row}")
    ws1.cell(grand_row, 3, "1萬元以上＋1萬元以下合計")
    ws1.cell(grand_row, 4, "與「全部捐款與補助明細（逐筆列出）」總計一致")
    style_range(ws1, 1, grand_row, 4, grand_row, font=font_bold, fill=subtitle_fill, border=blue_border)
    ws1.cell(grand_row, 2).number_format = "#,##0"
    ws1.cell(grand_row, 2).alignment = Alignment(horizontal="right", vertical="center")
    ws1.cell(grand_row, 3).font = font_note
    ws1.cell(grand_row, 4).font = font_note
    ws1.row_dimensions[grand_row].height = 24

    ws1.column_dimensions["A"].width = 46
    ws1.column_dimensions["B"].width = 14
    ws1.column_dimensions["C"].width = 38
    ws1.column_dimensions["D"].width = 58
    ws1.freeze_panes = "A4"

    # =========================================================
    # Sheet 2: 全部捐款與補助明細（逐筆列出）
    # =========================================================
    ws2 = wb.create_sheet("全部捐款與補助明細（逐筆列出）")

    ws2.merge_cells("A1:J1")
    ws2["A1"] = f"115年度全部捐款與補助明細（逐筆列出，{VERSION}）"
    ws2["A1"].font = font_title
    ws2["A1"].fill = title_fill
    ws2["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws2.row_dimensions[1].height = 28

    ws2.merge_cells("A2:J2")
    ws2["A2"] = f"本期刊登明細（Excel {len(raw_items)} 筆 + TXT {len(supplements)} 筆，共 {len(raw_items) + len(supplements)} 筆）｜{PERIOD_LABEL}｜產出日期：{GENERATED_DATE}"
    ws2["A2"].font = font_subtitle
    ws2["A2"].fill = subtitle_fill
    ws2["A2"].alignment = Alignment(horizontal="center", vertical="center")
    ws2.row_dimensions[2].height = 22

    headers2 = ["項次", "資料來源檔案", "日期", "單據編號", "捐贈者／補助單位", "項目名稱", "原始分類", "單據類型", "金額（元）", "單筆達1萬元以上"]
    ws2.append(headers2)
    style_range(
        ws2, 1, 3, 10, 3,
        font=font_header,
        fill=header_fill,
        border=grid_border,
        alignment=Alignment(horizontal="center", vertical="center", wrap_text=True),
    )
    ws2.row_dimensions[3].height = 24

    all_rows = list(raw_items)
    for t in supplements:
        all_rows.append(
            {
                "source": t["source"],
                "date": t["date"],
                "receipt_no": t["receipt_no"],
                "donor": t["donor"],
                "item_name": t["item_name"],
                "raw_category": t["raw_category"],
                "receipt_type": t["receipt_type"],
                "amount": t["amount"],
            }
        )

    s2_start = 4
    for seq, r_item in enumerate(all_rows, start=1):
        row_idx = s2_start + seq - 1
        over_flag = "是" if r_item["amount"] >= 10000 else "否"
        ws2.append([
            seq,
            r_item["source"],
            r_item["date"],
            r_item["receipt_no"],
            r_item["donor"],
            r_item["item_name"],
            r_item["raw_category"],
            r_item["receipt_type"],
            r_item["amount"],
            over_flag,
        ])
        fill = zebra_fill if row_idx % 2 == 1 else None
        style_range(ws2, 1, row_idx, 10, row_idx, font=font_body, fill=fill, border=grid_border)
        ws2.cell(row_idx, 1).alignment = Alignment(horizontal="center", vertical="center")
        ws2.cell(row_idx, 3).alignment = Alignment(horizontal="center", vertical="center")
        ws2.cell(row_idx, 4).alignment = Alignment(horizontal="center", vertical="center")
        ws2.cell(row_idx, 9).alignment = Alignment(horizontal="right", vertical="center")
        ws2.cell(row_idx, 9).number_format = "#,##0"
        ws2.cell(row_idx, 10).alignment = Alignment(horizontal="center", vertical="center")
        ws2.row_dimensions[row_idx].height = 20

    s2_end = s2_start + len(all_rows) - 1
    s2_total = s2_end + 1
    ws2.cell(s2_total, 1, "總計")
    ws2.cell(s2_total, 5, f"共 {len(all_rows)} 筆")
    ws2.cell(s2_total, 9, f"=SUM(I{s2_start}:I{s2_end})")
    style_range(ws2, 1, s2_total, 10, s2_total, font=font_bold, fill=total_fill, border=grid_border)
    ws2.cell(s2_total, 1).alignment = Alignment(horizontal="center", vertical="center")
    ws2.cell(s2_total, 9).number_format = "#,##0"
    ws2.cell(s2_total, 9).alignment = Alignment(horizontal="right", vertical="center")
    ws2.row_dimensions[s2_total].height = 24

    col_widths2 = [6, 36, 12, 14, 44, 34, 28, 20, 14, 16]
    for i, w in enumerate(col_widths2, start=1):
        ws2.column_dimensions[get_column_letter(i)].width = w
    ws2.freeze_panes = "A4"

    # =========================================================
    # Sheet 3: 跨項目同單位彙總（共26位／家）
    # =========================================================
    ws3 = wb.create_sheet(f"跨項目同單位彙總（共{len(donor_totals)}位／家）")

    ws3.merge_cells("A1:G1")
    ws3["A1"] = f"跨項目同單位加總彙整（{VERSION}）"
    ws3["A1"].font = font_title
    ws3["A1"].fill = title_fill
    ws3["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws3.row_dimensions[1].height = 28

    ws3.merge_cells("A2:G2")
    ws3["A2"] = f"{PERIOD_LABEL}｜跨項目累計達1萬元以上共 {len(over_10k)} 位／家，低於1萬元共 {len(under_10k)} 位／家｜產出日期：{GENERATED_DATE}"
    ws3["A2"].font = font_subtitle
    ws3["A2"].fill = subtitle_fill
    ws3["A2"].alignment = Alignment(horizontal="center", vertical="center")
    ws3.row_dimensions[2].height = 22

    headers3 = ["項次", "捐贈者／補助單位", "項目名稱", "原始筆數", "累計金額（元）", "達1萬元以上", "備註／單據明細"]
    ws3.append(headers3)
    style_range(
        ws3, 1, 3, 7, 3,
        font=font_header,
        fill=header_fill,
        border=grid_border,
        alignment=Alignment(horizontal="center", vertical="center"),
    )
    ws3.row_dimensions[3].height = 24

    s3_start = 4
    for seq, d in enumerate(donor_totals, start=1):
        row_idx = s3_start + seq - 1
        over_flag = "是" if d["amount"] >= 10000 else "否"
        ws3.append([seq, d["donor"], d["item_name"], d["count"], d["amount"], over_flag, d["note"]])
        fill = zebra_fill if row_idx % 2 == 1 else None
        style_range(ws3, 1, row_idx, 7, row_idx, font=font_body, fill=fill, border=grid_border)
        ws3.cell(row_idx, 1).alignment = Alignment(horizontal="center", vertical="center")
        ws3.cell(row_idx, 4).alignment = Alignment(horizontal="center", vertical="center")
        ws3.cell(row_idx, 5).alignment = Alignment(horizontal="right", vertical="center")
        ws3.cell(row_idx, 5).number_format = "#,##0"
        ws3.cell(row_idx, 6).alignment = Alignment(horizontal="center", vertical="center")
        ws3.cell(row_idx, 7).font = font_note
        ws3.row_dimensions[row_idx].height = 20

    s3_end = s3_start + len(donor_totals) - 1
    s3_total = s3_end + 1
    ws3.cell(s3_total, 1, "總計")
    ws3.cell(s3_total, 2, f"共 {len(donor_totals)} 位／家")
    ws3.cell(s3_total, 4, f"=SUM(D{s3_start}:D{s3_end})")
    ws3.cell(s3_total, 5, f"=SUM(E{s3_start}:E{s3_end})")
    style_range(ws3, 1, s3_total, 7, s3_total, font=font_bold, fill=total_fill, border=grid_border)
    ws3.cell(s3_total, 1).alignment = Alignment(horizontal="center", vertical="center")
    ws3.cell(s3_total, 4).alignment = Alignment(horizontal="center", vertical="center")
    ws3.cell(s3_total, 5).alignment = Alignment(horizontal="right", vertical="center")
    ws3.cell(s3_total, 5).number_format = "#,##0"
    ws3.row_dimensions[s3_total].height = 24

    col_widths3 = [6, 46, 38, 10, 14, 14, 62]
    for i, w in enumerate(col_widths3, start=1):
        ws3.column_dimensions[get_column_letter(i)].width = w
    ws3.freeze_panes = "A4"

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)


def main():
    _, raw_items = parse_source_workbook(SOURCE_XLSX)
    rules = json.loads(DEFERRED_CONFIG.read_text(encoding="utf-8"))
    grouped_items, current_rows = select_current_period(raw_items, set(rules["deferred_receipts"]))
    supplements = [row for row in TXT_SUPPLEMENTS if row["donor"] not in rules["deferred_supplement_donors"]]
    donor_totals = aggregate_by_donor(grouped_items, supplements)
    assert sum(row["amount"] for row in current_rows + supplements) == sum(d["amount"] for d in donor_totals)
    build_output_workbook(donor_totals, current_rows, supplements, OUTPUT_XLSX)
    print(f"Generated: {OUTPUT_XLSX}")
    print(f"Unique donors: {len(donor_totals)} (>=10k: {sum(1 for d in donor_totals if d['amount'] >= 10000)}, <10k: {sum(1 for d in donor_totals if d['amount'] < 10000)})")
    print(f"Total amount: {sum(d['amount'] for d in donor_totals):,}")


if __name__ == "__main__":
    main()
