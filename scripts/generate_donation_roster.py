from pathlib import Path
import re
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

VERSION = "v1.0"
GENERATED_DATE = "2026-12-22"

BASE_DIR = Path(__file__).resolve().parent.parent
SOURCE_XLSX = BASE_DIR / "115年度全部捐款彙整表_1150504至1151231.xlsx"
OUTPUT_DIR = BASE_DIR / "output"
OUTPUT_XLSX = OUTPUT_DIR / f"校刊捐款芳名錄_1150504至1151231_{VERSION}.xlsx"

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
        "note": "來源：資料夾 TXT 檔（政府補助，請確認是否刊登於各界捐贈芳名錄）",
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
            # 例如：【1】00029 校務捐款（自行收納統一收據，10 位／家，原 12 筆）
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
                    "note": f"原彙整表共 {cnt} 筆：{detail}" if cnt > 1 else f"單據：{detail}",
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


def build_output_workbook(grouped_items, raw_items, output_path: Path):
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
    warn_fill = PatternFill("solid", fgColor="FFF2CC")

    font_title = Font(name="微軟正黑體", size=14, bold=True, color="FFFFFF")
    font_subtitle = Font(name="微軟正黑體", size=10, bold=True, color="1F4E78")
    font_header = Font(name="微軟正黑體", size=11, bold=True, color="FFFFFF")
    font_body = Font(name="微軟正黑體", size=10, color="000000")
    font_bold = Font(name="微軟正黑體", size=10, bold=True, color="000000")
    font_note = Font(name="微軟正黑體", size=9, color="595959")

    # =========================================================
    # Sheet 1: 各界補助捐贈經費（1萬元以上） — 比照照片格式與規則
    # =========================================================
    ws1 = wb.active
    ws1.title = "各界補助捐贈經費（1萬元以上）"

    ws1.merge_cells("A1:D1")
    ws1["A1"] = f"各界補助捐贈經費（{VERSION}）"
    ws1["A1"].font = font_title
    ws1["A1"].fill = title_fill
    ws1["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws1.row_dimensions[1].height = 28

    ws1.merge_cells("A2:D2")
    ws1["A2"] = f"115年5月4日至115年12月31日（僅列出1萬元以上）｜產出日期：{GENERATED_DATE}"
    ws1["A2"].font = font_subtitle
    ws1["A2"].fill = subtitle_fill
    ws1["A2"].alignment = Alignment(horizontal="center", vertical="center")
    ws1.row_dimensions[2].height = 22

    headers1 = ["補助單位", "金額", "項目名稱", "備註（資料來源／明細說明）"]
    ws1.append(headers1)
    style_range(
        ws1, 1, 3, 4, 3,
        font=font_header,
        fill=header_fill,
        border=blue_border,
        alignment=Alignment(horizontal="center", vertical="center"),
    )
    ws1.row_dimensions[3].height = 24

    # 篩選規則：同項目同捐贈者加總 >= 10,000 元，並納入資料夾 TXT 補助項目
    over_10k = [g for g in grouped_items if g["amount"] >= 10000]
    for t in TXT_SUPPLEMENTS:
        if t["amount"] >= 10000:
            over_10k.append(
                {
                    "donor": t["donor"],
                    "amount": t["amount"],
                    "item_name": t["item_name"],
                    "note": t["note"],
                    "is_gov": t["donor"] == "教育部",
                }
            )

    start_row = 4
    for idx, item in enumerate(over_10k, start=start_row):
        ws1.append([item["donor"], item["amount"], item["item_name"], item["note"]])
        row_fill = warn_fill if item.get("is_gov") else (zebra_fill if idx % 2 == 1 else None)
        style_range(ws1, 1, idx, 4, idx, font=font_body, fill=row_fill, border=blue_border)
        ws1.cell(idx, 1).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws1.cell(idx, 2).alignment = Alignment(horizontal="right", vertical="center")
        ws1.cell(idx, 2).number_format = "#,##0"
        ws1.cell(idx, 3).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws1.cell(idx, 4).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws1.cell(idx, 4).font = font_note
        ws1.row_dimensions[idx].height = 22

    end_row = start_row + len(over_10k) - 1
    total_row = end_row + 1
    ws1.cell(total_row, 1, "合計（含上述全部1萬元以上項目）")
    ws1.cell(total_row, 2, f"=SUM(B{start_row}:B{end_row})")
    ws1.cell(total_row, 3, f"共 {len(over_10k)} 筆")
    ws1.cell(total_row, 4, "註：跨項目加總達1萬元者（如致圓方正科技合計13,200元）可依「同項目彙總」分頁另行評估是否併列。")
    style_range(ws1, 1, total_row, 4, total_row, font=font_bold, fill=total_fill, border=blue_border)
    ws1.cell(total_row, 2).number_format = "#,##0"
    ws1.cell(total_row, 2).alignment = Alignment(horizontal="right", vertical="center")
    ws1.cell(total_row, 3).alignment = Alignment(horizontal="center", vertical="center")
    ws1.cell(total_row, 4).font = font_note
    ws1.cell(total_row, 4).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws1.row_dimensions[total_row].height = 26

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
    ws2["A2"] = f"含資料夾內所有檔案（Excel 42 筆 + TXT 2 筆，共 44 筆）｜統計期間：115/05/04～115/12/31｜產出日期：{GENERATED_DATE}"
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
    for t in TXT_SUPPLEMENTS:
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
    # Sheet 3: 同項目彙總（含未滿1萬元）
    # =========================================================
    ws3 = wb.create_sheet("同項目彙總（含未滿1萬元）")

    ws3.merge_cells("A1:G1")
    ws3["A1"] = f"同項目同捐贈者加總彙整（含未滿1萬元，{VERSION}）"
    ws3["A1"].font = font_title
    ws3["A1"].fill = title_fill
    ws3["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws3.row_dimensions[1].height = 28

    ws3.merge_cells("A2:G2")
    ws3["A2"] = f"用於核對未滿1萬元項目與跨項目累計金額｜產出日期：{GENERATED_DATE}"
    ws3["A2"].font = font_subtitle
    ws3["A2"].fill = subtitle_fill
    ws3["A2"].alignment = Alignment(horizontal="center", vertical="center")
    ws3.row_dimensions[2].height = 22

    headers3 = ["項次", "捐贈者／補助單位", "項目名稱", "原始筆數", "合計金額（元）", "同項目達1萬元", "備註／單據明細"]
    ws3.append(headers3)
    style_range(
        ws3, 1, 3, 7, 3,
        font=font_header,
        fill=header_fill,
        border=grid_border,
        alignment=Alignment(horizontal="center", vertical="center"),
    )
    ws3.row_dimensions[3].height = 24

    grouped_all = list(grouped_items)
    for t in TXT_SUPPLEMENTS:
        grouped_all.append(
            {
                "donor": t["donor"],
                "item_name": t["item_name"],
                "count": 1,
                "amount": t["amount"],
                "note": t["note"],
            }
        )

    s3_start = 4
    for seq, g in enumerate(grouped_all, start=1):
        row_idx = s3_start + seq - 1
        over_flag = "是" if g["amount"] >= 10000 else "否"
        ws3.append([seq, g["donor"], g["item_name"], g["count"], g["amount"], over_flag, g["note"]])
        fill = zebra_fill if row_idx % 2 == 1 else None
        style_range(ws3, 1, row_idx, 7, row_idx, font=font_body, fill=fill, border=grid_border)
        ws3.cell(row_idx, 1).alignment = Alignment(horizontal="center", vertical="center")
        ws3.cell(row_idx, 4).alignment = Alignment(horizontal="center", vertical="center")
        ws3.cell(row_idx, 5).alignment = Alignment(horizontal="right", vertical="center")
        ws3.cell(row_idx, 5).number_format = "#,##0"
        ws3.cell(row_idx, 6).alignment = Alignment(horizontal="center", vertical="center")
        ws3.cell(row_idx, 7).font = font_note
        ws3.row_dimensions[row_idx].height = 20

    s3_end = s3_start + len(grouped_all) - 1
    s3_total = s3_end + 1
    ws3.cell(s3_total, 1, "總計")
    ws3.cell(s3_total, 2, f"共 {len(grouped_all)} 項")
    ws3.cell(s3_total, 4, f"=SUM(D{s3_start}:D{s3_end})")
    ws3.cell(s3_total, 5, f"=SUM(E{s3_start}:E{s3_end})")
    style_range(ws3, 1, s3_total, 7, s3_total, font=font_bold, fill=total_fill, border=grid_border)
    ws3.cell(s3_total, 1).alignment = Alignment(horizontal="center", vertical="center")
    ws3.cell(s3_total, 4).alignment = Alignment(horizontal="center", vertical="center")
    ws3.cell(s3_total, 5).alignment = Alignment(horizontal="right", vertical="center")
    ws3.cell(s3_total, 5).number_format = "#,##0"
    ws3.row_dimensions[s3_total].height = 24

    col_widths3 = [6, 46, 36, 10, 14, 15, 58]
    for i, w in enumerate(col_widths3, start=1):
        ws3.column_dimensions[get_column_letter(i)].width = w
    ws3.freeze_panes = "A4"

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)


def main():
    grouped_items, raw_items = parse_source_workbook(SOURCE_XLSX)
    build_output_workbook(grouped_items, raw_items, OUTPUT_XLSX)
    print(f"Generated: {OUTPUT_XLSX}")
    print(f"Grouped items: {len(grouped_items)} + {len(TXT_SUPPLEMENTS)} txt = {len(grouped_items) + len(TXT_SUPPLEMENTS)}")
    print(f"Raw items: {len(raw_items)} + {len(TXT_SUPPLEMENTS)} txt = {len(raw_items) + len(TXT_SUPPLEMENTS)}")
    print(f"Total amount (raw + txt): {sum(x['amount'] for x in raw_items) + sum(x['amount'] for x in TXT_SUPPLEMENTS):,}")


if __name__ == "__main__":
    main()
