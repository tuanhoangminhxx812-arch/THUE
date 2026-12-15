# -*- coding: utf-8 -*-
"""
Processor & Excel Exporter cho Bảng thống kê tiền thuế GTGT phát sinh
đề nghị Tổng công ty cấp tiền (Mẫu EVNHCMC).
"""
import io
import unicodedata
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import sys
import os

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
from utils import safe_float


def _normalize_text(s) -> str:
    """Chuyển chuỗi về chữ thường không dấu để đối chiếu từ khóa chính xác."""
    if pd.isna(s) or s is None:
        return ""
    text = str(s).strip().lower()
    text = text.replace("đ", "d")
    nfkd = unicodedata.normalize("NFKD", text)
    return "".join(c for c in nfkd if not unicodedata.combining(c))


def extract_xintien_defaults(all_results: dict, config: dict, taxvta: dict = None) -> dict:
    """
    Tự động trích xuất các chỉ tiêu đầu vào & đầu ra từ TA036, TA035 và Sổ cái TA030
    để điền sẵn chính xác 100% vào Bảng thống kê đề nghị TCTY cấp tiền.
    """
    ta036 = all_results.get("ta036", {})
    ta035 = all_results.get("ta035", {})
    ta036_detail = ta036.get("detail", pd.DataFrame())
    ta036_summary = ta036.get("summary", pd.DataFrame())
    ta035_detail = ta035.get("detail", pd.DataFrame())
    ta035_summary = ta035.get("summary", pd.DataFrame())

    # === ĐẦU VÀO (TA036 & Sổ cái TA030) ===
    tong_dau_vao = 0.0   # (5)
    dtxd = 0.0           # (4) Đầu tư xây dựng thực tế (không gồm VTĐĐ)
    mua_dien_tcty = 0.0  # (2) Điện mua nội bộ từ TCTY
    vttb_tcty_ta36 = 0.0 # Fallback từ TA036 nếu sổ cái không có TK13313

    xdcb_kw = _normalize_text(config.get("ta036_account_rules", {}).get("xdcb_keyword", "ĐẦU TƯ XÂY DỰNG")) if config else "dau tu xay dung"

    if not ta036_detail.empty and "ThueGTGT" in ta036_detail.columns:
        tong_dau_vao = safe_float(ta036_detail["ThueGTGT"].sum())

        for _, row in ta036_detail.iterrows():
            thue = safe_float(row.get("ThueGTGT", 0))
            loai_hinh_norm = _normalize_text(row.get("LoaiHinhSXKD", ""))
            item_norm = _normalize_text(row.get("MatHang", ""))
            seller_norm = _normalize_text(row.get("TenNguoiBan", ""))
            is_chi_nhanh = seller_norm.startswith("cn ") or "chi nhanh" in seller_norm
            is_tcty = ("tong cong ty dien luc" in seller_norm) and (not is_chi_nhanh)

            # (2) Mua điện nội bộ từ Tổng công ty
            if "dien mua noi bo" in item_norm or "mua dien noi bo" in item_norm:
                mua_dien_tcty += thue
            # (4) Đầu tư xây dựng (chỉ tính các hóa đơn có Loại hình SXKD = Đầu tư xây dựng)
            elif xdcb_kw and xdcb_kw in loai_hinh_norm:
                dtxd += thue
            # Fallback VTĐĐ từ TCTY
            elif is_tcty and ("vtdd" in item_norm or "dieu dong" in item_norm or "vttb" in item_norm):
                vttb_tcty_ta36 += thue

    elif not ta036_summary.empty and "TAIKHOAN" in ta036_summary.columns:
        s36_idx = ta036_summary.set_index("TAIKHOAN")
        if "TK13311" in s36_idx.index:
            tong_dau_vao += safe_float(s36_idx.loc["TK13311", "ThueGTGT"])
        if "TK13313" in s36_idx.index:
            dtxd = safe_float(s36_idx.loc["TK13313", "ThueGTGT"])
            tong_dau_vao += dtxd

    # (3) Nhận VTTB mua sắm tập trung điều động từ TCTY:
    # Lấy chuẩn từ Sổ cái TK 13313 (Tổng KC 13313 - ĐTXD thực tế), khớp 100% với hạch toán ERP
    kc_13313_total = 0.0
    if taxvta:
        kc_13313_total = safe_float(taxvta.get("kiem_do_tk", {}).get("TK333111", {}).get("kc_13313", 0.0))
    if kc_13313_total <= 0:
        ta030_1331 = all_results.get("ta030_1331", {})
        s30_1331 = ta030_1331.get("summary", pd.DataFrame())
        if not s30_1331.empty and "TaiKhoan" in s30_1331.columns:
            r13 = s30_1331[s30_1331["TaiKhoan"] == "TK13313"]
            if not r13.empty:
                kc_13313_total = safe_float(r13.iloc[0].get("PSNo", 0.0))

    if kc_13313_total >= dtxd and kc_13313_total > 0:
        vttb_tcty = kc_13313_total - dtxd
    else:
        vttb_tcty = vttb_tcty_ta36

    sxkd_ngoai = tong_dau_vao - mua_dien_tcty - vttb_tcty - dtxd  # (1)

    # === ĐẦU RA (TA035) ===
    tong_dau_ra = 0.0  # (9)
    ban_dien = 0.0     # (6) DIEN01
    ban_cspk = 0.0     # (7) CSPK02

    if not ta035_detail.empty and "ThueGTGT" in ta035_detail.columns:
        tong_dau_ra = safe_float(ta035_detail["ThueGTGT"].sum())

    if not ta035_summary.empty and "PHANLOAI" in ta035_summary.columns:
        s35_idx = ta035_summary.set_index("PHANLOAI")
        if "DIEN01" in s35_idx.index:
            ban_dien = safe_float(s35_idx.loc["DIEN01", "ThueGTGT"])
        if "CSPK02" in s35_idx.index:
            ban_cspk = safe_float(s35_idx.loc["CSPK02", "ThueGTGT"])
        if tong_dau_ra == 0 and "Cộng" in s35_idx.index:
            tong_dau_ra = safe_float(s35_idx.loc["Cộng", "ThueGTGT"])

    sx_khac = tong_dau_ra - ban_dien - ban_cspk  # (8)

    return {
        "du_truoc_dien": 0.0,         # (A)
        "sxkd_ngoai": sxkd_ngoai,     # (1)
        "mua_dien_tcty": mua_dien_tcty,  # (2)
        "vttb_tcty": vttb_tcty,       # (3)
        "dtxd": dtxd,                 # (4)
        "tong_dau_vao": tong_dau_vao, # (5)
        "ban_dien": ban_dien,         # (6)
        "ban_cspk": ban_cspk,         # (7)
        "sx_khac": sx_khac,           # (8)
        "tong_dau_ra": tong_dau_ra,   # (9)
        "tcty_da_cap": 0.0,           # (14) - người dùng nhập trên web hoặc điền sau vào Excel
        "da_nop_sxkd": 0.0,
        "da_nop_dtxd": 0.0,
        "bu_tru_khac": 0.0,
    }


def calculate_xintien(inputs: dict) -> dict:
    """
    Tính toán toàn bộ các chỉ tiêu (1) -> (15) theo đúng quy tắc EVNHCMC:
    - (5) = (1)+(2)+(3)+(4) (hoặc (1) = (5)-(2)-(3)-(4))
    - (9) = (6)+(7)+(8)
    - (10) = (9) - (5)
    - Nếu (10) > 0:
        (11) = (6) + (7) - (2) - (3) - (A)
        (12) = 0, (13) = 0
        (15) = (11) - (14)
    - Nếu (10) <= 0:
        (11) = 0
        (12) = -(10)
        (13) = (2) + (3) + (A) - (6) - (7) (nếu (12) > 0)
        (15) = (12) - (13) - (14)
    """
    a = safe_float(inputs.get("du_truoc_dien", 0))
    c2 = safe_float(inputs.get("mua_dien_tcty", 0))
    c3 = safe_float(inputs.get("vttb_tcty", 0))
    c4 = safe_float(inputs.get("dtxd", 0))
    c5 = safe_float(inputs.get("tong_dau_vao", 0))
    c1 = c5 - c2 - c3 - c4

    c6 = safe_float(inputs.get("ban_dien", 0))
    c7 = safe_float(inputs.get("ban_cspk", 0))
    c9 = safe_float(inputs.get("tong_dau_ra", 0))
    c8 = c9 - c6 - c7

    c10 = c9 - c5
    c14 = safe_float(inputs.get("tcty_da_cap", 0))

    if c10 > 0:
        c11 = c6 + c7 - c2 - c3 - a
        c12 = 0.0
        c13 = 0.0
        c15 = c11 - c14
    else:
        c11 = 0.0
        c12 = -c10
        c13 = (c2 + c3 + a - c6 - c7) if c12 > 0 else 0.0
        c15 = c12 - c13 - c14

    # Phân tích chi tiết cấu thành (15) khi (10) > 0
    hoan_sxkd_dtxd = (c1 + c4 - c8) - c14

    return {
        "du_truoc_dien": a,
        "sxkd_ngoai": c1,
        "mua_dien_tcty": c2,
        "vttb_tcty": c3,
        "dtxd": c4,
        "tong_dau_vao": c5,
        "ban_dien": c6,
        "ban_cspk": c7,
        "sx_khac": c8,
        "tong_dau_ra": c9,
        "phat_sinh": c10,
        "dien_sau_bu_tru": c11,
        "con_duoc_khau_tru": c12,
        "khau_tru_dien_noibo": c13,
        "tcty_da_cap": c14,
        "da_nop_sxkd": safe_float(inputs.get("da_nop_sxkd", 0)),
        "da_nop_dtxd": safe_float(inputs.get("da_nop_dtxd", 0)),
        "bu_tru_khac": safe_float(inputs.get("bu_tru_khac", 0)),
        "con_duoc_cap": c15,
        "hoan_sxkd_dtxd": hoan_sxkd_dtxd,
    }


def export_xintien_excel(calc: dict, config: dict) -> bytes:
    """
    Xuất file Excel 'Bảng thống kê tiền thuế GTGT phát sinh đề nghị Tổng công ty cấp tiền'
    đúng chuẩn mẫu EVNHCMC, có sẵn công thức động (khi anh điền thêm số ở ô R14 thì V14 tự nhảy).
    """
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Công thức GTGT"

    font_name = "Times New Roman"
    num_fmt = '#,##0;(#,##0);"-"'

    thin = Side(style="thin", color="000000")
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)

    fill_header = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    fill_sub = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    fill_yellow = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    fill_total = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")

    report_month = config.get("report_month", "") if config else ""
    try:
        month_num = int(report_month.split("-")[1])
        year_num = int(report_month.split("-")[0])
    except Exception:
        month_num = 1
        year_num = 2026

    company_name = config.get(
        "company_name",
        "CHI NHÁNH TỔNG CÔNG TY ĐIỆN LỰC THÀNH PHỐ HỒ CHÍ MINH TNHH - CÔNG TY ĐIỆN LỰC VŨNG TÀU"
    ) if config else "CÔNG TY ĐIỆN LỰC VŨNG TÀU"

    # === HEADER ĐƠN VỊ ===
    ws["A1"] = "TỔNG CÔNG TY ĐIỆN LỰC TP. HỒ CHÍ MINH"
    ws["A1"].font = Font(name=font_name, size=11, bold=True)
    ws["A2"] = company_name
    ws["A2"].font = Font(name=font_name, size=11, bold=True)

    ws.merge_cells("A4:V4")
    ws["A4"] = f"BẢNG THỐNG KÊ TIỀN THUẾ GTGT PHÁT SINH ĐỀ NGHỊ TỔNG CÔNG TY CẤP TIỀN - THÁNG {month_num:02d}/{year_num}"
    ws["A4"].font = Font(name=font_name, size=13, bold=True)
    ws["A4"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[4].height = 28

    # === TIÊU ĐỀ BẢNG (ROWS 6-9) ===
    merges = [
        ("A6:A8", f"Tháng"),
        ("B6:B8", "Thuế GTGT còn được khấu trừ kỳ trước chuyển sang của hoạt động điện"),
        ("C6:H6", "Thuế GTGT mua vào theo sổ sách trong kỳ"),
        ("I6:M6", "Thuế GTGT bán ra theo sổ sách trong kỳ"),
        ("N6:N8", "Thuế GTGT phát sinh trong kỳ"),
        ("O6:O8", "Tiền thuế GTGT (hoạt động bán điện, CSPK) sau khi bù trừ thuế GTGT từ mua điện nội bộ, nhận VTTB từ TCTY (*)"),
        ("P6:P8", "Thuế GTGT còn được khấu trừ (**)"),
        ("Q6:Q8", "Trong đó: Thuế GTGT còn được khấu trừ của hoạt động điện gồm điện nội bộ và nhận VTTB (đầu vào lớn hơn đầu ra)"),
        ("R6:R8", "Số tiền thuế GTGT Tổng công ty đã cấp tạm ứng cho đơn vị (bao gồm SXKD và ĐTXD) trong kỳ"),
        ("S6:T6", "Thuế GTGT đơn vị đã nộp về Tổng công ty"),
        ("U6:U8", "Thuế GTGT bù trừ khác"),
        ("V6:V8", "Tổng thuế GTGT đơn vị còn được cấp"),
        ("C7:C8", "Tài khoản"),
        ("D7:D8", "Hoạt động SXKD (không bao gồm mua điện TCTY)"),
        ("E7:E8", "Mua điện từ Tổng công ty"),
        ("F7:F8", "Nhận VTTB mua sắm tập trung được điều động từ TCTY"),
        ("G7:G8", "Đầu tư xây dựng"),
        ("H7:H8", "Tổng cộng"),
        ("I7:I8", "Tài khoản"),
        ("J7:J8", "Điện"),
        ("K7:K8", "Công suất phản kháng"),
        ("L7:L8", "Sản xuất khác"),
        ("M7:M8", "Tổng cộng"),
        ("S7:S8", "Hoạt động SXKD"),
        ("T7:T8", "Hoạt động ĐTXD"),
    ]

    for rng, label in merges:
        ws.merge_cells(rng)
        top_left = rng.split(":")[0]
        ws[top_left] = label

    for r in range(6, 9):
        ws.row_dimensions[r].height = 28
        for c in range(1, 23):
            cell = ws.cell(row=r, column=c)
            cell.font = Font(name=font_name, size=10, bold=True)
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.fill = fill_header
            cell.border = border_all

    # === ROW 9: KÝ HIỆU CÔNG THỨC ===
    formula_labels = {
        1: "",
        2: "(A)",
        3: "",
        4: "(1)",
        5: "(2)",
        6: "(3)",
        7: "(4)",
        8: "(5) = (1)+(2)+(3)+(4)",
        9: "",
        10: "(6)",
        11: "(7)",
        12: "(8)",
        13: "(9) = (6)+(7)+(8)",
        14: "(10) = (9) - (5)",
        15: "(11) = (6)+(7)-(2)-(3)-(A)",
        16: "(12) = -(10)",
        17: "(13) = (2)+(3)+(A)-(6)-(7)",
        18: "(14)",
        19: "(14a)",
        20: "(14b)",
        21: "(14c)",
        22: "(15) = (11)-(14) hoặc (12)-(13)-(14)",
    }
    ws.row_dimensions[9].height = 26
    for c, txt in formula_labels.items():
        cell = ws.cell(row=9, column=c, value=txt)
        cell.font = Font(name=font_name, size=9, italic=True, bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.fill = fill_sub
        cell.border = border_all

    # === ROW 10: DỮ LIỆU & CÔNG THỨC ĐỘNG ===
    r_data = 10
    ws.row_dimensions[r_data].height = 24

    ws.cell(r_data, 1, month_num).alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(r_data, 2, round(calc["du_truoc_dien"]))
    ws.cell(r_data, 3, "13311 / 13313").alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(r_data, 4, round(calc["sxkd_ngoai"]))
    ws.cell(r_data, 5, round(calc["mua_dien_tcty"]))
    ws.cell(r_data, 6, round(calc["vttb_tcty"]))
    ws.cell(r_data, 7, round(calc["dtxd"]))
    ws.cell(r_data, 8, f"=D{r_data}+E{r_data}+F{r_data}+G{r_data}")

    ws.cell(r_data, 9, "33311").alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(r_data, 10, round(calc["ban_dien"]))
    ws.cell(r_data, 11, round(calc["ban_cspk"]))
    ws.cell(r_data, 12, round(calc["sx_khac"]))
    ws.cell(r_data, 13, f"=J{r_data}+K{r_data}+L{r_data}")

    ws.cell(r_data, 14, f"=M{r_data}-H{r_data}")
    ws.cell(r_data, 15, f"=IF(N{r_data}>0, J{r_data}+K{r_data}-E{r_data}-F{r_data}-B{r_data}, 0)")
    ws.cell(r_data, 16, f"=IF(N{r_data}<0, -N{r_data}, 0)")
    ws.cell(r_data, 17, f"=IF(P{r_data}>0, E{r_data}+F{r_data}+B{r_data}-J{r_data}-K{r_data}, 0)")
    ws.cell(r_data, 18, round(calc["tcty_da_cap"]))
    ws.cell(r_data, 19, round(calc["da_nop_sxkd"]) if calc["da_nop_sxkd"] else None)
    ws.cell(r_data, 20, round(calc["da_nop_dtxd"]) if calc["da_nop_dtxd"] else None)
    ws.cell(r_data, 21, round(calc["bu_tru_khac"]) if calc["bu_tru_khac"] else None)
    ws.cell(r_data, 22, f"=IF(N{r_data}>0, O{r_data}-R{r_data}, P{r_data}-Q{r_data}-R{r_data})")

    for c in range(1, 23):
        cell = ws.cell(r_data, c)
        is_bold = c in (8, 13, 14, 15, 18, 22)
        cell.font = Font(name=font_name, size=10, bold=is_bold)
        cell.border = border_all
        if c not in (1, 3, 9):
            cell.number_format = num_fmt
            cell.alignment = Alignment(horizontal="right", vertical="center")
        if c == 18:
            cell.fill = fill_yellow  # Ô anh sẽ nhập số TCTY cấp tạm ứng
        elif c == 22:
            cell.fill = fill_total   # Kết quả tổng đề nghị cấp

    # === GHI CHÚ HƯỚNG DẪN ===
    notes = [
        "Ghi chú hướng dẫn:",
        "- Ô màu vàng (R10 - Cột 14): Anh nhập tổng số tiền thuế GTGT Tổng công ty đã cấp tạm ứng trong kỳ (từ ERP TK 3363611 / 3363613 bên Có), cột V10 (15) sẽ tự động cập nhật.",
        "- (*): Chỉ tiêu (11) tự động hiển thị khi Thuế GTGT phát sinh trong kỳ (10) > 0.",
        "- (**): Chỉ tiêu (12) và (13) chỉ hiển thị khi Thuế GTGT phát sinh trong kỳ (10) < 0.",
        "- Hướng dẫn tính chỉ tiêu (15) - Tổng thuế GTGT đơn vị còn được cấp:",
        "   + Nếu (10) > 0: (15) = (11) - (14)  [Gồm tiền nộp NSNN theo tờ khai (10) + hoàn phần thuế đầu vào SXKD & ĐTXD đã chi chưa được tạm ứng hết]",
        "   + Nếu (10) < 0: (15) = (12) - (13) - (14)",
    ]
    for idx, line in enumerate(notes, start=12):
        ws.cell(idx, 1, line).font = Font(
            name=font_name,
            size=10,
            bold=(idx == 12),
            italic=(idx > 12)
        )

    # === CHỮ KÝ ===
    sig_row = 21
    ws.merge_cells(f"C{sig_row}:F{sig_row}")
    ws[f"C{sig_row}"] = "Người lập"
    ws[f"C{sig_row}"].font = Font(name=font_name, size=11, bold=True)
    ws[f"C{sig_row}"].alignment = Alignment(horizontal="center")

    ws.merge_cells(f"J{sig_row}:M{sig_row}")
    ws[f"J{sig_row}"] = "Kế toán trưởng / Trưởng phòng"
    ws[f"J{sig_row}"].font = Font(name=font_name, size=11, bold=True)
    ws[f"J{sig_row}"].alignment = Alignment(horizontal="center")

    ws.merge_cells(f"R{sig_row}:V{sig_row}")
    ws[f"R{sig_row}"] = "Lãnh đạo đơn vị"
    ws[f"R{sig_row}"].font = Font(name=font_name, size=11, bold=True)
    ws[f"R{sig_row}"].alignment = Alignment(horizontal="center")

    # === ĐỘ RỘNG CỘT ===
    col_widths = {
        1: 8, 2: 18, 3: 14, 4: 18, 5: 18, 6: 18, 7: 16, 8: 20,
        9: 12, 10: 20, 11: 16, 12: 16, 13: 20, 14: 18, 15: 20,
        16: 18, 17: 20, 18: 20, 19: 16, 20: 16, 21: 16, 22: 22
    }
    for c_idx, width in col_widths.items():
        ws.column_dimensions[get_column_letter(c_idx)].width = width

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output.getvalue()
