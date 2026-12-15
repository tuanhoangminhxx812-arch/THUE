# -*- coding: utf-8 -*-
"""
Tổng hợp TAXVTA - sheet chính kết hợp dữ liệu từ tất cả processor.
Tính toán cross-check và kiểm tra chênh lệch.
"""
import pandas as pd
import sys
import os
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

from utils import safe_float


def process_taxvta(all_results: dict, config: dict) -> dict:
    """
    Tổng hợp dữ liệu từ tất cả processor thành báo cáo chính.

    Args:
        all_results: dict chứa kết quả từ tất cả processor
        config: cấu hình

    Returns dict:
      - 'thue_dau_vao': Tổng hợp thuế đầu vào
      - 'thue_dau_ra': Tổng hợp thuế đầu ra
      - 'cross_checks': Các kiểm tra chéo
      - 'kiem_do_tk': Kiểm dò theo tài khoản
    """
    # === THUẾ ĐẦU VÀO ===
    ta036 = all_results.get("ta036", {})
    ta036_summary = ta036.get("summary", pd.DataFrame())
    ta036_ts = ta036.get("summary_thue_suat", pd.DataFrame())

    ta030_1331 = all_results.get("ta030_1331", {})
    ta030_1331_summary = ta030_1331.get("summary", pd.DataFrame())

    # Thuế đầu vào theo TK
    thue_dau_vao = {
        "TA036": {},
        "TA030": {},
        "chenh_lech": {}
    }

    for _, row in ta036_summary.iterrows():
        tk = row["TAIKHOAN"]
        if tk != "Tổng cộng":
            thue_dau_vao["TA036"][tk] = {
                "doanh_so": row["DoanhSoChuaThue"],
                "thue": row["ThueGTGT"]
            }

    for _, row in ta030_1331_summary.iterrows():
        tk = row["TaiKhoan"]
        thue_dau_vao["TA030"][tk] = {
            "ps_no": row["PSNo"],
            "ps_co": row["PSCo"]
        }

    # Tính chênh lệch TA036 vs TA030
    for tk in ["TK13311", "TK13313"]:
        ta036_thue = thue_dau_vao["TA036"].get(tk, {}).get("thue", 0)
        ta030_psno = thue_dau_vao["TA030"].get(tk, {}).get("ps_no", 0)
        # Thuế đầu vào: TA036.ThueGTGT should = TA030.PSNo (phát sinh nợ)
        # Nhưng cần tính tổng PS Nợ từ data (không phải dòng tổng, vì có kết chuyển)
        thue_dau_vao["chenh_lech"][tk] = ta036_thue - ta030_psno

    # Thuế đầu vào theo thuế suất (cho tờ khai)
    thue_dv_theo_ts = []
    if not ta036_ts.empty:
        for _, row in ta036_ts.iterrows():
            ts = row["ThueSuat"]
            if str(ts) != "Tổng":
                thue_dv_theo_ts.append({
                    "thue_suat": safe_float(ts),
                    "doanh_so": row["DoanhSoChuaThue"],
                    "thue": row["ThueGTGT"]
                })

    # === THUẾ ĐẦU RA ===
    ta035 = all_results.get("ta035", {})
    ta035_summary = ta035.get("summary", pd.DataFrame())

    gl0903 = all_results.get("gl0903", {})
    gl0903_summary = gl0903.get("summary", pd.DataFrame())

    bchdon = all_results.get("bchdon", {})
    bchdon_summary = bchdon.get("summary", pd.DataFrame())

    kd4a = all_results.get("kd4a", {})

    # Thuế đầu ra
    thue_dau_ra = {
        "TA035": {},
        "GL0903": {},
        "KD4A": kd4a,
        "BCHDON": {}
    }

    # TA035 theo phân loại
    if not ta035_summary.empty:
        for _, row in ta035_summary.iterrows():
            pl = row["PHANLOAI"]
            if pl != "Cộng":
                thue_dau_ra["TA035"][pl] = {
                    "doanh_so": row["DoanhSoChuaThue"],
                    "thue": row["ThueGTGT"]
                }

    # GL0903 theo phân loại
    if not gl0903_summary.empty:
        for _, row in gl0903_summary.iterrows():
            pl = row["PHANLOAI"]
            if pl != "Tổng cộng":
                thue_dau_ra["GL0903"][pl] = {
                    "co_nt": row["CoNT"]
                }

    # BC_HDon theo TRONG/CUOITHANG
    if not bchdon_summary.empty:
        for _, row in bchdon_summary.iterrows():
            tg = row["THOIGIAN"]
            thue_dau_ra["BCHDON"][tg] = {
                "tien_dien": row["TienDien"],
                "thue_dien": row["ThueDien"],
                "tong_dien": row["TongTienDien"],
                "tien_cspk": row["TienCSPK"],
                "thue_cspk": row["ThueCSPK"],
                "tong_cspk": row["TongCSPK"]
            }

    # === CROSS-CHECK TOÀN DIỆN ===
    cross_checks = []

    # 1. TA036 vs TA030_1331 (Đầu vào)
    tong_ta036 = 0
    tong_ta030 = 0
    for tk in ["TK13311", "TK13313"]:
        cl = thue_dau_vao["chenh_lech"].get(tk, 0)
        val_a = thue_dau_vao["TA036"].get(tk, {}).get("thue", 0)
        val_b = thue_dau_vao["TA030"].get(tk, {}).get("ps_no", 0)
        tong_ta036 += val_a
        tong_ta030 += val_b
        cross_checks.append({
            "name": f"TA036 vs TA030 ({tk})",
            "source_a": f"TA036 ({tk})",
            "value_a": val_a,
            "source_b": f"TA030 PS Nợ ({tk})",
            "value_b": val_b,
            "chenh_lech": cl,
            "status": "✓ OK" if abs(cl) < 1 else "⚠ LỆCH"
        })

    cl_tong_133 = tong_ta036 - tong_ta030
    cross_checks.append({
        "name": "TỔNG THUẾ ĐẦU VÀO (13311+13313)",
        "source_a": "TA036 Tổng thuế",
        "value_a": tong_ta036,
        "source_b": "TA030 Tổng PS Nợ",
        "value_b": tong_ta030,
        "chenh_lech": cl_tong_133,
        "status": "✓ OK" if abs(cl_tong_133) < 1 else "⚠ LỆCH"
    })

    # 2. TA035 vs TA030_3331 (Đầu ra)
    ta030_3331 = all_results.get("ta030_3331", {})
    ta030_3331_summary = ta030_3331.get("summary", pd.DataFrame())

    dien_codes = {"DIEN01", "CSPK02", "DIEN00", "CSPK00"}
    ta35_thue_333111 = sum(safe_float(thue_dau_ra["TA035"].get(c, {}).get("thue", 0)) for c in dien_codes)
    ta35_thue_333113 = safe_float(thue_dau_ra["TA035"].get("1388DD", {}).get("thue", 0))
    ta35_thue_333114 = safe_float(thue_dau_ra["TA035"].get("4500TT", {}).get("thue", 0))
    ta35_thue_khac = sum(
        safe_float(v.get("thue", 0))
        for k, v in thue_dau_ra["TA035"].items()
        if k not in dien_codes and k not in {"1388DD", "4500TT"}
    )

    socai_333111 = 0.0
    socai_333113 = 0.0
    socai_333114 = 0.0
    socai_khac = 0.0
    if not ta030_3331_summary.empty and "PHANLOAI" in ta030_3331_summary.columns:
        for _, row in ta030_3331_summary.iterrows():
            pl = str(row["PHANLOAI"]).strip()
            ps_co = safe_float(row.get("PSCo", 0))
            if pl in dien_codes:
                socai_333111 += ps_co
            elif pl == "1388DD":
                socai_333113 += ps_co
            elif pl == "4500TT":
                socai_333114 += ps_co
            else:
                socai_khac += ps_co

    # 333111 (Điện + CSPK)
    cl_333111 = ta35_thue_333111 - socai_333111
    cross_checks.append({
        "name": "TA035 vs TA030 (TK 333111)",
        "source_a": "TA035 (Điện + CSPK)",
        "value_a": ta35_thue_333111,
        "source_b": "TA030 PS Có (TK333111)",
        "value_b": socai_333111,
        "chenh_lech": cl_333111,
        "status": "✓ OK" if abs(cl_333111) < 1 else ("✓ OK (Làm tròn)" if abs(cl_333111) < 50000 else "⚠ LỆCH")
    })

    # 333113 (1388ĐĐ)
    cl_333113 = ta35_thue_333113 - socai_333113
    cross_checks.append({
        "name": "TA035 vs TA030 (TK 333113)",
        "source_a": "TA035 (1388ĐĐ)",
        "value_a": ta35_thue_333113,
        "source_b": "TA030 PS Có (TK333113)",
        "value_b": socai_333113,
        "chenh_lech": cl_333113,
        "status": "✓ OK" if abs(cl_333113) < 1 else ("✓ OK (Làm tròn)" if abs(cl_333113) < 50000 else "⚠ LỆCH")
    })

    # 333114 (4500TT)
    cl_333114 = ta35_thue_333114 - socai_333114
    cross_checks.append({
        "name": "TA035 vs TA030 (TK 333114)",
        "source_a": "TA035 (4500TT)",
        "value_a": ta35_thue_333114,
        "source_b": "TA030 PS Có (TK333114)",
        "value_b": socai_333114,
        "chenh_lech": cl_333114,
        "status": "✓ OK" if abs(cl_333114) < 1 else ("✓ OK (Làm tròn)" if abs(cl_333114) < 50000 else "⚠ LỆCH")
    })

    if abs(ta35_thue_khac) > 0 or abs(socai_khac) > 0:
        cl_khac = ta35_thue_khac - socai_khac
        cross_checks.append({
            "name": "TA035 vs TA030 (Bán ra khác)",
            "source_a": "TA035 (5118QT / Thanh lý / Khác)",
            "value_a": ta35_thue_khac,
            "source_b": "TA030 PS Có (Khác)",
            "value_b": socai_khac,
            "chenh_lech": cl_khac,
            "status": "✓ OK" if abs(cl_khac) < 1 else ("✓ OK (Làm tròn)" if abs(cl_khac) < 50000 else "⚠ LỆCH")
        })

    tong_ta35_ra = ta35_thue_333111 + ta35_thue_333113 + ta35_thue_333114 + ta35_thue_khac
    tong_ta30_ra = socai_333111 + socai_333113 + socai_333114 + socai_khac
    cl_tong_ra = tong_ta35_ra - tong_ta30_ra
    cross_checks.append({
        "name": "TỔNG THUẾ ĐẦU RA (TA035 vs TA030)",
        "source_a": "TA035 Tổng thuế đầu ra",
        "value_a": tong_ta35_ra,
        "source_b": "TA030 Tổng PS Có",
        "value_b": tong_ta30_ra,
        "chenh_lech": cl_tong_ra,
        "status": "✓ OK" if abs(cl_tong_ra) < 1 else ("✓ OK (Làm tròn)" if abs(cl_tong_ra) < 50000 else "⚠ LỆCH")
    })

    # 3. GCS vs 4A (Kinh doanh)
    gcs_dien = safe_float(bchdon_summary[bchdon_summary["THOIGIAN"] == "TỔNG CỘNG"]["TienDien"].sum()) if not bchdon_summary.empty else 0
    kd4a_dien = safe_float(kd4a.get("DoanhThu_DTDL", 0))
    cl_dien = gcs_dien - kd4a_dien
    cross_checks.append({
        "name": "GCS vs 4A (Doanh số Tiền điện)",
        "source_a": "GCS Tiền điện",
        "value_a": gcs_dien,
        "source_b": "4A Doanh thu ĐTDL",
        "value_b": kd4a_dien,
        "chenh_lech": cl_dien,
        "status": "✓ OK" if abs(cl_dien) < 1 else "⚠ LỆCH"
    })

    gcs_cspk = safe_float(bchdon_summary[bchdon_summary["THOIGIAN"] == "TỔNG CỘNG"]["TienCSPK"].sum()) if not bchdon_summary.empty else 0
    kd4a_cspk = safe_float(kd4a.get("DoanhThu_CSPK", 0))
    cl_cspk = gcs_cspk - kd4a_cspk
    cross_checks.append({
        "name": "GCS vs 4A (Doanh số CSPK)",
        "source_a": "GCS Tiền CSPK",
        "value_a": gcs_cspk,
        "source_b": "4A Tiền CSPK",
        "value_b": kd4a_cspk,
        "chenh_lech": cl_cspk,
        "status": "✓ OK" if abs(cl_cspk) < 1 else "⚠ LỆCH"
    })

    # 4. Kiểm tra số dư SPC
    spc_target = float(config.get("tk13311_du_spc", 60549888887))
    du_dk_1331 = ta030_1331.get("du_dau_ky", {}).get("TK13311", {})
    spc_actual = safe_float(du_dk_1331.get("no", spc_target))
    cl_spc = spc_actual - spc_target
    cross_checks.append({
        "name": "Số Dư Nợ Cũ SPC (TK 13311)",
        "source_a": "Sổ cái TA030",
        "value_a": spc_actual,
        "source_b": "Mục tiêu cố định",
        "value_b": spc_target,
        "chenh_lech": cl_spc,
        "status": "✓ OK (Khớp chuẩn)" if abs(cl_spc) < 1 else "🚨 LỆCH"
    })

    # === KIỂM DÒ THEO TÀI KHOẢN (Layout chữ T - Đọc động 100% từ TA030_3331 & TA030_1331) ===
    spc_333_target = float(config.get("tk333111_du_spc", 1500000000))

    # --- 1. TK 13311 ---
    du_dk_1331_dict = ta030_1331.get("du_dau_ky", {}).get("TK13311", {})
    du_dk_13311 = safe_float(du_dk_1331_dict.get("no", spc_target))
    ps_no_13311 = 0.0
    kc_333_13311 = 0.0
    kc_13313_from_1331 = 0.0

    ta030_1331_detail = ta030_1331.get("detail", pd.DataFrame())
    if not ta030_1331_detail.empty:
        t_13311 = ta030_1331_detail[(ta030_1331_detail["TaiKhoan"] == "TK13311") & (ta030_1331_detail["LoaiDong"] == "TONG")]
        if not t_13311.empty:
            ps_no_13311 = safe_float(t_13311.iloc[0]["PSNo"])
            kc_333_13311 = safe_float(t_13311.iloc[0]["PSCo"])
        else:
            d_13311 = ta030_1331_detail[(ta030_1331_detail["TaiKhoan"] == "TK13311") & (ta030_1331_detail["LoaiDong"] == "DATA")]
            ps_no_13311 = safe_float(d_13311["PSNo"].sum())
            kc_333_13311 = safe_float(d_13311["PSCo"].sum())

        t_13313 = ta030_1331_detail[(ta030_1331_detail["TaiKhoan"] == "TK13313") & (ta030_1331_detail["LoaiDong"] == "TONG")]
        if not t_13313.empty:
            kc_13313_from_1331 = safe_float(t_13313.iloc[0]["PSCo"])

    du_ck_13311 = du_dk_13311 + ps_no_13311 - kc_333_13311

    # --- 2. TK 333111 ---
    du_dk_333_dict = ta030_3331.get("du_dau_ky", {}).get("TK33311", {})
    du_dk_333_no = safe_float(du_dk_333_dict.get("no", 0.0))
    du_dk_333_co = safe_float(du_dk_333_dict.get("co", 0.0))

    ps_co_333 = tong_ta30_ra if tong_ta30_ra > 0 else tong_ta35_ra
    da_nop_thue = 0.0
    da_nop_label = "Đã nộp tiền thuế GTGT kỳ trước"
    kc_13311_333 = kc_333_13311
    kc_13313_333 = kc_13313_from_1331

    ta030_3331_detail = ta030_3331.get("detail", pd.DataFrame())
    if not ta030_3331_detail.empty:
        d_333 = ta030_3331_detail[(ta030_3331_detail["TaiKhoan"] == "TK33311") & (ta030_3331_detail["LoaiDong"] == "DATA")]
        if not d_333.empty:
            ps_co_actual = safe_float(d_333["PSCo"].sum())
            if ps_co_actual > 0:
                ps_co_333 = ps_co_actual

            tong_ps_no_333_all = safe_float(d_333["PSNo"].sum())
            kc_13313_calc = 0.0
            for _, row in d_333.iterrows():
                ps_n = safe_float(row.get("PSNo", 0))
                if abs(ps_n) < 0.5:
                    continue
                dg = str(row.get("DienGiai", "")).strip()
                dg_low = dg.lower()
                if "nộp" in dg_low or "nop" in dg_low:
                    da_nop_thue += ps_n
                    da_nop_label = dg
                elif "13313" in dg_low or "đtxd" in dg_low or "dtxd" in dg_low or "xdcb" in dg_low or "vtđđ" in dg_low or "vtdd" in dg_low:
                    kc_13313_calc += ps_n

            # Đảm bảo cân đối tổng PS Nợ TK 333111: KC 13311 + KC 13313 + Đã nộp thuế = Tổng PS Nợ
            if kc_13311_333 > 0:
                rem = tong_ps_no_333_all - kc_13311_333 - da_nop_thue
                if abs(rem) > 0.5:
                    kc_13313_333 = rem
            else:
                kc_13313_333 = kc_13313_calc
                kc_13311_333 = tong_ps_no_333_all - kc_13313_333 - da_nop_thue

    tong_ps_no_333 = kc_13311_333 + kc_13313_333 + da_nop_thue
    # Dư cuối kỳ trên sổ TK 333111 (dương = Dư Nợ, âm = Dư Có)
    du_ck_333_net = (du_dk_333_no + tong_ps_no_333) - (du_dk_333_co + ps_co_333)
    du_ck_333_no = du_ck_333_net if du_ck_333_net > 0 else 0.0
    du_ck_333_co = abs(du_ck_333_net) if du_ck_333_net < 0 else 0.0
    # CỘNG = Dư Nợ cuối kỳ - Dư Có cuối kỳ - Số dư Nợ SPC cố định (âm = Số thuế phải nộp)
    cong_333_net = du_ck_333_net - spc_333_target

    kiem_do = {
        "TK333111": {
            "du_dau_ky_no": du_dk_333_no,
            "du_dau_ky_co": du_dk_333_co,
            "du_dau_ky_hcm": du_dk_333_no,  # tương thích ngược
            "du_dau_ky_spc": spc_333_target,
            "ps_co": ps_co_333,
            "kc_13311": kc_13311_333,
            "kc_13313": kc_13313_333,
            "da_nop_thue": da_nop_thue,
            "da_nop_label": da_nop_label,
            "tong_ps_no": tong_ps_no_333,
            "tong_ps_co": ps_co_333,
            "du_cuoi_ky_no": du_ck_333_no,
            "du_cuoi_ky_co": du_ck_333_co,
            "du_cuoi_ky_hcm": du_ck_333_co if du_ck_333_co > 0 else -du_ck_333_no,
            "cong_net": cong_333_net,
        },
        "TK13311": {
            "du_dau_ky": du_dk_13311,
            "ps_no": ps_no_13311,
            "kc_333": kc_333_13311,
            "du_cuoi_ky": du_ck_13311,
            "du_cuoi_ky_spc": spc_target,
            "con_kt_thuc_te": du_ck_13311 - spc_target,
        }
    }

    return {
        "thue_dau_vao": thue_dau_vao,
        "thue_dau_ra": thue_dau_ra,
        "thue_dv_theo_ts": thue_dv_theo_ts,
        "cross_checks": cross_checks,
        "kiem_do_tk": kiem_do
    }

