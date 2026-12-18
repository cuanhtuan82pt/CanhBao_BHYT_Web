from datetime import datetime
import io
import zipfile
import docx
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Cảnh báo chi KCB BHYT - Phú Ninh", layout="wide")
st.title("🏥 Công cụ tạo Phiếu trình & Công văn cảnh báo chi KCB BHYT")

with st.sidebar:
  st.header("⚙️ Thông tin kỳ báo cáo")
  ngay_vb = st.text_input("Ngày văn bản:", "ngày 18 tháng 12 năm 2026")
  thang_truoc = st.text_input("Kỳ đánh giá trước:", "10/2026")
  thang_nay = st.text_input("Kỳ cảnh báo này:", "11/2026")
  so_thang_lk = st.text_input("Số tháng lũy kế:", "11")
  nam_bc = st.text_input("Năm báo cáo:", "2026")
  cv_tinh = st.text_input(
      "Số CV BHXH Tỉnh:", "3599/BHXH-CĐBHYT ngày 17/12/2026"
  )
  cv_tt = st.text_input(
      "Số CV TT Giám định:", "728/TTKS-GSYT ngày 15/12/2026"
  )
  han_tm = st.text_input("Hạn gửi thuyết minh:", "25/12/2026")
  chuyen_vien = st.text_input("Chuyên viên trình:", "Nguyễn Trường Sơn")
  pho_gd = st.text_input("Phó Giám đốc ký:", "Đỗ Anh Tuấn")

st.subheader("1. Thông tin cơ sở KCB & Đánh giá sau cảnh báo tháng trước")
df_mac_dinh = pd.DataFrame([
    {
        "Nhom_Don_Vi": "PKDK_DUC_CHI",
        "Ma_CSKCB": "25358",
        "Ten_Kinh_Gui": (
            "Phòng khám Đa khoa Đức Chí thuộc Công ty TNHH Y tế và Giáo dục Đức"
            " Chí"
        ),
        "Ten_Phieu_Trinh": (
            "PKĐK Đức Chí thuộc công ty TNHH y tế và giáo dục Đức Chí"
        ),
        "CV_Thang_Truoc": "98/CV-BHXH ngày 20/11/2026",
        "Danh_Gia_Thang_Truoc": (
            "Lũy kế 10 tháng năm 2026, chi phí bình quân khám ngoại trú 284.586"
            " đồng/lượt, mức “Tăng cao”. So với lũy kế 10 tháng, chi phí bình"
            " quân lũy kế 11 tháng của nhóm khám ngoại trú giảm 3.301"
            " đồng/lượt.\nQua xem xét văn bản thuyết minh số 105/CV-ĐC ngày"
            " 26/11/2026 của đơn vị, cơ quan BHXH nhận thấy: Phòng khám nêu ảnh"
            " hưởng của người bệnh mạn tính, điều trị kéo dài và nhu cầu cận"
            " lâm sàng. Cần tách số lượt và mức chi của nhóm này so với nhóm còn"
            " lại."
        ),
    },
    {
        "Nhom_Don_Vi": "TTYT_PHU_NINH",
        "Ma_CSKCB": "25008",
        "Ten_Kinh_Gui": "Trung tâm Y tế khu vực Phù Ninh",
        "Ten_Phieu_Trinh": "Trung tâm y tế khu vực Phù Ninh",
        "CV_Thang_Truoc": "97/CV-BHXH ngày 20/11/2026",
        "Danh_Gia_Thang_Truoc": (
            "Đối với mã 25008, lũy kế 10 tháng năm 2026, chi phí bình quân khám"
            " ngoại trú 447.133 đồng/lượt, mức “Tăng rất cao”. So với lũy kế 10"
            " tháng, chi phí bình quân lũy kế 11 tháng của nhóm khám ngoại trú"
            " giảm 1.984 đồng/lượt.\nĐối với mã 25356, lũy kế 10 tháng năm"
            " 2026, chi phí bình quân khám ngoại trú 328.272 đồng/lượt, mức"
            " “Tăng rất cao”. So với lũy kế 10 tháng, chi phí bình quân lũy kế"
            " 11 tháng của nhóm khám ngoại trú tăng 945 đồng/lượt.\nQua xem xét"
            " văn bản thuyết minh số 1973/BC-TTYT ngày 27/11/2026 của đơn vị,"
            " cơ quan BHXH nhận thấy: Trung tâm nêu việc tiếp nhận thêm người"
            " bệnh đái tháo đường, tăng huyết áp từ tuyến xã. Cần tách số người"
            " bệnh mới, số lượt tái khám và chi phí thuốc mỗi đợt tại từng địa"
            " điểm."
        ),
    },
    {
        "Nhom_Don_Vi": "TTYT_PHU_NINH",
        "Ma_CSKCB": "25356",
        "Ten_Kinh_Gui": "Trung tâm Y tế khu vực Phù Ninh",
        "Ten_Phieu_Trinh": "Trung tâm y tế khu vực Phù Ninh",
        "CV_Thang_Truoc": "",
        "Danh_Gia_Thang_Truoc": "",
    },
])
df_td = st.data_editor(df_mac_dinh, num_rows="dynamic", use_container_width=True)

st.subheader("2. Tải lên các file Excel Phụ lục (I, II, IX, XII, XVIII, XX)")
uploaded_files = st.file_uploader(
    "Chọn một hoặc nhiều file Excel phụ lục:",
    type=["xlsx", "xls"],
    accept_multiple_files=True,
)

def lam_sach_so(val):
  if pd.isna(val):
    return 0.0
  s = str(val).strip().replace(".", "").replace(",", ".")
  try:
    return float(s)
  except ValueError:
    return 0.0

def format_tien(val):
  return f"{int(round(val)):,}".replace(",", ".")

def xac_dinh_loai_phu_luc(text_upper: str) -> str:
  # Kiểm tra từ số La Mã dài đến ngắn để tránh nhầm lẫn (XX trước X, XVIII trước I...)
  if "PHỤ LỤC XX" in text_upper or "PL XX" in text_upper or "PL20" in text_upper:
    return "PL_XX"
  if (
      "PHỤ LỤC XVIII" in text_upper
      or "PL XVIII" in text_upper
      or "PL18" in text_upper
  ):
    return "PL_XVIII"
  if (
      "PHỤ LỤC XII" in text_upper
      or "PL XII" in text_upper
      or "PL12" in text_upper
  ):
    return "PL_XII"
  if "PHỤ LỤC IX" in text_upper or "PL IX" in text_upper or "PL9" in text_upper:
    return "PL_IX"
  if "PHỤ LỤC II" in text_upper or "PL II" in text_upper or "PL2" in text_upper:
    return "PL_II"
  if "PHỤ LỤC I" in text_upper or "PL I" in text_upper or "PL1" in text_upper:
    return "PL_I"
  return "KHAC"

def doc_phu_luc_tu_upload(files) -> dict:
  du_lieu = {}
  for f in files:
    xls = pd.ExcelFile(f)
    for sheet_name in xls.sheet_names:
      df_raw = pd.read_excel(xls, sheet_name=sheet_name, header=None)
      if df_raw.empty:
        continue
      tieu_de = (
          " ".join(df_raw.iloc[:8].fillna("").astype(str).values.flatten())
          .upper()
      )
      nguon_nhan_dien = f"{tieu_de} {f.name.upper()} {sheet_name.upper()}"
      loai_pl = xac_dinh_loai_phu_luc(nguon_nhan_dien)

      for _, row in df_raw.iterrows():
        ma_tim_thay = None
        col_ma_idx = 0
        for c_idx in range(min(4, len(row))):
          val_str = str(row[c_idx]).strip().split(".")[0]
          if val_str.isdigit() and len(val_str) == 5:
            ma_tim_thay = val_str
            col_ma_idx = c_idx
            break

        if ma_tim_thay:
          if ma_tim_thay not in du_lieu:
            ten_cs = (
                str(row[col_ma_idx + 1]).strip()
                if len(row) > col_ma_idx + 1
                else ""
            )
            du_lieu[ma_tim_thay] = {"ten_cskcb": ten_cs}

          # Nếu chưa nhận diện được loại phụ lục ở tiêu đề, mặc định coi là Phụ lục II (hoặc I) nếu có số liệu
          if loai_pl == "KHAC":
            loai_pl = "PL_II"

          offset = col_ma_idx
          if loai_pl in ["PL_I", "PL_II", "PL_IX", "PL_XII"]:
            cpbq = lam_sach_so(row[9 + offset]) if len(row) > 9 + offset else 0
            cl_tq = (
                lam_sach_so(row[13 + offset]) if len(row) > 13 + offset else 0
            )
            dong_text = " ".join(row.fillna("").astype(str).values).upper()
            cb_text = (
                "Tăng rất cao"
                if ("RẤT CAO" in dong_text or "RAT CAO" in dong_text)
                else ("Tăng cao" if "TĂNG CAO" in dong_text else "Tăng cao")
            )
            du_lieu[ma_tim_thay][loai_pl] = {
                "cpbq": format_tien(cpbq),
                "cl_tq": format_tien(cl_tq),
                "canh_bao": cb_text,
            }
          elif loai_pl == "PL_XVIII":
            du_lieu[ma_tim_thay]["PL_XVIII"] = True
          elif loai_pl == "PL_XX":
            ten_dv = (
                str(row[6 + offset]).strip()
                if len(row) > 6 + offset
                else "Chụp cắt lớp vi tính"
            )
            so_luot = (
                int(lam_sach_so(row[7 + offset]))
                if len(row) > 7 + offset
                else 0
            )
            tang = (
                int(lam_sach_so(row[9 + offset]))
                if len(row) > 9 + offset
                else 0
            )
            du_lieu[ma_tim_thay].setdefault("PL_XX", []).append({
                "ten_dv": ten_dv,
                "so_luot": format_tien(so_luot),
                "tang": format_tien(tang),
            })
  return du_lieu

def set_font(run, size=13, bold=False, italic=False):
  run.font.name = "Times New Roman"
  run.font.size = Pt(size)
  run.bold = bold
  run.italic = italic

def xoa_vien_bang(table):
  tblPr = table._tbl.tblPr
  borders = OxmlElement("w:tblBorders")
  for b in ["top", "left", "bottom", "right", "insideH", "insideV"]:
    edge = OxmlElement(f"w:{b}")
    edge.set(qn("w:val"), "none")
    borders.append(edge)
  tblPr.append(borders)

def cam_ngat_trang_bang(table):
  for row in table.rows:
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))

def tao_header(doc, so_vb=None, trich_yeu=None):
  table = doc.add_table(rows=1, cols=2)
  table.alignment = WD_TABLE_ALIGNMENT.CENTER
  if so_vb is not None:
    xoa_vien_bang(table)
  c_l, c_r = table.cell(0, 0), table.cell(0, 1)
  c_l.width, c_r.width = Cm(7.5), Cm(9.5)
  p_l = c_l.paragraphs[0]
  p_l.alignment = WD_ALIGN_PARAGRAPH.CENTER
  set_font(p_l.add_run("BẢO HIỂM XÃ HỘI TỈNH PHÚ THỌ\n"), size=11)
  set_font(
      p_l.add_run("BẢO HIỂM XÃ HỘI CƠ SỞ PHÙ NINH"), size=11, bold=True
  )
  if so_vb:
    set_font(p_l.add_run(f"\nSố: {so_vb}\n"), size=12)
    set_font(p_l.add_run(trich_yeu), size=11, italic=True)
  p_r = c_r.paragraphs[0]
  p_r.alignment = WD_ALIGN_PARAGRAPH.CENTER
  set_font(
      p_r.add_run("CỘNG HOÀ XÃ HỘI CHỦ NGHĨA VIỆT NAM\n"), size=11, bold=True
  )
  set_font(
      p_r.add_run("Độc lập - Tự do - Hạnh phúc\n"), size=12, bold=True
  )
  set_font(p_r.add_run(f"Phù Ninh, {ngay_vb}"), size=12, italic=True)

def doc_to_bytes(doc) -> bytes:
  buf = io.BytesIO()
  doc.save(buf)
  buf.seek(0)
  return buf.getvalue()

if uploaded_files:
  du_lieu_xem_truoc = doc_phu_luc_tu_upload(uploaded_files)
  if du_lieu_xem_truoc:
    st.success(
        "✅ Hệ thống đã đọc được dữ liệu của các mã CSKCB:"
        f" **{', '.join(du_lieu_xem_truoc.keys())}**"
    )
    with st.expander("👁 Xem chi tiết số liệu hệ thống vừa đọc từ Excel"):
      st.json(du_lieu_xem_truoc)
  else:
    st.error(
        "⚠️ Không tìm thấy mã CSKCB 5 chữ số nào (như 25358, 25008, 25356)"
        " trong các file Excel vừa tải lên!"
    )

if st.button("🚀 TẠO PHIẾU TRÌNH & CÔNG VĂN (TẢI VỀ FILE ZIP)", type="primary"):
  if not uploaded_files:
    st.warning("Vui lòng tải lên ít nhất 1 file Excel Phụ lục trước khi chạy!")
  else:
    du_lieu_pl = doc_phu_luc_tu_upload(uploaded_files)
    zip_buffer = io.BytesIO()

    with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
      for nhom_dv, group_df in df_td.groupby("Nhom_Don_Vi"):
        first_row = group_df.iloc[0]
        ten_kg = str(first_row["Ten_Kinh_Gui"])
        ten_pt = str(first_row["Ten_Phieu_Trinh"])
        cv_cu = str(first_row["CV_Thang_Truoc"])
        dg_cu = str(first_row["Danh_Gia_Thang_Truoc"])
        ds_ma = group_df["Ma_CSKCB"].astype(str).str.strip().tolist()

        # --- 1. PHIẾU TRÌNH ---
        doc_pt = docx.Document()
        for s in doc_pt.sections:
          s.top_margin, s.bottom_margin, s.left_margin, s.right_margin = (
              Cm(2.0),
              Cm(2.0),
              Cm(2.5),
              Cm(2.0),
          )
        tao_header(doc_pt)
        p_t = doc_pt.add_paragraph()
        p_t.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_t.paragraph_format.space_before = Pt(12)
        set_font(
            p_t.add_run("PHIẾU TRÌNH GIẢI QUYẾT CÔNG VIỆC\n"),
            size=14,
            bold=True,
        )
        set_font(
            p_t.add_run("Kính gửi: Phó Giám đốc BHXH cơ sở Phù Ninh"),
            size=13,
            bold=True,
        )

        p_vd = doc_pt.add_paragraph()
        p_vd.paragraph_format.first_line_indent = Cm(1.0)
        set_font(p_vd.add_run("Vấn đề trình: "), size=13, bold=True)
        set_font(
            p_vd.add_run(
                "Phê duyệt công văn gửi cơ sở khám chữa bệnh về việc đánh giá"
                f" sau cảnh báo tháng {thang_truoc} và cảnh báo chi KCB BHYT"
                f" tháng {thang_nay} đối với {ten_pt}."
            ),
            size=13,
        )

        tbl = doc_pt.add_table(rows=1, cols=2)
        tbl.style = "Table Grid"
        cam_ngat_trang_bang(tbl)
        c1, c2 = tbl.cell(0, 0), tbl.cell(0, 1)
        c1.width, c2.width = Cm(9.5), Cm(7.0)
        set_font(
            c1.paragraphs[0].add_run("1. Tóm tắt nội dung:\n"),
            size=13,
            bold=True,
        )
        p1_b = c1.add_paragraph()
        p1_b.paragraph_format.first_line_indent = Cm(0.8)
        p1_b.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        set_font(
            p1_b.add_run(
                f"Thực hiện Công văn số {cv_tinh} của Bảo hiểm xã hội tỉnh Phú"
                " Thọ về việc đánh giá sau cảnh báo tháng"
                f" {thang_truoc} và cảnh báo chi KCB BHYT tháng {thang_nay}. Bộ"
                f" phận chế độ BHYT dự thảo công văn gửi {ten_pt} về việc đánh"
                f" giá sau cảnh báo tháng {thang_truoc} và cảnh báo chi KCB"
                f" BHYT tháng {thang_nay}."
            ),
            size=13,
        )
        p1_c = c1.add_paragraph()
        p1_c.paragraph_format.first_line_indent = Cm(0.8)
        set_font(
            p1_c.add_run("Đề nghị ông Phó Giám đốc phê duyệt./."), size=13
        )

        p_cv = c1.add_paragraph()
        p_cv.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_font(
            p_cv.add_run(f"Chuyên viên\n\n\n\n{chuyen_vien}"),
            size=13,
            bold=True,
        )

        p2 = c2.paragraphs[0]
        p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_font(
            p2.add_run(
                "2. Ý kiến của Phó Giám đốc phụ trách chế độ BHYT.\nĐồng"
                f" ý\n\n\n\n{pho_gd}"
            ),
            size=13,
            bold=True,
        )
        zf.writestr(f"Phieu_Trinh_{nhom_dv}.docx", doc_to_bytes(doc_pt))

        # --- 2. CÔNG VĂN ---
        doc_cv = docx.Document()
        for s in doc_cv.sections:
          s.top_margin, s.bottom_margin, s.left_margin, s.right_margin = (
              Cm(1.8),
              Cm(1.8),
              Cm(2.5),
              Cm(2.0),
          )
        tao_header(
            doc_cv,
            so_vb="      /CV-BHXH",
            trich_yeu=(
                f"V/v đánh giá sau cảnh báo tháng {thang_truoc} và\ncảnh báo"
                f" chi KCB BHYT tháng {thang_nay}"
            ),
        )
        p_kg = doc_cv.add_paragraph()
        p_kg.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_kg.paragraph_format.space_before = Pt(8)
        set_font(p_kg.add_run(f"Kính gửi: {ten_kg}"), size=13)

        p_in = doc_cv.add_paragraph()
        p_in.paragraph_format.first_line_indent = Cm(1.0)
        p_in.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        set_font(
            p_in.add_run(
                f"Thực hiện Công văn số {cv_tt} của Trung tâm Kiểm soát thanh"
                " toán bảo hiểm xã hội, bảo hiểm y tế điện tử về việc thông báo"
                " các chi phí khám bệnh, chữa bệnh (KCB) bảo hiểm y tế (BHYT)"
                f" tăng cao tháng {thang_nay}, Bảo hiểm xã hội cơ sở Phù Ninh"
                " thông báo và đề nghị đơn vị phối hợp thực hiện các nội dung"
                " sau."
            ),
            size=13,
        )

        p_m1 = doc_cv.add_paragraph()
        p_m1.paragraph_format.first_line_indent = Cm(1.0)
        set_font(
            p_m1.add_run(
                f"1. Đánh giá kết quả sau cảnh báo tháng {thang_truoc}:"
            ),
            size=13,
            bold=True,
        )

        p_m1_1 = doc_cv.add_paragraph()
        p_m1_1.paragraph_format.first_line_indent = Cm(1.0)
        p_m1_1.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        set_font(
            p_m1_1.add_run(
                f"Tại Công văn số {cv_cu}, Bảo hiểm xã hội cơ sở Phù Ninh đã"
                " đề nghị đơn vị rà soát các chỉ số chi phí KCB BHYT."
            ),
            size=13,
        )

        for doan in dg_cu.split("\n"):
          if doan.strip():
            p_dg = doc_cv.add_paragraph()
            p_dg.paragraph_format.first_line_indent = Cm(1.0)
            p_dg.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            set_font(p_dg.add_run(doan.strip()), size=13)

        p_m2 = doc_cv.add_paragraph()
        p_m2.paragraph_format.first_line_indent = Cm(1.0)
        set_font(
            p_m2.add_run(f"2. Cảnh báo chi phí KCB BHYT tháng {thang_nay}:"),
            size=13,
            bold=True,
        )

        for ma in ds_ma:
          if ma not in du_lieu_pl:
            continue
          d = du_lieu_pl[ma]
          if len(ds_ma) > 1:
            p_sub = doc_cv.add_paragraph()
            p_sub.paragraph_format.first_line_indent = Cm(1.0)
            set_font(
                p_sub.add_run(f"Mã {ma} - {d['ten_cskcb']}:"),
                size=13,
                bold=True,
            )

          cau_van = []
          if "PL_I" in d:
            cau_van.append(
                f"Tháng {thang_nay}, chi phí bình quân khám ngoại trú"
                f" {d['PL_I']['cpbq']} đồng/lượt, mức"
                f" “{d['PL_I']['canh_bao']}” (Phụ lục I)."
            )
          if "PL_II" in d:
            cau_van.append(
                f"Lũy kế {so_thang_lk} tháng năm {nam_bc}, chi phí bình quân"
                f" khám ngoại trú {d['PL_II']['cpbq']} đồng/lượt, mức"
                f" “{d['PL_II']['canh_bao']}” (Phụ lục II)."
            )
          if "PL_XVIII" in d:
            cau_van.append(
                "Phụ lục XVIII ghi nhận mức tăng cao hoặc rất cao trong tháng"
                f" {thang_truoc} và tháng {thang_nay} đối với khám ngoại trú."
            )
          if "PL_IX" in d:
            cau_van.append(
                "Theo Phụ lục IX, chi phí xét nghiệm bình quân khi khám ngoại"
                f" trú trong {so_thang_lk} tháng đầu năm {nam_bc} là"
                f" {d['PL_IX']['cpbq']} đồng/lượt có phát sinh nhóm chi phí"
                " này, cao hơn nhóm tương ứng toàn quốc"
                f" {d['PL_IX']['cl_tq']} đồng/lượt."
            )
          if "PL_XII" in d:
            cau_van.append(
                "Theo Phụ lục XII, chi phí thuốc bình quân khi khám ngoại trú"
                f" trong {so_thang_lk} tháng đầu năm {nam_bc} là"
                f" {d['PL_XII']['cpbq']} đồng/lượt có phát sinh nhóm chi phí"
                " này, cao hơn nhóm tương ứng toàn quốc"
                f" {d['PL_XII']['cl_tq']} đồng/lượt."
            )
          if "PL_XX" in d:
            for dv in d["PL_XX"]:
              cau_van.append(
                  f"Trong {so_thang_lk} tháng đầu năm {nam_bc}, Phụ lục XX ghi"
                  f" nhận dịch vụ “{dv['ten_dv']}” được thực hiện"
                  f" {dv['so_luot']} lần, tăng {dv['tang']} lần thực hiện so"
                  " với cùng kỳ năm trước."
              )

          if cau_van:
            p_cb = doc_cv.add_paragraph()
            p_cb.paragraph_format.first_line_indent = Cm(1.0)
            p_cb.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            set_font(p_cb.add_run(" ".join(cau_van)), size=13)

          if "PL_XX" in d:
            p_dn = doc_cv.add_paragraph()
            p_dn.paragraph_format.first_line_indent = Cm(1.0)
            p_dn.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            set_font(
                p_dn.add_run(
                    "Đề nghị đối chiếu số người bệnh, số lần thực hiện trên"
                    " mỗi người và căn cứ chỉ định lại dịch vụ nêu trên."
                ),
                size=13,
            )

        p_m3 = doc_cv.add_paragraph()
        p_m3.paragraph_format.first_line_indent = Cm(1.0)
        set_font(
            p_m3.add_run("3. Nội dung đề nghị thực hiện:"), size=13, bold=True
        )

        p_m3_1 = doc_cv.add_paragraph()
        p_m3_1.paragraph_format.first_line_indent = Cm(1.0)
        p_m3_1.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        set_font(
            p_m3_1.add_run(
                "Đề nghị đơn vị rà soát các chỉ số tại phụ lục kèm theo, đối"
                " chiếu cơ cấu bệnh, số lượt và chi phí từng nhóm dịch vụ trên"
                " cùng phạm vi. Kết quả rà soát cần được lưu tại đơn vị để"
                " đánh giá trong kỳ tiếp theo."
            ),
            size=13,
        )

        p_m3_2 = doc_cv.add_paragraph()
        p_m3_2.paragraph_format.first_line_indent = Cm(1.0)
        p_m3_2.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p_m3_2.paragraph_format.keep_with_next = True
        set_font(
            p_m3_2.add_run(
                "Đơn vị phải gửi văn bản thuyết minh về Bảo hiểm xã hội cơ sở"
                f" Phù Ninh trước ngày {han_tm}. Đề nghị tập trung vào những"
                " chỉ số tăng cao, tăng rất cao và nội dung trọng tâm đã nêu,"
                " phân tích nguyên nhân khách quan, chủ quan, lượng hóa mức tác"
                " động, nêu giải pháp, thời điểm thực hiện và chỉ tiêu đánh"
                " giá. Nội dung đã giải trình đầy đủ không phải báo cáo"
                " lại./."
            ),
            size=13,
        )

        # Khóa chống ngắt trang tuyệt đối cho khối chữ ký
        tbl_s = doc_cv.add_table(rows=1, cols=2)
        xoa_vien_bang(tbl_s)
        cam_ngat_trang_bang(tbl_s)
        c_nn, c_ky = tbl_s.cell(0, 0), tbl_s.cell(0, 1)
        c_nn.width, c_ky.width = Cm(8.5), Cm(8.0)

        p_nn = c_nn.paragraphs[0]
        p_nn.paragraph_format.keep_together = True
        set_font(
            p_nn.add_run("Nơi nhận:\n"), size=11, bold=True, italic=True
        )
        set_font(
            p_nn.add_run(
                "- Như trên;\n- BHXH tỉnh (Phòng Chế độ BHYT);\n- Lưu: VT."
            ),
            size=10,
        )

        p_ky = c_ky.paragraphs[0]
        p_ky.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_ky.paragraph_format.keep_together = True
        set_font(
            p_ky.add_run(f"KT. GIÁM ĐỐC\nPHÓ GIÁM ĐỐC\n\n\n\n{pho_gd}"),
            size=12,
            bold=True,
        )
        zf.writestr(f"Cong_Van_{nhom_dv}.docx", doc_to_bytes(doc_cv))

    st.success(
        "Đã tạo xong toàn bộ Phiếu trình và Công văn! Bấm nút bên dưới để tải"
        " về:"
    )
    st.download_button(
        label="📥 Tải xuống toàn bộ hồ sơ (.ZIP)",
        data=zip_buffer.getvalue(),
        file_name=f"Ho_So_Canh_Bao_BHYT_{thang_nay.replace('/', '_')}.zip",
        mime="application/zip",
    )
