import os
import io
import csv
import json
import re
import time
from datetime import datetime
from concurrent.futures import ThreadPoolExecutor, as_completed

import streamlit as st
import openpyxl
from openpyxl.styles import Alignment, Font, Border, Side
from PIL import Image
from pypdf import PdfReader, PdfWriter
from google import genai
from google.genai import types

# ================= CẤU HÌNH TÀI KHOẢN & MODEL =================
MODEL_NAME = "gemini-3.5-flash-lite"
PAGES_PER_BATCH = 10   # Gộp 10 trang PDF / 1 lần gửi
MAX_WORKERS = 5        # Chạy song song 5 luồng cho nhanh

USERS = {
    "admin": "admin123",
    "nv1": "pass111",
    "nv2": "pass222",
}

LOG_FILE = "lich_su_su_dung.csv"
# ==============================================================

st.set_page_config(page_title="Tool Mục Lục Văn Bản", page_icon="📄", layout="centered")

# 1. KHÓA ĐĂNG NHẬP BẰNG TÀI KHOẢN
if "user" not in st.session_state:
    st.session_state.user = None

if not st.session_state.user:
    st.title("🔐 Đăng nhập hệ thống")
    u = st.text_input("Tài khoản")
    p = st.text_input("Mật khẩu", type="password")
    if st.button("Đăng nhập"):
        if USERS.get(u) == p:
            st.session_state.user = u
            st.rerun()
        else:
            st.error("Sai tài khoản hoặc mật khẩu!")
    st.stop()

col1, col2 = st.columns([4, 1])
with col1:
    st.title("📄 Tool Trích Xuất Mục Lục Văn Bản")
    st.caption(f"Đang đăng nhập: **{st.session_state.user}**")
with col2:
    if st.button("Đăng xuất"):
        st.session_state.user = None
        st.rerun()

def write_log(username: str, total_pages: int, filename: str):
    file_exists = os.path.isfile(LOG_FILE)
    with open(LOG_FILE, mode="a", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        if not file_exists:
            writer.writerow(["Thời gian", "Tài khoản", "Tên file", "Số trang/ảnh"])
        writer.writerow([datetime.now().strftime("%d/%m/%Y %H:%M:%S"), username, filename, total_pages])

PROMPT_BATCH = """
Tài liệu đính kèm gồm đúng {count} trang (đánh số thứ tự từ 1 đến {count}).
Hãy đọc TỪNG TRANG và trả về DUY NHẤT 1 mảng JSON (không giải thích thêm) gồm đúng {count} phần tử theo đúng thứ tự trang, mỗi phần tử có các key sau:
[
  {{
    "trang": 1,
    "so_ky_hieu": "Số, ký hiệu văn bản (bỏ chữ Số:, giữ nguyên khoảng trắng dấu gạch; không có để rỗng)",
    "ngay_thang_nam": "dd/mm/yyyy (chỉ có tháng/năm thì mm/yyyy; không có để rỗng)",
    "ten_loai_trich_yeu": "Tên loại và trích yếu nội dung văn bản (chuẩn hóa viết hoa tiếng Việt, đổi V/v thành 'về việc', không viết hoa toàn bộ)",
    "tac_gia": "Nếu là Đảng ủy phường 2 / Đảng ủy phường 02 thì CHỈ ghi đúng 2 chữ 'ĐU'. Còn lại các cơ quan/chi bộ/đơn vị khác thì viết rõ tên đầy đủ (không viết tắt)",
    "ban_chinh_goc": "Ghi 'Bản gốc', 'Bản chính', hoặc 'Dự thảo' nếu thấy rõ, không thì để trống",
    "ban_sao": "Ghi 'Bản sao' nếu có, không thì để trống",
    "do_mat": "Chỉ ghi khi có dấu Mật/Tối mật/Tuyệt mật, không có để trống",
    "ghi_chu": "Ghi chú thêm nếu có, không thì để trống"
  }}
]
"""

def parse_json_array(text: str, expected: int) -> list:
    match = re.search(r"\[.*\]", text, re.DOTALL)
    if match:
        try:
            arr = json.loads(match.group(0))
            if isinstance(arr, list):
                return arr
        except json.JSONDecodeError:
            pass
    return [{
        "so_ky_hieu": "", "ngay_thang_nam": "",
        "ten_loai_trich_yeu": f"[Lỗi định dạng JSON]: {text.strip()[:120]}",
        "tac_gia": "", "ban_chinh_goc": "", "ban_sao": "", "do_mat": "", "ghi_chu": ""
    } for _ in range(expected)]

def process_batch(client, batch_index, pdf_bytes, count, label):
    prompt = PROMPT_BATCH.format(count=count)
    for attempt in range(3):
        try:
            part = types.Part.from_bytes(data=pdf_bytes, mime_type="application/pdf")
            response = client.models.generate_content(
                model=MODEL_NAME,
                contents=[part, prompt],
            )
            items = parse_json_array(response.text, count)
            while len(items) < count:
                items.append({"ten_loai_trich_yeu": "[Thiếu dữ liệu trang này]"})
            return batch_index, items[:count], None
        except Exception as e:
            if "503" in str(e) and attempt < 2:
                time.sleep(4)
            else:
                err = [{"ten_loai_trich_yeu": f"[Lỗi đọc {label}]: {e}"} for _ in range(count)]
                return batch_index, err, str(e)

# 2. GIAO DIỆN SỬ DỤNG
api_key = st.text_input("Nhập Gemini API Key của bạn", type="password", help="Key chỉ dùng tạm trong phiên này, tắt tab là tự xóa.")
template_file = st.file_uploader("Bước 1: Tải lên file MẪU.xlsx", type=["xlsx"])
input_files = st.file_uploader(
    "Bước 2: Tải lên file PDF hoặc ảnh chụp văn bản",
    type=["pdf", "jpg", "jpeg", "png", "webp"],
    accept_multiple_files=True
)

if st.button("🚀 Bắt đầu trích xuất", type="primary"):
    if not api_key:
        st.warning("Vui lòng nhập Gemini API Key!")
        st.stop()
    if not template_file or not input_files:
        st.warning("Vui lòng tải đủ file MẪU.xlsx và ít nhất 1 file PDF/ảnh!")
        st.stop()

    t0 = time.time()
    client = genai.Client(api_key=api_key)

    batches = []
    img_files = []
    file_names = []

    for f in input_files:
        file_names.append(f.name)
        ext = os.path.splitext(f.name)[1].lower()
        if ext == ".pdf":
            reader = PdfReader(io.BytesIO(f.read()))
            total_p = len(reader.pages)
            for start in range(0, total_p, PAGES_PER_BATCH):
                writer = PdfWriter()
                end = min(start + PAGES_PER_BATCH, total_p)
                for p in range(start, end):
                    writer.add_page(reader.pages[p])
                buf = io.BytesIO()
                writer.write(buf)
                batches.append((len(batches), buf.getvalue(), end - start, f"{f.name} (Trang {start+1}-{end})"))
        else:
            img_files.append(f)

    total_tasks = len(batches) + len(img_files)
    progress_bar = st.progress(0, text="Đang gửi dữ liệu xử lý...")
    done_count = 0

    results = {}
    if batches:
        with ThreadPoolExecutor(max_workers=MAX_WORKERS) as executor:
            futures = {
                executor.submit(process_batch, client, idx, data, cnt, lbl): lbl
                for idx, data, cnt, lbl in batches
            }
            for future in as_completed(futures):
                lbl = futures[future]
                idx, items, err = future.result()
                results[idx] = items
                done_count += 1
                progress_bar.progress(done_count / total_tasks, text=f"Đã xong: {lbl}")

    all_rows = []
    for idx in sorted(results.keys()):
        all_rows.extend(results[idx])

    for img_f in img_files:
        try:
            img = Image.open(img_f)
            resp = client.models.generate_content(
                model=MODEL_NAME,
                contents=[img, PROMPT_BATCH.format(count=1)],
            )
            all_rows.extend(parse_json_array(resp.text, 1)[:1])
        except Exception as e:
            all_rows.append({"ten_loai_trich_yeu": f"[Lỗi đọc ảnh {img_f.name}]: {e}"})
        done_count += 1
        progress_bar.progress(done_count / total_tasks, text=f"Đã xong: {img_f.name}")

    # Ghi vào MẪU.xlsx
    wb = openpyxl.load_workbook(io.BytesIO(template_file.read()))
    ws = wb.active
    start_row = 6
    if ws.max_row >= start_row:
        ws.delete_rows(start_row, ws.max_row - start_row + 1)

    font_data = Font(name="Times New Roman", size=13)
    thin = Side(style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    align_left = Alignment(horizontal="left", vertical="center", wrap_text=True)

    for i, info in enumerate(all_rows):
        row_num = start_row + i

        # Chuẩn hóa riêng cột 5 (Tác giả): Đảng ủy Phường 2 -> ĐU
        tac_gia_raw = str(info.get("tac_gia", "")).strip()
        if re.search(r"đảng\s*ủy\s*phường\s*0?2\b", tac_gia_raw, re.IGNORECASE):
            tac_gia_final = "ĐU"
        else:
            tac_gia_final = tac_gia_raw

        row_values = [
            f"{i+1:02d}",
            info.get("so_ky_hieu", ""),
            info.get("ngay_thang_nam", ""),
            info.get("ten_loai_trich_yeu", ""),
            tac_gia_final,
            info.get("ban_chinh_goc", ""),
            info.get("ban_sao", ""),
            info.get("do_mat", ""),
            str(i + 1),
            info.get("ghi_chu", "")
        ]
        for col_idx, val in enumerate(row_values, start=1):
            cell = ws.cell(row=row_num, column=col_idx, value=val)
            cell.font = font_data
            cell.border = border
            cell.number_format = "@"
            # Chỉ cột 4 (Tên loại và trích yếu) căn trái, tất cả các cột còn lại căn giữa
            cell.alignment = align_left if col_idx == 4 else align_center

        # Tự tính chiều cao dòng rộng rãi để không bị cắt chữ
        lines_c2 = max(1, (len(str(row_values[1])) // 12 + 1))
        lines_c4 = max(1, (len(str(row_values[3])) // 36 + 1))
        lines_c5 = max(1, (len(str(row_values[4])) // 14 + 1))
        max_lines = max(lines_c2, lines_c4, lines_c5)
        ws.row_dimensions[row_num].height = max(28, max_lines * 20)

    out_buf = io.BytesIO()
    wb.save(out_buf)
    out_buf.seek(0)

    write_log(st.session_state.user, len(all_rows), ", ".join(file_names))

    elapsed = round(time.time() - t0, 1)
    st.success(f"Hoàn tất {len(all_rows)} trang/ảnh trong {elapsed} giây!")
    st.download_button(
        label="📥 Tải file Excel kết quả về máy",
        data=out_buf,
        file_name=f"Muc_luc_ket_qua_{datetime.now().strftime('%d%m_%H%M')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

# 3. CHỈ ADMIN MỚI THẤY LỊCH SỬ AI ĐÃ DÙNG
if st.session_state.user == "admin":
    st.divider()
    with st.expander("📊 Xem lịch sử sử dụng (chỉ Admin)"):
        if os.path.isfile(LOG_FILE):
            with open(LOG_FILE, "r", encoding="utf-8-sig") as f:
                st.text(f.read())
        else:
            st.info("Chưa có lượt sử dụng nào.")