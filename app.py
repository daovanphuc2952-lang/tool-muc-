import os
import io
import csv
import json
import re
import time
from datetime import datetime
from collections import Counter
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
    "ngay_thang_nam": "Ghi ngày/tháng/năm (nếu khuyết ngày hoặc khuyết tháng thì vẫn giữ nguyên phần có được, ví dụ: /02/2001 hoặc //2001 hoặc 05//2001; không có thì để rỗng)",
    "ten_loai_trich_yeu": "Tên loại và trích yếu nội dung văn bản (chuẩn hóa viết hoa tiếng Việt, đổi V/v thành 'về việc', không viết hoa toàn bộ)",
    "tac_gia": "Nếu là Đảng ủy phường 2 / Đảng ủy phường 02 thì CHỈ ghi đúng 2 chữ 'ĐU'. Còn lại các cơ quan/chi bộ/đơn vị khác thì viết rõ tên đầy đủ (không viết tắt)",
    "do_mat": "Chỉ ghi khi có dấu Mật/Tối mật/Tuyệt mật, không có để trống",
    "is_du_thao": false
  }}
]
Lưu ý quan trọng: Nếu ở góc dưới chỗ ký hiệu văn bản (hoặc trên tiêu đề) có chữ "Dự thảo" / "DỰ THẢO" thì đặt "is_du_thao": true, không có thì để false.
"""

def format_date_and_flags(raw_date: str):
    """Chuẩn hóa ngày: ngày 1-9 -> 2 số (01-09); tháng 1-3 -> 2 số (01-03); tháng 4-9 -> 1 số (4-9)."""
    raw = str(raw_date or "").strip()
    flags = []
    if not raw:
        return "", flags

    # Tách theo dấu /, -, .
    parts = [p.strip() for p in re.split(r"[/\-.]", raw)]
    d_str, m_str, y_str = "", "", ""

    if len(parts) == 3:
        d_str, m_str, y_str = parts
    elif len(parts) == 2:
        # Không rõ ngày, chỉ có tháng/năm
        m_str, y_str = parts
    else:
        return raw, flags

    # Xử lý ngày
    d_fmt = ""
    if not d_str or not d_str.isdigit():
        flags.append("Thiếu ngày")
    else:
        d_val = int(d_str)
        d_fmt = f"{d_val:02d}" if 1 <= d_val <= 9 else str(d_val)

    # Xử lý tháng
    m_fmt = ""
    if not m_str or not m_str.isdigit():
        flags.append("Thiếu tháng")
    else:
        m_val = int(m_str)
        if m_val in (1, 2, 3):
            m_fmt = f"{m_val:02d}"
        elif 4 <= m_val <= 9:
            m_fmt = str(m_val)
        else:
            m_fmt = str(m_val)

    # Ghép lại chuỗi ngày tháng năm
    if d_fmt and m_fmt and y_str:
        return f"{d_fmt}/{m_fmt}/{y_str}", flags
    elif not d_fmt and m_fmt and y_str:
        return f"{m_fmt}/{y_str}", flags
    elif d_fmt and not m_fmt and y_str:
        return f"{d_fmt}//{y_str}", flags
    elif not d_fmt and not m_fmt and y_str:
        return y_str, flags
    else:
        return raw, flags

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
        "tac_gia": "", "do_mat": "", "is_du_thao": False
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

    # Chuẩn hóa trước ngày tháng và đếm trùng (tên + ngày tháng + số ký hiệu)
    processed = []
    dup_keys = []
    for info in all_rows:
        skh = str(info.get("so_ky_hieu", "")).strip()
        ten = str(info.get("ten_loai_trich_yeu", "")).strip()
        ngay_fmt, date_flags = format_date_and_flags(info.get("ngay_thang_nam", ""))
        tac_gia_raw = str(info.get("tac_gia", "")).strip()
        tac_gia_final = "ĐU" if re.search(r"đảng\s*ủy\s*phường\s*0?2\b", tac_gia_raw, re.IGNORECASE) else tac_gia_raw
        do_mat = str(info.get("do_mat", "")).strip()
        is_du_thao = bool(info.get("is_du_thao", False))

        key = (re.sub(r"\s+", " ", ten).lower(), ngay_fmt, re.sub(r"\s+", "", skh).lower())
        if ten or skh or ngay_fmt:
            dup_keys.append(key)
        processed.append((skh, ngay_fmt, ten, tac_gia_final, do_mat, date_flags, is_du_thao, key))

    key_counts = Counter(dup_keys)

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

    for i, (skh, ngay_fmt, ten, tac_gia_final, do_mat, date_flags, is_du_thao, key) in enumerate(processed):
        row_num = start_row + i

        # Tổng hợp Ghi chú
        notes = []
        if key_counts.get(key, 0) > 1 and (ten or skh or ngay_fmt):
            notes.append("Trùng")
        notes.extend(date_flags)
        if is_du_thao:
            notes.append("Dự thảo")
        ghi_chu_final = "; ".join(notes)

        row_values = [
            f"{i+1:02d}",
            skh,
            ngay_fmt,
            ten,
            tac_gia_final,
            "",        # Bản chính/bản gốc -> để trống
            "",        # Bản sao -> để trống
            do_mat,    # Chỉ giữ Độ mật
            "",        # Trang số -> để trống
            ghi_chu_final
        ]
        for col_idx, val in enumerate(row_values, start=1):
            cell = ws.cell(row=row_num, column=col_idx, value=val)
            cell.font = font_data
            cell.border = border
            cell.number_format = "@"
            # Chỉ cột 4 (Tên loại và trích yếu) căn trái, tất cả các cột còn lại căn giữa
            cell.alignment = align_left if col_idx == 4 else align_center

        # Tự tính chiều cao dòng rộng rãi
        lines_c2 = max(1, (len(str(row_values[1])) // 12 + 1))
        lines_c4 = max(1, (len(str(row_values[3])) // 36 + 1))
        lines_c5 = max(1, (len(str(row_values[4])) // 14 + 1))
        lines_c10 = max(1, (len(str(row_values[9])) // 14 + 1))
        max_lines = max(lines_c2, lines_c4, lines_c5, lines_c10)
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