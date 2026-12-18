import base64
from concurrent.futures import ThreadPoolExecutor, as_completed
import io
import json
import math
import os
import random
import re
import time
import unicodedata
from copy import copy
from datetime import date, datetime
from difflib import SequenceMatcher

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import pandas as pd
import requests
import streamlit as st
from google import genai
from google.genai import types
from PIL import Image, ImageOps

# ==============================================================================
# CẤU HÌNH GIAO DIỆN TỐI ƯU ĐIỆN THOẠI (MOBILE-FIRST)
# ==============================================================================
st.set_page_config(
    page_title="Tool hóa đơn MTT - Trái cây",
    page_icon="🍎",
    layout="centered",
    initial_sidebar_state="collapsed",
)

st.markdown(
    """
    <style>
    .main { background-color: #f4f6f8; }
    .stButton>button {
        width: 100%;
        background-color: #2e7d32;
        color: white;
        font-weight: bold;
        border-radius: 10px;
        padding: 12px;
        border: none;
        font-size: 16px;
    }
    .stButton>button:hover { background-color: #1b5e20; color: white; }
    h1 { color: #1b5e20; text-align: center; font-size: 1.65rem !important; }
    .stDownloadButton>button {
        width: 100%;
        background-color: #0277bd;
        color: white;
        font-weight: bold;
        border-radius: 10px;
        padding: 12px;
        font-size: 16px;
    }
    .stDownloadButton>button:hover { background-color: #01579b; color: white; }
    </style>
    """,
    unsafe_allow_html=True,
)

st.markdown("<h1>🍎 Tool Lên Hóa Đơn MTT (Trái Cây)</h1>", unsafe_allow_html=True)
st.markdown(
    "<p style='text-align: center; color: #555; font-size: 0.95rem;'>"
    "Quét ảnh đơn hàng song song tốc độ cao & tự động lên đơn khách lẻ từ file tồn kho theo chuẩn MTT.</p>",
    unsafe_allow_html=True,
)

# ==============================================================================
# BẢO MẬT API KEY & CẤU HÌNH TỐC ĐỘ / MODEL
# ==============================================================================
try:
    API_KEY = st.secrets["GEMINI_API_KEY"]
except Exception:
    st.error("⚠️ Chưa cấu hình GEMINI_API_KEY trong mục Secrets của Streamlit Cloud!")
    st.stop()

FALLBACK_MODELS = [
    "gemini-3.8-flash",
    "gemini-3.7-flash",
    "gemini-3.6-flash",
    "gemini-3.5-flash-lite",
    "gemini-3.1-flash-lite",
    "gemini-2.5-flash-lite",
    "gemini-2.5-flash",
]

BATCH_SIZE = 4         # Chia đều 12 ảnh thành 3 lô x 4 ảnh để chạy song song nhanh nhất
MAX_WORKERS = 3        # Gửi tối đa 3 lô song song cùng lúc (tránh chạm giới hạn 429)
MAX_IMAGE_SIDE = 1400  # Nén cạnh lớn nhất về 1400px (đủ nét đọc chữ, giảm 5-8 lần dung lượng)
JPEG_QUALITY = 85

CUSTOMER_COLS = [
    "STT",
    "Mã khách hàng",
    "Tên khách hàng",
    "MST/CCCD chủ hộ",
    "MSĐVCQHVNS",
    "Căn cước công dân",
    "Địa chỉ",
    "Người nhận HĐ",
    "Email",
    "Số điện thoại",
    "Ngừng sử dụng",
]

DEFAULT_CUSTOMER_PATHS = [
    "Danh_sach_khach_hang.xlsx",
    "Danh_sach_khach_hang.xls",
    "Danh_sach_khach_hang (2).xls",
    "Danh_sach_khach_hang (2).xlsx",
]

DEFAULT_TEMPLATE_PATHS = [
    "Mau_hoa_don_ban_hang_MTT_2.xls",
    "Mau_hoa_don_ban_hang_MTT_2.xlsx",
    "Mau_hoa_don_ban_hang_MTT.xlsx",
    "Mau_hoa_don_ban_hang_MTT.xls",
]

MTT_HEADERS = [
    "Số thứ tự hóa đơn (*)",
    "Ngày hóa đơn",
    "Tên đơn vị mua hàng",
    "Mã số thuế",
    "Địa chỉ",
    "Người mua hàng",
    "Email",
    "Số điện thoại",
    "Căn cước công dân",
    "Hình thức thanh toán (*)",
    "Tên hàng hóa/dịch vụ (*)",
    "ĐVT",
    "Số lượng",
    "Đơn giá",
    "Thành tiền",
]

MTT_COL_WIDTHS = [
    23.15, 20.71, 30.70, 20.86, 30.01,
    20.86, 30.70, 18.58, 21.43, 24.86,
    25.71, 15.71, 15.71, 25.71, 25.71,
]

ABBREV_MAP = {
    "vp": "van phong",
    "ubnd": "uy ban nhan dan",
    "hdnd": "hdnd",
    "dbqh": "dbqh",
    "th": "tieu hoc",
    "cd": "cao dang",
    "cty": "cong ty",
    "ct": "cong ty",
    "ks": "khach san",
    "tt": "trung tam",
    "bt": "bao tang",
}


# ==============================================================================
# TẠO FILE MẪU MTT TÍCH HỢP SẴN
# ==============================================================================
def create_builtin_mtt_template() -> bytes:
    """Tạo file mẫu hóa đơn bán hàng MTT chuẩn 15 cột (sheet 'Hóa đơn bán hàng', dòng 1-8)."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Hóa đơn bán hàng"

    font_title = Font(name="Times New Roman", size=14, bold=True)
    font_guide_bold = Font(name="Times New Roman", size=11, bold=True, italic=True)
    font_guide = Font(name="Times New Roman", size=11, italic=True)
    font_header = Font(name="Times New Roman", size=12, bold=True)
    font_data = Font(name="Times New Roman", size=12)

    header_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    thin_side = Side(style="thin", color="BFBFBF")
    thin_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    ws["A1"] = "File mẫu danh sách hóa đơn để nhập vào phần mềm "
    ws["A1"].font = font_title
    ws["A2"] = "Hướng dẫn:"
    ws["A2"].font = font_guide_bold
    ws["A3"] = "- Điền dữ liệu hóa đơn cần lập trên phần mềm vào các cột tương ứng trên file này"
    ws["A4"] = "- Các cột có dấu (*) là những cột bắt buộc"
    ws["A5"] = "- Nếu muốn nhập thêm thông tin khác, người dùng có thể tự thêm cột trên file này (VD: Mã khách hàng, Mã hàng, Tỷ lệ chiết khấu)"
    ws["A6"] = "- Các dòng dữ liệu phía dưới chỉ là ví dụ minh họa"
    for r in range(3, 7):
        ws.cell(row=r, column=1).font = font_guide

    ws.row_dimensions[8].height = 25
    for col_idx, (title, width) in enumerate(zip(MTT_HEADERS, MTT_COL_WIDTHS), start=1):
        col_letter = openpyxl.utils.get_column_letter(col_idx)
        ws.column_dimensions[col_letter].width = width

        c8 = ws.cell(row=8, column=col_idx, value=title)
        c8.font = font_header
        c8.fill = header_fill
        c8.border = thin_border
        c8.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        c9 = ws.cell(row=9, column=col_idx, value=None)
        c9.font = font_data
        c9.border = thin_border
        if col_idx in (13, 14, 15):
            c9.alignment = Alignment(horizontal="right", vertical="center")
        elif col_idx in (1, 2, 12):
            c9.alignment = Alignment(horizontal="center", vertical="center")
        else:
            c9.alignment = Alignment(horizontal="left", vertical="center")

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ==============================================================================
# NÉN ẢNH & QUÉT AI SONG SONG THEO LÔ (TAB 1)
# ==============================================================================
def compress_image_to_jpeg_bytes(file_bytes: bytes) -> bytes:
    """Tự xoay đúng chiều ảnh chụp điện thoại, thu nhỏ tối đa 1400px và nén JPEG."""
    with Image.open(io.BytesIO(file_bytes)) as img:
        img = ImageOps.exif_transpose(img)
        if img.mode != "RGB":
            img = img.convert("RGB")
        img.thumbnail((MAX_IMAGE_SIDE, MAX_IMAGE_SIDE), Image.Resampling.LANCZOS)
        out = io.BytesIO()
        img.save(out, format="JPEG", quality=JPEG_QUALITY, optimize=True)
        return out.getvalue()


def parse_json_array(raw_text: str):
    text = (raw_text or "").strip()
    if text.startswith("```json"):
        text = text[7:]
    elif text.startswith("```"):
        text = text[3:]
    if text.endswith("```"):
        text = text[:-3]
    text = text.strip()
    data = json.loads(text)
    return data if isinstance(data, list) else []


def process_batch_worker(chunk_idx: int, chunk_payload: list, api_key: str):
    """Chạy trong luồng song song: gửi 1 lô ảnh nén lên Gemini với fallback tự động."""
    client = genai.Client(api_key=api_key)
    file_names = [name for name, _ in chunk_payload]
    image_parts = [
        types.Part.from_bytes(data=jpg_bytes, mime_type="image/jpeg")
        for _, jpg_bytes in chunk_payload
    ]

    prompt = f"""
Bạn là trợ lý kế toán hộ kinh doanh trái cây. Dưới đây là {len(file_names)} ảnh đơn hàng theo đúng thứ tự: {file_names}.
Đọc từng ảnh, tự sửa lỗi chính tả tiếng Việt do ảnh mờ/viết tay, trích xuất mọi dòng mặt hàng của TỪNG ảnh.
Bỏ qua các dòng tổng cộng (Total / Tổng cộng).

Trả về duy nhất mảng JSON hợp lệ (không giải thích, không markdown). Mỗi phần tử gồm đúng 5 trường:
- ten_anh: Tên file ảnh chính xác chứa mặt hàng đó
- ten_hang: Tên mặt hàng tiếng Việt chuẩn xác
- don_vi_tinh: Đơn vị tính trong ảnh (nếu không ghi để "")
- so_luong: Số lượng dạng số
- don_gia: Đơn giá dạng số

Ví dụ:
[{{"ten_anh": "{file_names[0]}", "ten_hang": "Táo đỏ", "don_vi_tinh": "Kg", "so_luong": 2.5, "don_gia": 45000}}]
"""

    contents = image_parts + [prompt]
    config = types.GenerateContentConfig(
        temperature=0.1,
        response_mime_type="application/json",
    )

    last_err = None
    for model_name in FALLBACK_MODELS:
        for attempt in range(2):
            try:
                response = client.models.generate_content(
                    model=model_name,
                    contents=contents,
                    config=config,
                )
                items = parse_json_array(response.text)
                return chunk_idx, items, model_name
            except Exception as e:
                last_err = e
                err_str = str(e)
                is_overload = any(
                    k in err_str
                    for k in ("503", "UNAVAILABLE", "429", "RESOURCE_EXHAUSTED")
                )
                is_not_found = "404" in err_str or "NOT_FOUND" in err_str

                if is_not_found:
                    break
                if is_overload:
                    if attempt == 0:
                        time.sleep(2)
                        continue
                    break
                raise e

    raise last_err


# ==============================================================================
# HÀM TIỆN ÍCH CHUẨN HÓA, ĐỊNH DẠNG SỐ VIỆT NAM & GỢI Ý KHÁCH HÀNG
# ==============================================================================
def fmt_vn(val, decimals=0) -> str:
    """Định dạng số hiển thị kiểu Việt Nam: dấu chấm (.) hàng nghìn, dấu phẩy (,) thập phân."""
    try:
        num = float(val)
        if decimals == 0:
            return f"{num:,.0f}".replace(",", ".")
        s = f"{num:,.{decimals}f}".replace(",", "_").replace(".", ",").replace("_", ".")
        if "," in s:
            s = s.rstrip("0").rstrip(",")
        return s
    except Exception:
        return str(val)


def strip_accents(text: str) -> str:
    if not text:
        return ""
    text = str(text).replace("đ", "d").replace("Đ", "D")
    nfkd = unicodedata.normalize("NFKD", text)
    return "".join(c for c in nfkd if not unicodedata.combining(c))


def clean_str(val) -> str:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    s = unicodedata.normalize("NFC", str(val)).strip()
    return "" if s.lower() == "nan" else s


def to_number(val, default=0.0):
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return default
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip()
    if not s:
        return default
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        parts = s.split(",")
        if len(parts) == 2 and len(parts[1]) <= 2:
            s = s.replace(",", ".")
        else:
            s = s.replace(",", "")
    elif s.count(".") > 1:
        s = s.replace(".", "")
    elif "." in s:
        parts = s.split(".")
        if len(parts) == 2 and len(parts[1]) == 3 and len(parts[0]) >= 1:
            s = s.replace(".", "")
    try:
        return float(s)
    except Exception:
        return default


def clean_excel_num(val):
    num = to_number(val, 0.0)
    if abs(num - round(num)) < 1e-9:
        return int(round(num))
    return round(num, 4)


def process_item_name(name: str) -> str:
    if not name:
        return ""
    name = str(name)
    name = re.sub(r"(?i)\btotal\b", "", name).strip()
    name = re.sub(r"\s*/\s*[a-zA-Z].*$", "", name).strip()
    name = re.sub(r"\s+", " ", name)
    words = name.split()
    return " ".join(w.lower().capitalize() for w in words)


def process_unit(name: str, unit: str, don_gia) -> str:
    unit_clean = clean_str(unit)
    name_lower = clean_str(name).lower()
    price = to_number(don_gia, 0.0)

    if "chuối" in name_lower and 0 < price < 8000:
        return "Trái"
    if not unit_clean:
        return "Kg"
    return unit_clean.lower().capitalize()


def clean_filename_for_match(filename: str) -> str:
    base = re.sub(r"\.[^.]+$", "", filename or "")
    base = re.sub(r"^[\d\s._\-/]+", "", base)
    base = re.sub(r"[\s._\-]+\d+$", "", base)
    base = strip_accents(base).lower()
    base = re.sub(r"[^a-z0-9\s]", " ", base)
    return re.sub(r"\s+", " ", base).strip()


def expand_tokens(cleaned: str):
    tokens = []
    for tok in cleaned.split():
        if tok in ABBREV_MAP:
            tokens.extend(ABBREV_MAP[tok].split())
        else:
            tokens.append(tok)
    return tokens


def suggest_customer_code(filename: str, df_kh: pd.DataFrame) -> str:
    cleaned = clean_filename_for_match(filename)
    if not cleaned or df_kh.empty:
        return ""

    compact = cleaned.replace(" ", "")
    expanded_tokens = set(expand_tokens(cleaned))
    best_code = ""
    best_score = 0.0

    for _, row in df_kh.iterrows():
        ma_raw = clean_str(row.get("Mã khách hàng", ""))
        ma = strip_accents(ma_raw).lower()
        ma_compact = re.sub(r"[^a-z0-9]", "", ma)
        ten = strip_accents(clean_str(row.get("Tên khách hàng", ""))).lower()
        ten_clean = re.sub(r"[^a-z0-9\s]", " ", ten)
        ten_tokens = set(ten_clean.split())

        score = 0.0
        if ma_compact:
            if compact == ma_compact:
                score = max(score, 1.0)
            elif len(compact) >= 3 and (compact in ma_compact or ma_compact in compact):
                ratio = min(len(compact), len(ma_compact)) / max(len(compact), len(ma_compact))
                score = max(score, 0.85 + 0.14 * ratio)

        if expanded_tokens and ten_tokens:
            matched = sum(1 for t in expanded_tokens if t in ten_tokens)
            overlap = matched / len(expanded_tokens)
            if overlap > 0:
                score = max(score, 0.65 * overlap + (0.25 if overlap == 1.0 else 0.0))

        if ma_compact:
            score = max(score, SequenceMatcher(None, compact, ma_compact).ratio() * 0.8)
        if ten_clean:
            score = max(score, SequenceMatcher(None, cleaned, ten_clean).ratio() * 0.75)

        if score > best_score:
            best_score = score
            best_code = ma_raw

    return best_code if best_score >= 0.5 else ""


# ==============================================================================
# TỰ ĐỘNG DÒ & ĐỌC FILE TRONG KHO GITHUB
# ==============================================================================
def find_existing_file(candidates, keyword=None):
    for p in candidates:
        if os.path.exists(p):
            return p
    if keyword:
        try:
            for fname in sorted(os.listdir(".")):
                low = strip_accents(fname).lower()
                if (low.endswith(".xlsx") or low.endswith(".xls")) and keyword in low:
                    return fname
        except Exception:
            pass
    return None


def load_customers_from_bytes(raw_bytes: bytes) -> pd.DataFrame:
    xls = pd.ExcelFile(io.BytesIO(raw_bytes))
    sheet = "Danh sách khách hàng" if "Danh sách khách hàng" in xls.sheet_names else xls.sheet_names[0]
    df = pd.read_excel(io.BytesIO(raw_bytes), sheet_name=sheet, header=3, dtype=str)
    for col in CUSTOMER_COLS:
        if col not in df.columns:
            df[col] = ""
    df = df[CUSTOMER_COLS].copy()
    for col in CUSTOMER_COLS:
        df[col] = df[col].apply(clean_str)
    df = df[df["Tên khách hàng"] != ""]
    df = df[df["Ngừng sử dụng"].str.lower().isin(["", "false", "0", "không"])]
    return df.reset_index(drop=True)


def export_customers_to_xlsx_bytes(df_kh: pd.DataFrame) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Danh sách khách hàng"
    ws.cell(row=2, column=1, value="DANH SÁCH KHÁCH HÀNG")
    for c_idx, col_name in enumerate(CUSTOMER_COLS, start=1):
        ws.cell(row=4, column=c_idx, value=col_name)
    for r_idx, (_, row) in enumerate(df_kh.iterrows(), start=5):
        for c_idx, col_name in enumerate(CUSTOMER_COLS, start=1):
            val = str(r_idx - 4) if col_name == "STT" else clean_str(row.get(col_name, ""))
            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            cell.number_format = "@"
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def save_customers_to_github(xlsx_bytes: bytes, target_path: str = "Danh_sach_khach_hang.xlsx"):
    token = st.secrets.get("GITHUB_TOKEN", "")
    repo = st.secrets.get("GITHUB_REPO", "")
    branch = st.secrets.get("GITHUB_BRANCH", "main")
    if not token or not repo:
        return False, "Chưa cấu hình GITHUB_TOKEN/GITHUB_REPO trong Secrets."

    url = f"https://api.github.com/repos/{repo}/contents/{target_path}"
    headers = {
        "Authorization": f"token {token}",
        "Accept": "application/vnd.github.v3+json",
    }
    sha = None
    get_res = requests.get(url, headers=headers, params={"ref": branch}, timeout=15)
    if get_res.status_code == 200:
        sha = get_res.json().get("sha")

    payload = {
        "message": f"Cap nhat danh sach khach hang ({datetime.now().strftime('%d/%m/%Y %H:%M')})",
        "content": base64.b64encode(xlsx_bytes).decode("utf-8"),
        "branch": branch,
    }
    if sha:
        payload["sha"] = sha

    put_res = requests.put(url, headers=headers, json=payload, timeout=20)
    if put_res.status_code in (200, 201):
        return True, "Đã tự động lưu vĩnh viễn danh sách khách hàng lên GitHub!"
    return False, f"Không thể lưu lên GitHub (mã {put_res.status_code})."


def copy_row_style(ws, src_row: int, dst_row: int, max_col: int = 15):
    for col in range(1, max_col + 1):
        src_cell = ws.cell(row=src_row, column=col)
        dst_cell = ws.cell(row=dst_row, column=col)
        if src_cell.has_style:
            dst_cell.font = copy(src_cell.font)
            dst_cell.fill = copy(src_cell.fill)
            dst_cell.border = copy(src_cell.border)
            dst_cell.alignment = copy(src_cell.alignment)
            dst_cell.number_format = src_cell.number_format


# ==============================================================================
# ĐỔ DỮ LIỆU VÀO MẪU MTT (DÙNG CHUNG CHO CẢ TAB 1 & TAB 2)
# ==============================================================================
def build_mtt_excel(
    template_bytes: bytes,
    items_df: pd.DataFrame,
    image_customer_map: dict,
    df_kh: pd.DataFrame,
    invoice_date_str: str,
    payment_method: str,
    group_by_customer: bool = True,
    repeat_buyer_info: bool = True,
):
    """Xuất file Excel chuẩn mẫu MTT cho Tab 1."""
    wb = openpyxl.load_workbook(io.BytesIO(template_bytes))
    sheet_name = "Hóa đơn bán hàng" if "Hóa đơn bán hàng" in wb.sheetnames else wb.sheetnames[0]
    ws = wb[sheet_name]

    ws.data_validations.dataValidation.clear()
    wb.defined_names.clear()

    for col_idx, header_text in enumerate(MTT_HEADERS, start=1):
        ws.cell(row=8, column=col_idx, value=header_text)

    if ws.max_row > 9:
        ws.delete_rows(10, ws.max_row - 9)
    for c in range(1, 16):
        cell = ws.cell(row=9, column=c)
        cell.value = None
        cell.hyperlink = None

    kh_lookup = {}
    for _, r_kh in df_kh.iterrows():
        code = clean_str(r_kh.get("Mã khách hàng", ""))
        if code:
            kh_lookup[code] = r_kh.to_dict()

    working_df = items_df.copy()
    working_df["ten_hang_clean"] = working_df["Tên hàng"].apply(clean_str)
    working_df = working_df[working_df["ten_hang_clean"] != ""].reset_index(drop=True)
    working_df["_ma_kh"] = working_df["Tên ảnh"].apply(
        lambda img: clean_str(image_customer_map.get(clean_str(img), ""))
    )

    invoice_groups = []
    if group_by_customer:
        seen_keys = []
        grouped_rows = {}
        for _, row in working_df.iterrows():
            ma_kh = row["_ma_kh"]
            key = f"KH::{ma_kh}" if ma_kh else f"IMG::{clean_str(row['Tên ảnh'])}"
            if key not in grouped_rows:
                seen_keys.append(key)
                grouped_rows[key] = []
            grouped_rows[key].append(row)
        for key in seen_keys:
            rows_list = grouped_rows[key]
            invoice_groups.append((rows_list[0]["_ma_kh"], rows_list))
    else:
        seen_imgs = []
        grouped_rows = {}
        for _, row in working_df.iterrows():
            img = clean_str(row["Tên ảnh"])
            if img not in grouped_rows:
                seen_imgs.append(img)
                grouped_rows[img] = []
            grouped_rows[img].append(row)
        for img in seen_imgs:
            rows_list = grouped_rows[img]
            invoice_groups.append((rows_list[0]["_ma_kh"], rows_list))

    preview_rows = []
    current_row = 9
    for inv_idx, (ma_kh, rows_list) in enumerate(invoice_groups, start=1):
        kh_info = kh_lookup.get(ma_kh, {})
        ten_dv = clean_str(kh_info.get("Tên khách hàng", ""))
        mst = clean_str(kh_info.get("MST/CCCD chủ hộ", ""))
        dia_chi = clean_str(kh_info.get("Địa chỉ", ""))
        nguoi_mua = clean_str(kh_info.get("Người nhận HĐ", ""))
        email = clean_str(kh_info.get("Email", ""))
        sdt = clean_str(kh_info.get("Số điện thoại", ""))
        cccd = clean_str(kh_info.get("Căn cước công dân", ""))

        for item_pos, item in enumerate(rows_list):
            if current_row > 9:
                copy_row_style(ws, 9, current_row, max_col=15)

            fill_buyer = repeat_buyer_info or (item_pos == 0)

            c_stt = ws.cell(row=current_row, column=1, value=str(inv_idx))
            c_stt.number_format = "@"

            b_val = invoice_date_str if fill_buyer else ""
            c_val = ten_dv if fill_buyer else ""
            d_val = mst if fill_buyer else ""
            e_val = dia_chi if fill_buyer else ""
            f_val = nguoi_mua if fill_buyer else ""
            g_val = email if fill_buyer else ""
            h_val = sdt if fill_buyer else ""
            i_val = cccd if fill_buyer else ""
            j_val = payment_method if fill_buyer else ""

            for col_i, val_str in (
                (2, b_val), (3, c_val), (4, d_val), (5, e_val),
                (6, f_val), (7, g_val), (8, h_val), (9, i_val), (10, j_val),
            ):
                cell = ws.cell(row=current_row, column=col_i, value=val_str if val_str else None)
                cell.hyperlink = None
                cell.number_format = "@"

            ten_hang = clean_str(item["Tên hàng"])
            ws.cell(row=current_row, column=11, value=ten_hang).number_format = "@"

            dvt = clean_str(item["ĐVT"])
            ws.cell(row=current_row, column=12, value=dvt).number_format = "@"

            sl_val = clean_excel_num(item["Số lượng"])
            ws.cell(row=current_row, column=13, value=sl_val).number_format = "General"

            dg_val = clean_excel_num(item["Đơn giá"])
            ws.cell(row=current_row, column=14, value=dg_val).number_format = "#,##0"

            tt_val = int(round(to_number(sl_val, 0.0) * to_number(dg_val, 0.0)))
            ws.cell(row=current_row, column=15, value=tt_val).number_format = "#,##0"

            preview_rows.append(
                {
                    "STT HĐ": str(inv_idx),
                    "Ngày HĐ": b_val,
                    "Tên đơn vị mua hàng (Cột C)": c_val,
                    "MST": d_val,
                    "Địa chỉ": e_val,
                    "HTTT": j_val,
                    "Tên hàng hóa": ten_hang,
                    "ĐVT": dvt,
                    "Số lượng": sl_val,
                    "Đơn giá": dg_val,
                    "Thành tiền (Cột O)": tt_val,
                }
            )
            current_row += 1

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue(), pd.DataFrame(preview_rows)


def build_retail_mtt_excel(
    template_bytes: bytes,
    retail_df: pd.DataFrame,
    invoice_date_str: str,
    payment_method: str,
    buyer_org: str = "Khách lẻ không lấy hóa đơn",
    buyer_person: str = "",
    repeat_buyer_info: bool = True,
):
    """Xuất file Excel chuẩn mẫu MTT 15 cột cho Tab 2 (Khách lẻ từ Tồn kho)."""
    wb = openpyxl.load_workbook(io.BytesIO(template_bytes))
    sheet_name = "Hóa đơn bán hàng" if "Hóa đơn bán hàng" in wb.sheetnames else wb.sheetnames[0]
    ws = wb[sheet_name]

    ws.data_validations.dataValidation.clear()
    wb.defined_names.clear()

    for col_idx, header_text in enumerate(MTT_HEADERS, start=1):
        ws.cell(row=8, column=col_idx, value=header_text)

    if ws.max_row > 9:
        ws.delete_rows(10, ws.max_row - 9)
    for c in range(1, 16):
        cell = ws.cell(row=9, column=c)
        cell.value = None
        cell.hyperlink = None

    working = retail_df.copy()
    working["Tên hàng"] = working["Tên hàng"].apply(clean_str)
    working["Số lượng"] = working["Số lượng"].apply(lambda x: to_number(x, 0.0))
    working["Đơn giá"] = working["Đơn giá"].apply(lambda x: to_number(x, 0.0))
    working = working[(working["Tên hàng"] != "") & (working["Số lượng"] > 0)].reset_index(drop=True)

    working["_inv_key"] = working["Số HĐ"].apply(lambda x: str(int(to_number(x, 1))))
    inv_order = list(dict.fromkeys(working["_inv_key"].tolist()))

    preview_rows = []
    current_row = 9
    for seq_idx, inv_key in enumerate(inv_order, start=1):
        sub_df = working[working["_inv_key"] == inv_key]
        for item_pos, (_, item) in enumerate(sub_df.iterrows()):
            if current_row > 9:
                copy_row_style(ws, 9, current_row, max_col=15)

            fill_buyer = repeat_buyer_info or (item_pos == 0)

            ws.cell(row=current_row, column=1, value=str(seq_idx)).number_format = "@"

            b_val = invoice_date_str if fill_buyer else ""
            c_val = clean_str(buyer_org) if fill_buyer else ""
            f_val = clean_str(buyer_person) if fill_buyer else ""
            j_val = payment_method if fill_buyer else ""

            for col_i, val_str in (
                (2, b_val), (3, c_val), (4, ""), (5, ""),
                (6, f_val), (7, ""), (8, ""), (9, ""), (10, j_val),
            ):
                cell = ws.cell(row=current_row, column=col_i, value=val_str if val_str else None)
                cell.hyperlink = None
                cell.number_format = "@"

            ten_hang = clean_str(item["Tên hàng"])
            ws.cell(row=current_row, column=11, value=ten_hang).number_format = "@"

            dvt = clean_str(item["ĐVT"])
            ws.cell(row=current_row, column=12, value=dvt).number_format = "@"

            sl_val = clean_excel_num(item["Số lượng"])
            ws.cell(row=current_row, column=13, value=sl_val).number_format = "General"

            dg_val = clean_excel_num(item["Đơn giá"])
            ws.cell(row=current_row, column=14, value=dg_val).number_format = "#,##0"

            tt_val = int(round(to_number(sl_val, 0.0) * to_number(dg_val, 0.0)))
            ws.cell(row=current_row, column=15, value=tt_val).number_format = "#,##0"

            preview_rows.append(
                {
                    "STT HĐ": str(seq_idx),
                    "Ngày HĐ": b_val,
                    "Tên đơn vị mua hàng (Cột C)": c_val,
                    "Người mua (Cột F)": f_val,
                    "HTTT": j_val,
                    "Tên hàng hóa": ten_hang,
                    "ĐVT": dvt,
                    "Số lượng": sl_val,
                    "Đơn giá": dg_val,
                    "Thành tiền (Cột O)": tt_val,
                }
            )
            current_row += 1

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue(), pd.DataFrame(preview_rows)


# ==============================================================================
# XỬ LÝ FILE TỒN KHO & THUẬT TOÁN PHỐI ĐƠN KHÁCH LẺ (TAB 2)
# ==============================================================================
def parse_inventory_bytes(raw_bytes: bytes) -> pd.DataFrame:
    """Đọc file Tổng hợp tồn kho (chuẩn MISA ASP 2 dòng tiêu đề), lọc các mặt hàng tồn > 0."""
    xls = pd.ExcelFile(io.BytesIO(raw_bytes))
    sheet = xls.sheet_names[0]
    for s in xls.sheet_names:
        if "tồn" in s.lower() or "ton" in strip_accents(s).lower():
            sheet = s
            break

    df_raw = pd.read_excel(io.BytesIO(raw_bytes), sheet_name=sheet, header=None)

    hdr_row = None
    for idx in range(min(25, len(df_raw))):
        vals = [clean_str(v).lower() for v in df_raw.iloc[idx].tolist()]
        if any("tên hàng" in v for v in vals):
            hdr_row = idx
            break
    if hdr_row is None:
        raise ValueError("Không tìm thấy dòng tiêu đề chứa 'Tên hàng' trong file tồn kho.")

    top_row = df_raw.iloc[hdr_row].ffill().apply(lambda v: clean_str(v).lower()).tolist()
    has_sub_row = (hdr_row + 1 < len(df_raw)) and any(
        "số lượng" in clean_str(v).lower() for v in df_raw.iloc[hdr_row + 1].tolist()
    )
    sub_row = (
        df_raw.iloc[hdr_row + 1].apply(lambda v: clean_str(v).lower()).tolist()
        if has_sub_row
        else [""] * len(top_row)
    )
    data_start = hdr_row + (2 if has_sub_row else 1)

    def find_col(top_kw=None, sub_kw=None, exact_top=None):
        for c in range(len(top_row)):
            t, s = top_row[c], sub_row[c]
            if exact_top and exact_top in t:
                return c
            if top_kw and sub_kw and (top_kw in t) and (sub_kw in s):
                return c
        return None

    col_ma = find_col(exact_top="mã hàng")
    col_ten = find_col(exact_top="tên hàng")
    col_dvt = find_col(exact_top="đvt") or find_col(exact_top="đơn vị")
    col_sl_dk = find_col("đầu kỳ", "số lượng")
    col_gt_dk = find_col("đầu kỳ", "giá trị")
    col_dg_dk = find_col("đầu kỳ", "đơn giá")
    col_sl_nhap = find_col("nhập", "số lượng")
    col_gt_nhap = find_col("nhập", "giá trị")
    col_dg_nhap = find_col("nhập", "đơn giá")
    col_dg_xuat = find_col("xuất", "đơn giá")
    col_sl_ton = find_col("cuối kỳ", "số lượng") or find_col(exact_top="tồn")
    col_dg_ton = find_col("cuối kỳ", "đơn giá")

    if col_ten is None or col_sl_ton is None:
        raise ValueError("Không nhận diện được cột 'Tên hàng' hoặc 'Cuối kỳ - Số lượng'.")

    records = []
    for _, row in df_raw.iloc[data_start:].iterrows():
        first_cell = clean_str(row.iloc[0]).lower()
        ten = clean_str(row.iloc[col_ten])
        if not ten or "tổng cộng" in first_cell or "tổng cộng" in ten.lower():
            continue

        sl_ton = to_number(row.iloc[col_sl_ton], 0.0)
        if sl_ton <= 0:
            continue

        ma = clean_str(row.iloc[col_ma]) if col_ma is not None else ten
        dvt = clean_str(row.iloc[col_dvt]) if col_dvt is not None else "Kg"
        if not dvt:
            dvt = "Kg"
        elif dvt.lower() == "kg":
            dvt = "Kg"

        def get_num(c_idx):
            return to_number(row.iloc[c_idx], 0.0) if c_idx is not None else 0.0

        sl_dk, gt_dk, dg_dk = get_num(col_sl_dk), get_num(col_gt_dk), get_num(col_dg_dk)
        sl_nhap, gt_nhap, dg_nhap = get_num(col_sl_nhap), get_num(col_gt_nhap), get_num(col_dg_nhap)
        dg_xuat = get_num(col_dg_xuat)
        dg_ton = get_num(col_dg_ton)

        # Đơn giá BQ thực tế (Đầu kỳ + Nhập kho) - tránh méo giá do chưa tính lại giá xuất kho
        if (sl_dk + sl_nhap) > 0 and (gt_dk + gt_nhap) > 0:
            dg_bq_tong = (gt_dk + gt_nhap) / (sl_dk + sl_nhap)
        elif dg_nhap > 0:
            dg_bq_tong = dg_nhap
        elif dg_dk > 0:
            dg_bq_tong = dg_dk
        elif dg_xuat > 0:
            dg_bq_tong = dg_xuat
        else:
            dg_bq_tong = max(0.0, dg_ton)

        records.append(
            {
                "Mã hàng": ma,
                "Tên hàng": ten,
                "ĐVT": dvt,
                "Tồn kho": round(sl_ton, 4),
                "ĐGBQ (ĐK+Nhập)": int(math.ceil(dg_bq_tong)),
                "ĐGBQ Nhập": int(math.ceil(dg_nhap if dg_nhap > 0 else dg_bq_tong)),
                "ĐGBQ Xuất": int(math.ceil(dg_xuat if dg_xuat > 0 else dg_bq_tong)),
                "ĐGBQ Cuối kỳ": int(math.ceil(dg_ton)) if dg_ton > 0 else int(math.ceil(dg_bq_tong)),
            }
        )

    return pd.DataFrame(records)


def round_up_price(price: float, step: int = 1000) -> int:
    if price <= 0:
        return 0
    if step <= 0:
        return int(math.ceil(price))
    return int(math.ceil(price / step) * step)


def is_integer_unit(dvt: str) -> bool:
    u = clean_str(dvt).lower()
    return any(k in u for k in ("quả", "trái", "nải", "cái", "hộp", "thùng", "gói", "bó", "túi", "khay"))


def generate_retail_invoices(
    df_eligible: pd.DataFrame,
    target_amount: int,
    num_invoices: int = 1,
    seed: int = 42,
):
    """Phối hàng khách lẻ từ danh sách tồn kho > 0:
    - Cam kết tổng số lượng xuất của từng mặt hàng <= Tồn kho (không bao giờ âm kho).
    - Đơn giá bán >= Giá BQ sàn (không bán lỗ).
    - Tổng tiền thanh toán khớp sát nhất (ưu tiên khớp đúng từng đồng) với target_amount.
    """
    rng = random.Random(seed)
    items = df_eligible.copy().reset_index(drop=True)
    items["remaining"] = items["Tồn kho"].astype(float)
    items["is_int"] = items["ĐVT"].apply(is_integer_unit)
    items["floor_price"] = items["Giá BQ sàn"].apply(lambda x: int(math.ceil(to_number(x, 0.0))))
    items["price"] = items.apply(
        lambda r: max(int(round(to_number(r["Đơn giá bán"], 0.0))), r["floor_price"]),
        axis=1,
    )

    if num_invoices <= 1:
        inv_targets = [int(round(target_amount))]
    else:
        weights = [rng.uniform(0.75, 1.25) for _ in range(num_invoices)]
        w_sum = sum(weights)
        inv_targets = [int(round(target_amount * w / w_sum / 1000.0) * 1000) for w in weights]
        inv_targets[-1] = int(round(target_amount)) - sum(inv_targets[:-1])
        if inv_targets[-1] <= 0:
            base = int(target_amount // num_invoices)
            inv_targets = [base] * num_invoices
            inv_targets[-1] += int(round(target_amount)) - sum(inv_targets)

    all_rows = []
    for inv_idx, inv_target in enumerate(inv_targets, start=1):
        avail_indices = [
            i for i in range(len(items))
            if items.at[i, "remaining"] > 1e-6 and items.at[i, "price"] > 0
        ]
        if not avail_indices or inv_target <= 0:
            continue

        rng.shuffle(avail_indices)
        chosen = []
        cap = 0.0
        min_items = min(len(avail_indices), max(5, min(9, len(avail_indices))))
        for i in avail_indices:
            chosen.append(i)
            cap += items.at[i, "remaining"] * items.at[i, "price"]
            if len(chosen) >= min_items and cap >= inv_target * 1.25:
                break

        q_map = {i: 0.0 for i in chosen}
        p_map = {i: int(items.at[i, "price"]) for i in chosen}
        weights = {
            i: rng.uniform(0.5, 1.5) * min(items.at[i, "remaining"] * p_map[i], inv_target)
            for i in chosen
        }
        w_tot = sum(weights.values()) or 1.0

        for i in chosen:
            max_q = items.at[i, "remaining"]
            p = p_map[i]
            step = 1.0 if items.at[i, "is_int"] else 0.5
            raw_q = (inv_target * weights[i] / w_tot) / p
            q = math.floor(min(raw_q, max_q) / step) * step
            q_map[i] = round(q, 2)

        def current_sum():
            return sum(int(round(q_map[i] * p_map[i])) for i in chosen)

        # Pha 1 & 2: Điều chỉnh đơn lẻ + hoán đổi cặp ở bước sạch (1.0 -> 0.5 -> 0.1)
        for step_kg in (1.0, 0.5, 0.1):
            for _ in range(400):
                diff = inv_target - current_sum()
                if diff == 0:
                    break
                best_move = None
                best_abs = abs(diff)
                for i in chosen:
                    step = 1.0 if items.at[i, "is_int"] else step_kg
                    p = p_map[i]
                    max_q = items.at[i, "remaining"]
                    cur_q = q_map[i]
                    if diff > 0:
                        max_add = math.floor((max_q - cur_q + 1e-9) / step)
                        if max_add >= 1:
                            want = max(1, min(max_add, int(diff // max(1, int(round(p * step))))))
                            for k in (want, want + 1, 1):
                                if 1 <= k <= max_add:
                                    nq = round(cur_q + k * step, 4)
                                    if nq <= max_q + 1e-9:
                                        delta = int(round(nq * p)) - int(round(cur_q * p))
                                        na = abs(diff - delta)
                                        if na < best_abs:
                                            best_abs = na
                                            best_move = (i, nq)
                    else:
                        max_sub = math.floor((cur_q + 1e-9) / step)
                        if max_sub >= 1:
                            want = max(1, min(max_sub, int((-diff) // max(1, int(round(p * step))))))
                            for k in (want, want + 1, 1):
                                if 1 <= k <= max_sub:
                                    nq = max(0.0, round(cur_q - k * step, 4))
                                    delta = int(round(nq * p)) - int(round(cur_q * p))
                                    na = abs(diff - delta)
                                    if na < best_abs:
                                        best_abs = na
                                        best_move = (i, nq)
                if best_move is None:
                    break
                q_map[best_move[0]] = best_move[1]

            # Hoán đổi cặp 2 mặt hàng ở cùng bước để khớp tròn 0đ
            for _ in range(30):
                diff = inv_target - current_sum()
                if diff == 0:
                    break
                best_pair = None
                best_abs = abs(diff)
                for i in chosen:
                    si = 1.0 if items.at[i, "is_int"] else step_kg
                    pi = p_map[i]
                    qi = q_map[i]
                    mxi = items.at[i, "remaining"]
                    for di in (-2, -1, 1, 2):
                        nqi = round(qi + di * si, 4)
                        if nqi < -1e-9 or nqi > mxi + 1e-9:
                            continue
                        nqi = max(0.0, nqi)
                        d_i = int(round(nqi * pi)) - int(round(qi * pi))
                        for j in chosen:
                            if j <= i:
                                continue
                            sj = 1.0 if items.at[j, "is_int"] else step_kg
                            pj = p_map[j]
                            qj = q_map[j]
                            mxj = items.at[j, "remaining"]
                            for dj in (-2, -1, 1, 2):
                                nqj = round(qj + dj * sj, 4)
                                if nqj < -1e-9 or nqj > mxj + 1e-9:
                                    continue
                                nqj = max(0.0, nqj)
                                d_j = int(round(nqj * pj)) - int(round(qj * pj))
                                na = abs(diff - (d_i + d_j))
                                if na < best_abs:
                                    best_abs = na
                                    best_pair = (i, nqi, j, nqj)
                                    if best_abs == 0:
                                        break
                            if best_abs == 0:
                                break
                        if best_abs == 0:
                            break
                    if best_abs == 0:
                        break
                if best_pair is None:
                    break
                i1, q1, i2, q2 = best_pair
                q_map[i1] = q1
                q_map[i2] = q2

        # Pha 3: Nếu số tiền lẻ (không tròn 500đ/1.000đ), tinh chỉnh bước 0.01 kg
        if inv_target - current_sum() != 0:
            for _ in range(100):
                diff = inv_target - current_sum()
                if diff == 0:
                    break
                best_move = None
                best_abs = abs(diff)
                for i in chosen:
                    if items.at[i, "is_int"]:
                        continue
                    p = p_map[i]
                    cur_q = q_map[i]
                    max_q = items.at[i, "remaining"]
                    ideal_q = round(cur_q + diff / p, 2)
                    for cand in (ideal_q, round(ideal_q + 0.01, 2), round(ideal_q - 0.01, 2)):
                        if 0 <= cand <= max_q + 1e-9:
                            delta = int(round(cand * p)) - int(round(cur_q * p))
                            na = abs(diff - delta)
                            if na < best_abs:
                                best_abs = na
                                best_move = (i, cand)
                if best_move is None:
                    break
                q_map[best_move[0]] = best_move[1]

        for i in chosen:
            q = q_map[i]
            if q > 0:
                q = min(q, items.at[i, "remaining"])
                items.at[i, "remaining"] = max(0.0, round(items.at[i, "remaining"] - q, 4))
                p = p_map[i]
                all_rows.append(
                    {
                        "Số HĐ": inv_idx,
                        "Tên hàng": items.at[i, "Tên hàng"],
                        "ĐVT": items.at[i, "ĐVT"],
                        "Số lượng": round(q, 2),
                        "Đơn giá": p,
                        "Thành tiền": int(round(q * p)),
                    }
                )

    return pd.DataFrame(all_rows)


# ==============================================================================
# KHỞI TẠO SESSION STATE CHUNG
# ==============================================================================
if "customers_df" not in st.session_state:
    local_kh_path = find_existing_file(DEFAULT_CUSTOMER_PATHS, keyword="khach")
    if local_kh_path:
        try:
            with open(local_kh_path, "rb") as f:
                st.session_state["customers_df"] = load_customers_from_bytes(f.read())
            st.session_state["customers_source_note"] = f"Tự động nạp từ kho GitHub (`{local_kh_path}`)"
        except Exception as e:
            st.warning(f"Không đọc được file khách hàng sẵn có ({local_kh_path}): {e}")
            st.session_state["customers_df"] = pd.DataFrame(columns=CUSTOMER_COLS)
            st.session_state["customers_source_note"] = "Chưa có file khách hàng"
    else:
        st.session_state["customers_df"] = pd.DataFrame(columns=CUSTOMER_COLS)
        st.session_state["customers_source_note"] = "Chưa đặt file khách hàng lên GitHub"

for key, default_val in (
    ("last_uploaded_kh_id", None),
    ("customers_modified", False),
    ("scanned_df", None),
    ("image_customer_map", {}),
    ("scan_id", 0),
    ("inv_file_id", None),
    ("inv_raw_pos_df", None),
    ("retail_order_df", None),
    ("retail_gen_id", 0),
    ("retail_seed", 42),
    ("retail_target_used", 0),
):
    if key not in st.session_state:
        st.session_state[key] = default_val

local_tpl_path = find_existing_file(DEFAULT_TEMPLATE_PATHS, keyword="mau_hoa_don")


def get_active_template_bytes(uploaded_tpl=None) -> bytes:
    if uploaded_tpl is not None:
        return uploaded_tpl.getvalue()
    if local_tpl_path is not None:
        with open(local_tpl_path, "rb") as f_tpl:
            return f_tpl.read()
    return create_builtin_mtt_template()


# ==============================================================================
# CHIA 2 TAB CHỨC NĂNG CHÍNH
# ==============================================================================
tab1, tab2 = st.tabs(["📷 Quét ảnh lên đơn (MTT)", "🧾 Xuất khách lẻ từ Tồn kho"])


# ##############################################################################
# TAB 1: QUÉT ẢNH LÊN ĐƠN HÀNG LOẠT (CHẠY SONG SONG SIÊU TỐC)
# ##############################################################################
with tab1:
    st.subheader("1️⃣ Chọn ảnh đơn hàng & thiết lập hóa đơn")

    uploaded_images = st.file_uploader(
        "📷 Chọn hoặc chụp nhiều ảnh hóa đơn/đơn hàng trái cây:",
        type=["jpg", "jpeg", "png", "webp"],
        accept_multiple_files=True,
        key="tab1_img_uploader",
    )

    col1, col2 = st.columns(2)
    with col1:
        invoice_date = st.date_input("📅 Ngày hóa đơn", value=date.today(), format="DD/MM/YYYY", key="tab1_date")
    with col2:
        payment_method = st.selectbox(
            "💳 Hình thức thanh toán (*)",
            options=["TM/CK", "Chuyển khoản", "Tiền mặt"],
            index=0,
            key="tab1_pay",
        )

    group_mode = st.radio(
        "🧾 Quy tắc gom hóa đơn:",
        options=[
            "Gom các ảnh cùng khách hàng thành 1 hóa đơn",
            "Mỗi ảnh là 1 hóa đơn riêng",
        ],
        index=0,
        key="tab1_group",
    )
    group_by_customer = group_mode.startswith("Gom")

    repeat_buyer_info = st.checkbox(
        "📋 Điền thông tin đơn vị mua hàng (Cột B–J) ở tất cả các dòng của hóa đơn (khuyên dùng để tránh mất Cột C khi import)",
        value=True,
        key="tab1_repeat",
    )

    kh_count = len(st.session_state["customers_df"])
    if kh_count > 0:
        st.caption(
            f"✅ Mẫu MTT: **Tích hợp sẵn** | "
            f"Danh sách khách hàng: **{kh_count} đơn vị** ({st.session_state['customers_source_note']})"
        )
    else:
        st.warning(
            "⚠️ Chưa tìm thấy file `Danh_sach_khach_hang (2).xls` trong kho GitHub. "
            "Bạn có thể tải file lên GitHub 1 lần duy nhất hoặc tải tạm ở mục bên dưới."
        )

    with st.expander("📂 Tùy chọn nâng cao: Tải đè file mẫu MTT hoặc file khách hàng"):
        if local_tpl_path:
            st.caption(f"Đang ưu tiên file mẫu trên GitHub: `{local_tpl_path}` (nếu không có sẽ dùng mẫu chuẩn tích hợp sẵn).")
        else:
            st.caption("✅ Đang dùng **file mẫu MTT chuẩn 15 cột tích hợp sẵn trong code**.")
        uploaded_template = st.file_uploader(
            "Tải file mẫu hóa đơn MTT khác (chỉ dùng khi muốn đổi mẫu):",
            type=["xls", "xlsx"],
            key="tpl_uploader",
        )

        uploaded_kh_file = st.file_uploader(
            "Tải file Danh sách khách hàng khác (.xls / .xlsx):",
            type=["xls", "xlsx"],
            key="kh_uploader",
        )
        if uploaded_kh_file is not None:
            kh_file_id = f"{uploaded_kh_file.name}_{uploaded_kh_file.size}"
            if st.session_state["last_uploaded_kh_id"] != kh_file_id:
                try:
                    st.session_state["customers_df"] = load_customers_from_bytes(uploaded_kh_file.getvalue())
                    st.session_state["last_uploaded_kh_id"] = kh_file_id
                    st.session_state["customers_source_note"] = f"Nạp tạm từ `{uploaded_kh_file.name}`"
                    if st.session_state["scanned_df"] is not None:
                        new_map = {}
                        for img_name in st.session_state["scanned_df"]["Tên ảnh"].unique():
                            new_map[img_name] = suggest_customer_code(img_name, st.session_state["customers_df"])
                        st.session_state["image_customer_map"] = new_map
                    st.success(f"✅ Đã nạp {len(st.session_state['customers_df'])} khách hàng!")
                except Exception as e:
                    st.error(f"Lỗi đọc file khách hàng: {e}")

    if uploaded_images:
        if st.button("🚀 Tiến hành quét AI siêu tốc (chạy song song)", key="btn_scan_ai"):
            t_start = time.time()
            try:
                total_imgs = len(uploaded_images)
                progress_bar = st.progress(0.05, text=f"🗜️ Đang nén tối ưu {total_imgs} ảnh trước khi gửi AI...")

                compressed_items = []
                for f_img in uploaded_images:
                    raw_bytes = f_img.getvalue()
                    jpg_bytes = compress_image_to_jpeg_bytes(raw_bytes)
                    compressed_items.append((f_img.name, jpg_bytes))

                chunks = [
                    compressed_items[i : i + BATCH_SIZE]
                    for i in range(0, len(compressed_items), BATCH_SIZE)
                ]
                total_chunks = len(chunks)
                workers = min(MAX_WORKERS, total_chunks)

                progress_bar.progress(
                    0.20,
                    text=f"⚡ Đang gửi song song {total_chunks} lô ({total_imgs} ảnh) lên {FALLBACK_MODELS[0]}...",
                )

                batch_results = {}
                used_models = []
                completed_count = 0

                with ThreadPoolExecutor(max_workers=workers) as executor:
                    future_map = {
                        executor.submit(process_batch_worker, idx, chunk, API_KEY): idx
                        for idx, chunk in enumerate(chunks)
                    }
                    for future in as_completed(future_map):
                        c_idx, items, model_used = future.result()
                        batch_results[c_idx] = items
                        if model_used not in used_models:
                            used_models.append(model_used)
                        completed_count += 1
                        pct = 0.20 + 0.75 * (completed_count / total_chunks)
                        progress_bar.progress(
                            pct,
                            text=f"⚡ Đã xong {completed_count}/{total_chunks} lô...",
                        )

                all_data = []
                for idx in range(total_chunks):
                    all_data.extend(batch_results.get(idx, []))

                elapsed = time.time() - t_start
                progress_bar.progress(1.0, text=f"✅ Hoàn tất quét {total_imgs} ảnh trong {elapsed:.1f} giây!")

                if not all_data:
                    st.warning("Không trích xuất được dòng hàng hóa nào từ các ảnh đã tải lên.")
                else:
                    df_raw = pd.DataFrame(all_data)
                    for col in ["ten_anh", "ten_hang", "don_vi_tinh", "so_luong", "don_gia"]:
                        if col not in df_raw.columns:
                            df_raw[col] = ""

                    df_raw["Tên ảnh"] = df_raw["ten_anh"].apply(clean_str)
                    df_raw["Tên hàng"] = df_raw["ten_hang"].apply(process_item_name)
                    df_raw["Số lượng"] = df_raw["so_luong"].apply(lambda x: to_number(x, 0.0))
                    df_raw["Đơn giá"] = df_raw["don_gia"].apply(lambda x: to_number(x, 0.0))
                    df_raw["ĐVT"] = df_raw.apply(
                        lambda r: process_unit(r["Tên hàng"], r["don_vi_tinh"], r["Đơn giá"]),
                        axis=1,
                    )
                    df_raw["Thành tiền"] = (df_raw["Số lượng"] * df_raw["Đơn giá"]).round(0)

                    df_clean = df_raw[df_raw["Tên hàng"] != ""][
                        ["Tên ảnh", "Tên hàng", "ĐVT", "Số lượng", "Đơn giá", "Thành tiền"]
                    ].reset_index(drop=True)

                    st.session_state["scan_id"] += 1
                    st.session_state["scanned_df"] = df_clean

                    df_kh_now = st.session_state["customers_df"]
                    new_map = {}
                    for img_name in df_clean["Tên ảnh"].unique():
                        new_map[img_name] = suggest_customer_code(img_name, df_kh_now)
                    st.session_state["image_customer_map"] = new_map

                    model_note = f" | Model: {', '.join(used_models)}" if used_models else ""
                    st.success(
                        f"🎉 Quét xong {len(df_clean)} dòng hàng từ {df_clean['Tên ảnh'].nunique()} ảnh "
                        f"trong **{elapsed:.1f} giây**!{model_note}"
                    )

            except Exception as e:
                err_msg = str(e)
                if "429" in err_msg or "RESOURCE_EXHAUSTED" in err_msg:
                    st.error(
                        "⚠️ Đã chạm giới hạn lượt gọi miễn phí của Google Gemini (Lỗi 429). "
                        "Vui lòng chờ 1-2 phút rồi thử lại hoặc đổi API Key khác."
                    )
                elif "503" in err_msg or "UNAVAILABLE" in err_msg:
                    st.error(
                        "⚠️ Hệ thống AI Google đang quá tải tạm thời (Lỗi 503). "
                        "Bạn đợi khoảng 1-2 phút rồi bấm quét lại nhé!"
                    )
                elif "404" in err_msg or "NOT_FOUND" in err_msg:
                    st.error(
                        "⚠️ Không tìm thấy model phù hợp (Lỗi 404). "
                        "Mở mục '⚙️ Công cụ kỹ thuật' ở cuối trang để kiểm tra danh sách model khả dụng."
                    )
                else:
                    st.error(f"Đã có lỗi xảy ra: {err_msg}")

    if st.session_state["scanned_df"] is not None and not st.session_state["scanned_df"].empty:
        st.markdown("---")
        st.subheader("2️⃣ Gán đơn vị mua hàng theo từng ảnh")

        df_kh = st.session_state["customers_df"]
        kh_codes = [""] + df_kh["Mã khách hàng"].tolist()
        kh_labels = {"": "-- Chưa chọn (Cột C sẽ trống) --"}
        kh_info_map = {}
        for _, r_kh in df_kh.iterrows():
            code = clean_str(r_kh["Mã khách hàng"])
            name = clean_str(r_kh["Tên khách hàng"])
            kh_labels[code] = f"[{code}] {name}"
            kh_info_map[code] = r_kh.to_dict()

        unique_imgs = list(dict.fromkeys(st.session_state["scanned_df"]["Tên ảnh"].tolist()))
        missing_kh_imgs = []

        for img_idx, img_name in enumerate(unique_imgs):
            current_code = st.session_state["image_customer_map"].get(img_name, "")
            if current_code not in kh_codes:
                current_code = ""
            default_idx = kh_codes.index(current_code)

            selected_code = st.selectbox(
                f"🖼️ Ảnh `{img_name}`",
                options=kh_codes,
                index=default_idx,
                format_func=lambda c: kh_labels.get(c, c),
                key=f"sel_kh_{st.session_state['scan_id']}_{img_idx}_{img_name}",
            )
            st.session_state["image_customer_map"][img_name] = selected_code

            if selected_code and selected_code in kh_info_map:
                info = kh_info_map[selected_code]
                details = [f"**Tên ĐV (Cột C):** {info['Tên khách hàng']}"]
                if clean_str(info.get("MST/CCCD chủ hộ")):
                    details.append(f"**MST:** {info['MST/CCCD chủ hộ']}")
                if clean_str(info.get("Địa chỉ")):
                    details.append(f"**ĐC:** {info['Địa chỉ']}")
                st.caption(" | ".join(details))
            else:
                missing_kh_imgs.append(img_name)

        if missing_kh_imgs:
            st.warning(
                f"⚠️ Có **{len(missing_kh_imgs)} ảnh** chưa chọn đơn vị mua hàng (`{', '.join(missing_kh_imgs)}`)."
            )

        with st.expander("➕ Thêm khách hàng mới vào danh sách"):
            with st.form("form_add_customer", clear_on_submit=True):
                new_ten = st.text_input("Tên đơn vị mua hàng (*)")
                new_ma = st.text_input("Mã khách hàng (để trống sẽ tự tạo từ tên)")
                c_a, c_b = st.columns(2)
                with c_a:
                    new_mst = st.text_input("Mã số thuế / CCCD chủ hộ")
                    new_ng_mua = st.text_input("Người mua hàng / Nhận HĐ")
                    new_sdt = st.text_input("Số điện thoại")
                with c_b:
                    new_cccd = st.text_input("Căn cước công dân")
                    new_email = st.text_input("Email")
                    new_msdv = st.text_input("MSĐVCQHVNS (nếu có)")
                new_diachi = st.text_input("Địa chỉ")
                submitted = st.form_submit_button("💾 Lưu khách hàng mới")

                if submitted:
                    if not new_ten.strip():
                        st.error("Vui lòng nhập Tên đơn vị mua hàng!")
                    else:
                        auto_code = new_ma.strip().upper()
                        if not auto_code:
                            auto_code = re.sub(
                                r"[^A-Z0-9]", "", strip_accents(new_ten).upper()
                            )[:16]
                        existing_codes = set(st.session_state["customers_df"]["Mã khách hàng"].tolist())
                        base_code = auto_code or "KHMOI"
                        suffix = 1
                        while auto_code in existing_codes:
                            auto_code = f"{base_code}{suffix}"
                            suffix += 1

                        new_row = {
                            "STT": str(len(st.session_state["customers_df"]) + 1),
                            "Mã khách hàng": auto_code,
                            "Tên khách hàng": new_ten.strip(),
                            "MST/CCCD chủ hộ": new_mst.strip(),
                            "MSĐVCQHVNS": new_msdv.strip(),
                            "Căn cước công dân": new_cccd.strip(),
                            "Địa chỉ": new_diachi.strip(),
                            "Người nhận HĐ": new_ng_mua.strip(),
                            "Email": new_email.strip(),
                            "Số điện thoại": new_sdt.strip(),
                            "Ngừng sử dụng": "",
                        }
                        st.session_state["customers_df"] = pd.concat(
                            [st.session_state["customers_df"], pd.DataFrame([new_row])],
                            ignore_index=True,
                        )
                        st.session_state["customers_modified"] = True

                        xlsx_kh_bytes = export_customers_to_xlsx_bytes(st.session_state["customers_df"])
                        try:
                            with open("Danh_sach_khach_hang.xlsx", "wb") as f_out:
                                f_out.write(xlsx_kh_bytes)
                        except Exception:
                            pass

                        ok_gh, msg_gh = save_customers_to_github(xlsx_kh_bytes, "Danh_sach_khach_hang.xlsx")
                        if ok_gh:
                            st.success(f"✅ Đã thêm [{auto_code}] {new_ten.strip()}. {msg_gh}")
                        else:
                            st.success(f"✅ Đã thêm [{auto_code}] {new_ten.strip()} vào phiên làm việc hiện tại!")
                        st.rerun()

        if st.session_state["customers_modified"]:
            st.download_button(
                label="💾 Tải danh sách khách hàng mới nhất (.xlsx)",
                data=export_customers_to_xlsx_bytes(st.session_state["customers_df"]),
                file_name="Danh_sach_khach_hang.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="dl_kh_btn",
            )

        st.markdown("---")
        st.subheader("3️⃣ Rà soát & chỉnh sửa nhanh chi tiết hàng hóa")
        st.caption("Chạm trực tiếp vào ô để sửa tên hàng, ĐVT, số lượng, đơn giá trước khi xuất hóa đơn MTT.")

        edited_df = st.data_editor(
            st.session_state["scanned_df"],
            num_rows="dynamic",
            use_container_width=True,
            column_config={
                "Tên ảnh": st.column_config.TextColumn("Tên ảnh"),
                "Tên hàng": st.column_config.TextColumn("Tên hàng hóa (*)"),
                "ĐVT": st.column_config.TextColumn("ĐVT"),
                "Số lượng": st.column_config.NumberColumn("Số lượng", format="%.2f"),
                "Đơn giá": st.column_config.NumberColumn("Đơn giá", format="%,.0f"),
                "Thành tiền": st.column_config.NumberColumn("Thành tiền", format="%,.0f", disabled=True),
            },
            key=f"editor_items_{st.session_state['scan_id']}",
        )

        calc_df = edited_df.copy()
        calc_df["Số lượng"] = calc_df["Số lượng"].apply(lambda x: to_number(x, 0.0))
        calc_df["Đơn giá"] = calc_df["Đơn giá"].apply(lambda x: to_number(x, 0.0))
        calc_df["Thành tiền"] = (calc_df["Số lượng"] * calc_df["Đơn giá"]).round(0)

        st.markdown("---")
        st.subheader("4️⃣ Kiểm tra trước & xuất file Excel MTT")

        try:
            mtt_bytes, preview_df = build_mtt_excel(
                template_bytes=get_active_template_bytes(uploaded_template),
                items_df=calc_df,
                image_customer_map=st.session_state["image_customer_map"],
                df_kh=st.session_state["customers_df"],
                invoice_date_str=invoice_date.strftime("%d/%m/%Y"),
                payment_method=payment_method,
                group_by_customer=group_by_customer,
                repeat_buyer_info=repeat_buyer_info,
            )

            so_hd = preview_df["STT HĐ"].nunique() if not preview_df.empty else 0
            tong_tien = preview_df["Thành tiền (Cột O)"].sum() if not preview_df.empty else 0
            st.info(
                f"📊 Dự kiến xuất **{so_hd} hóa đơn** | **{len(preview_df)} dòng hàng** | "
                f"Tổng tiền: **{fmt_vn(tong_tien)} đ** | Thanh toán: **{payment_method}**"
            )

            with st.expander("👁️ Xem trước dữ liệu chuẩn MTT (kiểm tra Cột C & Cột O trước khi tải)", expanded=True):
                st.dataframe(preview_df, use_container_width=True, hide_index=True)

            out_filename = f"Hoa_don_MTT_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
            st.download_button(
                label="📥 Tải file Excel mẫu hóa đơn MTT (.xlsx)",
                data=mtt_bytes,
                file_name=out_filename,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="dl_mtt_tab1",
            )
        except Exception as e:
            st.error(f"Lỗi khi tạo file Excel mẫu MTT: {e}")

    elif not uploaded_images:
        st.info("💡 Chọn hoặc chụp một hay nhiều ảnh đơn hàng ở phía trên để bắt đầu.")


# ##############################################################################
# TAB 2: XUẤT HÓA ĐƠN KHÁCH LẺ TỪ FILE TỒN KHO
# ##############################################################################
with tab2:
    st.subheader("1️⃣ Tải file Tổng hợp tồn kho")
    st.caption(
        "Hệ thống tự động lọc các mặt hàng có **Số lượng tồn cuối kỳ > 0**, đảm bảo xuất không âm kho "
        "và đơn giá bán thị trường không thấp hơn giá bình quân."
    )

    uploaded_inv = st.file_uploader(
        "📂 Tải lên file Tổng hợp tồn kho (.xlsx / .xls):",
        type=["xlsx", "xls"],
        key="tab2_inv_uploader",
    )

    if uploaded_inv is not None:
        cur_inv_id = f"{uploaded_inv.name}_{uploaded_inv.size}"
        if st.session_state["inv_file_id"] != cur_inv_id:
            try:
                parsed_pos = parse_inventory_bytes(uploaded_inv.getvalue())
                st.session_state["inv_file_id"] = cur_inv_id
                st.session_state["inv_raw_pos_df"] = parsed_pos
                st.session_state["retail_order_df"] = None
            except Exception as e:
                st.error(f"Lỗi đọc file tồn kho: {e}")
                st.session_state["inv_raw_pos_df"] = None

    if st.session_state["inv_raw_pos_df"] is not None:
        df_pos_base = st.session_state["inv_raw_pos_df"]
        if df_pos_base.empty:
            st.warning("⚠️ Không có mặt hàng nào có số lượng tồn kho cuối kỳ lớn hơn 0.")
        else:
            st.success(f"✅ Đã lọc được **{len(df_pos_base)} mặt hàng** còn tồn kho > 0.")

            st.subheader("2️⃣ Cấu hình giá bán thị trường & danh sách hàng được phép xuất")

            c_cfg1, c_cfg2 = st.columns(2)
            with c_cfg1:
                price_basis = st.selectbox(
                    "📌 Căn cứ Giá bình quân sàn:",
                    options=[
                        "ĐGBQ (ĐK+Nhập)",
                        "ĐGBQ Nhập",
                        "ĐGBQ Xuất",
                        "ĐGBQ Cuối kỳ",
                    ],
                    index=0,
                    help=(
                        "Khuyên dùng 'ĐGBQ (ĐK+Nhập)' vì trên báo cáo tồn kho MISA chưa tính lại giá xuất kho, "
                        "cột ĐGBQ Cuối kỳ có thể bị âm hoặc lệch cao bất thường."
                    ),
                    key="tab2_basis",
                )
            with c_cfg2:
                round_step = st.selectbox(
                    "🎯 Làm tròn giá bán lên bậc:",
                    options=[1000, 500, 100],
                    index=0,
                    format_func=lambda x: f"{fmt_vn(x)} đ",
                    key="tab2_round",
                )

            markup_pct = st.slider(
                "📈 Cộng thêm biên lợi nhuận so với giá BQ sàn (%):",
                min_value=0,
                max_value=40,
                value=12,
                step=1,
                key="tab2_markup",
            )

            df_catalog = pd.DataFrame(
                {
                    "Chọn xuất": True,
                    "Tên hàng": df_pos_base["Tên hàng"],
                    "ĐVT": df_pos_base["ĐVT"],
                    "Tồn kho": df_pos_base["Tồn kho"],
                    "Giá BQ sàn": df_pos_base[price_basis],
                    "Đơn giá bán": df_pos_base[price_basis].apply(
                        lambda p: max(
                            int(math.ceil(p)),
                            round_up_price(p * (1 + markup_pct / 100.0), round_step),
                        )
                    ),
                }
            )

            st.caption("👇 Bỏ tick mặt hàng không muốn xuất hoặc sửa trực tiếp **Đơn giá bán** theo giá thị trường thực tế:")
            edited_catalog = st.data_editor(
                df_catalog,
                use_container_width=True,
                hide_index=True,
                column_config={
                    "Chọn xuất": st.column_config.CheckboxColumn("Chọn", default=True),
                    "Tên hàng": st.column_config.TextColumn("Tên hàng", disabled=True),
                    "ĐVT": st.column_config.TextColumn("ĐVT", disabled=True),
                    "Tồn kho": st.column_config.NumberColumn("Tồn kho tối đa", format="%.2f", disabled=True),
                    "Giá BQ sàn": st.column_config.NumberColumn("Giá BQ sàn (đ)", format="%,.0f", disabled=True),
                    "Đơn giá bán": st.column_config.NumberColumn("Đơn giá bán (đ)", format="%,.0f", min_value=0),
                },
                key=f"tab2_catalog_{st.session_state['inv_file_id']}_{price_basis}_{markup_pct}_{round_step}",
            )

            active_catalog = edited_catalog[edited_catalog["Chọn xuất"] == True].copy()
            below_floor_df = active_catalog[active_catalog["Đơn giá bán"] < active_catalog["Giá BQ sàn"]]
            if not below_floor_df.empty:
                bad_names = ", ".join(below_floor_df["Tên hàng"].tolist())
                st.warning(
                    f"⚠️ Có {len(below_floor_df)} mặt hàng có Đơn giá bán thấp hơn Giá BQ sàn ({bad_names}). "
                    "Khi lên đơn, hệ thống sẽ tự nâng tối thiểu bằng Giá BQ sàn."
                )

            effective_prices = active_catalog.apply(
                lambda r: max(to_number(r["Đơn giá bán"], 0.0), to_number(r["Giá BQ sàn"], 0.0)),
                axis=1,
            )
            max_possible_total = int(round((active_catalog["Tồn kho"] * effective_prices).sum()))
            st.info(
                f"📦 Đang chọn **{len(active_catalog)}/{len(edited_catalog)} mặt hàng** | "
                f"Tổng giá trị tồn kho tối đa có thể xuất: **{fmt_vn(max_possible_total)} đ**"
            )

            # ==================================================================
            # BƯỚC 3: NHẬP SỐ TIỀN THANH TOÁN & TỰ ĐỘNG LÊN ĐƠN KHÁCH LẺ
            # ==================================================================
            st.markdown("---")
            st.subheader("3️⃣ Nhập tổng số tiền thanh toán & tạo đơn khách lẻ")

            c_t1, c_t2 = st.columns([2, 1])
            with c_t1:
                target_amount = st.number_input(
                    "💰 Tổng số tiền thanh toán cần lên đơn (VNĐ):",
                    min_value=0,
                    max_value=max(max_possible_total, 1_000_000_000),
                    value=min(5_000_000, max_possible_total) if max_possible_total > 0 else 0,
                    step=100_000,
                    key="tab2_target_amount",
                )
            with c_t2:
                num_retail_invoices = st.number_input(
                    "🧾 Số hóa đơn:",
                    min_value=1,
                    max_value=50,
                    value=1,
                    step=1,
                    help="Để 1 nếu xuất gộp 1 hóa đơn khách lẻ, hoặc nhập 2, 3... để tự tách thành nhiều hóa đơn.",
                    key="tab2_num_inv",
                )

            c_d1, c_d2 = st.columns(2)
            with c_d1:
                retail_date = st.date_input("📅 Ngày hóa đơn", value=date.today(), format="DD/MM/YYYY", key="tab2_date")
            with c_d2:
                retail_pay = st.selectbox(
                    "💳 Hình thức thanh toán (*)",
                    options=["TM/CK", "Tiền mặt", "Chuyển khoản"],
                    index=0,
                    key="tab2_pay",
                )

            c_b1, c_b2 = st.columns(2)
            with c_b1:
                retail_buyer_org = st.text_input(
                    "🏢 Tên đơn vị mua hàng (Cột C):",
                    value="Khách lẻ không lấy hóa đơn",
                    key="tab2_buyer_org",
                )
            with c_b2:
                retail_buyer_person = st.text_input(
                    "👤 Người mua hàng (Cột F - tùy chọn):",
                    value="",
                    key="tab2_buyer_person",
                )

            c_btn1, c_btn2 = st.columns([2, 1])
            with c_btn1:
                btn_generate = st.button("✨ Tự động lên đơn khách lẻ", key="btn_gen_retail")
            with c_btn2:
                btn_shuffle = st.button("🎲 Đổi phối hàng", key="btn_shuffle_retail")

            if btn_generate or btn_shuffle:
                if active_catalog.empty:
                    st.error("⚠️ Vui lòng chọn ít nhất 1 mặt hàng để xuất.")
                elif target_amount <= 0:
                    st.error("⚠️ Vui lòng nhập tổng số tiền thanh toán lớn hơn 0.")
                elif target_amount > max_possible_total:
                    st.error(
                        f"⚠️ Số tiền nhập vào (**{fmt_vn(target_amount)} đ**) vượt quá tổng giá trị hàng tồn tối đa "
                        f"(**{fmt_vn(max_possible_total)} đ**). Vui lòng giảm số tiền hoặc điều chỉnh đơn giá bán."
                    )
                else:
                    if btn_shuffle:
                        st.session_state["retail_seed"] = random.randint(1, 999_999)
                    order_df = generate_retail_invoices(
                        df_eligible=active_catalog,
                        target_amount=int(target_amount),
                        num_invoices=int(num_retail_invoices),
                        seed=st.session_state["retail_seed"],
                    )
                    st.session_state["retail_order_df"] = order_df
                    st.session_state["retail_gen_id"] += 1
                    st.session_state["retail_target_used"] = int(target_amount)

            # ==================================================================
            # BƯỚC 4: RÀ SOÁT, KIỂM TRA TỒN KHO & XUẤT FILE EXCEL MTT
            # ==================================================================
            if st.session_state["retail_order_df"] is not None and not st.session_state["retail_order_df"].empty:
                st.markdown("---")
                st.subheader("4️⃣ Kiểm tra đơn khách lẻ & xuất file Excel MTT")

                edited_retail = st.data_editor(
                    st.session_state["retail_order_df"],
                    num_rows="dynamic",
                    use_container_width=True,
                    hide_index=True,
                    column_config={
                        "Số HĐ": st.column_config.NumberColumn("Số HĐ", min_value=1, step=1, format="%d"),
                        "Tên hàng": st.column_config.TextColumn("Tên hàng hóa (*)"),
                        "ĐVT": st.column_config.TextColumn("ĐVT"),
                        "Số lượng": st.column_config.NumberColumn("Số lượng", format="%.2f", min_value=0.0),
                        "Đơn giá": st.column_config.NumberColumn("Đơn giá (đ)", format="%,.0f", min_value=0),
                        "Thành tiền": st.column_config.NumberColumn("Thành tiền (đ)", format="%,.0f", disabled=True),
                    },
                    key=f"tab2_editor_{st.session_state['retail_gen_id']}",
                )

                r_calc = edited_retail.copy()
                r_calc["Tên hàng"] = r_calc["Tên hàng"].apply(clean_str)
                r_calc["Số lượng"] = r_calc["Số lượng"].apply(lambda x: to_number(x, 0.0))
                r_calc["Đơn giá"] = r_calc["Đơn giá"].apply(lambda x: to_number(x, 0.0))
                r_calc["Thành tiền"] = (r_calc["Số lượng"] * r_calc["Đơn giá"]).round(0).astype(int)

                actual_total = int(r_calc["Thành tiền"].sum())
                target_used = st.session_state["retail_target_used"]
                diff_amt = actual_total - target_used

                stock_map = dict(zip(edited_catalog["Tên hàng"], edited_catalog["Tồn kho"]))
                floor_map = dict(zip(edited_catalog["Tên hàng"], edited_catalog["Giá BQ sàn"]))

                exported_by_item = r_calc.groupby("Tên hàng", as_index=False)["Số lượng"].sum()
                check_rows = []
                over_stock_items = []
                for _, er in exported_by_item.iterrows():
                    t_name = er["Tên hàng"]
                    sl_xuat = float(er["Số lượng"])
                    ton_dau = float(stock_map.get(t_name, 0.0))
                    ton_con = round(ton_dau - sl_xuat, 4)
                    if ton_con < -1e-6:
                        over_stock_items.append(f"{t_name} (xuất {fmt_vn(sl_xuat, 2)} > tồn {fmt_vn(ton_dau, 2)})")
                    check_rows.append(
                        {
                            "Tên hàng": t_name,
                            "Tồn ban đầu": ton_dau,
                            "SL xuất khách lẻ": round(sl_xuat, 2),
                            "Tồn còn lại": ton_con,
                        }
                    )

                low_price_items = []
                for _, rr in r_calc.iterrows():
                    t_name = rr["Tên hàng"]
                    if t_name in floor_map and rr["Đơn giá"] < floor_map[t_name]:
                        low_price_items.append(
                            f"{t_name} ({fmt_vn(rr['Đơn giá'])} đ < sàn {fmt_vn(floor_map[t_name])} đ)"
                        )

                if over_stock_items:
                    st.error(f"🚫 CẢNH BÁO ÂM KHO: {'; '.join(over_stock_items)}")
                if low_price_items:
                    st.error(f"🚫 CẢNH BÁO GIÁ THẤP HƠN GIÁ BQ: {'; '.join(low_price_items)}")

                if not over_stock_items and not low_price_items:
                    diff_label = "khớp chính xác 0 đ" if diff_amt == 0 else f"chênh lệch {diff_amt:+,.0f} đ".replace(",", ".")
                    st.success(
                        f"✅ Hợp lệ 100% (không âm kho, giá ≥ giá BQ) | "
                        f"Tổng tiền đơn: **{fmt_vn(actual_total)} đ** ({diff_label})"
                    )

                with st.expander("📦 Đối chiếu Tồn kho trước & sau khi xuất khách lẻ"):
                    st.dataframe(pd.DataFrame(check_rows), use_container_width=True, hide_index=True)

                retail_repeat_buyer = st.checkbox(
                    "📋 Điền thông tin người mua (Cột B–J) ở tất cả các dòng (tránh mất Cột C khi import)",
                    value=True,
                    key="tab2_repeat",
                )

                try:
                    retail_mtt_bytes, retail_preview = build_retail_mtt_excel(
                        template_bytes=get_active_template_bytes(),
                        retail_df=r_calc,
                        invoice_date_str=retail_date.strftime("%d/%m/%Y"),
                        payment_method=retail_pay,
                        buyer_org=retail_buyer_org,
                        buyer_person=retail_buyer_person,
                        repeat_buyer_info=retail_repeat_buyer,
                    )

                    with st.expander("👁️ Xem trước dữ liệu chuẩn MTT trước khi tải"):
                        st.dataframe(retail_preview, use_container_width=True, hide_index=True)

                    retail_filename = f"Hoa_don_Khach_le_MTT_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
                    st.download_button(
                        label="📥 Tải file Excel hóa đơn khách lẻ chuẩn MTT (.xlsx)",
                        data=retail_mtt_bytes,
                        file_name=retail_filename,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key="dl_mtt_tab2",
                    )
                except Exception as e:
                    st.error(f"Lỗi khi tạo file Excel mẫu MTT: {e}")

    else:
        st.info("💡 Tải lên file `Tong_hop_ton_kho...xlsx` xuất từ phần mềm kế toán để bắt đầu lên đơn khách lẻ.")


# ==============================================================================
# CÔNG CỤ KỸ THUẬT THU GỌN Ở CUỐI TRANG
# ==============================================================================
st.markdown("---")
with st.expander("⚙️ Công cụ kỹ thuật (Kiểm tra Model Gemini)"):
    if st.button("🔍 Dò tìm tên Model chuẩn", key="btn_list_models"):
        try:
            client = genai.Client(api_key=API_KEY)
            models = client.models.list()
            st.success("Các Model tài khoản của bạn được phép dùng:")
            for m in models:
                st.write(f"- `{m.name}`")
        except Exception as e:
            st.error(f"Lỗi khi dò tìm: {e}")
