#!/usr/bin/env python3
"""
Chuyển file "Chi tiết hóa đơn" xuất từ KiotViet -> file mẫu chứng từ bán hàng để nhập vào AMIS.

Cách dùng:
    python kiot_to_amis.py <file_kiot.xlsx> [--danhmuc Danh_muc.xlsx] [--doichieu bang_ma.xlsx] [--out ket_qua.xlsx]

Tồn kho (cột CÓ THỂ XUẤT) lấy từ sheet "Tồn Kho" (hoặc "DM tồn kho"); bảng đối chiếu mã hàng từ sheet "Đối chiếu mã hàng".
Bảng đối chiếu mã hàng được lấy theo thứ tự ưu tiên:
    1. Sheet "Đối chiếu mã hàng" nằm ngay trong file Kiot (nếu có)
    2. File --doichieu (nếu truyền vào; lấy sheet "Đối chiếu mã hàng" hoặc sheet đầu tiên)
    3. Sheet "Đối chiếu mã hàng" trong file danh mục

File danh mục (mặc định tìm "Danh_mục_giới_thiệu.xlsx" cùng thư mục) cần có 3 sheet:
    "Danh mục"                          -> khách hàng đặc biệt (mã KHxxxxxx của Kiot)
    "Đối chiếu mã hàng"                 -> bảng mã Amis <-> Kiot (cập nhật mỗi ngày)
    "Trả kết quả (Mẫu xuất hóa đơn)"    -> mẫu Amis (lấy tiêu đề cột từ đây)
Sau khi đối chiếu, tool so sánh tổng số lượng xuất của từng mã Amis với cột "CÓ THỂ XUẤT" trong bảng đối chiếu
và liệt kê các mã bị âm kho trong sheet "Cảnh báo" (bỏ qua cước cuộn -LE, mã "Không VAT", dịch vụ DV*).
Cần cài: pip install pandas openpyxl
"""
import argparse
import re
import sys
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

# ----------------------------------------------------------------------------
# CẤU HÌNH (sửa ở đây nếu quy tắc thay đổi)
# ----------------------------------------------------------------------------
VAT_RATE = 8                  # % thuế GTGT
PRICE_INCLUDES_VAT = True     # Giá trên Kiot đã gồm VAT? (True: tách ngược ra giá trước thuế)
DEFAULT_ADDRESS = "Phường Tân An, Thành phố Cần Thơ"
START_DATE = "2026-11-01"      # chỉ xuất đơn từ ngày này trở đi (đổi bằng --tu-ngay yyyy-mm-dd)
EXPORTED_SHEET = "Đã xuất"     # sheet trong file Danh mục chứa các mã hóa đơn đã xuất (bỏ qua khi xuất lại)
CARRIERS_WAIT_DELIVERY = ["J&T FW", "Viettel Post FW"]   # chỉ xuất khi Trạng thái giao hàng = "Giao thành công"
SKIP_CHANNELS = ["Xuất vật tư đóng gói", "NVBPlay Outlet", "NVBPlay", "NVBPlay - Authentic Sports"]
HONORIFICS = {"anh", "chị", "chú", "cô", "bác", "em", "ông", "bà", "thầy", "cậu", "dì",
              "mợ", "bạn", "dượng", "thím", "mẹ", "cha", "ba", "má", "a", "c"}

# Màu (theo sheet "Các lưu ý")
FILL_HARD = PatternFill("solid", fgColor="FFC000")       # kênh "Hàng khó bán NVBPlay" (vàng cam đậm)
FILL_PINK = PatternFill("solid", fgColor="FFC0CB")       # Người mua hàng = "Khách lẻ" (hồng)
FILL_UNPAID = PatternFill("solid", fgColor="FFE699")    # chưa thanh toán (vàng nhạt)
FILL_PARTIAL = PatternFill("solid", fgColor="F8CBAD")   # thanh toán chưa đủ (cam nhạt)
FONT_RETURN = Font(color="FF0000")                      # có mã trả hàng (chữ đỏ)
FILL_BAD_CODE = PatternFill("solid", fgColor="D9B3FF")  # mã Amis không dùng được, cần xử lý tay (tím)
FILL_NA = PatternFill("solid", fgColor="FFFF00")        # mã hàng đối chiếu ra #N/A / chưa có trong bảng (vàng)
FILL_NOVAT = PatternFill("solid", fgColor="B4C7E7")     # mã hàng đối chiếu ra "Không VAT" (xanh dương nhạt)
FILL_PICKLE = PatternFill("solid", fgColor="A9D08E")    # bóng Pickleball nhiều ĐVT, cần check (xanh lá)
ITEM_FILLS = (FILL_BAD_CODE, FILL_NA, FILL_NOVAT, FILL_PICKLE)

DHG_DEFAULT_COLS = [
    "Chi nhánh", "Mã hóa đơn", "Thời gian", "Mã trả hàng", "Mã khách hàng", "Tên khách hàng", "Điện thoại",
    "Địa chỉ (Khách hàng)", "Bảng giá", "Người bán", "Kênh bán", "Người tạo", "Đối tác giao hàng",
    "Địa chỉ (Người nhận)", "Khu vực (Người nhận)", "Phường/Xã (Người nhận)", "Ghi chú giao hàng", "Ghi chú",
    "Tổng tiền hàng", "Giảm giá hóa đơn", "Thu khác", "Khách cần trả", "Khách đã trả", "Tiền mặt", "Thẻ", "Ví",
    "Chuyển khoản", "Điểm", "Tổng Voucher", "Còn cần thu (COD)", "Thời gian giao hàng", "Trạng thái",
    "Mã số thuế người bán", "Trạng thái giao hàng", "Nhóm hàng", "Mã hàng", "Mã vạch", "Tên hàng", "Thương hiệu",
    "ĐVT", "Ghi chú hàng hóa", "Số lượng", "Đơn giá", "Giảm giá %", "Giảm giá", "Giá bán", "Thành tiền"]  # dự phòng
TEMPLATE_SHEET = "Trả kết quả (Mẫu xuất hóa đơn)"
HEADER_ROW, DATA_ROW = 9, 10

# Mẫu file Amis (sheet "Trả kết quả (Mẫu xuất hóa đơn)") được nhúng sẵn trong tool -> file danh mục không cần chứa sheet này.
# (Nếu file danh mục có sheet đó thì tool vẫn ưu tiên dùng sheet của bạn.)
TEMPLATE_B64 = """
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
"""
STOCK_SHEETS = ("Tồn Kho", "DM tồn kho")   # tên sheet tồn kho được chấp nhận


# ----------------------------------------------------------------------------
# HÀM PHỤ
# ----------------------------------------------------------------------------
def clean_name(raw):
    """Bỏ đại từ xưng hô ở đầu, bỏ nội dung trong ngoặc, viết hoa chữ cái đầu mỗi từ."""
    if raw is None or (isinstance(raw, float) and pd.isna(raw)):
        return ""
    s = re.sub(r"\(.*?\)", " ", str(raw))
    s = re.sub(r"\s+", " ", s).strip()
    words = s.split(" ")
    i = 0
    while i < len(words) - 1 and words[i].lower().strip(".,") in HONORIFICS:
        i += 1
    words = words[i:]
    return " ".join(w[:1].upper() + w[1:].lower() for w in words if w)


def build_address(khu_vuc, phuong_xa):
    """Ghép địa chỉ từ Khu vực + Phường/Xã (người nhận) theo dạng: Phường/Xã, Quận/Huyện, Tỉnh/TP."""
    kv = "" if pd.isna(khu_vuc) else str(khu_vuc).strip()
    px = "" if pd.isna(phuong_xa) else str(phuong_xa).strip()
    parts = []
    if px:
        parts.append(px)
    if " - " in kv:                       # dạng "An Giang - Thành phố Long Xuyên"
        tinh, huyen = [p.strip() for p in kv.rsplit(" - ", 1)]   # tách ở dấu " - " cuối (tỉnh có thể có gạch như "Bà Rịa - Vũng Tàu")
        parts += [huyen, tinh]
    elif kv:
        parts.append(kv)
    return ", ".join(parts)


def load_special_customers(danhmuc_path):
    """Đọc sheet 'Danh mục' -> dict {mã KH Kiot: thông tin khách đặc biệt}."""
    df = pd.read_excel(danhmuc_path, sheet_name="Danh mục", dtype=str)
    df.columns = [c.strip() for c in df.columns]
    out = {}
    for _, r in df.iterrows():
        m = re.search(r"\bKH\d+\b", str(r.iloc[0]))
        if not m:
            continue
        buyer = r["Người mua hàng"]
        out[m.group(0)] = dict(
            ma=str(r["Mã khách hàng"]).strip(),
            ten=str(r["Tên khách hàng"]).strip(),
            diachi=str(r["Địa chỉ"]).strip(),
            mst="" if pd.isna(r["Mã số thuế/CCCD"]) else str(r["Mã số thuế/CCCD"]).strip(),
            nguoimua="" if (pd.isna(buyer) or str(buyer).strip().lower() == "trống") else str(buyer).strip(),
        )
    return out


def _clean(x):
    x = "" if x is None else str(x).strip()
    return "" if x.lower() in ("nan", "#n/a", "none") else x


def load_item_map(path, sheet=None):
    """Đọc bảng đối chiếu mã hàng. Hỗ trợ 2 dạng:
    - Dạng mới (có cột MÃ AMIS, TÊN AMIS, ĐVT, Tồn Amis, TỒN KIOT, CÓ THỂ XUẤT, Mã KIOT):
        + dòng có 'Mã KIOT'  -> mã Kiot -> mã Amis, kèm tồn
        + dòng 'Mã KIOT' trống (khối cũ bên dưới) -> mã Kiot nằm ở cột ĐVT, tên Kiot ở cột TÊN AMIS, không có tồn
    - Dạng cũ (cột 'Mã Amis 1' và 'KIOT 2').
    Trả về (kiot->amis, mã Kiot bị trùng với nhiều mã Amis, tồn theo mã Amis {amis: {ten, ctx}})."""
    xl = pd.ExcelFile(path)
    if sheet is None or sheet not in xl.sheet_names:
        sheet = "Đối chiếu mã hàng" if "Đối chiếu mã hàng" in xl.sheet_names else xl.sheet_names[0]
    raw = pd.read_excel(path, sheet_name=sheet, header=None, dtype=str, keep_default_na=False)
    hdr, layout = None, None
    for i in range(min(10, len(raw))):
        vals = [str(x).strip() for x in raw.iloc[i]]
        if "Mã KIOT" in vals and "MÃ AMIS" in vals:
            hdr, layout = i, "new"; break
        if "KIOT 2" in vals:
            hdr, layout = i, "old"; break
        low = [v.lower() for v in vals]
        if "mã amis" in low and "kiot" in low:
            hdr, layout = i, "simple"; break
    if hdr is None:
        sys.exit(f"Sheet '{sheet}' trong {Path(path).name} không đúng cấu trúc bảng đối chiếu.")
    df = raw.iloc[hdr + 1:].copy()
    df.columns = [str(x).strip() for x in raw.iloc[hdr]]

    pairs, stock = [], {}
    if layout == "simple":
        ka = [c for c in df.columns if c.lower() == "mã amis"][0]
        kk = [c for c in df.columns if c.lower() == "kiot"][0]
        for a_, k_ in zip(df[ka], df[kk]):
            if _clean(k_):
                pairs.append((_clean(k_), str(a_).strip()))
    elif layout == "old":
        for a_, k_ in zip(df["Mã Amis 1"], df["KIOT 2"]):
            if _clean(k_):
                pairs.append((_clean(k_), str(a_).strip()))
    else:
        for _, r in df.iterrows():
            amis, kiot = _clean(r["MÃ AMIS"]), _clean(r["Mã KIOT"])
            ctx = _clean(r["CÓ THỂ XUẤT"])
            if not ctx and amis and (_clean(r["Tồn Amis"]) or _clean(r["TỒN KIOT"])):
                # file chưa được Excel tính lại công thức -> tự tính: nếu TỒN KIOT <= Tồn Amis thì Tồn Amis - TỒN KIOT, ngược lại 0
                try:
                    _ta, _tk = float(_clean(r["Tồn Amis"]) or 0), float(_clean(r["TỒN KIOT"]) or 0)
                    ctx = str(_ta - _tk if _tk <= _ta else 0)
                except ValueError:
                    pass
            raw_kiot = str(r["Mã KIOT"]).strip()
            if kiot:                                   # khối mới: Mã KIOT -> MÃ AMIS (+ tồn)
                pairs.append((kiot, amis))
            elif raw_kiot == "" and not ctx and _clean(r["ĐVT"]):
                # khối cũ (Mã KIOT trống hẳn, không có tồn): mã Kiot nằm ở cột ĐVT
                pairs.append((_clean(r["ĐVT"]), amis))
            # dòng có Mã KIOT = #N/A: mặt hàng Amis chưa có mã Kiot -> chỉ lấy tồn, không tạo cặp map
            if amis and ctx and amis not in stock:
                try:
                    stock[amis] = {"ten": _clean(r["TÊN AMIS"]), "ctx": float(ctx)}
                except ValueError:
                    pass
    seen, conflicts, out = {}, set(), {}
    for k_, a_ in pairs:                               # dòng đứng trước được ưu tiên
        if k_ in seen and seen[k_] != a_:
            conflicts.add(k_)
        seen.setdefault(k_, a_)
    return seen, sorted(conflicts), stock


VALID_CODE = re.compile(r"^[A-Za-z0-9._\-]+$")
# Các "mã" Amis không theo dạng mã thông thường nhưng vẫn là mã dùng được (không cần cảnh báo)
OK_SPECIAL = {"không vat": "Không VAT"}


def pick_customer(inv, special):
    """Trả về (mã KH, tên KH, địa chỉ, người mua, MST) cho 1 hóa đơn (inv = dòng đầu của hóa đơn)."""
    doitac = str(inv.get("Đối tác giao hàng") or "")
    ghichu = str(inv.get("Ghi chú") or "")
    the = inv.get("Thẻ") or 0
    makh = str(inv.get("Mã khách hàng") or "").strip()

    if doitac == "J&T FW":
        return ("KH.JNT", "Bán cho người tiêu dùng qua J&t Express",
                build_address(inv["Khu vực (Người nhận)"], inv["Phường/Xã (Người nhận)"]),
                clean_name(inv["Người nhận"]), "")
    if doitac == "Viettel Post FW":
        return ("KH.VIETTEL", "Bán cho người tiêu dùng qua Viettel Post",
                build_address(inv["Khu vực (Người nhận)"], inv["Phường/Xã (Người nhận)"]),
                clean_name(inv["Người nhận"]), "")
    name = clean_name(inv["Tên khách hàng"])
    if the and the > 0:
        return ("KH.MPOS", "Bán cho người tiêu dùng thanh toán qua Mpos", DEFAULT_ADDRESS, name, "")
    if "appotapay" in ghichu.lower():
        return ("KH.APPOTA", "Bán cho người tiêu dùng thanh toán qua Appotapay", DEFAULT_ADDRESS, name, "")
    if "fundiin" in ghichu.lower():
        return ("KH.FUNDIIN", "Bán cho người tiêu dùng thanh toán qua Fundiin", DEFAULT_ADDRESS, name, "")
    if makh in special:
        s = special[makh]
        return (s["ma"], s["ten"], s["diachi"], s["nguoimua"], s["mst"])
    return ("NVB.LE", "Bán cho người tiêu dùng tại cửa hàng", DEFAULT_ADDRESS, name, "")


def allocate_discount(lines, discount):
    """Phân bổ giảm giá cả hóa đơn vào các dòng theo tỷ lệ thành tiền; dòng cuối nhận phần dư."""
    gross = [float(x) for x in lines["Thành tiền"]]
    total = sum(gross)
    if not discount or total <= 0:
        return gross
    out, used = [], 0
    last = max(i for i, g in enumerate(gross) if g > 0)
    for i, g in enumerate(gross):
        if g <= 0:
            out.append(g)
        elif i == last:
            out.append(g - (discount - used))
        else:
            d = round(discount * g / total)
            used += d
            out.append(g - d)
    return out


# ----------------------------------------------------------------------------
# CHÍNH
# ----------------------------------------------------------------------------
def _norm(name):
    """Bỏ dấu, bỏ khoảng trắng/gạch dưới, viết thường để so tên file linh hoạt."""
    import unicodedata
    n = unicodedata.normalize("NFD", str(name)).replace("đ", "d").replace("Đ", "D")
    n = "".join(c for c in n if unicodedata.category(c) != "Mn")
    return re.sub(r"[^a-z0-9]", "", n.lower())


def find_danhmuc(folder):
    """File danh mục = file .xlsx trong thư mục có đủ 2 sheet 'Danh mục' và 'Đối chiếu mã hàng' (tên file gì cũng được,
    ví dụ 'Data xuất 03.11'). Nhiều file thì lấy file mới nhất."""
    c = []
    for f in folder.glob("*.xlsx"):
        n = _norm(f.stem)
        if f.name.startswith("~$") or n.startswith("amis") or n.startswith("xhd") or "kiot" in n and "danhmuc" not in n:
            continue
        try:
            wb_ = load_workbook(f, read_only=True)
            names = {x.strip() for x in wb_.sheetnames}
            wb_.close()
        except Exception:
            continue
        if {"Danh mục", "Đối chiếu mã hàng"} <= names:
            c.append(f)
    return max(c, key=lambda f: f.stat().st_mtime) if c else None


def find_kiot(folder):
    c = [f for f in folder.glob("*.xlsx")
         if "kiot" in _norm(f.stem) and "danhmuc" not in _norm(f.stem)
         and not _norm(f.stem).startswith(("amis", "xhd")) and not f.name.startswith("~$")]
    return max(c, key=lambda f: f.stat().st_mtime) if c else None


def wb_names(path):
    return pd.ExcelFile(path).sheet_names


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("kiot", nargs="?", default=None, help="File chi tiết Kiot (bỏ trống: tự lấy file Kiot mới nhất trong thư mục)")
    ap.add_argument("--danhmuc", default=None)
    ap.add_argument("--doichieu", default=None, help="File riêng chứa bảng đối chiếu mã hàng (tuỳ chọn)")
    ap.add_argument("--out", default=None)
    ap.add_argument("--ngay-kiot", action="store_true",
                    help="Dùng ngày hóa đơn trong Kiot làm ngày hạch toán (mặc định: công thức =TODAY() như mẫu)")
    ap.add_argument("--tu-ngay", default=START_DATE, help="Chỉ xuất đơn từ ngày này (yyyy-mm-dd), mặc định " + START_DATE)
    a = ap.parse_args()

    here = Path(__file__).resolve().parent
    if not a.kiot:
        f = find_kiot(here)
        if not f:
            sys.exit("Không tìm thấy file Kiot trong thư mục tool (tên file cần có chữ 'Kiot').")
        a.kiot = str(f)
        print(f"Tự chọn file Kiot: {f.name}")
    danhmuc = Path(a.danhmuc) if a.danhmuc else find_danhmuc(here)
    if not danhmuc or not danhmuc.exists():
        sys.exit("Không tìm thấy file danh mục (file Excel có 2 sheet 'Danh mục' và 'Đối chiếu mã hàng') cùng thư mục với tool. Dùng --danhmuc <đường dẫn>.")

    special = load_special_customers(danhmuc)
    if "Đối chiếu mã hàng" in pd.ExcelFile(a.kiot).sheet_names:
        map_file = a.kiot; src_map = f"sheet trong {Path(a.kiot).name}"
    elif a.doichieu:
        map_file = a.doichieu; src_map = Path(a.doichieu).name
    else:
        map_file = danhmuc; src_map = f"{danhmuc.name}"
    item_map, map_conflicts, stock = load_item_map(map_file, "Đối chiếu mã hàng")
    # Tồn kho: ưu tiên sheet "DM tồn kho" (trong file Kiot, file đối chiếu hoặc file danh mục)
    for f in (a.kiot, map_file, danhmuc):
        _sn = [x for x in STOCK_SHEETS if x in pd.ExcelFile(f).sheet_names]
        if _sn:
            stock = load_item_map(f, _sn[0])[2]; break

    kiot = pd.read_excel(a.kiot, sheet_name=0)
    kiot_raw = pd.read_excel(a.kiot, sheet_name=0)      # dữ liệu gốc (chưa lọc) để đưa vào sheet "ĐH gốc"
    # ---- lọc: chỉ lấy đơn từ ngày --tu-ngay và bỏ các đơn đã có trong sheet "Đã xuất" của file Danh mục
    exported, no_need = set(), set()
    if EXPORTED_SHEET in wb_names(danhmuc):
        _ex = pd.read_excel(danhmuc, sheet_name=EXPORTED_SHEET, header=None, dtype=str)
        for row_ in _ex.values.tolist():                # mỗi dòng: mã HĐ + (tuỳ chọn) ghi chú / ngày xuất
            txt_ = [v for v in row_ if isinstance(v, str)]
            codes_ = {c_ for v in txt_ for c_ in (x_.rstrip(".") for x_ in re.findall(r"HD[\w.]+", v.strip().upper()))}
            exported.update(codes_)
            if any("khongcanxuat" in _norm(v) for v in txt_):    # ghi "Không cần xuất" -> đơn không cần xuất HĐ
                no_need.update(codes_)
    else:
        print(f"(Chưa có sheet '{EXPORTED_SHEET}' trong file danh mục -> coi như chưa xuất đơn nào)")
    t0 = pd.Timestamp(a.tu_ngay)
    # đơn ĐÃ XUẤT ở những ngày trước mà nay Kiot có mã trả hàng (khách đổi/trả) -> không xuất lại, báo để xử lý tay
    exp_ret = []
    if exported and "Mã trả hàng" in kiot.columns:
        _r = kiot[kiot["Mã hóa đơn"].astype(str).str.strip().str.upper().isin(exported - no_need) & kiot["Mã trả hàng"].notna()
                  & (kiot["Mã trả hàng"].astype(str).str.strip() != "")]
        for m_, g_ in _r.groupby("Mã hóa đơn", sort=False):
            h_ = g_.iloc[0]
            exp_ret.append([m_, ", ".join(sorted({str(x).strip() for x in g_["Mã trả hàng"]})),
                            pd.Timestamp(h_["Thời gian"]).strftime("%d/%m/%Y"), str(h_.get("Tên khách hàng") or ""),
                            float(pd.to_numeric(h_.get("Khách cần trả"), errors="coerce") or 0)])
    if exp_ret:
        print("!!! ĐƠN ĐÃ XUẤT TRƯỚC ĐÓ NHƯNG NAY CÓ MÃ TRẢ HÀNG (khách đổi/trả, cần xử lý tay, tool KHÔNG xuất lại):")
        for x in exp_ret:
            print(f"  - {x[0]} | trả hàng {x[1]} | {x[2]} | {x[3]} | {x[4]:,.0f}")
    def _keep(df):
        d = pd.to_datetime(df["Thời gian"], errors="coerce", dayfirst=True)
        # đơn giao qua J&T FW / Viettel Post FW chỉ xuất khi trạng thái giao hàng = "Giao thành công"
        dt = df["Đối tác giao hàng"].astype(str).str.strip()
        chua_giao = dt.isin(CARRIERS_WAIT_DELIVERY) & (df["Trạng thái giao hàng"].astype(str).str.strip() != "Giao thành công")
        return df[(d >= t0) & ~chua_giao & ~df["Mã hóa đơn"].astype(str).str.strip().str.upper().isin(exported)].copy()
    n_all = kiot["Mã hóa đơn"].nunique()
    _d = pd.to_datetime(kiot["Thời gian"], errors="coerce", dayfirst=True)
    _hold = kiot[(_d >= t0) & kiot["Đối tác giao hàng"].astype(str).str.strip().isin(CARRIERS_WAIT_DELIVERY)
                 & (kiot["Trạng thái giao hàng"].astype(str).str.strip() != "Giao thành công")]
    if not _hold.empty:
        print(f"Chưa xuất {_hold['Mã hóa đơn'].nunique()} đơn J&T/Viettel chưa 'Giao thành công' (sẽ xuất ở lần sau): "
              + ", ".join(list(_hold["Mã hóa đơn"].unique())[:15]) + (" ..." if _hold["Mã hóa đơn"].nunique() > 15 else ""))
    kiot_all = kiot.copy()                             # toàn bộ đơn trong file Kiot (để lập bảng tổng quan, kể cả đơn không xuất)
    kiot, kiot_raw = _keep(kiot), _keep(kiot_raw)
    if no_need:
        print(f"Có {len(no_need)} mã được bạn đánh dấu 'Không cần xuất' trong sheet '{EXPORTED_SHEET}' -> bỏ qua, không xuất.")
    print(f"Lọc đơn từ {t0:%d/%m/%Y}: giữ {kiot['Mã hóa đơn'].nunique()}/{n_all} đơn; bỏ qua {len(exported)} mã trong sheet '{EXPORTED_SHEET}'.")
    if kiot.empty:
        sys.exit(f"Không có đơn mới nào cần xuất (từ {t0:%d/%m/%Y}, chưa có trong sheet '{EXPORTED_SHEET}').")

    for c in ("Thẻ", "Khách cần trả", "Khách đã trả", "Giảm giá hóa đơn"):
        kiot[c] = pd.to_numeric(kiot[c], errors="coerce").fillna(0)
    kiot["Mã hàng"] = kiot["Mã hàng"].astype(str).str.strip()

    skipped = kiot[kiot["Kênh bán"].isin(SKIP_CHANNELS)]
    kiot = kiot[~kiot["Kênh bán"].isin(SKIP_CHANNELS)].copy()
    # (Đã bỏ quy tắc loại dòng "Dịch vụ đan lưới vợt" giá 0: nay vẫn xuất như các dòng khác, giá 0 -> Hàng khuyến mại = Có)
    if kiot.empty:
        sys.exit("Không còn hóa đơn nào cần xuất sau khi lọc kênh bán.")

    # ---- mở mẫu Amis, xác định vị trí cột theo tên tiêu đề
    _no_need_here = sorted({str(x) for x in kiot_all["Mã hóa đơn"] if str(x).strip().upper() in no_need})
    wb = load_workbook(danhmuc)
    if TEMPLATE_SHEET not in wb.sheetnames:            # danh mục gọn: dùng mẫu nhúng sẵn trong tool
        import base64, io
        wb_tpl = load_workbook(io.BytesIO(base64.b64decode("".join(TEMPLATE_B64.split()))))
        wb = wb_tpl
    dhg_cols, dhg_sum = list(DHG_DEFAULT_COLS), {"Số lượng", "Thành tiền"}
    if "ĐH gốc" in wb.sheetnames:                      # sheet mẫu: dòng 2 = tên cột cần lấy, dòng 1 = ô tổng SUBTOTAL
        sh = wb["ĐH gốc"]
        cols = [str(c.value).strip() for c in sh[2] if c.value]
        if cols:
            dhg_cols = cols
            dhg_sum = {str(sh.cell(2, c.column).value).strip() for c in sh[1]
                       if isinstance(c.value, str) and c.value.upper().startswith("=SUBTOTAL")
                       and sh.cell(2, c.column).value}
    for n in wb.sheetnames:
        if n != TEMPLATE_SHEET:
            del wb[n]
    ws = wb[TEMPLATE_SHEET]
    col = {str(c.value).strip(): c.column for c in ws[HEADER_ROW] if c.value}
    ncols = ws.max_column
    for c in range(1, ncols + 1):                      # xóa dòng ví dụ
        ws.cell(DATA_ROW, c).value = None

    def put(r, name, val, fmt=None):
        cell = ws.cell(r, col[name], val)
        if fmt:
            cell.number_format = fmt
        return cell

    warnings = {"unmapped": [], "badcode": [], "unpaid": [], "partial": [], "return": [],
                "processing": [], "hardsell": [], "amkho": [], "khongton": [], "khongvat": [], "le": [], "khachle": [], "pickle": [], "conflict": map_conflicts}
    stock_lines = []   # (mã Kiot, tên Kiot, mã Amis, SL, mã hóa đơn) các dòng cần check tồn
    detail_lines = []  # (loại, mã hóa đơn, mã Kiot, tên hàng, ghi chú) các dòng hàng cần kiểm tra -> bảng chi tiết ở sheet Cảnh báo
    order_notes = []   # (loại, mã hóa đơn, người mua, chi tiết) các đơn cần chú ý
    flagged_lines = {}      # {(mã hóa đơn, mã Kiot): [lý do]}  # (mã hóa đơn, mã Kiot) các dòng có mã cần xem lại -> tô chữ đỏ ở sheet "ĐH gốc"
    order_totals = []   # tổng tiền mỗi đơn (theo đúng các dòng đã đưa vào file xuất)
    r = DATA_ROW
    for mahd, g in kiot.groupby("Mã hóa đơn", sort=False):
        g = g.reset_index(drop=True)
        head = g.iloc[0]
        ngay = pd.Timestamp(head["Thời gian"]).normalize().to_pydatetime()
        makh, tenkh, diachi, nguoimua, mst = pick_customer(head, special)

        nets_gross = allocate_discount(g, head["Giảm giá hóa đơn"])
        need, paid = head["Khách cần trả"], head["Khách đã trả"]
        cur = {"mahd": mahd, "bhl": re.sub(r"^HD", "BHL", mahd), "kh": makh, "nguoimua": nguoimua,
               "sl": 0, "ck": 0, "net": 0, "vat": 0, "need": need, "paid": paid,
               "ghichu": ""}
        order_totals.append(cur)
        # đơn Kiot đã thu đủ bằng tiền mặt (không có thẻ/chuyển khoản/ví/điểm/voucher) -> Thu tiền ngay - Tiền mặt
        _amt = lambda c: (lambda v: float(v) if pd.notna(v) else 0.0)(pd.to_numeric(head.get(c), errors="coerce"))
        cash_full = (need > 0 and paid >= need and _amt("Tiền mặt") > 0 and
                     all(_amt(c) <= 0 for c in ("Thẻ", "Chuyển khoản", "Ví", "Điểm", "Tổng Voucher")))
        fill = None
        if need > 0 and paid <= 0:
            fill = FILL_UNPAID; warnings["unpaid"].append(mahd)
            order_notes.append(("Đơn chưa thanh toán", mahd, nguoimua, f"Cần trả {need:,.0f} - đã trả 0"))
        elif 0 < paid < need:
            fill = FILL_PARTIAL; warnings["partial"].append(mahd)
            order_notes.append(("Đơn thanh toán chưa đủ", mahd, nguoimua, f"Cần trả {need:,.0f} - đã trả {paid:,.0f} - còn thiếu {need - paid:,.0f}"))
        if str(head["Kênh bán"]).strip() == "Hàng khó bán NVBPlay":   # vẫn xuất nhưng cảnh báo + tô màu cả dòng
            fill = FILL_HARD; warnings["hardsell"].append(mahd)
            order_notes.append(("Đơn kênh 'Hàng khó bán NVBPlay'", mahd, nguoimua, "Vẫn xuất, tô vàng cam đậm"))
        is_return = pd.notna(head["Mã trả hàng"]) and str(head["Mã trả hàng"]).strip() != ""
        if is_return:
            warnings["return"].append(f"{mahd} ({head['Mã trả hàng']})")
            order_notes.append(("Đơn có mã trả hàng", mahd, nguoimua, f"Mã trả hàng: {head['Mã trả hàng']}"))
        if str(head["Trạng thái"]) != "Hoàn thành":
            warnings["processing"].append(f"{mahd} ({head['Trạng thái']})")
            order_notes.append(("Đơn chưa 'Hoàn thành' (vẫn xuất)", mahd, nguoimua, f"Trạng thái Kiot: {head['Trạng thái']}"))

        for i, line in g.iterrows():
            sl = line["Số lượng"]
            gross = nets_gross[i]
            if PRICE_INCLUDES_VAT:
                net = round(gross / (1 + VAT_RATE / 100))
            else:
                net = round(gross)
            if PRICE_INCLUDES_VAT:
                vat = round(gross) - net    # thuế = tiền Kiot thu - tiền trước thuế => tổng dòng khớp Kiot tuyệt đối
            else:
                vat = round(net * VAT_RATE / 100)
            dongia = round(net / sl, 2) if sl else 0

            kiot_code = line["Mã hàng"]
            amis = item_map.get(kiot_code)
            dvt = None                      # ĐVT mặc định để trống, chỉ điền với các trường hợp đã lưu ý
            item_fill, item_note = None, None
            why = []                        # lý do lỗi của dòng này -> cột ghi chú ở sheet "ĐH gốc"
            if amis is None or amis.upper() == "#N/A" or amis == "":
                item_fill = FILL_NA
                why.append("Mã hàng #N/A: chưa có trong bảng 'Đối chiếu mã hàng' - cần bổ sung mã Amis (ô vàng)")
                warnings["unmapped"].append(f"{mahd}: {kiot_code} - {line['Tên hàng']}")
                detail_lines.append(("Mã hàng #N/A / chưa có trong bảng đối chiếu", mahd, kiot_code, line["Tên hàng"], "Bổ sung mã vào sheet 'Đối chiếu mã hàng'"))
                ma_out = kiot_code
            elif amis.lower().replace(" ", "") == "khôngvat":
                if kiot_code.upper().endswith("-LE"):      # cước cuộn: bỏ -LE, ĐVT = Tép
                    ma_out, dvt = kiot_code[:-3], "Tép"
                    warnings["le"].append(mahd)
                else:
                    ma_out, item_fill = "Không VAT", FILL_NOVAT
                    why.append("Mã đối chiếu là 'Không VAT' - xuất mã 'Không VAT' (ô xanh dương)")
                    warnings["khongvat"].append(f"{mahd}: {kiot_code} - {line['Tên hàng']}")
                    detail_lines.append(("Mã đối chiếu là 'Không VAT'", mahd, kiot_code, line["Tên hàng"], "Xuất mã 'Không VAT' (ô xanh dương)"))
            else:
                ma_out = amis
                if VALID_CODE.match(amis):
                    stock_lines.append((kiot_code, str(line["Tên hàng"]), amis, sl, mahd))
                if not VALID_CODE.match(amis):
                    item_fill = FILL_BAD_CODE
                    why.append(f"Mã Amis không dùng được ('{amis}') - cần xử lý tay (ô tím)")
                    warnings["badcode"].append(f"{mahd}: {kiot_code} -> '{amis}' - {line['Tên hàng']}")
                    detail_lines.append(("Mã Amis không dùng được", mahd, kiot_code, line["Tên hàng"], f"Đối chiếu ra '{amis}' - cần xử lý tay (ô tím)"))
            if "bóng pickleball" in str(line["Tên hàng"]).lower():
                item_fill = FILL_PICKLE
                why.append(f"Bóng Pickleball - check đơn vị tính (ĐVT Kiot: {line['ĐVT']}) (ô xanh lá)")
                warnings["pickle"].append(f"{mahd}: {kiot_code} - {line['Tên hàng']} (ĐVT Kiot: {line['ĐVT']})")
                detail_lines.append(("Bóng Pickleball - check đơn vị tính", mahd, kiot_code, line["Tên hàng"], f"ĐVT Kiot: {line['ĐVT']}"))

            put(r, "Hình thức bán hàng", "Bán hàng hóa trong nước")
            put(r, "Phương thức thanh toán", "Thu tiền ngay - Tiền mặt" if cash_full else "Chưa thu tiền")
            for k in ("Kiêm phiếu xuất kho", "Lập kèm hóa đơn", "Hóa đơn từ máy tính tiền"):
                put(r, k, "Có")
            put(r, "Đã lập hóa đơn", "Đã lập")
            gl = get_column_letter(col["Ngày hạch toán (*)"])
            put(r, "Ngày hạch toán (*)", ngay if a.ngay_kiot else "=TODAY()", "dd/mm/yyyy")
            put(r, "Ngày chứng từ", f"={gl}{r}", "dd/mm/yyyy")
            put(r, "Ngày hóa đơn", f"={gl}{r}", "dd/mm/yyyy")
            put(r, "Mã hóa đơn", mahd)
            put(r, "Số chứng từ (*)", re.sub(r"^HD", "BHL", mahd))
            put(r, "Số phiếu xuất", re.sub(r"^HD", "XKL", mahd))
            put(r, "Hình thức thanh toán", "TM/CK")
            put(r, "Mã khách hàng", makh)
            put(r, "Tên khách hàng", tenkh)
            put(r, "Địa chỉ", diachi)
            put(r, "Người mua hàng", nguoimua)
            put(r, "Mã số thuế", mst)
            put(r, "Diễn giải/Lý do nộp", f"Bán hàng {tenkh}")
            put(r, "Lý do xuất", f"Xuất kho bán hàng {tenkh}")
            put(r, "Mã hàng", ma_out)               # Tên hàng để trống: Amis tự hiện khi nhập
            _c = lambda n: get_column_letter(col[n])
            put(r, "Hàng khuyến mại", "Có" if net == 0 else None)
            put(r, "TK Tiền/Chi phí/Nợ (*)", "1111" if cash_full else "131")
            put(r, "TK Doanh thu/Có (*)", "5111")
            put(r, "ĐVT", dvt)
            put(r, "Số lượng", sl)
            # Thành tiền là ô nhập (giữ nguyên khi sửa số lượng); Đơn giá = Thành tiền / Số lượng nên sửa SL thì đơn giá tự đổi;
            # Tiền thuế = Thành tiền x % thuế nên sửa thành tiền thì thuế đổi theo
            put(r, "Thành tiền", net, "#,##0")
            cur["sl"] += sl; cur["net"] += net; cur["vat"] += vat
            _sl, _dg, _tt, _pt = (f"{_c(n)}{r}" for n in ("Số lượng", "Đơn giá", "Thành tiền", "% thuế GTGT"))
            put(r, "Đơn giá", f"=IF({_sl}=0,0,ROUND({_tt}/{_sl},2))", "#,##0.00")
            put(r, "% thuế GTGT", VAT_RATE)
            _off = int(vat - int(net * VAT_RATE / 100 + 0.5))     # chênh 0/±1đ để tổng dòng khớp đúng số tiền Kiot thu
            put(r, "Tiền thuế GTGT", f"=ROUND({_tt}*{_pt}/100,0)" + (f"{_off:+d}" if _off else ""), "#,##0")
            put(r, "TK thuế GTGT", "33311")
            put(r, "Mã kho", "NVB")
            put(r, "TK giá vốn", "632")
            put(r, "TK Kho", "156")

            for c in range(1, ncols + 1):
                cell = ws.cell(r, c)
                if fill:
                    cell.fill = fill
                if is_return:
                    cell.font = FONT_RETURN
            if str(nguoimua).strip().lower() == "khách lẻ":
                if mahd not in warnings["khachle"]:
                    warnings["khachle"].append(mahd)
            if item_fill:                        # màu theo mã hàng: chỉ tô ô Mã hàng + ĐVT để không đè màu của đơn
                ws.cell(r, col["Mã hàng"]).fill = item_fill
                ws.cell(r, col["ĐVT"]).fill = item_fill
                flagged_lines.setdefault((mahd, str(kiot_code).strip()), [])
                for w_ in why:
                    if w_ not in flagged_lines[(mahd, str(kiot_code).strip())]:
                        flagged_lines[(mahd, str(kiot_code).strip())].append(w_)
            r += 1

    # ---- bật sẵn bộ lọc ở dòng tiêu đề của sheet up Amis
    if r > DATA_ROW:
        ws.auto_filter.ref = f"A{HEADER_ROW}:{get_column_letter(ncols)}{r - 1}"

    # ---- ô tổng theo mẫu: AI7 tổng số lượng, AK7 tổng thành tiền, AS1 tổng thành tiền sau thuế
    last = r - 1
    cl = lambda name: get_column_letter(col[name])
    sub = lambda name: f"SUBTOTAL(9,{cl(name)}{DATA_ROW}:{cl(name)}{last})"   # SUBTOTAL: lọc dòng thì tổng đổi theo
    ws.cell(7, col["Số lượng"]).value = "=" + sub("Số lượng")
    ws.cell(7, col["Thành tiền"]).value = "=" + sub("Thành tiền")
    ws.cell(1, col["% thuế GTGT"]).value = "=" + sub("Thành tiền") + "+" + sub("Tiền thuế GTGT")
    for cc in (ws.cell(7, col["Số lượng"]), ws.cell(7, col["Thành tiền"]), ws.cell(1, col["% thuế GTGT"])):
        cc.number_format = "#,##0"

    # ---- kiểm tra tồn (âm kho) theo mã Amis, so với cột CÓ THỂ XUẤT
    agg = {}
    for kc, tk, ac, q, mh in stock_lines:
        e = agg.setdefault(ac, {"kiot": {}, "sl": 0, "od": {}})
        e["kiot"].setdefault(kc, tk)
        e["sl"] += q
        e["od"][mh] = e["od"].get(mh, 0) + q
    neg_rows, nostock_rows = [], []
    for ac, e in agg.items():
        kcodes = ", ".join(e["kiot"].keys())
        knames = " | ".join(e["kiot"].values())
        od = [(m_, q_) for m_, q_ in e["od"].items()]
        if ac in stock:
            ctx = stock[ac]["ctx"]
            if e["sl"] > ctx:
                neg_rows.append([kcodes, knames, e["sl"], ctx, ctx - e["sl"], stock[ac]["ten"], ac, od])
        elif not ac.upper().startswith("DV") and ac.upper() not in ("STICKER",):
            nostock_rows.append([kcodes, knames, e["sl"], None, None, "(không có trong bảng tồn)", ac, od])
    neg_rows.sort(key=lambda x: x[4])
    warnings["amkho"] = [f"{x[6]} ({x[4]:g})" for x in neg_rows]
    warnings["khongton"] = [x[6] for x in nostock_rows]

    # ---- sheet cảnh báo (trình bày theo mức độ, có mã đơn hàng chi tiết)
    from openpyxl.styles import Alignment, Border, Side
    wsw = wb.create_sheet("Cảnh báo")
    wsw.sheet_view.showGridLines = False
    thin = Side(style="thin", color="BFBFBF"); box = Border(left=thin, right=thin, top=thin, bottom=thin)
    wrap = Alignment(wrap_text=True, vertical="top")
    LV = {"RED": ("CẦN XỬ LÝ", "F8CBAD", "C00000"), "ORG": ("CẦN KIỂM TRA", "FFE699", "7F6000"),
          "BLU": ("THÔNG TIN", "DDEBF7", "1F4E78"), "OK": ("OK", "E2EFDA", "548235")}
    for colL, wd in zip("ABCDEFGHI", (16, 44, 34, 16, 34, 11, 12, 12, 34)):
        wsw.column_dimensions[colL].width = wd

    def band(row, text, color="1F4E78"):
        wsw.cell(row, 1, text).font = Font(bold=True, size=12, color="FFFFFF")
        for j in range(1, 10):
            wsw.cell(row, j).fill = PatternFill("solid", fgColor=color)
        return row + 1

    def head_row(row, heads):
        for j, h in enumerate(heads, start=1):
            c = wsw.cell(row, j, h)
            c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="D9D9D9"); c.border = box
            c.alignment = Alignment(wrap_text=True, vertical="center")
        return row + 1

    def put_row(row, vals, red_cols=()):
        for j, v in enumerate(vals, start=1):
            c = wsw.cell(row, j, v); c.border = box; c.alignment = wrap
            if j in red_cols:
                c.font = Font(bold=True, color="C00000")
        return row + 1

    def orders_txt(od):
        return "\n".join(f"{m_}  (SL {q_:g})" for m_, q_ in od)

    wr = 1
    wsw.cell(wr, 1, "BÁO CÁO CẢNH BÁO").font = Font(bold=True, size=16, color="1F4E78"); wr += 1
    wsw.cell(wr, 1, f"Đơn xuất lần này: {kiot['Mã hóa đơn'].nunique()}  |  Dòng hàng: {r - DATA_ROW}  |  "
                    f"Từ ngày {t0:%d/%m/%Y}  |  Tạo lúc {pd.Timestamp.now():%d/%m/%Y %H:%M}").font = Font(italic=True, color="595959")
    wr += 2

    # --- 1. Tổng quan theo mức độ
    wr = band(wr, "1. TỔNG QUAN - mục có màu đỏ/cam cần xem trước, mục xanh lá là không có vấn đề")
    wr = head_row(wr, ["Mức độ", "Nội dung", "Số lượng", "", "Mã đơn / mã hàng liên quan"])
    ov = [
        ("RED", "ÂM KHO - mã hàng xuất vượt 'CÓ THỂ XUẤT' (xem mục 2)", len(neg_rows), [f"{x[6]} ({x[4]:g})" for x in neg_rows]),
        ("RED", "Đơn ĐÃ XUẤT trước đó nhưng nay có mã trả hàng (xem mục 3)", len(exp_ret), [x[0] for x in exp_ret]),
        ("RED", "Mã hàng #N/A / chưa có trong bảng đối chiếu (ô vàng)", len(warnings["unmapped"]), warnings["unmapped"]),
        ("RED", "Mã Amis không dùng được - xử lý tay (ô tím)", len(warnings["badcode"]), warnings["badcode"]),
        ("RED", "Mã Kiot trùng nhiều mã Amis trong bảng đối chiếu", len(warnings["conflict"]), [str(x) for x in warnings["conflict"]]),
        ("RED", "Đơn chưa thanh toán (tô vàng)", len(warnings["unpaid"]), warnings["unpaid"]),
        ("RED", "Đơn thanh toán chưa đủ (tô cam)", len(warnings["partial"]), warnings["partial"]),
        ("RED", "Đơn có mã trả hàng (chữ đỏ)", len(warnings["return"]), warnings["return"]),
        ("ORG", "Đơn J&T/Viettel chưa 'Giao thành công' - chưa xuất, lần sau tự xuất", _hold["Mã hóa đơn"].nunique(), list(_hold["Mã hóa đơn"].unique())),
        ("ORG", "Đơn trạng thái khác 'Hoàn thành' (vẫn xuất)", len(warnings["processing"]), warnings["processing"]),
        ("ORG", "Đơn kênh 'Hàng khó bán NVBPlay' (vẫn xuất, tô vàng cam đậm)", len(warnings["hardsell"]), warnings["hardsell"]),
        ("ORG", "Mã hàng đối chiếu là 'Không VAT' (ô xanh dương)", len(warnings["khongvat"]), warnings["khongvat"]),
        ("ORG", "Bóng Pickleball cần check đơn vị tính (ô xanh lá)", len(warnings["pickle"]), warnings["pickle"]),
        ("ORG", "Mã Amis chưa có trong bảng tồn - không check được âm kho (xem mục 2)", len(nostock_rows), [x[6] for x in nostock_rows]),
        ("BLU", "Người mua hàng là 'Khách Lẻ' (ô hồng)", len(warnings["khachle"]), warnings["khachle"]),
        ("BLU", "Cước cuộn -LE đã đổi mã gốc + ĐVT Tép (không cần xử lý)", len(warnings["le"]), warnings["le"]),
        ("BLU", "Đơn đánh dấu 'Không cần xuất' ở sheet 'Đã xuất' (có trong file Kiot lần này)",
         len(_no_need_here), _no_need_here),
        ("BLU", "Hóa đơn bỏ qua (kênh không xuất HĐ)", skipped["Mã hóa đơn"].nunique(), list(skipped["Mã hóa đơn"].unique())),
    ]
    ov.sort(key=lambda x: (x[2] == 0, ["RED", "ORG", "BLU"].index(x[0])))     # mục có vấn đề lên trước
    for lv, label, n, items in ov:
        key = lv if n else "OK"
        txt, bg, fg = LV[key]
        wsw.cell(wr, 1, txt).fill = PatternFill("solid", fgColor=bg)
        wsw.cell(wr, 1).font = Font(bold=True, color=fg)
        wsw.cell(wr, 2, label); wsw.cell(wr, 3, n)
        wsw.cell(wr, 3).font = Font(bold=True, color=fg if n else "7F7F7F")
        wsw.cell(wr, 3).alignment = Alignment(horizontal="center", vertical="top")
        wsw.cell(wr, 5, (", ".join(map(str, items[:40])) + (f" ... (+{len(items) - 40})" if len(items) > 40 else "")) if n else "")
        wsw.merge_cells(start_row=wr, start_column=5, end_row=wr, end_column=9)
        for j in range(1, 10):
            wsw.cell(wr, j).border = box
            if j != 3:
                wsw.cell(wr, j).alignment = wrap
            if not n and j == 2:
                wsw.cell(wr, j).font = Font(color="7F7F7F")
        wr += 1
    wr += 1

    # --- 2. Âm kho: tên sản phẩm + mã đơn hàng
    wr = band(wr, f"2. ÂM KHO - {len(neg_rows)} mã hàng xuất vượt 'CÓ THỂ XUẤT' (so theo tổng SL của các đơn xuất lần này)", "C00000")
    wsw.cell(wr, 1, "Kiểm tra theo mã Amis; không áp dụng cho cước cuộn -LE, mã 'Không VAT', dịch vụ DV*, STICKER.").font = Font(italic=True, color="595959")
    wr += 1
    if neg_rows:
        wr = head_row(wr, ["Mã Amis", "Tên sản phẩm (theo Amis)", "Tên hàng trên Kiot", "Mã Kiot", "Mã đơn hàng (SL trong đơn)",
                           "Tổng SL xuất", "Có thể xuất", "Số lượng âm", ""])
        wsw.cell(wr - 1, 9).value = None
        for kc, tk, q, ctx, am, ten_amis, ma_amis, od in neg_rows:
            wr = put_row(wr, [ma_amis, ten_amis, tk, kc, orders_txt(od), q, ctx, am], red_cols=(8,))
    else:
        wsw.cell(wr, 1, "Không có mã nào bị âm kho.").font = Font(bold=True, color="548235"); wr += 1
    if nostock_rows:
        wr += 1
        wsw.cell(wr, 1, f"Chưa có trong bảng tồn ({len(nostock_rows)} mã Amis) - không check được âm kho:").font = Font(bold=True)
        wr += 1
        wr = head_row(wr, ["Mã Amis", "Ghi chú", "Tên hàng trên Kiot", "Mã Kiot", "Mã đơn hàng (SL trong đơn)", "Tổng SL xuất"])
        for kc, tk, q, ctx, am, ten_amis, ma_amis, od in nostock_rows:
            wr = put_row(wr, [ma_amis, ten_amis, tk, kc, orders_txt(od), q])
    wr += 1

    # --- 3. Đơn đã xuất trước đó nay có mã trả hàng
    if exp_ret:
        wr = band(wr, f"3. ĐƠN ĐÃ XUẤT TRƯỚC ĐÓ NHƯNG NAY CÓ MÃ TRẢ HÀNG ({len(exp_ret)} đơn) - tool không xuất lại, cần xử lý tay", "C00000")
        wr = head_row(wr, ["Mã hóa đơn", "Tên khách hàng", "Mã trả hàng", "Ngày", "Khách cần trả"])
        for x in exp_ret:
            wr = put_row(wr, [x[0], x[3], x[1], x[2], x[4]], red_cols=(1, 3))
            wsw.cell(wr - 1, 5).number_format = "#,##0"
        wr += 1

    # --- 4. Các đơn cần chú ý (thanh toán, trả hàng, trạng thái...)
    if order_notes:
        wr = band(wr, f"4. CÁC ĐƠN CẦN CHÚ Ý ({len(order_notes)} dòng)", "BF8F00")
        wr = head_row(wr, ["Mã hóa đơn", "Loại cảnh báo", "Người mua hàng", "", "Chi tiết"])
        for loai, m_, kh_, ct_ in sorted(order_notes, key=lambda x: (x[0], x[1])):
            wr = put_row(wr, [m_, loai, kh_, "", ct_])
            wsw.merge_cells(start_row=wr - 1, start_column=5, end_row=wr - 1, end_column=9)
        wr += 1

    # --- 5. Các dòng hàng cần kiểm tra (mã chưa đối chiếu, mã lỗi, Không VAT, Pickleball)
    if detail_lines:
        wr = band(wr, f"5. CÁC DÒNG HÀNG CẦN KIỂM TRA ({len(detail_lines)} dòng)", "BF8F00")
        wr = head_row(wr, ["Mã hóa đơn", "Loại cảnh báo", "Tên hàng", "Mã Kiot", "Ghi chú"])
        for loai, m_, kc_, tn_, gc_ in sorted(detail_lines, key=lambda x: (x[0], x[1])):
            wr = put_row(wr, [m_, loai, tn_, kc_, gc_])
            wsw.merge_cells(start_row=wr - 1, start_column=5, end_row=wr - 1, end_column=9)
    wsw.freeze_panes = "A4"

    # ---- sheet "Tiền đơn hàng": thành tiền sau thuế của từng đơn và số tiền khách đã trả
    after_tax = {o["mahd"]: o["net"] + o["vat"] for o in order_totals}   # giá trị ban đầu (để so sánh)
    wst = wb.create_sheet("Tiền đơn hàng")
    heads = ["Mã hóa đơn", "Ngày", "Mã khách hàng (Amis)", "Tên khách hàng", "Thành tiền sau thuế", "Khách đã trả",
             "Còn thiếu", "Hình thức thanh toán", "Tình trạng", "Trạng thái đơn", "Kênh bán",
             "Tên gốc (tool tạo, không sửa)", "Đã sửa tên", "Ghi chú (từ ĐH gốc)", "Tình trạng xuất"]
    for j, h in enumerate(heads, start=1):
        c = wst.cell(2, j, h)
        c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="D9D9D9")
    # đơn bị loại (không xuất lần này) cũng được liệt kê, kèm lý do ở cột O
    _exp_ids = {str(x).strip().upper() for x in exported}
    _ret_ids = {x[0] for x in exp_ret}
    _final_ids = set(kiot["Mã hóa đơn"])
    kiot_ex = kiot_all[~kiot_all["Mã hóa đơn"].isin(_final_ids)].copy()
    for c_ in ("Thẻ", "Khách cần trả", "Khách đã trả", "Giảm giá hóa đơn"):
        kiot_ex[c_] = pd.to_numeric(kiot_ex[c_], errors="coerce").fillna(0)
    _tn = pd.to_datetime(kiot_ex["Thời gian"], errors="coerce", dayfirst=True)
    def _why(m_, h_):
        if str(m_).strip().upper() in no_need:
            return "KHÔNG CẦN XUẤT (đã đánh dấu ở sheet 'Đã xuất')"
        if str(m_).strip().upper() in _exp_ids:
            return "ĐÃ XUẤT trước đó" + (" - CÓ MÃ TRẢ HÀNG, cần xử lý" if m_ in _ret_ids else "")
        if pd.to_datetime(h_["Thời gian"], errors="coerce", dayfirst=True) < t0:
            return f"Trước ngày lọc ({t0:%d/%m/%Y})"
        if str(h_.get("Đối tác giao hàng")).strip() in CARRIERS_WAIT_DELIVERY and str(h_.get("Trạng thái giao hàng")).strip() != "Giao thành công":
            return f"CHỜ GIAO THÀNH CÔNG ({str(h_.get('Đối tác giao hàng')).strip()}: {str(h_.get('Trạng thái giao hàng')).strip()})"
        if h_["Kênh bán"] in SKIP_CHANNELS:
            return f"Kênh không xuất HĐ ({h_['Kênh bán']})"
        return "Không xuất"
    GREY = PatternFill("solid", fgColor="EDEDED")
    _sn = "'" + ws.title.replace("'", "''") + "'"
    _rg = lambda n: f"{_sn}!${get_column_letter(col[n])}${DATA_ROW}:${get_column_letter(col[n])}${max(r - 1, DATA_ROW)}"
    n_o = 0
    for mahd, g in pd.concat([kiot, kiot_ex]).groupby("Mã hóa đơn", sort=False):
        h0 = g.iloc[0]
        excluded = mahd not in _final_ids
        status_txt = _why(mahd, h0) if excluded else "Xuất lần này"
        n_o += 1
        i = 2 + n_o
        need, paid = float(h0["Khách cần trả"]), float(h0["Khách đã trả"])
        if need > 0 and paid <= 0:
            tt, fl = "Chưa thanh toán", FILL_UNPAID
        elif 0 < paid < need:
            tt, fl = "Thanh toán chưa đủ", FILL_PARTIAL
        elif paid > need:
            tt, fl = "Khách trả dư", None
        else:
            tt, fl = "Đã thanh toán đủ", None
        pm = []                                           # hình thức thanh toán theo các cột của Kiot
        for lab, cname in (("Tiền mặt", "Tiền mặt"), ("Thẻ", "Thẻ"), ("Chuyển khoản", "Chuyển khoản"),
                           ("Ví", "Ví"), ("Điểm", "Điểm"), ("Voucher", "Tổng Voucher")):
            amt = pd.to_numeric(h0.get(cname), errors="coerce")
            if pd.notna(amt) and amt > 0:
                pm.append((lab, amt))
        if not pm:
            pay_txt = ("Chưa thanh toán" if need > 0 else "Đơn 0 đồng") if paid <= 0 else ""
        elif len(pm) == 1:
            pay_txt = pm[0][0]
        else:
            pay_txt = " + ".join(f"{lab} {amt:,.0f}" for lab, amt in pm)
        vals = [mahd, pd.Timestamp(h0["Thời gian"]).normalize().to_pydatetime(),
                pick_customer(h0, special)[0], pick_customer(h0, special)[3], (f"=SUMIFS({_rg('Thành tiền')},{_rg('Mã hóa đơn')},A{i})+SUMIFS({_rg('Tiền thuế GTGT')},{_rg('Mã hóa đơn')},A{i})"
                 if not excluded else need), paid, f"=E{i}-F{i}",
                pay_txt, tt, str(h0["Trạng thái"]), str(h0["Kênh bán"]),
                pick_customer(h0, special)[3], f'=IF(EXACT(D{i},L{i}),"","Đã sửa")',
                ("" if pd.isna(h0.get("Ghi chú")) else str(h0.get("Ghi chú")).strip()), status_txt]
        for j, v in enumerate(vals, start=1):
            c = wst.cell(i, j, v)
            if excluded:
                c.fill = GREY
            if j == 2:
                c.number_format = "dd/mm/yyyy"
            elif 5 <= j <= 7:
                c.number_format = "#,##0"
            if fl:
                c.fill = fl
    for j in range(5, 8):
        L = get_column_letter(j)
        c = wst.cell(1, j, f"=SUBTOTAL(9,{L}3:{L}{2 + n_o})")
        c.number_format = "#,##0"; c.font = Font(bold=True)
    wst.cell(1, 1, f'="Đang hiện "&SUBTOTAL(103,A3:A{2 + n_o})&"/{n_o} đơn"').font = Font(bold=True)
    wst.cell(1, 15, "▼ Lọc cột này = 'Xuất lần này' để xem các đơn được xuất (tổng bên trái tự đổi theo bộ lọc)").font = Font(italic=True, color="C00000", size=9)
    for L, wd in zip("ABCDEFGHIJKLMNO", (16, 12, 22, 26, 22, 16, 14, 34, 22, 16, 26, 28, 12, 45, 48)):
        wst.column_dimensions[L].width = wd
    wst.freeze_panes = "A3"
    if n_o:
        wst.auto_filter.ref = f"A2:O{2 + n_o}"

    # ---- Người mua hàng ở sheet Amis tự lấy từ cột "Tên khách hàng" của sheet "Tiền đơn hàng" (theo Mã hóa đơn)
    #      -> sửa tên ở sheet "Tiền đơn hàng" thì sheet Amis tự nhảy theo
    from openpyxl.formatting.rule import FormulaRule
    # Cột L giữ "tên gốc" do tool tạo; ô tên (cột D) bị sửa khác tên gốc thì tự tô vàng (ưu tiên hơn màu hồng "Khách lẻ")
    wst.cell(2, 12, "Tên gốc (tool tạo, đừng sửa)").font = Font(bold=True, color="7F7F7F")
    wst.cell(2, 12).fill = PatternFill("solid", fgColor="D9D9D9")
    for i_ in range(3, 3 + n_o):
        wst.cell(i_, 12, wst.cell(i_, 4).value).font = Font(color="7F7F7F")
    wst.column_dimensions["L"].width = 28
    if n_o:
        wst.auto_filter.ref = f"A2:O{2 + n_o}"
        yellow = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
        wst.conditional_formatting.add(f"D3:D{2 + n_o}", FormulaRule(
            formula=["NOT(EXACT(D3,L3))"], fill=yellow, stopIfTrue=True))
    ma_L, nm_L = get_column_letter(col["Mã hóa đơn"]), get_column_letter(col["Người mua hàng"])
    for rr in range(DATA_ROW, r):
        ws.cell(rr, col["Người mua hàng"]).value = (
            f"=IFERROR(VLOOKUP(${ma_L}{rr},'Tiền đơn hàng'!$A:$D,4,FALSE)&\"\",\"\")")
    pink = PatternFill(start_color="FFC0CB", end_color="FFC0CB", fill_type="solid")
    if r > DATA_ROW:                                   # "Khách lẻ" -> tô hồng (tự đổi màu khi sửa tên)
        ws.conditional_formatting.add(f"{nm_L}{DATA_ROW}:{nm_L}{r - 1}", FormulaRule(
            formula=[f'LOWER(TRIM({nm_L}{DATA_ROW}))="khách lẻ"'], fill=pink))
        yellow = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
        wst.conditional_formatting.add(f"M3:M{2 + n_o}", FormulaRule(
            formula=['M3="Đã sửa"'], fill=yellow, font=Font(bold=True)))
        wst.conditional_formatting.add(f"D3:D{2 + n_o}", FormulaRule(
            formula=['LOWER(TRIM(D3))="khách lẻ"'], fill=pink))
    wst.cell(1, 4, "▼ Sửa tên tại đây (ô sửa tự tô vàng), sheet Amis tự cập nhật").font = Font(italic=True, color="C00000", size=9)
    wst.cell(2, 4).fill = PatternFill("solid", fgColor="FFF2CC")

    # ---- sheet "ĐH gốc": dữ liệu đơn hàng gốc từ Kiot, CHỈ các đơn được xuất lần này (chỉ lấy các cột theo sheet mẫu)
    wsg = wb.create_sheet("ĐH gốc")
    for j, name in enumerate(dhg_cols, start=1):
        wsg.cell(2, j, name).font = Font(bold=True)
        wsg.cell(2, j).fill = PatternFill("solid", fgColor="D9D9D9")
    from collections import defaultdict
    order_flags = defaultdict(list)
    for loai_, m_, kh_, ct_ in order_notes:
        order_flags[m_].append(f"{loai_}: {ct_}")
    for m_ in warnings["khachle"]:
        order_flags[m_].append("Người mua hàng là 'Khách Lẻ'")
    neg_map, nostock_map = {}, {}
    for kc_, tk_, q_, ctx_, am_, ten_, ma_, od_ in neg_rows:
        for m_, _q in od_:
            neg_map[(m_, ma_)] = f"ÂM KHO mã Amis {ma_}: tổng xuất {q_:g}, có thể xuất {ctx_:g}, âm {abs(am_):g}"
    for kc_, tk_, q_, ctx_, am_, ten_, ma_, od_ in nostock_rows:
        for m_, _q in od_:
            nostock_map[(m_, ma_)] = f"Mã Amis {ma_} chưa có trong bảng tồn - không check được âm kho"
    kiot_raw = kiot_raw[kiot_raw["Mã hóa đơn"].isin(_final_ids)]
    n_g = len(kiot_raw)
    NOTE_COL = len(dhg_cols) + 1
    wsg.cell(2, NOTE_COL, "Ghi chú cảnh báo (tool)").font = Font(bold=True, color="C00000")
    wsg.cell(2, NOTE_COL).fill = PatternFill("solid", fgColor="F8CBAD")
    wsg.column_dimensions[get_column_letter(NOTE_COL)].width = 70
    for i, rec in enumerate(kiot_raw.to_dict("records"), start=3):
        for j, name in enumerate(dhg_cols, start=1):
            v = rec.get(name)
            if v is None or (isinstance(v, float) and pd.isna(v)) or (v is pd.NaT):
                continue
            if isinstance(v, pd.Timestamp):
                v = v.to_pydatetime()
            cell = wsg.cell(i, j, v)
            if hasattr(v, "year"):
                cell.number_format = "dd/mm/yyyy hh:mm"
            elif isinstance(v, (int, float)) and not isinstance(v, bool) and not any(k in name for k in ("Điện thoại", "Mã", "Số hóa đơn")):
                cell.number_format = "#,##0"
        _m = str(rec.get("Mã hóa đơn")); _k = (_m, str(rec.get("Mã hàng")).strip())
        _am = item_map.get(rec.get("Mã hàng"))
        notes, item_level = [], False
        if _k in flagged_lines:                                  # lỗi mã hàng (tô đỏ cả dòng)
            notes += flagged_lines[_k]; item_level = True
        if (_m, _am) in neg_map:                                 # âm kho (tô đỏ cả dòng)
            notes.append(neg_map[(_m, _am)]); item_level = True
        if (_m, _am) in nostock_map:
            notes.append(nostock_map[(_m, _am)])
        if _m in _final_ids:                                     # cảnh báo theo đơn (thanh toán, trả hàng, trạng thái...)
            notes += order_flags.get(_m, [])
        else:                                                    # đơn không xuất lần này: ghi lý do
            notes.append("ĐƠN KHÔNG XUẤT: " + _why(_m, rec))
        if notes:
            nc = len(dhg_cols) + 1
            wsg.cell(i, nc, "; ".join(dict.fromkeys(notes)))     # cột cuối: tất cả ghi chú/cảnh báo
            if item_level:
                for j in range(1, nc + 1):
                    wsg.cell(i, j).font = Font(color="FF0000", bold=True)
            else:
                wsg.cell(i, nc).font = Font(color="C65911", bold=True)
    for j, name in enumerate(dhg_cols, start=1):
        L = get_column_letter(j)
        if name in dhg_sum:
            c = wsg.cell(1, j, f"=SUBTOTAL(9,{L}3:{L}{2 + n_g})")
            c.number_format = "#,##0"; c.font = Font(bold=True)
        wsg.column_dimensions[L].width = min(max(len(str(name)) + 2, 12), 40)
    wsg.freeze_panes = "A3"
    if n_g:
        wsg.auto_filter.ref = f"A2:{get_column_letter(NOTE_COL)}{2 + n_g}"

    # ---- sheet "Mã vừa xuất": copy cột A dán vào sheet "Đã xuất" của file Danh mục để lần sau không xuất lại
    wsx = wb.create_sheet("Mã vừa xuất")
    wsx.cell(1, 1, "Mã hóa đơn").font = Font(bold=True)
    wsx.cell(1, 2, "Ngày").font = Font(bold=True)
    wsx.cell(1, 3, "Copy cột A (từ A2) dán nối tiếp vào sheet 'Đã xuất' trong file Danh mục").font = Font(italic=True, color="C00000")
    for i_, (m_, g_) in enumerate(kiot.groupby("Mã hóa đơn", sort=False), start=2):
        wsx.cell(i_, 1, m_)
        c_ = wsx.cell(i_, 2, pd.Timestamp(g_.iloc[0]["Thời gian"]).normalize().to_pydatetime()); c_.number_format = "dd/mm/yyyy"
    wsx.column_dimensions["A"].width = 18; wsx.column_dimensions["B"].width = 12

    # ---- lưu
    d0 = pd.to_datetime(kiot["Thời gian"]).min().strftime("%d-%m-%Y")
    d1 = pd.to_datetime(kiot["Thời gian"]).max().strftime("%d-%m-%Y")
    if a.out:
        out = Path(a.out)
    else:
        import datetime as _dt
        out = Path(a.kiot).with_name(f"XHĐ khách lẻ {_dt.date.today():%d.%m.%Y}.xlsx")
        k_ = 2
        while out.exists():          # chạy lần 2 trong ngày: không ghi đè file bạn đã chỉnh sửa
            out = out.with_name(f"XHĐ khách lẻ {_dt.date.today():%d.%m.%Y} ({k_}).xlsx")
            k_ += 1
    wb.save(out)

    print(f"Đã xuất: {out}  (bảng đối chiếu: {src_map})")
    print(f"  Hóa đơn: {kiot['Mã hóa đơn'].nunique()} | Dòng hàng: {r - DATA_ROW} | Bỏ qua: {skipped['Mã hóa đơn'].nunique()} HĐ")
    for lv_, label_, n_, _ in ov:                      # tóm tắt các mục có cảnh báo (chi tiết ở sheet 'Cảnh báo')
        if n_:
            print(f"  [{LV[lv_][0]}] {label_}: {n_}")

    # ---- báo âm kho ngay trên màn hình
    print("\n" + "=" * 70)
    if neg_rows:
        print(f"!!! CÓ {len(neg_rows)} MÃ BỊ ÂM KHO (chi tiết ở sheet 'Cảnh báo'):")
        for kc, tk, q, ctx, am, ten_amis, ma_amis, od in neg_rows:
            print(f"  - {ma_amis} | {ten_amis[:50]} | xuất {q:g}, có thể xuất {ctx:g}, ÂM {am:g}")
            print("      đơn: " + ", ".join(f"{m_} (x{q_:g})" for m_, q_ in od))
    else:
        print("Không có mã nào bị âm kho.")
    if nostock_rows:
        print(f"(Lưu ý: {len(nostock_rows)} mã chưa có trong sheet tồn kho ('Tồn Kho') nên không check được: "
              + ", ".join(x[6] for x in nostock_rows[:10]) + (" ..." if len(nostock_rows) > 10 else "") + ")")
    print("=" * 70)


def _pause():
    try:
        input("\nNhấn Enter để đóng cửa sổ...")
    except EOFError:
        pass


if __name__ == "__main__":
    double_click = len(sys.argv) == 1          # chạy bằng cách bấm đúp, không truyền tham số
    try:
        main()
    except SystemExit as e:                    # lỗi có chủ đích (thiếu file, sai cấu trúc...)
        if e.code not in (None, 0):
            print("\nLỖI:", e.code)
        if double_click or e.code not in (None, 0):
            _pause()
        raise
    except Exception:
        import traceback
        traceback.print_exc()
        print("\nTool gặp lỗi. Chụp màn hình thông báo này gửi lại để được hỗ trợ.")
        _pause()
        sys.exit(1)
    else:
        if double_click:
            _pause()
