import re, unicodedata, functools, pandas as pd

def s(v): return "" if pd.isna(v) else str(v).strip()
def plain(v):
    v = unicodedata.normalize("NFD", v.lower().replace("đ", "d"))
    return "".join(c for c in v if not unicodedata.combining(c))
def norm(v):
    v = " ".join(unicodedata.normalize("NFC", s(v)).lower().split())
    for a, b in (("tp", "thành phố"), ("tx", "thị xã"), ("tt", "thị trấn"), ("p", "phường"), ("q", "quận"), ("h", "huyện"), ("x", "xã")):
        v = re.sub(rf"^{a}(\.\s*|\s+)", b + " ", v)
    return v
def prov(v): return re.sub(r"^(tỉnh|thành phố) ", "", norm(v))

@functools.lru_cache
def catalog(level):
    d = pd.read_excel(f"{__file__.rsplit('core.py',1)[0]}danhmuc/{level}cap.xlsx", dtype=str)
    cols = ["Tỉnh Thành"] + (["Quận Huyện"] if level == 3 else []) + ["Phường Xã"]
    return [tuple(map(s, r)) for r in d[cols].dropna().values]

@functools.lru_cache
def index(level, loose):
    f = plain if loose else str
    out = {}
    for r in catalog(level):
        k = (f(prov(r[0])), *[f(norm(x)) for x in r[1:]])
        out.setdefault(k, set()).add(r)
    return out

def match(level, parts):
    key = (prov(parts[0]), *map(norm, parts[1:]))
    for loose in (False, True):
        hit = index(level, loose).get(tuple(map(plain, key)) if loose else key)
        if hit: return next(iter(hit)) if len(hit) == 1 else None

def fix_address(df, tinh, quan, phuong):
    df = df.copy()
    levels, states = [], []
    for i in df.index:
        t, q, p = s(df.at[i, tinh]), s(df.at[i, quan]), s(df.at[i, phuong])
        if not (t or q or p):
            levels.append(""); states.append("Không có địa chỉ"); continue
        two = not q or norm(q) == norm(p)
        hit = match(2, [t, p]) if two else match(3, [t, q, p])
        levels.append("2 cấp" if two else "3 cấp")
        states.append("Đạt" if hit else "Chưa đối chiếu")
        if hit:
            df.at[i, tinh], df.at[i, phuong] = hit[0], hit[-1]
            df.at[i, quan] = "" if two else hit[1]
    df["Quốc gia"] = "Vietnam"
    df["Cấp địa chỉ"], df["Trạng thái địa chỉ"] = levels, states
    return df

SAME = ["Tên sản phẩm*", "Mô tả sản phẩm", "Nhãn hiệu", "Loại sản phẩm", "Nhóm ngành nghề tính thuế GTGT, TNCN", "Tags",
        *[f"{a} {n}" for n in (1, 2, 3) for a in ("Thuộc tính", "Giá trị thuộc tính")],
        "Áp dụng thuế", "Barcode", "Ảnh đại diện", "Khối lượng", "Đơn vị khối lượng"]
COLS = """Đường dẫn/Alias|Tên sản phẩm*|Mô tả sản phẩm|Nhãn hiệu|Loại sản phẩm|Nhóm ngành nghề tính thuế GTGT, TNCN|Tags|Yêu cầu vận chuyển|Hiển thị*|Thuộc tính 1|Giá trị thuộc tính 1|Thuộc tính 2|Giá trị thuộc tính 2|Thuộc tính 3|Giá trị thuộc tính 3|Áp dụng thuế|Mã SKU|Barcode|Đơn vị tính|Ảnh đại diện|Chú thích ảnh|Thẻ tiêu đề(SEO Title)|Thẻ mô tả(SEO Description)|Mô tả ngắn|Quản lý kho|Quản lý lô - HSD|Số ngày cảnh báo trước hết hạn|Khối lượng|Đơn vị khối lượng|Ảnh phiên bản|Cho phép tiếp tục mua khi hết hàng|Giá|Giá so sánh|Giá vốn|STOCK|Id phiên bản""".split("|")

def v2_products(df, drop_skus=()):
    need = {"Tên sản phẩm*", "Mã SKU*"} - set(df.columns)
    if need: raise ValueError(f"Thiếu cột bắt buộc: {', '.join(need)}")
    stocks = [c for c in df.columns if c.startswith("LC_") and c.endswith("_Tồn kho ban đầu*")]
    costs = [c for c in df.columns if c.startswith("LC_") and c.endswith("_Giá vốn khởi tạo*")]
    names = ["Cửa hàng chính_Tồn kho"] if len(stocks) == 1 else [c[3:].replace(" ban đầu*", "") for c in stocks]
    cols = [x for c in COLS for x in (names if c == "STOCK" else [c])]
    rows, errors, used, seen, head, pending, dropped = [], [], set(), set(), "", False, 0
    for i, r in df.iterrows():
        g = lambda c: s(r.get(c, ""))
        name, sku, kind = g("Tên sản phẩm*"), g("Mã SKU*"), g("Hình thức quản lý sản phẩm")
        if name: head, pending = name, False
        if kind == "Combo sản phẩm" or sku in drop_skus:
            dropped += 1; pending = pending or bool(name); continue
        if pending: name, pending = head, False
        o = {c: g(c) for c in SAME}
        o.update({"Tên sản phẩm*": name, "Mã SKU": sku, "Đơn vị tính": g("Đơn vị"), "Số ngày cảnh báo trước hết hạn": g("Số ngày cảnh báo hết hạn"),
                  "Giá": g("PL_Giá bán lẻ"), "Hiển thị*": "Có", "Yêu cầu vận chuyển": "Có", "Quản lý kho": "Sapo", "Cho phép tiếp tục mua khi hết hàng": "Không"})
        problems = [] if sku else ["Thiếu SKU"]
        if sku and sku in seen: problems.append("SKU trùng")
        seen.add(sku)
        lot = kind == "Sản phẩm quản lý theo lô - hạn sử dụng"
        if lot: o["Quản lý lô - HSD"] = "Có"
        try:
            for src, dst in zip(stocks, names):
                v = g(src)
                o[dst] = "0" if lot or (v and float(v) < 0) else v
            prices = [float(g(c)) for c in costs if g(c)]
            if prices: o["Giá vốn"] = sum(prices) / len(prices)
        except ValueError:
            problems.append("Tồn kho hoặc giá vốn không phải số")
        if name:
            base = re.sub(r"[^a-z0-9]+", "-", re.sub(r"[^a-z0-9\s]", "", plain(name))).strip("-")
            alias, n = base, 0
            while alias and alias in used: n += 1; alias = f"{base}-{n}"
            used.add(alias); o["Đường dẫn/Alias"] = alias
        rows.append({c: o.get(c, "") for c in cols})
        if problems: errors.append({"Dòng file gốc": i + 2, "Mã SKU": sku, "Lỗi": "; ".join(problems)})
    return pd.DataFrame(rows, columns=cols), pd.DataFrame(errors), dropped
