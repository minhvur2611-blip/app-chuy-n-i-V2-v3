import io, zipfile, tempfile, pathlib, pandas as pd, streamlit as st
import core, kiotviet

def read(f):
    f.seek(0)
    if f.name.lower().endswith(".csv"): return pd.read_csv(f, dtype=str, keep_default_na=False, encoding="utf-8-sig")
    return pd.read_excel(f, dtype=str, keep_default_na=False)

def xlsx(df):
    b = io.BytesIO()
    with pd.ExcelWriter(b, engine="openpyxl") as w:
        df.to_excel(w, index=False)
        for row in w.sheets["Sheet1"].iter_rows():
            for c in row:
                if c.data_type == "f": c.data_type = "s"
    return b.getvalue()

KEYS = {"Tỉnh/Thành": ("tinhthanh", "tinhthanhpho", "tinh"), "Quận/Huyện": ("quanhuyen", "quan", "huyen"), "Phường/Xã": ("phuongxa", "phuong", "xa")}

def key(c): return "".join(x for x in core.plain(str(c)) if x.isalnum())

def kind(d):
    c = set(d.columns)
    if "Mã SKU của sản phẩm quy đổi*" in c: return "quydoi"
    if "Mã SKU của combo*" in c: return "combo"
    if {"Mã hàng", "Tên hàng"} <= c: return "kiotviet"
    if {"Mã SKU*", "Tên sản phẩm*"} <= c: return "v2"

def metrics(items):
    for col, (k, v) in zip(st.columns(len(items)), items): col.metric(k, v)

def products(files, box):
    found = {}
    for f in files:
        d = read(f); k = kind(d)
        if not k or k in found:
            box.error(f"{f.name}: " + ("trùng loại với file khác" if k else "không nhận ra loại file")); return
        found[k] = (f, d)
        box.success(f"{f.name}: " + {"v2": "Sản phẩm Sapo V2", "kiotviet": "Sản phẩm KiotViet", "combo": "Combo V2", "quydoi": "Quy đổi V2"}[k])
    if ("v2" in found) == ("kiotviet" in found):
        box.warning("Cần đúng một file sản phẩm chính (V2 hoặc KiotViet)."); return
    if "v2" in found:
        drop = set()
        for k, col in (("combo", "Mã SKU của combo*"), ("quydoi", "Mã SKU của sản phẩm quy đổi*")):
            if k in found: drop |= {core.s(v) for v in found[k][1][col]} - {""}
        src = found["v2"][1]
        out, err, dropped = core.v2_products(src, drop)
        with box:
            metrics([("Dòng nguồn", len(src)), ("Đầu ra", len(out)), ("Đã loại", dropped), ("Cần kiểm tra", len(err))])
            used = {"Tên sản phẩm*", "Mã SKU*", "Đơn vị", "Số ngày cảnh báo hết hạn", "PL_Giá bán lẻ", "Hình thức quản lý sản phẩm", *core.SAME}
            st.warning("Cột chưa ánh xạ: " + (", ".join(c for c in src.columns if c not in used and not c.startswith("LC_")) or "không có"))
            st.dataframe(out.head(100).astype(str))
            st.download_button("Tải file Sapo V3", xlsx(out), "san_pham_v3.xlsx", type="primary")
            if len(err): st.download_button("Tải danh sách lỗi", xlsx(err), "loi_v2.xlsx")
        return
    f, d = found["kiotviet"]
    with box, tempfile.TemporaryDirectory() as t:
        p = pathlib.Path(t, "nguon.xlsx"); p.write_bytes(xlsx(d) if f.name.lower().endswith(".csv") else f.getvalue())
        res = kiotviet.convert(str(p), str(pathlib.Path(t, "out")))
        if "error" in res: st.error(res["error"]); return
        z = io.BytesIO()
        with zipfile.ZipFile(z, "w") as zf:
            for x in sorted(pathlib.Path(t, "out").iterdir()):
                zf.write(x, x.name)
                if x.suffix == ".xlsx":
                    st.caption(x.name); st.dataframe(pd.read_excel(x, dtype=str).head(50))
        st.download_button("Tải bộ file Sapo V3 (.zip)", z.getvalue(), "kiotviet_v3.zip", type="primary")
        with st.expander("Báo cáo chi tiết"): st.json(res)

def contacts(f, box):
    src = read(f)
    cols = [next((c for n in names for c in src.columns if key(c) == n), None) for names in KEYS.values()]
    with box:
        if not all(cols):
            st.warning("Không tự nhận ra đủ cột địa chỉ, hãy chọn cột còn thiếu.")
            cols = [c or st.selectbox(label, list(src.columns), index=None) for c, label in zip(cols, KEYS)]
        if not all(cols) or len(set(cols)) < 3: return
        st.caption("Cột địa chỉ: " + " · ".join(cols))
        out = core.fix_address(src, *cols)
        bad = out[out["Trạng thái địa chỉ"] == "Chưa đối chiếu"]
        lv = out["Cấp địa chỉ"].value_counts()
        metrics([("Tổng dòng", len(out)), ("2 cấp", int(lv.get("2 cấp", 0))), ("3 cấp", int(lv.get("3 cấp", 0))), ("Chưa khớp", len(bad))])
        st.dataframe(out.head(100))
        st.download_button("Tải file đã chuẩn hóa", xlsx(out), "dia_chi_chuan_hoa.xlsx", type="primary")
        if len(bad): st.download_button("Tải dòng cần kiểm tra", xlsx(bad), "dia_chi_loi.xlsx")

st.set_page_config("Chuyển dữ liệu sang Ver 3", layout="wide")
st.markdown("<style>[data-testid=stVerticalBlockBorderWrapper]{background:#fff;border-radius:16px}button{border-radius:999px!important}</style>", unsafe_allow_html=True)
st.sidebar.markdown("## :blue[Sapo]")
job = st.sidebar.radio("CÔNG VIỆC", ["Sản phẩm", "Khách hàng", "Nhà cung cấp"])
noun = job.lower()
st.header("Chuyển danh sách sản phẩm sang Ver 3" if job == "Sản phẩm" else f"Chuẩn hóa địa chỉ {noun}")
st.caption("Chỉ cần thả file, app tự nhận diện nguồn và loại file.")
left, right = st.columns([3, 2])
with left.container(border=True):
    st.markdown("**① Chọn file**")
    if job == "Sản phẩm": data = st.file_uploader("File V2 hoặc KiotViet (kèm combo, quy đổi nếu có)", ["xlsx", "csv"], True, key=job)
    else: data = st.file_uploader(f"Danh sách {noun}", ["xlsx", "csv"], key=job)
box = right.container(border=True)
box.markdown("**② Kết quả**")
if not data: box.info("Chưa có kết quả. Hãy chọn file ở bước 1.")
else:
    try: products(data, box) if job == "Sản phẩm" else contacts(data, box)
    except Exception as e: box.error(f"Không xử lý được file: {e}")
