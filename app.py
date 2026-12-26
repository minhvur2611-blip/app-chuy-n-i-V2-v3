import io, zipfile, tempfile, pathlib, pandas as pd, streamlit as st
import core, kiotviet

def read(f):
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

def skus(f, col):
    if not f: return set()
    d = read(f)
    if col not in d: st.error(f"{f.name}: thiếu cột {col}"); st.stop()
    return {core.s(v) for v in d[col]} - {""}

st.set_page_config("Chuyển dữ liệu sang Sapo V3", layout="wide")
v2, kv = st.tabs(["Sapo V2 → Sapo V3", "CHUYỂN ĐỔI KIOTVIET SANG SAPO V3"])

with v2:
    f = st.file_uploader("File sản phẩm V2", ["xlsx", "csv"])
    cb = st.file_uploader("File combo (để loại SKU combo)", ["xlsx", "csv"])
    qd = st.file_uploader("File quy đổi (để loại SKU quy đổi)", ["xlsx", "csv"])
    if f:
        src = read(f)
        try: out, err, dropped = core.v2_products(src, skus(cb, "Mã SKU của combo*") | skus(qd, "Mã SKU của sản phẩm quy đổi*"))
        except ValueError as e: st.error(str(e)); st.stop()
        a, b, c, d = st.columns(4)
        a.metric("Dòng nguồn", len(src)); b.metric("Dòng đầu ra", len(out)); c.metric("Loại (combo/quy đổi)", dropped); d.metric("Dòng cần kiểm tra", len(err))
        used = {"Tên sản phẩm*", "Mã SKU*", "Đơn vị", "Số ngày cảnh báo hết hạn", "PL_Giá bán lẻ", "Hình thức quản lý sản phẩm", *core.SAME}
        st.warning("Cột nguồn chưa ánh xạ: " + (", ".join(x for x in src.columns if x not in used and not x.startswith("LC_")) or "không có"))
        st.dataframe(out.head(100).astype(str))
        st.download_button("Tải file Sapo V3", xlsx(out), "san_pham_v3.xlsx")
        if len(err): st.download_button("Tải danh sách lỗi", xlsx(err), "loi_v2.xlsx")

with kv:
    mode = st.radio("Loại dữ liệu", ["Sản phẩm", "Chuẩn hóa địa chỉ (khách hàng, NCC)"], horizontal=True)
    f = st.file_uploader("File KiotViet", ["xlsx", "csv"], key="kv")
    if f and mode == "Sản phẩm":
        with tempfile.TemporaryDirectory() as t:
            p = pathlib.Path(t, "nguon.xlsx"); p.write_bytes(xlsx(read(f)) if f.name.lower().endswith(".csv") else f.getvalue())
            res = kiotviet.convert(str(p), str(pathlib.Path(t, "out")))
            if "error" in res: st.error(res["error"]); st.stop()
            st.json(res, expanded=False)
            z = io.BytesIO()
            with zipfile.ZipFile(z, "w") as zf:
                for x in pathlib.Path(t, "out").iterdir():
                    zf.write(x, x.name)
                    if x.suffix == ".xlsx":
                        st.subheader(x.name); st.dataframe(pd.read_excel(x, dtype=str).head(50))
        st.download_button("Tải bộ file Sapo V3 (.zip)", z.getvalue(), "kiotviet_v3.zip")
    elif f:
        src = read(f); opts = list(src.columns)
        cols = [st.selectbox(x, opts, index=None) for x in ("Cột Tỉnh/Thành", "Cột Quận/Huyện", "Cột Phường/Xã")]
        if all(cols) and len(set(cols)) == 3:
            out = core.fix_address(src, *cols)
            bad = out[out["Trạng thái địa chỉ"] == "Chưa đối chiếu"]
            a, b, c, d = st.columns(4)
            a.metric("Tổng dòng", len(out)); b.metric("2 cấp", int((out["Cấp địa chỉ"] == "2 cấp").sum())); c.metric("3 cấp", int((out["Cấp địa chỉ"] == "3 cấp").sum())); d.metric("Chưa đối chiếu", len(bad))
            st.dataframe(out.head(100))
            st.download_button("Tải file đã chuẩn hóa", xlsx(out), "dia_chi_chuan_hoa.xlsx")
            if len(bad): st.download_button("Tải địa chỉ cần kiểm tra", xlsx(bad), "dia_chi_loi.xlsx")
