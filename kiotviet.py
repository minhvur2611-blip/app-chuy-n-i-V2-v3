#!/usr/bin/env python3
"""Chuyển file sản phẩm KiotViet (.xlsx) sang các file mẫu nhập Sapo Omni V3.

Cách dùng:
    python convert.py <file_kiotviet.xlsx> <thu_muc_output>

Output (trong thu_muc_output):
    sp_thuong_sapo.xlsx, sp_packsize_sapo.xlsx, sp_combo_sapo.xlsx  (file nào không có dòng thì không tạo)
    doi_chieu_quy_doi_nguoc.xlsx   (khi có quy đổi ngược / làm tròn / vấn đề combo)
    summary.json                   (số liệu để viết báo cáo)

Mã thoát: 0 = xong, 2 = lỗi đầu vào (thiếu cột bắt buộc, không đọc được file).
Quy tắc đầy đủ: xem SKILL.md. Cột và mapping nằm ở khối CẤU HÌNH bên dưới.
"""
import argparse, json, math, os, re, sys, unicodedata
from collections import Counter, defaultdict
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font

# ======================= CẤU HÌNH =======================
COLS_THUONG = ["Đường dẫn/Alias", "Tên sản phẩm*", "Mô tả sản phẩm", "Nhãn hiệu", "Loại sản phẩm",
    "Nhóm ngành nghề tính thuế GTGT, TNCN", "Tags", "Yêu cầu vận chuyển", "Hiển thị*",
    "Thuộc tính 1", "Giá trị thuộc tính 1", "Thuộc tính 2", "Giá trị thuộc tính 2", "Thuộc tính 3",
    "Giá trị thuộc tính 3", "Áp dụng thuế", "Mã SKU", "Barcode", "Đơn vị tính", "Ảnh đại diện",
    "Chú thích ảnh", "Thẻ tiêu đề(SEO Title)", "Thẻ mô tả(SEO Description)", "Mô tả ngắn", "Quản lý kho",
    "Quản lý lô - HSD", "Số ngày cảnh báo trước hết hạn", "Khối lượng", "Đơn vị khối lượng", "Ảnh phiên bản",
    "Cho phép tiếp tục mua khi hết hàng", "Giá", "Giá so sánh", "Giá vốn", "Cửa hàng chính_Tồn kho", "Id phiên bản"]
COLS_PACK = ["Đường dẫn/Alias", "Tên sản phẩm", "Mã SKU", "SKU tham chiếu", "Id phiên bản",
    "Id phiên bản tham chiếu", "Đơn vị tính*", "Số lượng*", "Barcode", "Giá bán", "Thuộc tính 1",
    "Giá trị thuộc tính 1", "Thuộc tính 2", "Giá trị thuộc tính 2", "Thuộc tính 3", "Giá trị thuộc tính 3"]
COLS_COMBO = ["Đường dẫn/Alias", "Tên sản phẩm*", "Mô tả sản phẩm", "Nhãn hiệu", "Loại sản phẩm", "Tags",
    "Yêu cầu vận chuyển", "Hiển thị*", "Thuộc tính 1", "Giá trị thuộc tính 1", "Thuộc tính 2",
    "Giá trị thuộc tính 2", "Thuộc tính 3", "Giá trị thuộc tính 3", "Áp dụng thuế", "Mã SKU", "Barcode",
    "Đơn vị tính", "Ảnh đại diện", "Giá", "Giá vốn", "SKU sản phẩm thành phần", "Số lượng sản phẩm thành phần"]
REQUIRED = ["Tên hàng", "Mã hàng", "Loại hàng"]
MAX_COMBO_COMPONENTS = 20
MAX_ATTRS = 3
EPS = 1e-6
# =========================================================


def blank(v):
    return v is None or (isinstance(v, float) and math.isnan(v)) or (isinstance(v, str) and v.strip() == "")

def get(row, col):
    if col is None or col not in row.index:
        return None
    v = row[col]
    return None if blank(v) else (v.strip() if isinstance(v, str) else v)

def to_float(v, default=None):
    try:
        return float(str(v).replace(",", ".")) if not blank(v) else default
    except ValueError:
        return default

def num(v):
    """Chuỗi/số -> int nếu nguyên, ngược lại float; None nếu rỗng."""
    f = to_float(v)
    if f is None:
        return None
    return int(f) if f == int(f) else f

def rnd(x):
    return int(math.floor(x + 0.5))  # x.5 làm tròn lên

def slug(s):
    s = s.replace("đ", "d").replace("Đ", "d")
    s = unicodedata.normalize("NFD", s)
    s = "".join(c for c in s if unicodedata.category(c) != "Mn").lower()
    return re.sub(r"-+", "-", re.sub(r"[^a-z0-9]+", "-", s)).strip("-")

def parse_attrs(t):
    out = []
    if t:
        for p in str(t).split("|")[:MAX_ATTRS]:
            n, _, v = p.partition(":")
            out.append((n.strip(), v.strip()))
    return out

def first_image(v):
    return v.split(",")[0].strip() if v else None

def fmt_qty(q):
    return int(round(q)) if abs(q - round(q)) < EPS else round(q, 6)

def assign_aliases(slugs, reserved=()):
    """Trả về alias cho từng slug: trùng -> -1,-2,... cho tất cả trong nhóm trùng; không đụng alias khác."""
    cnt = Counter(slugs)
    taken = set(s for s, c in cnt.items() if c == 1) | set(reserved)
    seen = defaultdict(int)
    out = []
    for s in slugs:
        if cnt[s] > 1 or s in reserved:
            while True:
                seen[s] += 1
                a = f"{s}-{seen[s]}"
                if a not in taken and a not in cnt:
                    break
            taken.add(a)
            out.append(a)
        else:
            out.append(s)
    return out

def save_xlsx(path, sheets):
    wb = Workbook()
    for k, (name, cols, rows) in enumerate(sheets):
        ws = wb.active if k == 0 else wb.create_sheet()
        ws.title = name[:31]
        ws.append(cols)
        for r in rows:
            ws.append(r if isinstance(r, list) else [r.get(c) for c in cols])
        for row in ws.iter_rows():
            for c in row:
                c.font = Font(name="Arial", bold=(c.row == 1))
        for col in ws.columns:
            ws.column_dimensions[col[0].column_letter].width = min(
                45, max(12, max(len(str(c.value or "")) for c in col[:200]) + 2))
        ws.freeze_panes = "A2"
    wb.save(path)


def convert(src, outdir):
    os.makedirs(outdir, exist_ok=True)
    try:
        df = pd.read_excel(src, dtype=str)
    except Exception as e:
        return {"error": f"Không đọc được file: {e}"}
    df.columns = [str(c).strip() for c in df.columns]
    missing_req = [c for c in REQUIRED if c not in df.columns]
    if missing_req:
        return {"error": f"Thiếu cột bắt buộc: {', '.join(missing_req)}"}

    total_in = len(df)
    df = df[df["Tên hàng"].notna() & (df["Tên hàng"].astype(str).str.strip() != "")].reset_index(drop=True)
    skipped = total_in - len(df)
    S = {"file": os.path.basename(src), "rows_in": total_in, "rows_skipped": skipped, "warnings": []}

    has = lambda c: c in df.columns
    # cột thiếu và cách xử lý
    price_col = "Giá bán trước thuế" if has("Giá bán trước thuế") else ("Giá bán" if has("Giá bán") else None)
    missing_cols = [c for c in ["Giá bán trước thuế", "VAT (%)", "Mã vạch", "Quản lý lô-hạn sử dụng",
                                "Thương hiệu", "Giá vốn", "Tồn kho", "ĐVT", "Mã ĐVT Cơ bản", "Quy đổi",
                                "Thuộc tính", "Hình ảnh (url1,url2...)", "Trọng lượng", "Mô tả",
                                "Hàng thành phần", "Nhóm hàng(3 Cấp)"] if not has(c)]
    S["missing_cols"] = missing_cols
    S["price_col_used"] = price_col

    dupe_sku = df["Mã hàng"][df["Mã hàng"].duplicated(keep=False)].dropna().unique().tolist()
    if dupe_sku:
        S["warnings"].append(f"SKU trùng trong file: {dupe_sku[:20]}")
    df["_q"] = df["Quy đổi"].map(lambda v: to_float(v, 1.0)) if has("Quy đổi") else 1.0
    df["_q"] = df["_q"].map(lambda q: q if q and q > 0 else 1.0)

    loai = df["Loại hàng"].fillna("").astype(str)
    is_combo = loai.str.contains("combo", case=False)
    is_pack = (df["Mã ĐVT Cơ bản"].notna() & ~is_combo) if has("Mã ĐVT Cơ bản") else pd.Series(False, index=df.index)
    by_sku = {r["Mã hàng"]: i for i, r in df.iterrows()}

    # ---------- Bước 3: quy đổi ngược ----------
    children = defaultdict(list)
    orphans = []
    for i in df.index[is_pack]:
        b = df.at[i, "Mã ĐVT Cơ bản"].strip()
        if b in by_sku:
            children[b].append(i)
        else:
            orphans.append(i)
    newbase, qn = {}, {}
    for b, ch in children.items():
        mi = min(ch, key=lambda i: (df.at[i, "_q"], i))
        if df.at[mi, "_q"] < 1:
            newbase[by_sku[b]] = mi
            qn[by_sku[b]] = df.at[mi, "_q"]
    swapped_new_sku = {df.at[i, "Mã hàng"]: df.at[m, "Mã hàng"] for i, m in newbase.items()}
    swapped_q = {df.at[i, "Mã hàng"]: qn[i] for i in newbase}
    new_base_idx = set(newbase.values())

    # ---------- Bước 4: SP Thường ----------
    recs = [dict(p=df.loc[i], u=df.loc[newbase.get(i, i)])
            for i in df.index if not is_combo[i] and not is_pack[i]]

    groups, cur = [], []
    for r in recs:
        has_attr = bool(parse_attrs(get(r["p"], "Thuộc tính")))
        if (cur and has_attr and r["p"]["Tên hàng"] == cur[-1]["p"]["Tên hàng"]
                and parse_attrs(get(cur[-1]["p"], "Thuộc tính"))):
            cur.append(r)
        else:
            if cur:
                groups.append(cur)
            cur = [r]
    if cur:
        groups.append(cur)

    slugs = [slug(gr[0]["p"]["Tên hàng"]) for gr in groups]
    aliases = assign_aliases(slugs)
    cnt = Counter(slugs)
    S["alias_dup_groups"] = sum(1 for v in cnt.values() if v > 1)
    S["alias_dup_rows"] = sum(v for v in cnt.values() if v > 1)

    alias_of_sku, thuong_rows = {}, []
    n_multi_groups = n_multi_rows = n_neg = n_service = n_lot = 0
    frac_stock = []
    for gr, a in zip(groups, aliases):
        if len(gr) > 1:
            n_multi_groups += 1
            n_multi_rows += len(gr)
        for k, r in enumerate(gr):
            p, u = r["p"], r["u"]
            alias_of_sku[u["Mã hàng"]] = a
            alias_of_sku[p["Mã hàng"]] = a
            o = {c: None for c in COLS_THUONG}
            first = k == 0
            if first:
                o["Đường dẫn/Alias"] = a
                o["Tên sản phẩm*"] = get(p, "Tên hàng")
                o["Mô tả sản phẩm"] = get(p, "Mô tả")
                o["Nhãn hiệu"] = get(p, "Thương hiệu")
                vat = to_float(get(p, "VAT (%)"))
                if vat and vat > 0:
                    o["Tags"] = f"Thuế {int(vat) if vat == int(vat) else vat}%"
            o["Loại sản phẩm"] = get(p, "Nhóm hàng(3 Cấp)")
            o["Yêu cầu vận chuyển"] = "Có"
            o["Hiển thị*"] = "Có"
            o["Áp dụng thuế"] = "Không"
            for j, (n, v) in enumerate(parse_attrs(get(p, "Thuộc tính")), 1):
                if first:
                    o[f"Thuộc tính {j}"] = n
                o[f"Giá trị thuộc tính {j}"] = v
            o["Mã SKU"] = get(u, "Mã hàng")
            o["Barcode"] = get(u, "Mã vạch")
            o["Đơn vị tính"] = get(u, "ĐVT")
            o["Ảnh đại diện"] = first_image(get(p, "Hình ảnh (url1,url2...)") or get(u, "Hình ảnh (url1,url2...)"))
            service = (get(p, "Loại hàng") or "") == "Dịch vụ"
            lot = (get(p, "Quản lý lô-hạn sử dụng") or "").lower() in ("có", "co")
            o["Quản lý kho"] = None if service else "Sapo"
            o["Quản lý lô - HSD"] = "Có" if lot else None
            o["Khối lượng"] = get(u, "Trọng lượng")
            o["Giá"] = num(get(u, price_col))
            o["Giá vốn"] = num(get(u, "Giá vốn"))
            tk = num(get(u, "Tồn kho"))
            if service:
                o["Cửa hàng chính_Tồn kho"] = 0
                n_service += 1
            elif lot:
                o["Cửa hàng chính_Tồn kho"] = None
                n_lot += 1
            elif tk is not None:
                if tk < 0:
                    n_neg += 1
                    tk = 0
                if tk != int(tk):
                    frac_stock.append([o["Mã SKU"], tk])
                o["Cửa hàng chính_Tồn kho"] = tk
            thuong_rows.append(o)
    S.update(multi_groups=n_multi_groups, multi_rows=n_multi_rows, stock_negative_to_zero=n_neg,
             service_rows=n_service, lot_rows=n_lot, fractional_stock=frac_stock)

    # ---------- Bước 5: Packsize ----------
    pack_rows, review_swap, review_round, no_alias = [], [], [], []
    for i in df.index:
        if is_combo[i]:
            continue
        old_base = i in newbase
        if not (is_pack[i] or old_base):
            continue
        r = df.loc[i]
        if old_base:
            ref_i, q, qref, kind = newbase[i], 1.0, qn[i], "Gốc cũ"
        else:
            b = r["Mã ĐVT Cơ bản"].strip()
            if b not in by_sku:  # SP gốc không có trong file
                ref_i, q, qref, kind = None, df.at[i, "_q"], 1.0, "Mồ côi"
            else:
                bi = by_sku[b]
                if i in new_base_idx:
                    continue  # đã thành SP Thường
                q = df.at[i, "_q"]
                if bi in newbase:
                    ref_i, qref, kind = newbase[bi], qn[bi], "Đơn vị khác"
                else:
                    ref_i, qref, kind = bi, 1.0, "Packsize thường"
        rel = q / qref
        sl = max(1, rnd(rel))
        exact = abs(rel - round(rel)) < EPS and round(rel) >= 1
        ref_sku = df.at[ref_i, "Mã hàng"] if ref_i is not None else r["Mã ĐVT Cơ bản"]
        o = {c: None for c in COLS_PACK}
        o["Đường dẫn/Alias"] = alias_of_sku.get(ref_sku)
        o["Tên sản phẩm"] = get(r, "Tên hàng")
        o["Mã SKU"] = r["Mã hàng"]
        o["SKU tham chiếu"] = ref_sku
        o["Đơn vị tính*"] = get(r, "ĐVT")
        o["Số lượng*"] = sl
        o["Barcode"] = get(r, "Mã vạch")
        o["Giá bán"] = num(get(r, price_col))
        for j, (n, v) in enumerate(parse_attrs(get(r, "Thuộc tính")), 1):
            o[f"Thuộc tính {j}"], o[f"Giá trị thuộc tính {j}"] = n, v
        pack_rows.append(o)
        if not o["Đường dẫn/Alias"]:
            no_alias.append(r["Mã hàng"])
        if kind in ("Gốc cũ", "Đơn vị khác"):
            ref = df.loc[ref_i]
            review_swap.append([ref["Mã hàng"], ref["Tên hàng"], get(ref, "ĐVT"), r["Mã hàng"],
                                get(r, "ĐVT"), get(r, "Quy đổi") or "1", sl, kind])
        if not exact:
            review_round.append([r["Mã hàng"], r["Tên hàng"], get(r, "ĐVT"), ref_sku, round(rel, 4), sl,
                                 "Đảo ngược" if kind in ("Gốc cũ", "Đơn vị khác") else "Thuận"])
    S.update(pack_rows=len(pack_rows), reverse_rows=int((df.loc[is_pack, "_q"] < 1).sum()),
             swap_groups=len(newbase), pack_from_swap=len(review_swap), rounded=review_round,
             pack_no_alias=no_alias, pack_orphans=[df.at[i, "Mã hàng"] for i in orphans])

    # ---------- Bước 6: Combo ----------
    combo_rows, comp_missing, comp_remap = [], [], []
    cidx = list(df.index[is_combo])
    thuong_alias = set(aliases)
    calias = assign_aliases([slug(df.at[i, "Tên hàng"]) for i in cidx], reserved=thuong_alias)
    skus = set(df["Mã hàng"])
    n_cut = 0
    for i, a in zip(cidx, calias):
        r = df.loc[i]
        comps = []
        for part in (get(r, "Hàng thành phần") or "").split("|"):
            part = part.strip()
            if not part:
                continue
            sk, sep, qt = part.rpartition(":")
            if not sep:
                sk, qt = part, "1"
            qv = to_float(qt, 1.0)
            if sk in swapped_new_sku:
                nsk, nq = swapped_new_sku[sk], qv / swapped_q[sk]
                comp_remap.append([r["Mã hàng"], r["Tên hàng"], sk, qv, nsk, round(nq, 4)])
                sk, qv = nsk, nq
            elif sk not in skus:
                comp_missing.append([r["Mã hàng"], r["Tên hàng"], sk])
            comps.append((sk, fmt_qty(qv)))
        if len(comps) > MAX_COMBO_COMPONENTS:
            n_cut += 1
            comps = comps[:MAX_COMBO_COMPONENTS]
        o = {c: None for c in COLS_COMBO}
        o["Đường dẫn/Alias"] = a
        o["Tên sản phẩm*"] = get(r, "Tên hàng")
        o["Mô tả sản phẩm"] = get(r, "Mô tả")
        o["Loại sản phẩm"] = get(r, "Nhóm hàng(3 Cấp)")
        o["Yêu cầu vận chuyển"], o["Hiển thị*"], o["Áp dụng thuế"] = "Có", "Có", "Không"
        for j, (n, v) in enumerate(parse_attrs(get(r, "Thuộc tính")), 1):
            o[f"Thuộc tính {j}"], o[f"Giá trị thuộc tính {j}"] = n, v
        o["Mã SKU"] = r["Mã hàng"]
        o["Barcode"] = get(r, "Mã vạch")
        o["Đơn vị tính"] = get(r, "ĐVT")
        o["Ảnh đại diện"] = first_image(get(r, "Hình ảnh (url1,url2...)"))
        o["Giá"] = num(get(r, price_col))
        o["Giá vốn"] = num(get(r, "Giá vốn"))
        if comps:
            o["SKU sản phẩm thành phần"], o["Số lượng sản phẩm thành phần"] = comps[0]
        combo_rows.append(o)
        for sk, qt in comps[1:]:
            e = {c: None for c in COLS_COMBO}
            e["SKU sản phẩm thành phần"], e["Số lượng sản phẩm thành phần"] = sk, qt
            combo_rows.append(e)
    S.update(combo_count=len(cidx), combo_rows=len(combo_rows), combo_cut=n_cut,
             combo_components_missing=comp_missing, combo_components_remapped=comp_remap)

    # ---------- Ghi file ----------
    files = {}
    if thuong_rows:
        files["sp_thuong_sapo.xlsx"] = [("SP Thường", COLS_THUONG, thuong_rows)]
    if pack_rows:
        files["sp_packsize_sapo.xlsx"] = [("SP Packsize", COLS_PACK, pack_rows)]
    if combo_rows:
        files["sp_combo_sapo.xlsx"] = [("SP Combo", COLS_COMBO, combo_rows)]
    if review_swap or review_round or comp_remap or comp_missing:
        files["doi_chieu_quy_doi_nguoc.xlsx"] = [
            ("Đảo gốc - packsize", ["SKU SP Thường (Sapo)", "Tên", "ĐVT SP Thường", "SKU packsize",
                                    "ĐVT packsize", "Quy đổi KiotViet", "Số lượng Sapo", "Vai trò"], review_swap),
            ("Làm tròn cần kiểm tra", ["SKU packsize", "Tên", "ĐVT", "SKU tham chiếu", "Số lượng tính được",
                                       "Số lượng Sapo", "Loại"], review_round),
            ("Combo đã đổi thành phần", ["SKU combo", "Tên combo", "SKU thành phần cũ", "SL cũ",
                                         "SKU thành phần mới", "SL mới"], comp_remap),
            ("Combo thiếu thành phần", ["SKU combo", "Tên combo", "SKU thành phần không có trong file"],
             comp_missing)]
    for name, sheets in files.items():
        save_xlsx(os.path.join(outdir, name), sheets)
    S["files"] = {n: len(s[0][2]) for n, s in files.items()}
    S["rows_thuong"] = len(thuong_rows)
    with open(os.path.join(outdir, "summary.json"), "w", encoding="utf-8") as f:
        json.dump(S, f, ensure_ascii=False, indent=2, default=str)
    return S


def print_summary(S):
    if "error" in S:
        print("LỖI:", S["error"])
        return
    print(f"File: {S['file']} | dòng đầu vào {S['rows_in']} | bỏ qua {S['rows_skipped']}")
    print(f"SP Thường {S['rows_thuong']} | Packsize {S['pack_rows']} | Combo {S['combo_count']} ({S['combo_rows']} dòng)")
    print(f"Cột thiếu: {S['missing_cols'] or 'không'} | cột giá dùng: {S['price_col_used']}")
    print(f"Alias trùng: {S['alias_dup_groups']} nhóm / {S['alias_dup_rows']} dòng | nhóm phiên bản: "
          f"{S['multi_groups']} nhóm / {S['multi_rows']} dòng")
    print(f"Tồn âm→0: {S['stock_negative_to_zero']} | Dịch vụ: {S['service_rows']} | Quản lý lô: {S['lot_rows']} | "
          f"tồn lẻ: {len(S['fractional_stock'])}")
    print(f"Quy đổi ngược: {S['reverse_rows']} dòng | nhóm đảo {S['swap_groups']} | packsize phát sinh {S['pack_from_swap']}")
    print(f"Làm tròn cần kiểm tra: {len(S['rounded'])} | packsize thiếu alias: {len(S['pack_no_alias'])} | "
          f"SP gốc không có trong file: {len(S['pack_orphans'])}")
    print(f"Combo: cắt >20 thành phần {S['combo_cut']} | đổi thành phần {len(S['combo_components_remapped'])} | "
          f"thiếu thành phần {len(S['combo_components_missing'])}")
    for w in S["warnings"]:
        print("Cảnh báo:", w)
    print("Đã tạo:", ", ".join(f"{n} ({c} dòng)" for n, c in S["files"].items()), "+ summary.json")


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description="KiotViet -> Sapo Omni V3 (sản phẩm)")
    ap.add_argument("input")
    ap.add_argument("outdir")
    a = ap.parse_args()
    res = convert(a.input, a.outdir)
    print_summary(res)
    sys.exit(2 if "error" in res else 0)
