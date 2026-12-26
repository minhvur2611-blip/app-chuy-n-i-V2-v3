#!/usr/bin/env python3
"""CLI cho công cụ chuyển Sapo V2 -> V3, để người hoặc AI agent gọi.

Đặt file này cạnh mã nguồn của app (server.py, rules*.py, convert*.py, ...).
stdout luôn là đúng 1 object JSON.
Mã thoát: 0 đạt | 1 dữ liệu còn lỗi | 2 sai tham số | 3 giấy phép | 4 lỗi hệ thống
"""
import argparse, json, os, sys, time

def out(code, **data):
    print(json.dumps({"exit_code": code, **data}, ensure_ascii=False, indent=2, default=str))
    sys.exit(code)

class Parser(argparse.ArgumentParser):
    def error(self, message):
        out(2, loi=message)

def parse():
    p = Parser(description="Sapo V2 -> V3")
    sub = p.add_subparsers(dest="cmd", required=True)
    b = sub.add_parser("branches", help="Liệt kê cột kho trong file sản phẩm")
    b.add_argument("--all", required=True)
    for cmd in ("check", "convert"):
        c = sub.add_parser(cmd)
        c.add_argument("type", choices=["sp", "kh", "ncc"])
        c.add_argument("--all", required=True, help="File V2 chính")
        c.add_argument("--combo")
        c.add_argument("--quydoi")
        c.add_argument("--out", required=True)
        c.add_argument("--map", action="append", default=[], metavar="CỘT_KHO=TÊN_CHI_NHÁNH_V3")
        c.add_argument("--no-stock", action="store_true", help="Cố ý không chuyển tồn kho")
    a = sub.add_parser("apply", help="Ghi file lỗi đã sửa NGƯỢC vào file V2 gốc")
    a.add_argument("--goc", required=True)
    a.add_argument("--loi", required=True)
    a.add_argument("--out", required=True)
    a.add_argument("--yes", action="store_true", help="Xác nhận được phép ghi vào file gốc")
    return p.parse_args()

def main():
    args = parse()
    for name in ("all", "combo", "quydoi", "goc", "loi"):
        path = getattr(args, name, None)
        if path and not os.path.isfile(path):
            out(2, loi=f"Không tìm thấy file --{name}: {path}")
    try:
        import server, convert, giay_phep
    except ImportError as e:
        out(4, loi=f"Thiếu mã nguồn hoặc thư viện: {e}")

    # Cùng luật giấy phép với giao diện
    gp = giay_phep.kiem_tra()
    if not gp.get("ok"):
        out(3, loi=gp.get("loi_nhan"), ly_do=gp.get("ly_do"), ma_may=gp.get("ma_may"))

    if args.cmd == "branches":
        cols = [str(c) for c in convert.doc_tieu_de(args.all)
                if c and str(c).endswith(server.COT_TON_KHO_HAU_TO)]
        out(0, kho=[{"cot": c, "goi_y": c.replace("LC_", "").replace(server.COT_TON_KHO_HAU_TO, "")}
                    for c in cols])

    if args.cmd == "apply":
        if not args.yes:
            out(2, loi="apply sẽ sửa file V2 gốc. Hỏi người dùng, được đồng ý mới thêm --yes.")
        job, d = server.chay_ap_nguoc, {"goc": args.goc, "loi": args.loi, "out": args.out}
    else:
        chi_nhanh = []
        for item in args.map:
            cot, sep, ten = item.rpartition("=")
            if not sep or not cot.strip() or not ten.strip():
                out(2, loi=f"--map sai dạng: {item}")
            chi_nhanh.append({"cot": cot, "ten": ten.strip(), "lay": True})
        if args.type == "sp":
            if not chi_nhanh and not args.no_stock:
                out(2, loi="Cần --map (xem lệnh branches) hoặc --no-stock.")
            header = convert.doc_tieu_de(args.all)
            sai = [c["cot"] for c in chi_nhanh if c["cot"] not in header]
            if sai:
                out(2, loi=f"Cột kho không có trong file: {sai}")
        prefix = {"sp": "", "kh": "kh_", "ncc": "ncc_"}[args.type]
        action = {"check": "kiem_tra", "convert": "chuyen_doi"}[args.cmd]
        job = getattr(server, f"chay_{prefix}{action}")
        d = {"all": args.all, "combo": args.combo, "quydoi": args.quydoi,
             "out": args.out, "chi_nhanh": chi_nhanh}
        # Soát trước khi chuyển: còn lỗi CHẶN thì dừng với mã 1
        if args.cmd == "convert":
            st = run(server, getattr(server, f"chay_{prefix}kiem_tra"), d)
            if st.get("loi_he_thong"):
                report(st)
            if args.type == "sp":
                bi_chan = not st.get("sach")
            else:
                bi_chan = any(n.get("chan") for n in st.get("nhom_loi") or [])
            if bi_chan:
                report(st, "Chưa chuyển đổi: dữ liệu còn lỗi chặn.", code=1)

    report(run(server, job, d))

def run(server, job, d):
    server.bat_dau(job, d)
    while True:
        st = server.TT.anh()
        if not st["dang_chay"]:
            return st
        time.sleep(0.2)

def report(st, note=None, code=None):
    if st.get("loi_he_thong"):
        out(4, loi=st["loi_he_thong"], loi_ghi_file=st.get("loi_ghi_file"))
    if code is None:
        code = 1 if st.get("sach") is False or st.get("so_loi") else 0
    keys = ("so_loi", "nhom_loi", "canh_bao", "file_loi", "duong_dan_chi_tiet",
            "ket_qua", "ket_qua_kh", "ket_qua_ncc", "ket_qua_sua")
    data = {k: st[k] for k in keys if st.get(k) not in (None, [], "")}
    if note:
        data["ghi_chu"] = note
    out(code, **data)

if __name__ == "__main__":
    try:
        main()
    except SystemExit:
        raise
    except Exception as e:
        out(4, loi=f"{type(e).__name__}: {e}")
