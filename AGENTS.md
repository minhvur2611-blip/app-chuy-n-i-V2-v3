# Công cụ chuyển Sapo V2 → V3: hướng dẫn cho AI agent

Chỉ thao tác qua `python cli.py`. stdout là JSON. Không tự viết lại luật chuyển đổi.

## Lệnh
    python cli.py branches --all sp.xlsx
    python cli.py check   sp  --all sp.xlsx [--combo c.xlsx] [--quydoi q.xlsx] --out KQ --map "LC_Kho A_Tồn kho ban đầu*=Chi nhánh 1"
    python cli.py convert sp  (cùng tham số)
    python cli.py check|convert kh  --all kh.xlsx  --out KQ
    python cli.py check|convert ncc --all ncc.xlsx --out KQ
    python cli.py apply --goc sp.xlsx --loi KQ/.../LOI_chi_tiet_de_sua.xlsx --out KQ --yes

## Quy trình
1. `branches` → HỎI người dùng tên chi nhánh V3 cho từng kho. Không tự dùng tên gợi ý.
2. `check`. Mã 1: báo tên lỗi, số lượng, đường dẫn file lỗi. Người dùng tự sửa.
3. `apply` chỉ khi người dùng nói đã sửa xong, đã đóng Excel và đồng ý ghi vào file gốc.
4. `check` lại đến khi sạch, rồi `convert`.
5. Báo số dòng từng file, cảnh báo và thứ tự nhập.

## Mã thoát
0 đạt · 1 dữ liệu còn lỗi · 2 sai tham số · 3 giấy phép (dừng, báo người dùng) · 4 lỗi hệ thống (đọc nhat_ky_loi.txt)

## Cấm
- Không tự sửa dữ liệu, không bỏ `--map` bằng `--no-stock` khi người dùng chưa đồng ý.
- Không sửa hoặc bỏ qua bước kiểm tra giấy phép.
- File khách hàng có dữ liệu cá nhân: không mở, không in từng dòng ra hội thoại, trừ khi người dùng yêu cầu.

## Thư viện
Python 3, `openpyxl`, `phonenumbers`.
