# tncn-3-way-reconciliation

Skill ZCode/Antigravity đối chiếu 3 nguồn thuế TNCN theo framework SIPOC:
**Bảng tổng hợp thu nhập (PIT CALCULATION) ↔ Tờ khai quyết toán 05/QTT-TNCN (TK, 05-1, 05-2) ↔ Sổ cái chi tiết TK 3341/3342/3343** (GL năm tài chính lệch kỳ 01/07–30/06).

## Tính năng
- Đối chiếu chênh lệch TNCT và thuế khấu trừ theo năm (Δ1 bảng lương–QTT, Δ2, Δ3 bảng lương–sổ 334 quy về năm dương lịch).
- Kiểm tra thuế 05-2: không cư trú 20% / cư trú không ủy quyền 10% (marker `[x]`).
- Cổng đối chiếu 4 check/năm bắt buộc PASS trước khi giao (exit code 2 nếu FAIL).
- Xuất Excel 5 sheet: Cảnh báo (màu theo mức độ + căn cứ pháp lý TT 111/2013, NĐ 125/2020), Đối chiếu tổng hợp, Chi tiết nhân sự QTT, Diễn biến theo tháng, Cổng kiểm chứng.
- Đã kiểm chứng 24/24 PASS trên hồ sơ thật 2020–2025 (6 năm, 18 file).

## Cài đặt
```
pip install openpyxl
```

## Chạy
```bat
"C:\Users\Admin\AppData\Local\Programs\Python\Python312\python.exe" -I scripts\doi_chieu_tncn.py ^
  --bl "<thư_mục_bảng_lương_Y*.xlsx>" --qtt "<thư_mục_QTT_TNCN_*.xlsx>" --gl "<thư_mục_FY*.xlsx>" --years 2020-2025
```
Tùy biến quy ước tên file qua `--bl-pattern`, `--qtt-pattern`, `--gl-pattern`. Kết quả xuất vào `output/<timestamp>/`.

## Bảo mật
Chỉ chứa mã nguồn skill — không chứa dữ liệu khách hàng thật. File đầu vào luôn read-only.