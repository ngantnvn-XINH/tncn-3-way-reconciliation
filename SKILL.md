---
name: tncn-3-way-reconciliation
description: >-
  Đối chiếu 3 nguồn thuế TNCN: bảng tổng hợp thu nhập (PIT CALCULATION) ↔ tờ khai quyết toán
  05/QTT-TNCN (TK, 05-1, 05-2) ↔ sổ cái chi tiết TK 3341/3342/3343 (GL năm tài chính lệch kỳ),
  tìm chênh lệch theo năm và theo cá nhân, xuất file Excel cảnh báo kèm căn cứ pháp lý theo
  framework SIPOC và cổng đối chiếu số liệu. Kích hoạt khi chị Ngân yêu cầu đối chiếu bảng lương
  với quyết toán TNCN, soi chênh lệch lương - thuế - sổ cái, rà soát 05/QTT-TNCN, kiểm tra
  thuế khấu trừ 10%/20% trên 05-2 — kể cả khi không nói rõ "đối chiếu 3 nguồn".
---

# Đối chiếu 3 nguồn TNCN: Bảng lương ↔ Quyết toán ↔ Sổ cái 334 (SIPOC)

Kỹ năng tái sử dụng cho mọi dự án có đủ 3 nhóm file: bảng tổng hợp thu nhập theo cá nhân,
tờ khai quyết toán TNCN, và sổ chi tiết general ledger (TK lương 334x). Đã kiểm chứng trên
hồ sơ FOURDIGIT VIETNAM 2020–2025 (24/24 cổng kiểm chứng PASS).

## 1. SIPOC

| Khâu | Nội dung |
|---|---|
| **Suppliers** | Kế toán đơn vị xuất bộ hồ sơ chuyển tỉnh/thanh tra (P3: sổ chi tiết BCDPS-NKS; P5: bảng tổng hợp thu nhập; Gmail: QTT_TNCN các năm). |
| **Inputs** | (1) `Y<nam>_*.xlsx` — sheet PIT CALCULATION dòng `Grand total` + khối tháng + khối chi tiết nhân sự; (2) `QTT_TNCN_<nam>.xlsx` — sheet `TK`, `05-1`, `05-2`; (3) `FY<ddmmyyyy>_*.xlsx` — sheet `3341`/`Acc 3341`, `3342`, `3343`. File gốc read-only tuyệt đối. |
| **Process** | (1) Khảo sát cấu trúc 18 file (sheet/dòng header) → (2) Script Python tuần tự: đọc bảng lương (Grand total + từng tháng), QTT (khớp theo NHãn chỉ tiêu), GL (cộng Nợ 334x quy về năm dương lịch) → (3) Đối chiếu Δ1/Δ2/Δ3 theo năm + kiểm tra thuế 05-2 → (4) Cổng đối chiếu 4 check/năm → (5) Xuất Excel 5 sheet vào `output/<timestamp>/`. |
| **Outputs** | `Canh bao doi chieu TNCN <y0>-<y1>.xlsx`: sheet Cảnh báo (màu CAO/TRUNG BÌNH/THẤP + căn cứ pháp lý), Đối chiếu tổng hợp, Chi tiết nhân sự QTT, Diễn biến theo tháng, Cổng kiểm chứng. |
| **Customers** | Chị Ngân & Đoàn kiểm tra (biên bản đối chiếu); skill hạ nguồn `vn-pit-tax-audit`, `nha-thau-tax-audit`; GitHub "Bộ Não Thứ 2". |

## 2. Cách chạy

```bat
"C:\Users\Admin\AppData\Local\Programs\Python\Python312\python.exe" -I "<skill>\scripts\doi_chieu_tncn.py" ^
  --bl "<thư_mục_bảng_lương>" --qtt "<thư_mục_QTT>" --gl "<thư_mục_GL>" [--years 2020-2025] [--out <thư_mục>]
```

- Quy ước tên file đổi được qua `--bl-pattern`, `--qtt-pattern`, `--gl-pattern` (mặc định `Y{y}_*.xlsx`, `QTT_TNCN_{y}.xlsx`, `FY*{fy}_*.xlsx`).
- Sheet bảng lương tự dò (dòng có `Grand total` trong 15 dòng đầu) — không cần hardcode tên sheet.
- Exit code 2 nếu có cổng kiểm chứng FAIL (kéo ra điều tra trước khi giao).

## 3. Logic đọc dữ liệu (đã kiểm chứng)

- **Bảng lương:** dòng `Grand total` và các dòng tháng — lấy dãy số liên tục **sau ô nhãn**
  (gross = số đầu, PIT = số cuối); dừng tại header `Taxble income` của khối chi tiết nhân sự.
- **QTT sheet TK:** khớp theo **nhãn chỉ tiêu** ("Tổng thu nhập chịu thuế…", "Tổng số thuế TNCN đã khấu trừ…")
  vì numbering mã chỉ tiêu đổi giữa các năm (2020 dùng [28]/[34], 2021+ dùng [23]/[31]).
- **05-1:** TNCT = cột 8 ([12]), thuế khấu trừ = cột 18 ([21]). **05-2:** TNCT = cột 7 ([11]), thuế = cột 11 ([15]),
  cột 6 = marker không cư trú `[x]`.
- **GL 334x:** cặp cột Debit/Credit = 2 cột nằm phải nhất trong header (3342 có Foreign Amount bên trái);
  FY kết thúc 30/06 → năm dương lịch y = T1–T6 từ FY(y) + T7–T12 từ FY(y+1).

## 4. Xử lý ngoại lệ (bài học bắt buộc)

| Ngoại lệ | Cách xử |
|---|---|
| `UnicodeEncodeError cp1252` khi in tiếng Việt (cờ `-I`) | `sys.stdout.reconfigure(encoding='utf-8', errors='replace')` đầu script. |
| Cột A chứa STT **số nguyên** trước nhãn tháng (2021 T1–T4) | Parse dãy số sau **ô nhãn**, không lấy "số đầu tiên của dòng". |
| Có 2 dòng `Grand total` (khối quý 2024) | Nhận **dòng đầu tiên**; dừng quét tháng tại header `Taxble income`. |
| Cột số phụ cuối dòng (2023: 502M/836M sau cột trống) | Dừng dãy số ở ô không phải số đầu tiên sau số đầu. |
| Mã chỉ tiêu TK đổi numbering giữa các năm | Khớp theo **nhãn chỉ tiêu**, không theo `[xx]`. |
| Thuế 05-2 ≠ 10% TNCT | Đối chiếu marker `[x]`: không cư trú = **20%**, cư trú không ủy quyền = 10% (Đk 25 TT 111/2013). Lệch >1% → cảnh báo TRUNG BÌNH. |
| Thiếu file GL năm đầu (FY30062020) | Bỏ qua phần phủ tháng tương ứng, ghi chú "dữ liệu GL chưa đủ", không suy diễn. |
| Ngày trong GL lẫn lộn datetime / `dd/mm/yyyy` / `yyyy-mm-dd` | parse_date thử nhiều format, validate khoảng ngày. |
| Lỗi cùng nguyên nhân ≥ 2 lần | Dừng ngay, inspect lại cấu trúc đầu vào, báo rõ nguyên nhân (max 2 retries). |

## 5. Cổng đối chiếu (bắt buộc trước khi giao)

Mỗi năm 4 check, tất cả phải PASS (Δ < 1 đ):
1. Σtháng TNCT bảng lương = Grand total; 2. Σtháng PIT = Grand total PIT;
3. TK TNCT = Σ05-1 + Σ05-2; 4. TK thuế = Σthuế 05-1 + Σthuế 05-2.
Cộng thêm: in bảng tổng hợp Δ1/Δ2/Δ3 theo năm (tối đa 20 dòng), tỷ lệ % chênh BL−GL,
liệt kê tháng thiếu trong GL. Chỉ báo cáo khi cổng PASS 100%.

## 6. Ngưỡng cảnh báo & căn cứ pháp lý

| Điều kiện | Mức | Căn cứ |
|---|---|---|
| Δ1/Δ2 (BL vs QTT) ≠ 0 | CAO | TT 80/2021/TT-BTC; truy thu + phạt 20% (Đk 16 NĐ 125/2020) |
| Thuế 05-2 lệch >1% so với 10%/20% | TRUNG BÌNH | Đk 25 TT 111/2013/TT-BTC |
| GL 334 thiếu tháng có lương | TRUNG BÌNH | Khoản 2 Đk 8 TT 111/2013 (TNCT tại thời điểm trả) |
| Chênh BL−GL >10% | TRUNG BÌNH | Rà soát chi chưa khấu trừ 10% |
| Chênh BL−GL 3–10% | THẤP (giải trình) | Lệch kỳ lương T12 trả T1, khoản trừ tại nguồn |

## 7. Đồng bộ

Sau khi test PASS: nhân bản nguyên thư mục skill sang
`C:\Users\Admin\.gemini\antigravity\scratch\<tên_skill>\` kèm README.md,
commit & push theo skill `github-second-brain-sync` (tài khoản `ngantnvn-XINH`).
Không đưa dữ liệu khách hàng thật (file `.xlsx` kết quả, đường dẫn hồ sơ khách) lên GitHub — chỉ mã nguồn skill.