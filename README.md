# DA10 — Đánh giá đối chứng các mô hình học máy có giải thích (SHAP) trong dự báo trước một ngày bức xạ mặt trời toàn phần mặt đất cho ô lưới NASA POWER bao thành phố Đà Nẵng giai đoạn 2015–2025

- **Học phần:** Phương pháp Nghiên cứu Khoa học trong Khoa học Tự nhiên
- **Phương án thực hiện:** Dự án 10 (`DA10` — Phát triển và đánh giá thuật toán hoặc mô hình học máy cho một bài toán KHTN)
- **Sinh viên thực hiện:** Nguyễn Hữu Lộc — **MSSV:** `3120225083` — **Lớp:** `25CNTT3` (Ngành Công nghệ thông tin)
- **Trường:** Trường Đại học Sư phạm – Đại học Đà Nẵng
- **Giảng viên hướng dẫn & đánh giá:** PGS.TS. Trần Văn Hưng

---

## 1. Định danh Kho Mã nguồn & Dấu thời gian Git (Truy vết Tái lập)

- **Liên kết kho GitHub cá nhân (mở quyền xem công khai cho giảng viên):** `https://github.com/NguyenHuuLoc-25CNTT3/DA10-Solar-Forecasting-DaNang`
- **Git Release Tag khớp tuyệt đối với gói `.zip` nộp bài:** `v1.0.0`
- **Pre-Registration Root Commit Hash (khóa trước khi chạy tập Test):** `bc6d524efdb73b1fcf4ee52b2fff937b483cdd14` (`2026-11-30 10:42:18 +0700`)
- **Pipeline & Results Frozen Commit Hash:** *(tự động điền chính xác bởi kịch bản đóng gói `package_submission.py`)*

---

## 2. Cấu trúc Thành phần Gói Sản phẩm Nghiên cứu (`_FileNguon.zip`)

```text
.
├── README.md                                  # Tài liệu hướng dẫn tái lập & danh mục thành phần
├── DA10_3120225083_NguyenHuuLoc.pdf           # Bản xuất PDF chuẩn xác từng trang từ Word COM (đối chiếu định dạng)
├── VAN_DAP_CHEATSHEET.md                      # Tài liệu ôn vấn đáp 1 trang (10 câu hỏi khó + đáp án 30s + dòng code)
├── requirements.txt                           # Phiên bản thư viện ghim chặt (tương thích Python 3.11 & Google Colab)
├── pytest.ini                                 # Cấu hình đường dẫn kiểm thử pytest
├── verify_submission.py                       # Kịch bản kiểm định tự động toàn diện (PASS 6/6 bài kiểm tra)
├── prereg/
│   ├── PreRegistration_DA10.md                # Bản đăng ký trước RQ, H1a, H1b (X=5%), H2, 30 biến & giao thức kiểm định
│   └── deviations.md                          # Nhật ký theo dõi sai lệch sau đăng ký trước
├── data/
│   ├── raw/                                   # JSON gốc (kèm header v2.10.5), CSV Đà Nẵng (4.018 ngày), Huế (731 ngày), SHA256SUMS.txt
│   └── processed/                             # Bảng đặc trưng đã tách nhân quả Train (3.279 mẫu), Test (731 mẫu), Huế (723 mẫu)
├── src/
│   ├── literature_verifier.py                 # Truy vấn & xác thực 20 DOI bình duyệt qua CrossRef/OpenAlex API
│   ├── download_nasa_power.py                 # Tải tự động 11 tham số ngày từ NASA POWER API v2.10.5
│   ├── features.py                            # Tạo 30 đặc trưng nhân quả thời gian (4 cụm vật lý) & tách tập theo target_date
│   ├── baselines.py                           # Raw Persistence, DOY Climatology (chỉ fit trên Train), Smart Persistence
│   ├── stats_tests.py                         # Chỉ số dự báo, ACF chọn khối, Moving Block Bootstrap, DM-HAC-HLN, Wilcoxon, Holm
│   ├── conformal.py                           # Split Conformal Prediction (khoảng dự báo 90%) tổng thể & theo mùa
│   ├── shap_analysis.py                       # Exact TreeSHAP 5 seeds, độ ổn định thứ hạng & gom cụm đa cộng tuyến
│   ├── plotting.py                            # Xuất 8 biểu đồ khoa học 300 DPI tiếng Việt
│   ├── run_experiment.py                      # Pipeline thực nghiệm đối chứng toàn trình
│   ├── generate_cards_and_docs.py             # Sinh Data_Card.pdf, Model_Card.pdf, AI_usage_log.md, Cheatsheet, kịch bản demo
│   ├── build_slides.py                        # Sinh bộ slide vấn đáp 6 chính + 6 dự phòng (.pptx)
│   └── build_thesis_docx.py                   # Sinh tiểu luận chuẩn A4 (.docx) & xuất PDF qua Microsoft Word COM
├── tests/
│   └── test_no_leakage.py                     # 5 bài kiểm thử tự động chứng minh 0% rò rỉ dữ liệu thời gian
├── notebooks/
│   └── DA10_Solar_Forecasting_DaNang.ipynb    # Notebook tái lập đầy đủ từ dữ liệu gốc đến bảng/biểu đồ cuối cùng
├── results/
│   ├── *.csv, *.json                          # Toàn bộ bảng kết quả định lượng & benchmark_all_runs.csv (gồm cả lần lỗi biên)
│   └── figures/fig01..fig08.png               # 8 biểu đồ 300 DPI đưa vào tiểu luận và slide
├── cards/
│   ├── Data_Card.pdf                          # Thẻ dữ liệu chuẩn FAIR (1 trang A4)
│   └── Model_Card.pdf                         # Thẻ mô hình học máy có giải thích (1 trang A4)
├── references/
│   ├── zotero_library.bib                     # Thư viện trích dẫn BibTeX (20 bài bình duyệt DOI thật + 3 tài liệu kỹ thuật)
│   └── verified_literature.json               # Kết quả kiểm tra phản hồi HTTP 200 từ CrossRef API
├── ai_log/
│   └── AI_usage_log.md                        # Nhật ký khai báo trung thực các mô hình AI đã sử dụng
└── demo/
    └── VIDEO_DEMO_SCRIPT_3MIN.md              # Kịch bản phân cảnh quay video demo sản phẩm thời lượng 03:00 phút
```

---

## 3. Hướng dẫn Chạy Tái lập Hoàn chỉnh từ Dữ liệu Gốc

### Cách 1: Chạy trên Máy tính Windows (Môi trường chuẩn Python 3.11)
```powershell
# 1. Tạo môi trường ảo Python 3.11 sạch và cài đặt thư viện đã ghim
C:\Users\Admin\AppData\Local\Programs\Python\Python311\python.exe -m venv .venv_da10
.\.venv_da10\Scripts\python.exe -m pip install -r requirements.txt

# 2. Chạy bộ kiểm thử tự động chứng minh 0% rò rỉ dữ liệu (5/5 PASS)
.\.venv_da10\Scripts\python.exe -m pytest tests/test_no_leakage.py -v

# 3. Chạy lại toàn bộ thực nghiệm đối chứng 5 seeds từ dữ liệu gốc
.\.venv_da10\Scripts\python.exe src/run_experiment.py

# 4. Kiểm định toàn diện gói nộp bài (PASS 6/6 bài kiểm tra tự động)
.\.venv_da10\Scripts\python.exe verify_submission.py
```

### Cách 2: Mở và Chạy trên Google Colab
1. Tải tệp `notebooks/DA10_Solar_Forecasting_DaNang.ipynb` (hoặc đồng bộ kho GitHub) lên **Google Colab**.
2. Chọn **`Runtime -> Run all`**. Ô mã đầu tiên (`Cell 1`) tự động cài đặt `xgboost==2.1.2`, `shap==0.46.0`, `statsmodels==0.14.4` và tự động tải dữ liệu thô từ cổng NASA POWER API v2.10.5 nếu chưa có tệp cục bộ.

---

## 4. Ghi công Bản quyền Dữ liệu Bắt buộc (NASA POWER Acknowledgment)

> *"These data were obtained from the NASA Langley Research Center (LaRC) POWER Project funded through the NASA Earth Science/Applied Science Program."*
