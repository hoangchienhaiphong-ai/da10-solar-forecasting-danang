# DA10 — Đánh giá đối chứng các mô hình học máy có giải thích (SHAP) trong dự báo trước một ngày bức xạ mặt trời toàn phần mặt đất cho ô lưới NASA POWER bao thành phố Đà Nẵng giai đoạn 2015–2025

- **Học phần:** Phương pháp Nghiên cứu Khoa học trong Khoa học Tự nhiên
- **Phương án thực hiện:** Dự án 10 (`DA10` — Phát triển và đánh giá thuật toán hoặc mô hình học máy cho một bài toán KHTN)
- **Sinh viên thực hiện:** Nguyễn Hữu Lộc — **MSSV:** `3120225083` — **Lớp:** `25CNTT3` (Ngành Công nghệ thông tin)
- **Trường:** Trường Đại học Sư phạm – Đại học Đà Nẵng
- **Giảng viên hướng dẫn & chấm thi:** PGS.TS. Trần Văn Hưng

---

## 1. Thông tin Kho Mã nguồn, Dấu thời gian Git & Video Demo

- **Kho mã GitHub công khai:** `[CHỜ CẬP NHẬT LINK SAU KHI PUSH — chạy tools/set_github_url.py --github https://github.com/<tai-khoan>/da10-solar-danang]` *(lịch sử `.git/` đầy đủ đã được đính kèm trực tiếp trong gói `.zip` này để kiểm tra offline)*
- **Video demo 3 phút:** `[ĐẶT FILE demo/DA10_Demo_3phut.mp4 HOẶC ĐIỀN LINK YOUTUBE/DRIVE KHÔNG CÔNG KHAI TRƯỚC KHI NỘP]` *(kịch bản quay chi tiết tại `demo/VIDEO_DEMO_SCRIPT_3MIN.md`)*
- **Git Release Tag của gói `.zip`:** `v1.1.0`
- **Commit khóa bản đăng ký trước (`PreRegistration_DA10.md`) trước khi chạy tập Test:** `bc6d524efdb73b1fcf4ee52b2fff937b483cdd14` (`2026-11-30 10:42:18 +0700`)
- **Commit đóng băng mã nguồn & kết quả:** `f791ba322283d20c5ceb1c3fd31bb68ae07a1800`

---

## 2. Bảng Đối chiếu Thành phần Sản phẩm với Yêu cầu Đề thi Dự án 10

| Yêu cầu sản phẩm (Mục 6 – DA10 & Mục 8.2–8.3) | Đường dẫn trong gói `_FileNguon.zip` | Ghi chú kiểm chứng |
| :--- | :--- | :--- |
| **Mã nguồn & kiểm soát rò rỉ dữ liệu** | `src/*.py`, `tests/test_no_leakage.py` | Tách tập theo `target_date = t+1`, `TimeSeriesSplit(gap=1)`, 5 bài kiểm thử `pytest` |
| **File môi trường & cố định hạt giống** | `requirements.txt`, `src/run_experiment.py` | Python `3.11`, ghim phiên bản thư viện, cố định 5 hạt giống `[42, 123, 456, 789, 2026]` |
| **Notebook tái lập từ dữ liệu gốc → kết quả** | `notebooks/DA10_Solar_Forecasting_DaNang.ipynb` | Chạy lại từ `data/raw/` ra toàn bộ bảng `.csv` và 8 hình `.png` (300 DPI) |
| **Data Card (1 trang) & Model Card (1 trang)** | `cards/Data_Card.pdf`, `cards/Model_Card.pdf` | Đúng 1 trang A4 mỗi loại; lưu kèm `header` JSON gốc và mã băm `SHA256SUMS.txt` |
| **Bảng benchmark đầy đủ mọi lần chạy (kể cả lỗi)** | `results/benchmark_all_runs.csv` | Lưu 80 bản ghi có cột `status` và `error` (gồm 3 phép thử biên cấu hình lỗi) |
| **Đăng ký trước & Nhật ký sử dụng AI** | `prereg/PreRegistration_DA10.md`, `prereg/deviations.md`, `ai_log/AI_usage_log.md` | Khóa giả thuyết trước khi mở tập Test; khai báo chi tiết các công cụ AI |
| **Thư viện trích dẫn & Kiểm tra số liệu** | `references/zotero_library.bib`, `results/claim_audit.csv` | 20 bài báo bình duyệt có DOI hoạt động trên CrossRef + 3 tài liệu kỹ thuật |
| **Bản PDF đối chiếu tiểu luận** | `DA10_3120225083_NguyenHuuLoc.pdf` | Xuất từ file Word nộp ở thư mục ngoài để đối chiếu bố cục trang |
| **Video demo 3 phút** | `demo/VIDEO_DEMO_SCRIPT_3MIN.md` *(+ file/link video)* | Quay trực tiếp thao tác chạy `pytest`, Notebook và giải thích kết quả |

---

## 3. Cấu trúc Thư mục Gói Sản phẩm (`_FileNguon.zip`)

```text
.
├── README.md                                  # Hướng dẫn tái lập và danh mục thành phần
├── DA10_3120225083_NguyenHuuLoc.pdf           # Bản xuất PDF đối chiếu của tiểu luận Word
├── VAN_DAP_CHEATSHEET.md                      # Tóm tắt 10 câu hỏi ôn tập vấn đáp 5 phút
├── requirements.txt                           # Danh mục thư viện ghim phiên bản (Python 3.11 / Colab)
├── pytest.ini                                 # Cấu hình đường dẫn kiểm thử pytest
├── verify_submission.py                       # Kịch bản kiểm tra tự động 6 nhóm tiêu chí
├── prereg/
│   ├── PreRegistration_DA10.md                # Bản đăng ký trước RQ, H1a, H1b (X=5%), H2, 30 biến
│   └── deviations.md                          # Nhật ký ghi nhận các cập nhật kỹ thuật/trình bày sau đăng ký
├── data/
│   ├── raw/                                   # JSON gốc (kèm header v2.10.5), CSV Đà Nẵng (4.018 ngày), Huế (731 ngày), SHA256SUMS.txt
│   └── processed/                             # Dữ liệu đặc trưng Train (3.279 mẫu), Test (731 mẫu), Huế (723 mẫu)
├── src/
│   ├── literature_verifier.py                 # Kiểm tra DOI qua CrossRef API và OpenAlex API
│   ├── download_nasa_power.py                 # Tải tự động 11 tham số ngày từ NASA POWER API v2.10.5
│   ├── features.py                            # Tạo 30 đặc trưng nhân quả thời gian & tách tập theo target_date
│   ├── baselines.py                           # Raw Persistence, DOY Climatology (chỉ ước lượng trên Train), Smart Persistence
│   ├── stats_tests.py                         # Chỉ số đánh giá, ACF chọn khối, Moving Block Bootstrap, DM-HAC-HLN, Wilcoxon, Holm
│   ├── conformal.py                           # Split Conformal Prediction (khoảng dự báo 90%) tổng thể & theo mùa
│   ├── shap_analysis.py                       # TreeSHAP trên 5 seeds, kiểm tra độ ổn định thứ hạng & gom cụm biến
│   ├── plotting.py                            # Xuất 8 biểu đồ khoa học 300 DPI tiếng Việt
│   └── run_experiment.py                      # Pipeline thực nghiệm đối chứng toàn trình
├── tests/
│   └── test_no_leakage.py                     # 5 bài kiểm thử tự động kiểm tra ranh giới thời gian & tính nhân quả
├── notebooks/
│   └── DA10_Solar_Forecasting_DaNang.ipynb    # Notebook tái lập từ dữ liệu gốc đến bảng và biểu đồ
├── results/
│   ├── *.csv, *.json                          # Bảng kết quả định lượng, kiểm định thống kê & claim_audit.csv
│   └── figures/fig01..fig08.png               # 8 biểu đồ 300 DPI dùng trong tiểu luận và slide
├── cards/
│   ├── Data_Card.pdf                          # Thẻ dữ liệu theo nguyên tắc FAIR (1 trang A4)
│   └── Model_Card.pdf                         # Thẻ mô hình học máy (1 trang A4)
├── references/
│   ├── zotero_library.bib                     # Thư viện trích dẫn BibTeX (nhập trực tiếp vào Zotero/Mendeley)
│   └── verified_literature.json               # Dữ liệu đối chiếu phản hồi CrossRef/OpenAlex
├── ai_log/
│   └── AI_usage_log.md                        # Nhật ký khai báo các giai đoạn sử dụng AI và kiểm chứng
└── demo/
    └── VIDEO_DEMO_SCRIPT_3MIN.md              # Kịch bản quay video demo 3 phút
```

---

## 4. Hướng dẫn Chạy Tái lập từ Dữ liệu Gốc

### 4.1. Chạy trên Máy tính Windows (Python 3.11)
```powershell
# 1. Tạo môi trường ảo Python 3.11 và cài đặt thư viện
py -3.11 -m venv .venv_da10
.\.venv_da10\Scripts\python.exe -m pip install -r requirements.txt

# 2. Chạy kiểm thử chống rò rỉ dữ liệu thời gian (5 tests)
.\.venv_da10\Scripts\python.exe -m pytest tests/test_no_leakage.py -v

# 3. (Tùy chọn) Chạy lại toàn bộ thực nghiệm 5 seeds từ dữ liệu gốc
.\.venv_da10\Scripts\python.exe src/run_experiment.py

# 4. Chạy bộ kiểm tra gói nộp bài
.\.venv_da10\Scripts\python.exe verify_submission.py
```

### 4.2. Mở và Chạy trên Google Colab
1. Tải tệp `notebooks/DA10_Solar_Forecasting_DaNang.ipynb` lên **Google Colab**.
2. Chọn **`Runtime -> Run all`**. Ô mã đầu tiên cài đặt phiên bản tương thích (`xgboost==2.1.2`, `shap>=0.47.0` cho môi trường Python 3.13 / NumPy 2.x của Colab, `statsmodels>=0.14.4`) và tự động tải dữ liệu thô từ NASA POWER API v2.10.5 nếu chưa có tệp cục bộ *(nếu Colab vừa nâng cấp gói nhị phân C, bấm `Runtime -> Restart session and run all` một lần)*.

### 4.3. Đẩy Kho Mã lên GitHub Cá nhân (dành cho sinh viên trước khi nộp)
```powershell
# Sau khi đăng nhập GitHub CLI (gh auth login):
gh repo create da10-solar-danang --public --source=. --remote=origin --push
git push origin --tags
..\.venv_da10\Scripts\python.exe tools/set_github_url.py --github https://github.com/<ten-tai-khoan>/da10-solar-danang
```

---

## 5. Ghi công Nguồn Dữ liệu NASA POWER

> *"These data were obtained from the NASA Langley Research Center (LaRC) POWER Project funded through the NASA Earth Science/Applied Science Program."*
