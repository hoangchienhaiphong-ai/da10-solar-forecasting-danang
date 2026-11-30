# KỊCH BẢN QUAY VIDEO DEMO SẢN PHẨM NGHIÊN CỨU (THỜI LƯỢNG CHUẨN 03:00 PHÚT)
**Dự án 10 (`DA10`) — Sinh viên:** Nguyễn Hữu Lộc (`3120225083`, Lớp `25CNTT3`)

## Chuẩn bị trước khi bấm máy quay (OBS Studio hoặc `Win + Alt + R`)
1. Mở sẵn VS Code tại thư mục `da10_solar_danang/` với cỡ chữ `14pt` dễ đọc (chế độ sáng hoặc tối độ tương phản cao).
2. Mở sẵn 3 tab: (Tab 1) Terminal PowerShell đã kích hoạt `.venv_da10`, (Tab 2) `notebooks/DA10_Solar_Forecasting_DaNang.ipynb`, (Tab 3) `cards/Model_Card.pdf` & `results/figures/fig02_model_benchmark_ci.png`.

---

## Phân cảnh chi tiết theo mốc giây (`00:00 – 03:00`)

- **`00:00 – 00:30` | Giới thiệu bài toán, dữ liệu thật & liêm chính Pre-registration:**
  - *Màn hình:* Hiển thị `README.md`, `prereg/PreRegistration_DA10.md` và chạy `git log --oneline` trong Terminal.
  - *Lời thoại:* "Em chào thầy PGS.TS. Trần Văn Hưng ạ. Em là Nguyễn Hữu Lộc, MSSV 3120225083, lớp 25CNTT3. Sau đây em xin trình bày sản phẩm nghiên cứu tái lập Dự án 10: Đánh giá đối chứng các mô hình học máy có giải thích trong dự báo trước 1 ngày bức xạ mặt trời toàn phần mặt đất tại ô lưới NASA POWER bao TP. Đà Nẵng giai đoạn 2015–2025. Trên lịch sử Git, bản đăng ký trước `PreRegistration_DA10.md` và mã băm dữ liệu gốc `SHA256SUMS.txt` đã được khóa dấu thời gian ở commit gốc trước khi em chạy tập kiểm tra độc lập 2024–2025."

- **`00:30 – 01:10` | Chạy trực tiếp kiểm thử tự động 0% rò rỉ dữ liệu (`pytest`):**
  - *Màn hình:* Gõ lệnh `pytest tests/test_no_leakage.py -v` trong môi trường Python 3.11 (`.venv_da10`) — hiển thị `5 passed` màu xanh trong ~2 giây; mở nhanh hàm `test_strict_temporal_causality_under_future_perturbation`.
  - *Lời thoại:* "Để loại bỏ hoàn toàn rò rỉ dữ liệu thời gian, em định danh mỗi dòng theo `target_date = t+1`, loại bỏ ngày `2023-12-31` khỏi `feature_date` của tập Train và chỉ cho phép 3 biến hình học thiên văn biết trước ở ngày `t+1`. Khi chạy `pytest`, cả 5 bài kiểm thử đều PASS 100%, bao gồm phép thử gán nhiễu ngẫu nhiên vào toàn bộ tương lai sau ngày `t` mà vector đặc trưng `X_t` vẫn bất biến tuyệt đối."

- **`01:10 – 02:15` | Trình diễn Notebook tái lập, bảng Benchmark & Kết quả kiểm định:**
  - *Màn hình:* Chuyển sang `DA10_Solar_Forecasting_DaNang.ipynb`, lướt mượt qua Cell 2 (`header` JSON `CERES SYN1deg` + `MERRA-2`), Cell 4 (`benchmark_all_runs.csv` có cả dòng `failed`), Cell 5 (`fig02_model_benchmark_ci.png`) và Cell 6 (`statistical_tests_dm_holm.csv`).
  - *Lời thoại:* "Toàn bộ thực nghiệm từ dữ liệu thô đến 8 biểu đồ 300 DPI được đóng gói tái lập trong Notebook có hỗ trợ chạy trực tiếp trên Google Colab. Với cùng ngân sách tinh chỉnh 20 cấu hình trên `TimeSeriesSplit(gap=1)` và tổ hợp 5 hạt giống cố định, `XGBoost` đạt RMSE thấp nhất `1,151 kWh/m²/ngày`, tăng kỹ năng dự báo `+15,43%` so với chuẩn ngành `Smart Persistence` với `p_Holm = 5,4e-10` theo kiểm định `Diebold–Mariano HAC-HLN`. Đáng chú ý, so với hồi quy `Ridge`, `XGBoost` tuy thắng có ý nghĩa thống kê (`p_Holm = 0,0197`) nhưng chỉ giảm `2,31%` RMSE — chưa đạt ngưỡng `5%` của giả thuyết `H1b`, và em giữ nguyên kết quả âm tính một phần này để phân tích giới hạn vật lý khi thiếu dự báo mây số trị ngày `t+1`."

- **`02:15 – 03:00` | Phân tích vật lý SHAP, Conformal 90% PI, Huế Zero-shot & Tổng kết:**
  - *Màn hình:* Cuộn qua Cell 7 (`fig04_conformal_90pi_monsoon.png`), Cell 8 (`fig05_shap_beeswarm.png`, `fig07_shap_stability_and_groups.png`), Cell 9 (`fig08_stress_extreme_and_hue.png`) và mở nhanh `cards/Data_Card.pdf` + `cards/Model_Card.pdf`.
  - *Lời thoại:* "Ở phần giải thích `TreeSHAP` và định lượng bất định, thứ hạng đặc trưng rất ổn định qua 5 seeds (`Spearman = 0,986`), khoảng dự báo `Split Conformal 90%` đạt độ phủ `90,42%` toàn tập nhưng sụt nhẹ còn `88,93%` vào mùa mưa bão Đà Nẵng, và khi chuyển giao không huấn luyện lại sang ô lưới TP. Huế bên kia đèo Hải Vân, các mô hình học máy vẫn duy trì kỹ năng dự báo dương. Đi kèm kho mã là `Data Card`, `Model Card` 1 trang và bộ kiểm tra `verify_submission.py` đạt `PASS 6/6`. Em xin cảm ơn thầy đã theo dõi ạ!"
