# BẢN ĐĂNG KÝ TRƯỚC KẾ HOẠCH NGHIÊN CỨU & PHÂN TÍCH (PRE-REGISTRATION)
## Dự án 10 (`DA10`) — Học phần Phương pháp Nghiên cứu Khoa học trong Khoa học Tự nhiên

- **Tên đề tài khóa cứng:** *Đánh giá đối chứng các mô hình học máy có giải thích (SHAP) trong dự báo trước một ngày bức xạ mặt trời toàn phần mặt đất cho ô lưới NASA POWER bao thành phố Đà Nẵng giai đoạn 2015–2025*
- **Sinh viên thực hiện:** Nguyễn Hữu Lộc — **MSSV:** `3120225083` — **Lớp:** `25CNTT3` (Ngành Công nghệ thông tin)
- **Đơn vị đào tạo:** Trường Đại học Sư phạm – Đại học Đà Nẵng
- **Giảng viên giảng dạy & đánh giá:** PGS.TS. Trần Văn Hưng
- **Ngày khởi tạo & khóa đặc tả:** `2026-11-30` (cam kết `git commit` tạo dấu thời gian **TRƯỚC KHI** viết hay thực thi bất kỳ hàm đánh giá nào trên tập kiểm tra độc lập `Test: 2024–2025`).

---

## 1. Cam kết Liêm chính Khoa học & Quy tắc Chống HARKing / p-hacking

1. Toàn bộ câu hỏi nghiên cứu, hệ giả thuyết ($H_{1a}, H_{1b}, H_{2a}, H_{2b}$), ngưỡng hiệu năng thực tiễn ($X = 5,0\%$), danh mục 30 đặc trưng vật lý – thống kê, quy tắc tách tập nhân quả thời gian theo `target_date`, ngân sách tinh chỉnh siêu tham số (`n_iter = 20`) và quy trình kiểm định thống kê được khóa cứng tại văn bản này trước khi tiếp cận tập `Test (2024-01-01 .. 2025-12-31)`.
2. Tập `Test` (`731` ngày mục tiêu) chỉ được suy luận và đánh giá **đúng 1 lần duy nhất** sau khi hoàn tất chọn siêu tham số bằng kiểm định chéo thời gian trên tập `Train (2015–2023)`.
3. Nếu quá trình triển khai kỹ thuật phát sinh bất kỳ điểm điều chỉnh nào so với bản đăng ký này, mọi sai khác bắt buộc phải ghi nhận minh bạch tại `prereg/deviations.md`, tuyệt đối không sửa lùi lịch sử Git.
4. **Cam kết báo cáo kết quả âm tính:** Nếu bất kỳ giả thuyết nào không đạt ngưỡng kỳ vọng hoặc không đạt ý nghĩa thống kê sau hiệu chỉnh đa so sánh Holm–Bonferroni, nghiên cứu giữ nguyên và báo cáo đầy đủ kết quả âm tính, tập trung phân tích nguyên nhân vật lý khí quyển và giới hạn thông tin thay vì điều chỉnh lại giả thuyết.

---

## 2. Nguồn Dữ liệu & Phạm vi Không gian – Thời gian

- **Nguồn dữ liệu chính:** NASA Langley Research Center (LaRC) POWER Project — API `v2.10.5` (`community=RE`, chuẩn thời gian `LST` — Local Solar Time, `fill_value = -999.0`).
- **Phân tách nguồn vật lý thành phần:**
  1. *Nhóm bức xạ và mây* (`ALLSKY_SFC_SW_DWN`, `CLRSKY_SFC_SW_DWN`, `TOA_SW_DWN`, `CLOUD_AMT`): sản phẩm vệ tinh **NASA CERES SYN1deg** (lưới gốc $1^\circ \times 1^\circ \approx 110\text{ km} \times 110\text{ km}$, đơn vị bức xạ $\text{kWh}\cdot\text{m}^{-2}\cdot\text{ngày}^{-1}$).
  2. *Nhóm khí tượng cận bề mặt* (`T2M`, `T2M_MAX`, `T2M_MIN`, `RH2M`, `PS`, `WS10M`, `PRECTOTCORR`): mô hình tái phân tích đồng hóa **NASA GMAO MERRA-2** (lưới gốc $0,5^\circ \times 0,625^\circ$).
- **Ô lưới nghiên cứu chính:** Tâm thành phố Đà Nẵng (`16.0544°N, 108.2022°E`), giai đoạn `2015-01-01` đến `2025-12-31` (`4.018` ngày liên tục).
- **Ô lưới kiểm tra chuyển giao không gian (Zero-shot Spatial Transfer):** Tâm thành phố Huế (`16.4637°N, 107.5909°E` — phía Bắc đèo Hải Vân), giai đoạn `2024-01-01` đến `2025-12-31` (`731` ngày thô; sau khi tạo độ trễ tối đa 7 ngày thu được `723` ngày mục tiêu kiểm tra độc lập `2024-01-09` đến `2025-12-31` không huấn luyện lại).

---

## 3. Câu hỏi Nghiên cứu & Hệ Giả thuyết Khóa cứng

### 3.1. Câu hỏi nghiên cứu
- **RQ1:** Trong bài toán dự báo trước một ngày ($\tau = t + 1$) bức xạ mặt trời toàn phần mặt đất (`ALLSKY_SFC_SW_DWN`) tại ô lưới NASA POWER bao TP. Đà Nẵng dưới điều kiện không rò rỉ dữ liệu thời gian, hai mô hình tập hợp cây quyết định phi tuyến (`Random Forest`, `XGBoost`) có đạt kỹ năng dự báo dương so với `Smart Persistence` và giảm sai số $\text{RMSE}$ vượt ngưỡng thực tiễn so với hồi quy tuyến tính điều chuẩn `Ridge` hay không?
- **RQ2:** Đóng góp biên của các đặc trưng qua phân tích `TreeSHAP` có ổn định qua 5 hạt giống ngẫu nhiên và giữa hai họ mô hình cây, đồng thời có phản ánh nhất quán cơ chế vật lý truyền xạ khí quyển nhiệt đới gió mùa hay không?
- **RQ3:** Khoảng dự báo phi tham số 90% bằng *Split Conformal Prediction* và sai số dự báo biến đổi như thế nào giữa mùa khô (tháng 1–8), mùa mưa bão (tháng 9–12), nhóm 5% ngày mưa/mây cực đoan và khi chuyển giao không huấn luyện lại sang ô lưới TP. Huế?

### 3.2. Hệ giả thuyết kiểm chứng được
- **Giả thuyết $H_{1a}$ (So với chuẩn ngành dự báo bức xạ):** Tổ hợp trung bình 5 hạt giống của mô hình `XGBoost` đạt chỉ số kỹ năng dự báo dương so với `Smart Persistence` ($\text{SS}_{\text{smart}} = 1 - \text{RMSE}_{\text{XGB}}/\text{RMSE}_{\text{smart}} > 0$) trên tập kiểm tra độc lập `2024–2025`, với mức giảm tổn thất bình phương sai số có ý nghĩa thống kê theo kiểm định Diebold–Mariano phương sai HAC hiệu chỉnh mẫu hữu hạn Harvey–Leybourne–Newbold (**DM-HAC-HLN**, $\alpha = 0,05$, có hiệu chỉnh đa so sánh **Holm–Bonferroni**).
- **Giả thuyết $H_{1b}$ (Phi tuyến đối đầu Tuyến tính — Ngưỡng $X = 5,0\%$):** Tổ hợp 5 hạt giống của `XGBoost` giảm ít nhất **$X = 5,0\%$** chỉ số $\text{RMSE}$ so với baseline tuyến tính có điều chuẩn $L_2$ (`Ridge`) trên tập kiểm tra độc lập ($\frac{\text{RMSE}_{\text{Ridge}} - \text{RMSE}_{\text{XGB}}}{\text{RMSE}_{\text{Ridge}}} \times 100\% \ge 5,0\%$), kèm ý nghĩa thống kê theo kiểm định **DM-HAC-HLN** sau hiệu chỉnh **Holm–Bonferroni** ($\alpha = 0,05$).
  - *Cơ sở chọn ngưỡng $X = 5,0\%$ từ tài liệu bình duyệt:* Tổng quan các công bố bình duyệt (Voyant et al., 2017, DOI: `10.1016/j.renene.2016.12.095`; Yang et al., 2018, DOI: `10.1016/j.solener.2017.11.023`; Yang et al., 2020, DOI: `10.1016/j.solener.2020.04.019`; Safari et al., 2026, DOI: `10.55164/ajstr.v29i7.262134`; Riyanto et al., 2026, DOI: `10.63158/journalisi.v8i5.1778`) cho thấy mức giảm $\text{RMSE}$ tương đối của tập hợp cây phi tuyến so với mô hình tuyến tính/tham chiếu dao động rất rộng (từ $\sim 2\text{--}5\%$ ở dự báo tự hồi quy quy mô ngày không có dự báo mây số trị NWP ngày $t+1$, đến $15\text{--}50\%$ ở quy mô giờ hoặc bài toán hiệu chỉnh đồng thời). Do bài toán chỉ khai thác quan trắc $\le t$ và hình học thiên văn tất định tại $t+1$, ngưỡng bảo thủ có cơ sở **$X = 5,0\%$** được khóa cứng trước khi mở tập Test.
- **Giả thuyết $H_2$ (Tính nhất quán vật lý SHAP & Dị thường mùa mưa bão):**
  - *$H_{2a}$ (Nhất quán vật lý SHAP):* Trên tập kiểm tra độc lập, giá trị `TreeSHAP` có tương quan hạng Spearman âm ($\rho_s < 0$) với độ che phủ mây (`CLOUD_AMT_t`) và độ ẩm tương đối (`RH2M_t`), đồng thời có tương quan hạng Spearman dương ($\rho_s > 0$) với bức xạ đỉnh khí quyển ngày mục tiêu (`TOA_SW_DWN_next`) và biên độ nhiệt ngày (`DTR_t = T2M_MAX_t - T2M_MIN_t`).
  - *$H_{2b}$ (Bất định mùa gió mùa):* Sai số chuẩn hóa $\text{nRMSE}$ của mô hình tốt nhất trong mùa mưa bão Đà Nẵng (tháng 9–12) cao hơn có ý nghĩa so với mùa khô (tháng 1–8), thể hiện qua khoảng tin cậy 95% Moving Block Bootstrap ($B = 1.000$) của hiệu số $\Delta \text{nRMSE} = \text{nRMSE}_{\text{mưa}} - \text{nRMSE}_{\text{khô}}$ nằm hoàn toàn phía trên giá trị $0$.

---

## 4. Kiến trúc Chống Rò rỉ Thời gian & Danh mục 30 Đặc trưng Khóa cứng

### 4.1. Quy tắc nhân quả thời gian và ranh giới tách tập
- Mỗi bản ghi học máy được định danh bởi cặp `(feature_date = t, target_date = tau = t + 1)` với biến mục tiêu $y_\tau = \text{ALLSKY\_SFC\_SW\_DWN}_{t+1}$.
- **Độ trễ khởi động (warmup):** Độ trễ quá khứ dài nhất là $7$ ngày ($t-7$), nên dòng hợp lệ đầu tiên có `feature_date = 2015-01-08` và `target_date = 2015-01-09`.
- **Tập Train + Validation:** Toàn bộ các dòng có `target_date <= 2023-12-31` (`3.279` mẫu, tương ứng `feature_date` từ `2015-01-08` đến `2023-12-30`; **loại bỏ hoàn toàn** dòng `feature_date = 2023-12-31` khỏi Train vì mục tiêu của nó là `2024-01-01`).
- **Tập Test độc lập:** Toàn bộ các dòng có `target_date` từ `2024-01-01` đến `2025-12-31` (`731` mẫu, tương ứng `feature_date` từ `2023-12-31` đến `2025-12-30`).
- **Giả định vận hành (Hindcast Assumption):** Giả định giá trị trung bình ngày $t$ sẵn sàng ngay cuối ngày $t$ để dự báo ngày $t+1$; độ trễ xử lý thực tế vài ngày của chuỗi vệ tinh CERES/MERRA-2 được ghi nhận là hạn chế vận hành tại phần Thảo luận.

### 4.2. Danh mục 30 đặc trưng đầu vào ($X_t$) theo 4 cụm vật lý
1. **Cụm 1 — Hình học thiên văn tất định tại $\tau = t+1$ (3 biến duy nhất ở $t+1$ được phép dùng):**
   `TOA_SW_DWN_next`, `sin_DOY_next`, `cos_DOY_next`. *(Tuyệt đối cấm `CLRSKY_SFC_SW_DWN` hay bất kỳ biến khí tượng nào của ngày $t+1$).*
2. **Cụm 2 — Trạng thái & lịch sử bức xạ tại $\le t$ (12 biến):**
   `ALLSKY_t`, `ALLSKY_lag1`, `ALLSKY_lag2`, `ALLSKY_lag3`, `ALLSKY_lag7`, `ALLSKY_roll3_mean`, `ALLSKY_roll7_mean`, `ALLSKY_roll7_std`, `KT_t` ($\text{ALLSKY}_t/\text{TOA}_t$), `KT_lag1`, `KT_roll3_mean`, `CLR_RATIO_t` ($\text{ALLSKY}_t/\text{CLRSKY}_t$).
3. **Cụm 3 — Động lực mây – ẩm – mưa tại $\le t$ (8 biến):**
   `CLOUD_AMT_t`, `CLOUD_AMT_lag1`, `CLOUD_AMT_roll3_mean`, `CLOUD_AMT_diff1`, `RH2M_t`, `RH2M_diff1`, `PRECTOTCORR_log_t` ($\ln(1 + P_t)$), `PRECTOTCORR_roll3_sum`.
4. **Cụm 4 — Nhiệt độ – khí áp – gió cận bề mặt tại $\le t$ (7 biến):**
   `T2M_t`, `DTR_t` ($T_{\max,t} - T_{\min,t}$), `DTR_lag1`, `PS_t`, `PS_diff1` ($PS_t - PS_{t-1}$), `WS10M_t`, `WS10M_roll3_mean`.

---

## 5. Mô hình Đối chứng, Ngân sách Tinh chỉnh & Giao thức Kiểm định

1. **6 Mô hình so sánh công bằng (4 Baselines + 2 Mô hình ML cây phi tuyến):**
   - `B1 - Raw Persistence`: $\hat{y}_{t+1} = y_t$.
   - `B2 - DOY Climatology`: Trung bình `ALLSKY_SFC_SW_DWN` theo ngày-trong-năm làm trơn tuần hoàn cửa sổ $\pm 7$ ngày, **chỉ ước lượng trên tập Train** của từng fold (và trên Train 2015–2023 khi đánh giá Test).
   - `B3 - Smart Persistence`: $\hat{y}_{t+1} = K_t \cdot \text{TOA\_SW\_DWN}_{t+1}$ với $K_t = \text{ALLSKY}_t / \text{TOA}_t$.
   - `B4 - Ridge Regression`: `Pipeline(StandardScaler, Ridge)` tinh chỉnh `20` giá trị `alpha` trải đều thang logarit $[10^{-3}, 10^{4}]$.
   - `M1 - Random Forest Regressor`: Tinh chỉnh ngẫu nhiên `n_iter = 20` cấu hình trên `TimeSeriesSplit(n_splits=5, gap=1)` (`random_state = 42`).
   - `M2 - XGBoost Regressor`: Tinh chỉnh ngẫu nhiên `n_iter = 20` cấu hình trên cùng `TimeSeriesSplit(n_splits=5, gap=1)` (`random_state = 42`).
   - Toàn bộ các lần chạy hợp lệ và kiểm thử biên lỗi cấu hình đều được ghi nhận đầy đủ vào `results/benchmark_all_runs.csv` (có cột `status`, `error`).
2. **Huấn luyện lại 5 hạt giống & Đánh giá Test 1 lần:**
   - Sau khi chốt siêu tham số tối ưu theo CV `RMSE`, huấn luyện lại trên toàn bộ tập Train `2015–2023` với `SEEDS = [42, 123, 456, 789, 2026]`. Báo cáo `mean ± SD` qua 5 seeds và dùng dự báo trung bình tổ hợp 5 seeds cho kiểm định thống kê trên tập Test.
3. **Bộ chỉ số & Kiểm định thống kê:**
   - Chỉ số chính: $\text{SS}_{\text{clim}}$ và $\text{SS}_{\text{smart}}$ theo chuẩn Yang et al. (2020). Chỉ số phụ: `RMSE`, `MAE`, `nRMSE (%)`, `MBE`, $R^2$ (loại bỏ `MAPE`).
   - Khoảng tin cậy **95% Moving Block Bootstrap** (`B = 1.000`, `seed = 42`), độ dài khối $L = \max(7, k_{\text{ACF}})$ xác định khách quan từ độ trễ đầu tiên mà hàm tự tương quan sai số ngoài mẫu trên tập Train rơi vào trong dải $\pm 1,96/\sqrt{N_{\text{oof}}}$.
   - Kiểm định chính: **DM-HAC-HLN** trên hiệu bình phương sai số $d_\tau = e_{1,\tau}^2 - e_{2,\tau}^2$ (băng thông Bartlett/Newey–West $q = \lfloor 4(N/100)^{2/9} \rfloor$ kiểm tra đối chiếu với tự tương quan sai số); kiểm định phụ: **Wilcoxon signed-rank**; áp dụng hiệu chỉnh **Holm–Bonferroni** ($\alpha = 0,05$) cho họ 6 cặp so sánh chính: `(XGB vs Smart)`, `(XGB vs Ridge)`, `(XGB vs Clim)`, `(RF vs Smart)`, `(RF vs Ridge)`, `(XGB vs RF)`.
4. **Split Conformal Prediction (90% PI):**
   - Huấn luyện mô hình trên `2015–2022` (`target_date <= 2022-12-31`), dùng trọn năm `2023` (`365` ngày mục tiêu `2023-01-01 .. 2023-12-31`) làm tập hiệu chuẩn $\mathcal{D}_{\text{cal}}$, tính điểm bất tương thích $s_i = |y_i - \hat{y}_i|$ và lượng vị hữu hạn mẫu $\hat{q}_{0,90} = \text{Quantile}_{\lceil (n_{\text{cal}}+1)(1-\alpha)\rceil / n_{\text{cal}}}(s_1, \dots, s_{n_{\text{cal}}})$ với $\alpha = 0,10$. Đánh giá độ phủ thực nghiệm (`PICP`) và độ rộng trung bình (`MPIW`) trên toàn tập Test và tách riêng mùa khô (tháng 1–8) vs. mùa mưa bão (tháng 9–12).
