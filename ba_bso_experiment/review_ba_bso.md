# BÁO CÁO REVIEW KỸ THUẬT & CÔNG BẰNG THỰC NGHIỆM (AI-02)

- **Người kiểm duyệt:** Nguyễn Ngọc Ly (Nhóm trưởng)
- **Đối tượng kiểm duyệt:** `benchmarks.py`, `ba.py`, `bso.py`, `run_all.py`
- **Script kiểm chứng tự động:** `verify_fairness.py`

## 1. Bảng kiểm tra tiêu chí công bằng thực nghiệm

| STT | Tiêu chí kiểm tra | Yêu cầu (Bảng 3.2) | Kết quả kiểm tra thực tế | Trạng thái |
|---|---|---|---|---|
| 1 | Số chiều không gian nghiệm | `D = 30` cho cả 5 hàm | Dùng chung `DEFAULT_DIM = 30` từ `benchmarks.py` | **ĐẠT** |
| 2 | Kích thước quần thể | `N = 30` cho cả BA và BSO | `pop_size = 30` ở cả `ba.py` và `bso.py` | **ĐẠT** |
| 3 | Số lần chạy độc lập & Seed | `R = 30`, `SEEDS = 1..30` | Cả 2 thuật toán dùng chung `np.random.default_rng(seed)` với `seed = 1..30` | **ĐẠT** |
| 4 | Ngân sách đánh giá hàm mục tiêu | Chính xác `150.000` evaluations/lượt | Đóng gói hàm `evaluate(x)` đếm `+1` mỗi lần gọi `func(x)` và dừng ngay khi `evals == 150_000` | **ĐẠT** |
| 5 | Chính sách sửa biên | Chiếu về cận gần nhất | Cả 2 gọi chung `clip_bounds(x, low, high)` trước khi đánh giá `func(x)` | **ĐẠT** |
| 6 | Tham số BA | `fmin=0, fmax=2, A0=0.25, r0=0.5, α=0.9, γ=0.9` | Khớp 100% trong `BA_DEFAULT_PARAMS` | **ĐẠT** |
| 7 | Tham số BSO | `K=5`, K-means (`n_init=5`), lịch nhiễu `σ_t` | Khớp 100% trong `BSO_DEFAULT_PARAMS` (`p_one=0.8, p_rep=0.2, k_slope=250, cluster_interval=25`), có xử lý cụm rỗng & trùng điểm | **ĐẠT** |
| 8 | Mốc ghi lịch sử hội tụ | 100 mốc cách đều `1.500` evals (`1.500 → 150.000`) | Cả 2 ghi đúng 100 mốc đơn điệu không tăng (`len == 100`) | **ĐẠT** |
| 9 | Kiểm tra NaN / Inf / Tràn biên | Không có giá trị bất thường | Tất cả nghiệm tốt nhất đều hữu hạn và nằm trong `[low, high]` | **ĐẠT** |
| 10 | Khả năng tái lập (Reproducibility) | Chạy lại cùng seed ra kết quả giống hệt | Đã kiểm chứng trên hàm Ackley (`seed = 7`): kết quả khớp tuyệt đối | **ĐẠT** |

## 2. Kết quả chạy kiểm thử mẫu (`verify_fairness.py`)
- Unit-test 5/5 hàm (`Sphere`, `Rosenbrock`, `Rastrigin`, `Ackley`, `Griewank`): `f(x*) = 0.0` (sai số `< 1e-12`).
- Chạy thử 1 seed (150.000 evaluations) trên `Sphere` và `Rastrigin`:
  - `BA` và `BSO` dừng chính xác tại `evaluations = 150000`.
  - Quá trình hội tụ mượt, không lỗi số học, xác nhận sẵn sàng chạy toàn bộ 300 lượt thực nghiệm (`AI-05`).
