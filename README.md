# Nghiên cứu và So sánh Bat Algorithm (BA) & Brain Storm Optimization (BSO)

> **Đề tài NCKH Sinh viên — Môn Trí tuệ nhân tạo (Năm học 2026–2027)**  
> **Trường Đại học Công nghệ Giao thông vận tải · Khoa Công nghệ Thông tin**  
> **Giảng viên hướng dẫn:** TS. Đỗ Bảo Sơn  
> **Nhóm 9 — Lớp 75DCTT26:** Phạm Thái Hưng · Nguyễn Mạnh Linh · Phạm Quang Khánh · Phạm Diệu Linh · Hoàng Văn Anh

---

## Cấu trúc kho lưu trữ

```text
TriTueNhanTao_Nhom9_BA-BSO/
├── ba_bso_experiment/
│   ├── benchmarks.py            # 5 hàm kiểm thử chuẩn (Sphere, Rosenbrock, Rastrigin, Ackley, Griewank, D=30)
│   ├── ba.py                    # Cài đặt Bat Algorithm (Yang, 2010) — ngân sách 150.000 evaluations
│   ├── bso.py                   # Cài đặt Brain Storm Optimization (Shi, 2011) — K-means (K=5), 150.000 evaluations
│   ├── verify_fairness.py       # Kiểm chứng tự động công bằng thực nghiệm (AI-02)
│   ├── review_ba_bso.md         # Báo cáo review kỹ thuật & công bằng (AI-02)
│   ├── run_all.py               # Chạy đủ 300 lượt thực nghiệm độc lập (R=30 seeds × 5 hàm × 2 thuật toán)
│   ├── summarize_results.py     # Tính Bảng 3.3 (Best, Mean ± Std, Median, SR, Runtime) & Wilcoxon Signed-Rank
│   ├── generate_flowcharts.py   # Vẽ Hình 1.1, Hình 2.1 (Lưu đồ BA), Hình 2.2 (Lưu đồ BSO) — 300 DPI
│   ├── plot_charts.py           # Vẽ Hình 3.1–3.5 (Hội tụ Log), Hình 3.6 (Boxplot), Hình 3.7 (Runtime) — 300 DPI
│   ├── build_report.py          # Tự động dựng Báo cáo tổng BM.NCKHSV-06 (.docx) kèm Equation chuẩn Word
│   ├── build_slides.py          # Tự động dựng Slide thuyết trình 14 trang (.pptx)
│   ├── requirements.txt         # Thư viện Python cần thiết
│   ├── figures/                 # Toàn bộ hình vẽ, lưu đồ, mã giả & biểu đồ 300 DPI
│   └── results/                 # Dữ liệu thô 300 lượt (CSV), bảng thống kê (CSV/XLSX), env_info.txt, Phụ lục code
└── Bao_cao/
    ├── Bao_cao_NCKH_Nhom9_BA_BSO_Final.docx   # Báo cáo tổng hoàn chỉnh chuẩn BM.NCKHSV-06
    ├── Bao_cao_NCKH_Nhom9_BA_BSO_Final.pdf    # Bản PDF xuất chuẩn để in / nộp
    └── Slide_BaoCao_NCKH_Nhom9_BA_BSO.pptx    # Slide thuyết trình báo cáo ngày 17/12
```

## Hướng dẫn tái lập thực nghiệm

```bash
cd ba_bso_experiment
pip install -r requirements.txt

# 1. Kiểm chứng 5 hàm chuẩn & công bằng 150.000 evaluations
python benchmarks.py
python verify_fairness.py

# 2. Chạy toàn bộ 300 lượt thực nghiệm độc lập (R = 30, D = 30)
python run_all.py

# 3. Tổng hợp thống kê (Bảng 3.3, kiểm định Wilcoxon) & vẽ biểu đồ 300 DPI
python summarize_results.py
python generate_flowcharts.py
python plot_charts.py

# 4. Xuất báo cáo Word BM.NCKHSV-06 & Slide thuyết trình 14 trang
python build_report.py
python build_slides.py
```
