"""
Generate publication-grade 300-DPI academic figures for Chapters 1 and 2:
  - figures/Hinh_1_1_CucTri.png         (Local vs Global Optimum illustration)
  - figures/Hinh_2_1_Flowchart_BA.png   (Bat Algorithm Flowchart)
  - figures/Hinh_2_2_Flowchart_BSO.png  (Brain Storm Optimization Flowchart)
"""

from __future__ import annotations

from pathlib import Path

import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.patches import FancyBboxPatch, Polygon
import numpy as np

BASE_DIR = Path(__file__).resolve().parent
FIG_DIR = BASE_DIR / "figures"
FIG_DIR.mkdir(parents=True, exist_ok=True)

plt.rcParams["font.family"] = "DejaVu Sans"
plt.rcParams["axes.unicode_minus"] = False


def make_hinh_1_1() -> None:
    x = np.linspace(-3.3, 3.3, 1200)
    y = 0.25 * (x - 0.35) ** 2 + 1.1 * np.cos(2.6 * x) + 2.4

    fig, ax = plt.subplots(figsize=(8.2, 4.7), dpi=300)
    ax.plot(x, y, color="#1d4ed8", linewidth=2.5, label="Hàm mục tiêu f(x) đa cực trị")
    ax.fill_between(x, y, 0.2, color="#dbeafe", alpha=0.4)

    # Identify global minimum and two clear local minima
    g_mask = (x > 0.5) & (x < 1.8)
    g_idx = np.where(g_mask)[0][np.argmin(y[g_mask])]
    gx, gy = x[g_idx], y[g_idx]

    l1_mask = (x > -2.0) & (x < -0.5)
    l1_idx = np.where(l1_mask)[0][np.argmin(y[l1_mask])]
    l2_mask = (x > -3.3) & (x < -2.3)
    l2_idx = np.where(l2_mask)[0][np.argmin(y[l2_mask])]

    ax.scatter([gx], [gy], color="#dc2626", s=115, zorder=6, edgecolor="white", linewidth=1.6, label="Cực tiểu toàn cục (Global Minimum)")
    ax.scatter([x[l1_idx], x[l2_idx]], [y[l1_idx], y[l2_idx]], color="#d97706", s=95, zorder=6, edgecolor="white", linewidth=1.5, label="Cực tiểu địa phương (Local Minima)")

    ax.annotate(
        "Cực tiểu toàn cục\nx*, f(x*) nhỏ nhất",
        xy=(gx, gy),
        xytext=(gx + 0.65, gy - 0.85),
        fontsize=9.2,
        fontweight="bold",
        color="#b91c1c",
        ha="center",
        bbox=dict(boxstyle="round,pad=0.35", facecolor="#fef2f2", edgecolor="#dc2626", lw=1.2),
        arrowprops=dict(arrowstyle="->", color="#dc2626", lw=1.6),
    )

    ax.annotate(
        "Cực tiểu địa phương 2\n(nguy cơ hội tụ sớm)",
        xy=(x[l1_idx], y[l1_idx]),
        xytext=(x[l1_idx] - 0.35, y[l1_idx] - 1.15),
        fontsize=8.8,
        color="#92400e",
        ha="center",
        bbox=dict(boxstyle="round,pad=0.3", facecolor="#fffbeb", edgecolor="#d97706", lw=1.1),
        arrowprops=dict(arrowstyle="->", color="#d97706", lw=1.5),
    )

    ax.annotate(
        "Cực tiểu địa phương 1",
        xy=(x[l2_idx], y[l2_idx]),
        xytext=(x[l2_idx] + 0.4, y[l2_idx] + 1.35),
        fontsize=8.8,
        color="#92400e",
        ha="center",
        bbox=dict(boxstyle="round,pad=0.3", facecolor="#fffbeb", edgecolor="#d97706", lw=1.1),
        arrowprops=dict(arrowstyle="->", color="#d97706", lw=1.5),
    )

    # Illustrate Exploration arc cleanly above the central peak
    ax.annotate(
        "",
        xy=(gx - 0.08, gy + 0.35),
        xytext=(x[l1_idx] + 0.08, y[l1_idx] + 0.35),
        arrowprops=dict(arrowstyle="->", connectionstyle="arc3,rad=-0.48", color="#059669", lw=1.9, ls="--"),
    )
    ax.text(0.0, 4.35, "Thăm dò (Exploration)\nvượt cực trị địa phương", fontsize=8.8, color="#047857", fontweight="bold", ha="center",
            bbox=dict(boxstyle="round,pad=0.25", facecolor="#ecfdf5", edgecolor="#10b981", lw=1.0))

    ax.set_title("Minh họa sự khác biệt giữa cực tiểu địa phương và cực tiểu toàn cục", fontsize=11.5, fontweight="bold", pad=12, color="#0f172a")
    ax.set_xlabel("Biến quyết định x (Miền tìm kiếm Ω)", fontsize=10, fontweight="bold")
    ax.set_ylabel("Giá trị hàm mục tiêu f(x)", fontsize=10, fontweight="bold")
    ax.set_ylim(0.2, 6.4)
    ax.grid(True, linestyle="--", alpha=0.35)
    ax.legend(loc="upper right", fontsize=8.4, framealpha=0.95)
    plt.tight_layout()
    plt.savefig(FIG_DIR / "Hinh_1_1_CucTri.png", dpi=300)
    plt.close(fig)


def _draw_oval(ax, cx, cy, w, h, text, fc="#1e3a8a", ec="#1e3a8a", tc="white", fs=9.5):
    box = FancyBboxPatch(
        (cx - w / 2, cy - h / 2), w, h,
        boxstyle="round,pad=0.02,rounding_size=0.35",
        facecolor=fc, edgecolor=ec, linewidth=1.6, zorder=3
    )
    ax.add_patch(box)
    ax.text(cx, cy, text, ha="center", va="center", color=tc, fontsize=fs, fontweight="bold", zorder=4)


def _draw_rect(ax, cx, cy, w, h, text, fc="#eff6ff", ec="#1d4ed8", tc="#0f172a", fs=8.8):
    box = FancyBboxPatch(
        (cx - w / 2, cy - h / 2), w, h,
        boxstyle="round,pad=0.02,rounding_size=0.08",
        facecolor=fc, edgecolor=ec, linewidth=1.5, zorder=3
    )
    ax.add_patch(box)
    ax.text(cx, cy, text, ha="center", va="center", color=tc, fontsize=fs, zorder=4, linespacing=1.28)


def _draw_diamond(ax, cx, cy, w, h, text, fc="#fef3c7", ec="#d97706", tc="#78350f", fs=8.5):
    pts = [(cx, cy + h / 2), (cx + w / 2, cy), (cx, cy - h / 2), (cx - w / 2, cy)]
    poly = Polygon(pts, closed=True, facecolor=fc, edgecolor=ec, linewidth=1.6, zorder=3)
    ax.add_patch(poly)
    ax.text(cx, cy, text, ha="center", va="center", color=tc, fontsize=fs, fontweight="bold", zorder=4, linespacing=1.2)


def _arrow(ax, p1, p2, label=None, lx=None, ly=None, color="#334155"):
    ax.annotate(
        "", xy=p2, xytext=p1,
        arrowprops=dict(arrowstyle="-|>,head_width=0.22,head_length=0.35", color=color, lw=1.4),
        zorder=2,
    )
    if label:
        tx = (p1[0] + p2[0]) / 2 if lx is None else lx
        ty = (p1[1] + p2[1]) / 2 if ly is None else ly
        ax.text(tx, ty, label, fontsize=8.3, fontweight="bold", color=color, ha="center", va="center",
                bbox=dict(boxstyle="round,pad=0.12", facecolor="white", edgecolor="none", alpha=0.85), zorder=5)


def make_hinh_2_1_ba() -> None:
    fig, ax = plt.subplots(figsize=(8.6, 11.4), dpi=300)
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 14.5)
    ax.axis("off")

    ax.text(5.0, 14.15, "LƯU ĐỒ THUẬT TOÁN BAT ALGORITHM (BA)", ha="center", va="center",
            fontsize=12.5, fontweight="bold", color="#1e3a8a")

    cx = 4.6
    _draw_oval(ax, cx, 13.35, 3.0, 0.62, "BẮT ĐẦU (BA)")
    _draw_rect(ax, cx, 12.15, 6.2, 1.0,
               "Khởi tạo quần thể N = 30 dơi trong [L, U]^D;\nvận tốc v_i = 0; tham số f_min, f_max, A_0, r_0, α, γ;\nĐánh giá f(x_i), lưu x* tốt nhất, evals = N")
    _draw_rect(ax, cx, 10.65, 6.2, 1.0,
               "Với mỗi cá thể i = 1..N (khi evals < 150.000):\nCập nhật tần số f_i = f_min + (f_max - f_min)·β\nCập nhật vận tốc v_i và vị trí ứng viên x_new = x_i + v_i")

    _draw_diamond(ax, cx, 9.15, 3.4, 1.0, "rand > r_i ?")
    _draw_rect(ax, 8.2, 9.15, 2.9, 0.95,
               "Tìm kiếm cục bộ:\nx_new = x* + ε·Ā_t\n(ε ~ U[-1, 1])",
               fc="#ecfdf5", ec="#059669")

    _draw_rect(ax, cx, 7.65, 5.8, 0.85,
               "Sửa biên: x_new = clip_bounds(x_new, L, U)\nĐánh giá f(x_new), tăng evals += 1; cập nhật x* nếu f(x_new) < f(x*)")

    _draw_diamond(ax, cx, 6.1, 4.2, 1.1, "f(x_new) ≤ f(x_i)\nvà rand < A_i ?")
    _draw_rect(ax, 8.2, 6.1, 2.9, 1.05,
               "Chấp nhận x_i = x_new\nGiảm âm thanh: A_i = α·A_i\nTăng phát xung:\nr_i = r_0(1 - exp(-γt))",
               fc="#ecfdf5", ec="#059669")

    _draw_rect(ax, cx, 4.55, 5.8, 0.72,
               "Ghi lịch sử hội tụ mỗi mốc 1.500 evaluations")

    _draw_diamond(ax, cx, 3.1, 4.2, 1.05, "Đạt điều kiện dừng?\n(evals ≥ 150.000)")
    _draw_rect(ax, cx, 1.75, 5.4, 0.75,
               "Xuất nghiệm tối ưu x*, f(x*), lịch sử hội tụ & thời gian chạy",
               fc="#f0f9ff", ec="#0284c7")
    _draw_oval(ax, cx, 0.65, 3.0, 0.62, "KẾT THÚC", fc="#0f172a", ec="#0f172a")

    # Main vertical arrows
    _arrow(ax, (cx, 13.04), (cx, 12.66))
    _arrow(ax, (cx, 11.65), (cx, 11.16))
    _arrow(ax, (cx, 10.15), (cx, 9.66))
    _arrow(ax, (cx, 8.65), (cx, 8.08), label="Sai", lx=cx - 0.38, ly=8.38)
    _arrow(ax, (cx, 7.22), (cx, 6.66))
    _arrow(ax, (cx, 5.55), (cx, 4.92), label="Sai", lx=cx - 0.38, ly=5.25)
    _arrow(ax, (cx, 4.19), (cx, 3.63))
    _arrow(ax, (cx, 2.57), (cx, 2.13), label="Đúng", lx=cx + 0.42, ly=2.36)
    _arrow(ax, (cx, 1.37), (cx, 0.96))

    # Branch 1 (Local search)
    _arrow(ax, (cx + 1.7, 9.15), (6.75, 9.15), label="Đúng", lx=6.42, ly=9.42, color="#059669")
    ax.plot([8.2, 8.2, cx + 2.9], [8.67, 7.65, 7.65], color="#059669", lw=1.4, zorder=2)
    _arrow(ax, (7.6, 7.65), (cx + 2.9, 7.65), color="#059669")

    # Branch 2 (Accept solution)
    _arrow(ax, (cx + 2.1, 6.1), (6.75, 6.1), label="Đúng", lx=6.52, ly=6.42, color="#059669")
    ax.plot([8.2, 8.2, cx + 2.9], [5.57, 4.55, 4.55], color="#059669", lw=1.4, zorder=2)
    _arrow(ax, (7.6, 4.55), (cx + 2.9, 4.55), color="#059669")

    # Loop back from Stop condition (Sai) to main loop
    ax.plot([cx - 2.1, 0.55, 0.55, cx - 3.1], [3.1, 3.1, 10.65, 10.65], color="#dc2626", lw=1.5, zorder=2)
    _arrow(ax, (0.55, 10.65), (cx - 3.1, 10.65), color="#dc2626")
    ax.text(1.55, 3.35, "Sai (Lặp tiếp t ← t + 1)", fontsize=8.4, fontweight="bold", color="#dc2626",
            bbox=dict(boxstyle="round,pad=0.15", facecolor="white", edgecolor="none"))

    plt.tight_layout()
    plt.savefig(FIG_DIR / "Hinh_2_1_Flowchart_BA.png", dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)


def make_hinh_2_2_bso() -> None:
    fig, ax = plt.subplots(figsize=(8.8, 11.8), dpi=300)
    ax.set_xlim(0, 10.2)
    ax.set_ylim(0, 15.0)
    ax.axis("off")

    ax.text(5.1, 14.65, "LƯU ĐỒ THUẬT TOÁN BRAIN STORM OPTIMIZATION (BSO)", ha="center", va="center",
            fontsize=12.2, fontweight="bold", color="#7c2d12")

    cx = 4.8
    _draw_oval(ax, cx, 13.85, 3.2, 0.62, "BẮT ĐẦU (BSO)", fc="#9a3412", ec="#9a3412")
    _draw_rect(ax, cx, 12.65, 6.4, 0.96,
               "Khởi tạo N = 30 ý tưởng trong [L, U]^D; tham số K = 5,\np_one = 0.8, p_rep = 0.2, lịch nhiễu σ_t (k = 250);\nĐánh giá f(x_i), lưu x* tốt nhất, evals = N",
               fc="#fff7ed", ec="#ea580c")

    _draw_rect(ax, cx, 11.25, 6.4, 0.9,
               "Phân cụm K-means (K = 5, n_init = 5) định kỳ mỗi 25 vòng;\nXác định đại diện tốt nhất mỗi cụm & (với XS p_rep) thay ngẫu nhiên 1 tâm cụm",
               fc="#fff7ed", ec="#ea580c")

    _draw_diamond(ax, cx, 9.7, 3.8, 1.05, "rand < p_one ?\n(Chọn 1 hay 2 cụm)")

    _draw_rect(ax, 2.35, 8.15, 3.6, 0.95,
               "Chọn 1 cụm theo xác suất kích thước:\nLấy tâm cụm (p = 0.4) hoặc\ncá thể ngẫu nhiên làm điểm cơ sở x_0",
               fc="#ecfdf5", ec="#059669", fs=8.3)
    _draw_rect(ax, 7.65, 8.15, 3.8, 0.95,
               "Chọn 2 cụm ngẫu nhiên:\nTổ hợp tuyến tính w·x_a + (1 - w)·x_b\n(tâm cụm hoặc cá thể) tạo x_0",
               fc="#eff6ff", ec="#2563eb", fs=8.3)

    _draw_rect(ax, cx, 6.55, 6.6, 0.95,
               "Tính biên độ nhiễu logistic: σ_t = u / [1 + exp((t - 0.5T) / k)]\nSinh ý tưởng mới: x_new = x_0 + σ_t · z   (z ~ N(0, I))",
               fc="#fff7ed", ec="#ea580c")

    _draw_rect(ax, cx, 5.15, 6.6, 0.92,
               "Sửa biên: x_new = clip_bounds(x_new, L, U); đánh giá f(x_new), evals += 1\nNếu f(x_new) < f(x_i) thì cập nhật x_i ← x_new; cập nhật x* & lịch sử hội tụ",
               fc="#fff7ed", ec="#ea580c")

    _draw_diamond(ax, cx, 3.55, 4.4, 1.05, "Đạt điều kiện dừng?\n(evals ≥ 150.000)")
    _draw_rect(ax, cx, 2.05, 5.6, 0.78,
               "Xuất nghiệm tối ưu x*, f(x*), lịch sử hội tụ & thời gian chạy",
               fc="#f0f9ff", ec="#0284c7")
    _draw_oval(ax, cx, 0.85, 3.2, 0.62, "KẾT THÚC", fc="#0f172a", ec="#0f172a")

    # Arrows
    _arrow(ax, (cx, 13.54), (cx, 13.14))
    _arrow(ax, (cx, 12.17), (cx, 11.71))
    _arrow(ax, (cx, 10.80), (cx, 10.23))

    # Split 1 cluster vs 2 clusters
    ax.plot([cx - 1.9, 2.35, 2.35], [9.7, 9.7, 8.63], color="#059669", lw=1.45, zorder=2)
    _arrow(ax, (2.35, 8.85), (2.35, 8.63), color="#059669")
    ax.text(2.55, 9.95, "Đúng (1 cụm)", fontsize=8.4, fontweight="bold", color="#059669")

    ax.plot([cx + 1.9, 7.65, 7.65], [9.7, 9.7, 8.63], color="#2563eb", lw=1.45, zorder=2)
    _arrow(ax, (7.65, 8.85), (7.65, 8.63), color="#2563eb")
    ax.text(7.55, 9.95, "Sai (2 cụm)", fontsize=8.4, fontweight="bold", color="#2563eb")

    # Merge to x_0 -> noise
    ax.plot([2.35, 2.35, cx - 0.6], [7.67, 7.3, 7.3], color="#059669", lw=1.4, zorder=2)
    _arrow(ax, (cx - 0.6, 7.3), (cx - 0.6, 7.03), color="#059669")

    ax.plot([7.65, 7.65, cx + 0.6], [7.67, 7.3, 7.3], color="#2563eb", lw=1.4, zorder=2)
    _arrow(ax, (cx + 0.6, 7.3), (cx + 0.6, 7.03), color="#2563eb")

    _arrow(ax, (cx, 6.07), (cx, 5.62))
    _arrow(ax, (cx, 4.69), (cx, 4.08))
    _arrow(ax, (cx, 3.02), (cx, 2.45), label="Đúng", lx=cx + 0.45, ly=2.76)
    _arrow(ax, (cx, 1.66), (cx, 1.16))

    # Loop back
    ax.plot([cx - 2.2, 0.35, 0.35, cx - 3.2], [3.55, 3.55, 11.25, 11.25], color="#dc2626", lw=1.5, zorder=2)
    _arrow(ax, (0.35, 11.25), (cx - 3.2, 11.25), color="#dc2626")
    ax.text(1.42, 3.82, "Sai (Lặp tiếp t ← t + 1)", fontsize=8.4, fontweight="bold", color="#dc2626",
            bbox=dict(boxstyle="round,pad=0.14", facecolor="white", edgecolor="none"))

    plt.tight_layout()
    plt.savefig(FIG_DIR / "Hinh_2_2_Flowchart_BSO.png", dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)


if __name__ == "__main__":
    make_hinh_1_1()
    make_hinh_2_1_ba()
    make_hinh_2_2_bso()
    print("Generated 300-DPI figures: Hinh_1_1_CucTri.png, Hinh_2_1_Flowchart_BA.png, Hinh_2_2_Flowchart_BSO.png")
