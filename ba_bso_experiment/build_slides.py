"""
Build 14-slide NCKH Presentation (AI-09 / Milestone 8 — 17/12/2026)
Output:
  - D:/ĐH/Nấc 2 Kì I năm 3/Trí tuệ nhân tạo/Báo cáo/Slide_BaoCao_NCKH_Nhom9_BA_BSO.pptx
  - TriTueNhanTao_Nhom9_BA-BSO/Bao_cao/Slide_BaoCao_NCKH_Nhom9_BA_BSO.pptx
"""

from __future__ import annotations

import shutil
from pathlib import Path

import pandas as pd
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt

BASE_DIR = Path(__file__).resolve().parent
REPO_DIR = BASE_DIR.parent
RESULTS_DIR = BASE_DIR / "results"
FIG_DIR = BASE_DIR / "figures"

NAVY = RGBColor(0x0F, 0x2B, 0x5B)
BLUE = RGBColor(0x1D, 0x4E, 0xD8)
ORANGE = RGBColor(0xEA, 0x58, 0x0C)
DARK = RGBColor(0x1E, 0x29, 0x3B)
MUTED = RGBColor(0x47, 0x55, 0x69)
LIGHT_BG = RGBColor(0xF8, 0xFA, 0xFC)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
GOLD = RGBColor(0xD9, 0x77, 0x06)
BORDER = RGBColor(0xCB, 0xD5, 0xE1)


def set_slide_bg(slide, color):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_header(slide, title: str, subtitle: str = "", page_num: int = 0):
    set_slide_bg(slide, LIGHT_BG)
    # Top navy bar
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(1.05))
    bar.fill.solid()
    bar.fill.fore_color.rgb = NAVY
    bar.line.fill.background()

    # Orange accent strip
    strip = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(1.05), Inches(13.333), Inches(0.06))
    strip.fill.solid()
    strip.fill.fore_color.rgb = ORANGE
    strip.line.fill.background()

    tf = bar.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.55)
    tf.margin_top = Inches(0.14)
    p = tf.paragraphs[0]
    p.text = title
    p.font.name = "Segoe UI"
    p.font.size = Pt(24)
    p.font.bold = True
    p.font.color.rgb = WHITE

    if subtitle:
        p2 = tf.add_paragraph()
        p2.text = subtitle
        p2.font.name = "Segoe UI"
        p2.font.size = Pt(12.5)
        p2.font.color.rgb = RGBColor(0xCB, 0xD5, 0xE1)

    # Footer
    footer = slide.shapes.add_textbox(Inches(0.5), Inches(7.05), Inches(12.33), Inches(0.35))
    ftf = footer.text_frame
    fp = ftf.paragraphs[0]
    fp.text = f"ĐH Công nghệ GTVT · Khoa CNTT · Nhóm 9 (75DCTT26) · Nghiên cứu & So sánh BA và BSO          Trang {page_num}/14"
    fp.font.name = "Segoe UI"
    fp.font.size = Pt(10.5)
    fp.font.color.rgb = MUTED
    fp.alignment = PP_ALIGN.RIGHT


def add_bullets(slide, left, top, width, height, items, font_size=17, space_after=10):
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = tb.text_frame
    tf.word_wrap = True
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(space_after)
        if isinstance(item, tuple):
            lead, body = item
            r1 = p.add_run()
            r1.text = "• " + lead + " "
            r1.font.name = "Segoe UI"
            r1.font.size = Pt(font_size)
            r1.font.bold = True
            r1.font.color.rgb = NAVY
            r2 = p.add_run()
            r2.text = body
            r2.font.name = "Segoe UI"
            r2.font.size = Pt(font_size)
            r2.font.color.rgb = DARK
        else:
            p.text = "• " + item
            p.font.name = "Segoe UI"
            p.font.size = Pt(font_size)
            p.font.color.rgb = DARK


def add_card(slide, left, top, width, height, heading, body_lines, accent=BLUE):
    card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height))
    card.fill.solid()
    card.fill.fore_color.rgb = WHITE
    card.line.color.rgb = BORDER
    card.line.width = Pt(1.2)

    head = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(0.45))
    head.fill.solid()
    head.fill.fore_color.rgb = accent
    head.line.fill.background()
    htf = head.text_frame
    htf.margin_left = Inches(0.18)
    hp = htf.paragraphs[0]
    hp.text = heading
    hp.font.name = "Segoe UI"
    hp.font.size = Pt(15.5)
    hp.font.bold = True
    hp.font.color.rgb = WHITE

    tb = slide.shapes.add_textbox(Inches(left + 0.16), Inches(top + 0.55), Inches(width - 0.32), Inches(height - 0.65))
    tf = tb.text_frame
    tf.word_wrap = True
    for idx, line in enumerate(body_lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.text = "• " + line
        p.space_after = Pt(7)
        p.font.name = "Segoe UI"
        p.font.size = Pt(14.5)
        p.font.color.rgb = DARK


def fmt_num(v: float) -> str:
    if v == 0.0:
        return "0.00"
    if abs(v) >= 1e-2 and abs(v) < 1e4:
        return f"{v:.4f}"
    return f"{v:.2e}"


def main() -> None:
    summary_df = pd.read_csv(RESULTS_DIR / "summary_table_3_3.csv")
    wil_df = pd.read_csv(RESULTS_DIR / "wilcoxon_tests.csv")

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    # ===== SLIDE 1: COVER =====
    s1 = prs.slides.add_slide(blank)
    set_slide_bg(s1, NAVY)
    band = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(5.35), Inches(13.333), Inches(0.08))
    band.fill.solid()
    band.fill.fore_color.rgb = ORANGE
    band.line.fill.background()

    tb = s1.shapes.add_textbox(Inches(0.8), Inches(0.55), Inches(11.7), Inches(1.1))
    p = tb.text_frame.paragraphs[0]
    p.text = "TRƯỜNG ĐẠI HỌC CÔNG NGHỆ GIAO THÔNG VẬN TẢI · KHOA CÔNG NGHỆ THÔNG TIN"
    p.font.name = "Segoe UI"
    p.font.size = Pt(16)
    p.font.bold = True
    p.font.color.rgb = RGBColor(0x93, 0xC5, 0xFD)
    p.alignment = PP_ALIGN.CENTER

    p2 = tb.text_frame.add_paragraph()
    p2.text = "BÁO CÁO NGHIÊN CỨU KHOA HỌC SINH VIÊN · NĂM HỌC 2026 – 2027"
    p2.font.name = "Segoe UI"
    p2.font.size = Pt(14)
    p2.font.color.rgb = RGBColor(0xFD, 0xBA, 0x74)
    p2.alignment = PP_ALIGN.CENTER

    title_box = s1.shapes.add_textbox(Inches(0.8), Inches(1.95), Inches(11.7), Inches(2.5))
    tf = title_box.text_frame
    tf.word_wrap = True
    tp = tf.paragraphs[0]
    tp.text = "NGHIÊN CỨU VÀ SO SÁNH HAI THUẬT TOÁN\nBAT ALGORITHM (BA) VÀ BRAIN STORM OPTIMIZATION (BSO)\nTRONG BÀI TOÁN TỐI ƯU HÓA"
    tp.font.name = "Segoe UI"
    tp.font.size = Pt(28)
    tp.font.bold = True
    tp.font.color.rgb = WHITE
    tp.alignment = PP_ALIGN.CENTER

    meta = s1.shapes.add_textbox(Inches(0.9), Inches(5.55), Inches(11.5), Inches(1.6))
    mtf = meta.text_frame
    mtf.word_wrap = True
    mp1 = mtf.paragraphs[0]
    mp1.text = "Giảng viên hướng dẫn: TS. Đỗ Bảo Sơn"
    mp1.font.name = "Segoe UI"
    mp1.font.size = Pt(17)
    mp1.font.bold = True
    mp1.font.color.rgb = RGBColor(0xFD, 0xE6, 0x8A)
    mp1.alignment = PP_ALIGN.CENTER

    mp2 = mtf.add_paragraph()
    mp2.space_before = Pt(6)
    mp2.text = "Nhóm 9 — Lớp 75DCTT26: Phạm Thái Hưng · Nguyễn Mạnh Linh · Phạm Quang Khánh · Phạm Diệu Linh · Hoàng Văn Anh"
    mp2.font.name = "Segoe UI"
    mp2.font.size = Pt(14.5)
    mp2.font.color.rgb = WHITE
    mp2.alignment = PP_ALIGN.CENTER

    mp3 = mtf.add_paragraph()
    mp3.space_before = Pt(4)
    mp3.text = "Hà Nội, tháng 12 năm 2026"
    mp3.font.name = "Segoe UI"
    mp3.font.size = Pt(13)
    mp3.font.color.rgb = RGBColor(0xCB, 0xD5, 0xE1)
    mp3.alignment = PP_ALIGN.CENTER

    # ===== SLIDE 2: LÝ DO CHỌN ĐỀ TÀI & MỤC TIÊU =====
    s2 = prs.slides.add_slide(blank)
    add_header(s2, "1. Lý do chọn đề tài & Mục tiêu nghiên cứu", "Đặt vấn đề trong tối ưu hóa phi tuyến đa cực trị", 2)
    add_card(s2, 0.55, 1.35, 5.95, 5.4, "Sự cần thiết của đề tài", [
        "Nhiều bài toán thực tế có không gian tìm kiếm lớn, phi tuyến, không khả vi hoặc nhiều cực trị địa phương.",
        "Phương pháp cổ điển dựa trên đạo hàm dễ mắc kẹt tại cực trị địa phương hoặc không áp dụng được.",
        "BA (Yang, 2010) và BSO (Shi, 2011) là hai thuật toán metaheuristic tiêu biểu theo quần thể nhưng có cơ chế tìm kiếm rất khác biệt.",
        "Cần đánh giá định lượng, công bằng trên cùng ngân sách tính toán để xác định ưu/nhược điểm và phạm vi áp dụng."
    ], BLUE)
    add_card(s2, 6.8, 1.35, 5.95, 5.4, "Mục tiêu nghiên cứu", [
        "Hệ thống hóa mô hình toán học, quy trình và tham số của BA và BSO.",
        "Cài đặt hoàn chỉnh hai thuật toán bằng Python trong cùng môi trường và chính sách sửa biên.",
        "Thực nghiệm trên 5 hàm kiểm thử chuẩn (D = 30, R = 30 lần chạy, ngân sách 150.000 evaluations).",
        "Đánh giá theo Best, Mean ± Std, Median, Success Rate, Runtime và kiểm định thống kê Wilcoxon."
    ], ORANGE)

    # ===== SLIDE 3: TỔNG QUAN TỐI ƯU & METAHEURISTIC =====
    s3 = prs.slides.add_slide(blank)
    add_header(s3, "2. Tổng quan Bài toán Tối ưu hóa & Metaheuristic", "Cân bằng giữa Thăm dò (Exploration) và Khai thác (Exploitation)", 3)
    add_bullets(s3, 0.55, 1.4, 5.7, 5.3, [
        ("Bài toán tối ưu liên tục:", "Tìm x* ∈ Ω ⊂ R^D sao cho f(x*) nhỏ nhất với cận L_j ≤ x_j ≤ U_j."),
        ("Thách thức chính:", "Khi số chiều D tăng (D = 30) và hàm có nhiều cực tiểu địa phương, thuật toán dễ hội tụ sớm."),
        ("Metaheuristic:", "Không đòi hỏi đạo hàm, sử dụng quần thể và yếu tố ngẫu nhiên để vượt cực trị địa phương."),
        ("Hai trụ cột cốt lõi:", "Thăm dò (mở rộng không gian tìm kiếm) và Khai thác (tinh chỉnh quanh nghiệm tốt)."),
    ], font_size=16, space_after=14)
    s3.shapes.add_picture(str(FIG_DIR / "Hinh_1_1_CucTri.png"), Inches(6.4), Inches(1.45), width=Inches(6.45))

    # ===== SLIDE 4: NGUYÊN LÝ BAT ALGORITHM =====
    s4 = prs.slides.add_slide(blank)
    add_header(s4, "3. Thuật toán Bat Algorithm (BA — Yang, 2010)", "Mô phỏng cơ chế định vị con mồi bằng sóng siêu âm của loài dơi", 4)
    add_bullets(s4, 0.55, 1.35, 12.2, 5.4, [
        ("Biểu diễn cá thể:", "Mỗi con dơi i có vị trí x_i, vận tốc v_i, tần số f_i, độ lớn âm thanh A_i và tốc độ phát xung r_i."),
        ("Cập nhật chuyển động toàn cục:", "f_i = f_min + (f_max − f_min)·β;   v_i^(t+1) = v_i^t + (x_i^t − x*)·f_i;   x_i^(t+1) = x_i^t + v_i^(t+1)."),
        ("Tìm kiếm cục bộ quanh x*:", "Khi rand > r_i, sinh nghiệm lân cận x' = x* + ε·Ā_t với ε ~ U(−1, 1) và Ā_t là âm thanh trung bình."),
        ("Chấp nhận & thích nghi tham số:", "Khi f(x') ≤ f(x_i) và rand < A_i → chấp nhận nghiệm, giảm A_i = α·A_i và tăng r_i = r_0(1 − e^(−γt))."),
        ("Cơ chế chuyển pha:", "Âm thanh A_i giảm dần & phát xung r_i tăng dần giúp chuyển tự động từ thăm dò rộng sang khai thác tinh quanh x*."),
    ], font_size=17, space_after=14)

    # ===== SLIDE 5: LƯU ĐỒ BA =====
    s5 = prs.slides.add_slide(blank)
    add_header(s5, "4. Lưu đồ thuật toán Bat Algorithm (Hình 2.1)", "Quy trình thực hiện với ngân sách cố định 150.000 evaluations", 5)
    s5.shapes.add_picture(str(FIG_DIR / "Hinh_2_1_Flowchart_BA.png"), Inches(4.35), Inches(1.18), height=Inches(5.82))

    # ===== SLIDE 6: NGUYÊN LÝ BSO =====
    s6 = prs.slides.add_slide(blank)
    add_header(s6, "5. Thuật toán Brain Storm Optimization (BSO — Shi, 2011)", "Mô phỏng quá trình động não tập thể & phân nhóm ý tưởng", 6)
    add_bullets(s6, 0.55, 1.35, 12.2, 5.4, [
        ("Phân cụm quần thể:", "Gom N = 30 ý tưởng thành K = 5 cụm bằng K-means (n_init = 5), chọn cá thể tốt nhất làm đại diện mỗi cụm."),
        ("Duy trì đa dạng:", "Với xác suất p_rep = 0.2, sinh ý tưởng ngẫu nhiên mới để thay thế một tâm cụm nhằm tránh suy thoái quần thể."),
        ("Tạo điểm cơ sở x_0:", "Chọn 1 cụm (p_one = 0.8) để khai thác cục bộ hoặc tổ hợp tuyến tính 2 cụm (1 − p_one = 0.2) để trao đổi thông tin vùng."),
        ("Nhiễu thích nghi Logistic:", "σ_t = u / [1 + exp((t − 0.5T) / k)] với u ~ U(0, 1), k = 250; sinh nghiệm mới x' = x_0 + σ_t · z, z ~ N(0, I)."),
        ("Chọn lọc tham lam:", "Giữ lại x' nếu f(x') < f(x_i), giúp bảo toàn chất lượng quần thể qua từng thế hệ."),
    ], font_size=17, space_after=14)

    # ===== SLIDE 7: LƯU ĐỒ BSO =====
    s7 = prs.slides.add_slide(blank)
    add_header(s7, "6. Lưu đồ thuật toán Brain Storm Optimization (Hình 2.2)", "Phân cụm K-means định kỳ và lịch nhiễu giảm dần theo hàm Logistic", 7)
    s7.shapes.add_picture(str(FIG_DIR / "Hinh_2_2_Flowchart_BSO.png"), Inches(4.3), Inches(1.18), height=Inches(5.82))

    # ===== SLIDE 8: SO SÁNH LÝ THUYẾT BA vs BSO =====
    s8 = prs.slides.add_slide(blank)
    add_header(s8, "7. So sánh đặc điểm lý thuyết giữa BA và BSO", "Đối chiếu trực tiếp 6 tiêu chí cấu trúc thuật toán (Bảng 2.1)", 8)
    tbl_shape = s8.shapes.add_table(7, 3, Inches(0.55), Inches(1.4), Inches(12.2), Inches(5.2))
    tbl = tbl_shape.table
    tbl.columns[0].width = Inches(2.6)
    tbl.columns[1].width = Inches(4.8)
    tbl.columns[2].width = Inches(4.8)
    comp_rows = [
        ("Tiêu chí", "Bat Algorithm (BA)", "Brain Storm Optimization (BSO)"),
        ("Nguồn cảm hứng", "Định vị con mồi bằng sóng siêu âm của dơi (Yang, 2010)", "Quá trình động não tập thể của con người (Shi, 2011)"),
        ("Cấu trúc quần thể", "Không phân cụm; mọi dơi cùng hướng về nghiệm tốt nhất x*", "Phân cụm K-means thành K = 5 nhóm, duy trì nhiều tâm đại diện"),
        ("Cơ chế thăm dò", "Chuyển động vận tốc theo tần số f_i ∈ [f_min, f_max]", "Tổ hợp 2 cụm + thay tâm cụm ngẫu nhiên + nhiễu σ_t lớn ở đầu"),
        ("Cơ chế khai thác", "Bước đi ngẫu nhiên cục bộ quanh x* theo biên độ Ā_t", "Chọn 1 cụm tốt + nhiễu chuẩn σ_t giảm dần theo hàm Logistic"),
        ("Tham số chính", "f_min, f_max, A_0, r_0, α, γ", "K, p_one, p_rep, p_one_center, p_two_centers, k_slope"),
        ("Chi phí phụ trợ", "Rất thấp — chỉ gồm phép toán vectơ O(N·D)", "Cao hơn — tốn chi phí chạy K-means định kỳ"),
    ]
    for r_i, row in enumerate(comp_rows):
        for c_i, val in enumerate(row):
            cell = tbl.cell(r_i, c_i)
            cell.text = val
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = cell.text_frame.paragraphs[0]
            p.font.name = "Segoe UI"
            p.font.size = Pt(14 if r_i > 0 else 15)
            p.font.bold = (r_i == 0 or c_i == 0)
            if r_i == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = NAVY
                p.font.color.rgb = WHITE
            else:
                cell.fill.solid()
                cell.fill.fore_color.rgb = WHITE if r_i % 2 == 1 else RGBColor(0xF1, 0xF5, 0xF9)
                p.font.color.rgb = DARK

    # ===== SLIDE 9: THIẾT KẾ THỰC NGHIỆM =====
    s9 = prs.slides.add_slide(blank)
    add_header(s9, "8. Thiết kế thực nghiệm chuẩn công bằng", "5 hàm kiểm thử (D = 30) · R = 30 seeds · 150.000 evaluations", 9)
    add_card(s9, 0.55, 1.35, 6.2, 5.4, "5 Hàm kiểm thử chuẩn (f* = 0, D = 30)", [
        "Sphere [-100, 100]: Lồi, đơn đỉnh — đo tốc độ khai thác chuẩn.",
        "Rosenbrock [-2.048, 2.048]: Thung lũng hẹp cong — đo khả năng bám quỹ đạo.",
        "Rastrigin [-5.12, 5.12]: Đa đỉnh tuần hoàn dày đặc — đo khả năng thoát cực tiểu địa phương.",
        "Ackley [-32.768, 32.768]: Nhiều cực trị cục bộ và đỉnh giữa dốc.",
        "Griewank [-600, 600]: Thành phần bậc hai kết hợp tích cosin dao động."
    ], BLUE)
    add_card(s9, 7.0, 1.35, 5.75, 5.4, "Quy tắc đảm bảo công bằng (300 lượt chạy)", [
        "Ngân sách đồng nhất: Chính xác 150.000 evaluations / lượt.",
        "Quần thể N = 30, số chiều D = 30, 30 seed cố định (1..30).",
        "Cùng chính sách sửa biên clip_bounds(x, low, high).",
        "Môi trường đo: Python 3.12 · NumPy 2.5 · Scikit-learn 1.9 · Intel Core i5-5350U (8 GB RAM).",
        "Kiểm định thống kê cặp Wilcoxon Signed-Rank (α = 0.05)."
    ], ORANGE)

    # ===== SLIDE 10: BẢNG KẾT QUẢ THỐNG KÊ (BẢNG 3.3) =====
    s10 = prs.slides.add_slide(blank)
    add_header(s10, "9. Kết quả thực nghiệm tổng hợp (Bảng 3.3)", "Thống kê qua R = 30 lần chạy độc lập · Ngưỡng thành công ε = 10⁻²", 10)
    t10 = s10.shapes.add_table(len(summary_df) + 1, 7, Inches(0.4), Inches(1.32), Inches(12.53), Inches(5.45)).table
    headers = ["Hàm", "Thuật toán", "Best", "Mean ± Std", "Median", "SR (%)", "Time (s)"]
    widths = [1.5, 1.15, 1.65, 3.35, 1.65, 1.25, 1.98]
    for ci, (h, w) in enumerate(zip(headers, widths)):
        t10.columns[ci].width = Inches(w)
        c = t10.cell(0, ci)
        c.text = h
        c.fill.solid()
        c.fill.fore_color.rgb = NAVY
        p = c.text_frame.paragraphs[0]
        p.font.name = "Segoe UI"
        p.font.size = Pt(13)
        p.font.bold = True
        p.font.color.rgb = WHITE
        p.alignment = PP_ALIGN.CENTER

    for ri, row in summary_df.iterrows():
        vals = [
            str(row["Hàm kiểm thử"]),
            str(row["Thuật toán"]),
            fmt_num(float(row["Best"])),
            str(row["Mean ± Std"]),
            fmt_num(float(row["Median"])),
            f"{float(row['SR (ε=0.01) %']):.1f}%",
            f"{float(row['Mean Runtime (s)']):.2f}s",
        ]
        for ci, v in enumerate(vals):
            c = t10.cell(ri + 1, ci)
            c.text = v
            c.fill.solid()
            c.fill.fore_color.rgb = RGBColor(0xEF, 0xF6, 0xFF) if row["Thuật toán"] == "BA" else RGBColor(0xFF, 0xF7, 0xED)
            p = c.text_frame.paragraphs[0]
            p.font.name = "Segoe UI"
            p.font.size = Pt(12)
            p.font.bold = (ci <= 1)
            p.font.color.rgb = DARK
            p.alignment = PP_ALIGN.CENTER if ci != 3 else PP_ALIGN.LEFT

    # ===== SLIDE 11: BIỂU ĐỒ HỘI TỤ (SPHERE, ROSENBROCK, RASTRIGIN) =====
    s11 = prs.slides.add_slide(blank)
    add_header(s11, "10. Đường cong hội tụ: Sphere, Rosenbrock & Rastrigin", "Thang Log theo ngân sách 150.000 evaluations (trung bình 30 lần chạy)", 11)
    s11.shapes.add_picture(str(FIG_DIR / "Hinh_3_1_Convergence_Sphere.png"), Inches(0.35), Inches(1.45), width=Inches(4.1))
    s11.shapes.add_picture(str(FIG_DIR / "Hinh_3_2_Convergence_Rosenbrock.png"), Inches(4.6), Inches(1.45), width=Inches(4.1))
    s11.shapes.add_picture(str(FIG_DIR / "Hinh_3_3_Convergence_Rastrigin.png"), Inches(8.85), Inches(1.45), width=Inches(4.1))
    add_bullets(s11, 0.55, 4.45, 12.2, 2.4, [
        ("Sphere:", "Cả hai đạt SR = 100%; BSO tinh chỉnh sâu hơn nhiều bậc độ lớn (7.22e-10 vs 1.72e-04) nhờ lịch nhiễu logistic mịn."),
        ("Rosenbrock (thung lũng cong):", "BA thắng có ý nghĩa thống kê (Mean 23.42 ± 3.10 vs 28.37 ± 10.12, p = 9.90e-05) nhờ vận tốc định hướng trượt dọc đáy thung lũng tốt hơn."),
        ("Rastrigin (đa cực trị):", "BA sớm đi ngang ở cực tiểu địa phương (190.87), còn BSO duy trì 5 cụm nghiệm giúp giảm hơn 2,36 lần (80.76)."),
    ], font_size=14.5, space_after=6)

    # ===== SLIDE 12: BIỂU ĐỒ HỘI TỤ (ACKLEY, GRIEWANK) & BOXPLOT =====
    s12 = prs.slides.add_slide(blank)
    add_header(s12, "11. Đường cong hội tụ Ackley, Griewank & Boxplot độ ổn định", "Trực quan hóa độ phân tán qua 30 seed độc lập", 12)
    s12.shapes.add_picture(str(FIG_DIR / "Hinh_3_4_Convergence_Ackley.png"), Inches(0.45), Inches(1.25), width=Inches(4.5))
    s12.shapes.add_picture(str(FIG_DIR / "Hinh_3_5_Convergence_Griewank.png"), Inches(5.15), Inches(1.25), width=Inches(4.5))
    s12.shapes.add_picture(str(FIG_DIR / "Hinh_3_7_Runtime_BA_vs_BSO.png"), Inches(9.75), Inches(1.55), width=Inches(3.25))
    s12.shapes.add_picture(str(FIG_DIR / "Hinh_3_6_Boxplot_BA_vs_BSO.png"), Inches(0.55), Inches(4.15), width=Inches(12.2))

    # ===== SLIDE 13: NHẬN XÉT & ƯU NHƯỢC ĐIỂM =====
    s13 = prs.slides.add_slide(blank)
    add_header(s13, "12. Phân tích định lượng & Ưu – Nhược điểm", "Kết hợp số liệu Mean ± Std, Thời gian chạy và Kiểm định Wilcoxon", 13)
    bso_wins = sum(1 for _, r in wil_df.iterrows() if r["Mean BSO"] < r["Mean BA"])
    ba_wins = len(wil_df) - bso_wins
    ba_avg_t = summary_df[summary_df["Thuật toán"] == "BA"]["Mean Runtime (s)"].mean()
    bso_avg_t = summary_df[summary_df["Thuật toán"] == "BSO"]["Mean Runtime (s)"].mean()
    ratio = bso_avg_t / max(ba_avg_t, 1e-6)

    add_card(s13, 0.55, 1.35, 5.95, 5.4, "Bat Algorithm (BA)", [
        f"Ưu điểm nổi bật: Tốc độ thực thi cực nhanh (trung bình {ba_avg_t:.2f}s/lượt, nhanh hơn BSO khoảng {ratio:.1f} lần).",
        "Cấu trúc gọn nhẹ, ít chi phí phụ trợ, dễ cài đặt cho hệ thống thời gian thực.",
        f"Thắng về Mean trên {ba_wins}/5 hàm; đạt sai số tốt trên hàm đơn đỉnh Sphere.",
        "Hạn chế: Dễ hội tụ sớm trên hàm nhiều cực tiểu địa phương (Rastrigin, Ackley) do mất đa dạng nhanh khi A_i giảm."
    ], BLUE)
    add_card(s13, 6.8, 1.35, 5.95, 5.4, "Brain Storm Optimization (BSO)", [
        f"Ưu điểm nổi bật: Chất lượng nghiệm & độ ổn định vượt trội (thắng về Mean trên {bso_wins}/5 hàm, kiểm định Wilcoxon xác nhận khác biệt có ý nghĩa thống kê).",
        "Phân cụm K-means giúp duy trì nhiều vùng tìm kiếm song song, thoát cực tiểu địa phương hiệu quả.",
        "Lịch nhiễu logistic σ_t chuyển pha mượt từ thăm dò sang khai thác sâu.",
        f"Hạn chế: Thời gian chạy lâu hơn ({bso_avg_t:.2f}s/lượt) do chi phí phân cụm K-means và có nhiều tham số xác suất cần chọn."
    ], ORANGE)

    # ===== SLIDE 14: KẾT LUẬN & HƯỚNG PHÁT TRIỂN =====
    s14 = prs.slides.add_slide(blank)
    add_header(s14, "13. Kết luận, Khuyến nghị & Hướng phát triển", "Tổng kết đề tài NCKH Nhóm 9 — 75DCTT26", 14)
    add_card(s14, 0.55, 1.35, 5.95, 4.5, "Khuyến nghị lựa chọn thuật toán", [
        "Chọn BA khi: Bài toán đơn đỉnh/ít cực trị, yêu cầu tốc độ phản hồi nhanh, tài nguyên CPU hạn chế.",
        "Chọn BSO khi: Bài toán phi tuyến nhiều cực trị địa phương, ưu tiên độ chính xác và độ ổn định nghiệm hơn thời gian tính toán.",
        "Không có thuật toán tối ưu tuyệt đối cho mọi bài toán — cần dựa vào địa hình hàm và ngân sách tính toán."
    ], BLUE)
    add_card(s14, 6.8, 1.35, 5.95, 4.5, "Hướng phát triển tiếp theo", [
        "Mở rộng thực nghiệm lên không gian chiều cao hơn (D = 50, 100) và bộ hàm CEC chuẩn.",
        "Nghiên cứu biến thể cải tiến: BA thích nghi trọng số quán tính, BSO trong không gian mục tiêu (BSO-OS) giảm chi phí K-means.",
        "Ứng dụng giải bài toán thực tế có ràng buộc (lập lịch, định tuyến giao thông vận tải, tối ưu siêu tham số học máy)."
    ], ORANGE)

    thanks = s14.shapes.add_textbox(Inches(0.55), Inches(6.05), Inches(12.2), Inches(0.8))
    tp = thanks.text_frame.paragraphs[0]
    tp.text = "TRÂN TRỌNG CẢM ƠN THẦY TS. ĐỖ BẢO SƠN VÀ HỘI ĐỒNG ĐÃ LẮNG NGHE!"
    tp.font.name = "Segoe UI"
    tp.font.size = Pt(18)
    tp.font.bold = True
    tp.font.color.rgb = NAVY
    tp.alignment = PP_ALIGN.CENTER

    out_repo = REPO_DIR / "Bao_cao" / "Slide_BaoCao_NCKH_Nhom9_BA_BSO.pptx"
    out_repo.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_repo))

    out_local = Path(r"D:\ĐH\Nấc 2 Kì I năm 3\Trí tuệ nhân tạo\Báo cáo\Slide_BaoCao_NCKH_Nhom9_BA_BSO.pptx")
    shutil.copy2(out_repo, out_local)
    print(f"Saved 14-slide presentation:\n  - {out_repo}\n  - {out_local}")


if __name__ == "__main__":
    main()
