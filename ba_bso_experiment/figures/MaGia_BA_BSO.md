# MÃ GIẢ THUẬT TOÁN BAT ALGORITHM (BA) VÀ BRAIN STORM OPTIMIZATION (BSO)

## Mã giả 2.1. Thuật toán Bat Algorithm (BA)

```text
Thuật toán BA(f, [L, U], D=30, N=30, MaxEvals=150000)
1.  Khởi tạo quần thể X = {x_1, ..., x_N} phân bố đều trong [L, U]^D
2.  Khởi tạo vận tốc v_i = 0, âm thanh A_i = A_0 = 0.25, xung r_i = 0 (r_0 = 0.5)
3.  Đánh giá f(x_i) cho i = 1..N; evals ← N; tìm nghiệm tốt nhất toàn cục x*
4.  t ← 0
5.  WHILE evals < MaxEvals DO
6.      t ← t + 1; tính mức âm thanh trung bình Ā_t = mean(A)
7.      FOR i = 1 TO N (và evals < MaxEvals) DO
8.          β ← U(0, 1);  f_i ← f_min + (f_max - f_min) * β
9.          v_i ← v_i + (x_i - x*) * f_i
10.         x_new ← x_i + v_i
11.         IF rand() > r_i THEN
12.             ε ← U(-1, 1)^D
13.             x_new ← x* + ε * Ā_t               // Tìm kiếm cục bộ quanh x*
14.         END IF
15.         x_new ← clip_bounds(x_new, L, U)       // Sửa biên thống nhất
16.         f_new ← f(x_new);  evals ← evals + 1
17.         IF f_new < f(x*) THEN x* ← x_new END IF
18.         IF (f_new <= f(x_i)) AND (rand() < A_i) THEN
19.             x_i ← x_new;  f(x_i) ← f_new
20.             A_i ← α * A_i
21.             r_i ← r_0 * (1 - exp(-γ * t))
22.         END IF
23.         Ghi nhận lịch sử hội tụ tại các mốc bội số 1.500 evaluations
24.     END FOR
25. END WHILE
26. RETURN x*, f(x*)
```

## Mã giả 2.2. Thuật toán Brain Storm Optimization (BSO)

```text
Thuật toán BSO(f, [L, U], D=30, N=30, K=5, MaxEvals=150000)
1.  Khởi tạo N ý tưởng X = {x_1, ..., x_N} phân bố đều trong [L, U]^D
2.  Đánh giá f(x_i) cho i = 1..N; evals ← N; tìm nghiệm tốt nhất toàn cục x*
3.  Phân cụm quần thể thành K = 5 cụm bằng K-means (n_init = 5), chọn đại diện tốt nhất mỗi cụm
4.  t ← 0;  T ← (MaxEvals - N) / N
5.  WHILE evals < MaxEvals DO
6.      t ← t + 1
7.      IF (t - 1) mod 25 == 0 THEN phân cụm lại bằng K-means (K = 5)
8.      ELSE cập nhật lại đại diện tốt nhất trong từng cụm END IF
9.      IF (evals < MaxEvals) AND (rand() < p_rep = 0.2) THEN
10.         Sinh ý tưởng ngẫu nhiên x_rand trong [L, U]^D; đánh giá f(x_rand); evals += 1
11.         Cập nhật tâm cụm ngẫu nhiên nếu f(x_rand) tốt hơn (và cập nhật x*)
12.     END IF
13.     Tính hệ số giảm logistic: L_t = 1 / [1 + exp((t - 0.5*T) / k)]   (k = 250)
14.     FOR i = 1 TO N (và evals < MaxEvals) DO
15.         IF rand() < p_one = 0.8 THEN
16.             Chọn 1 cụm c1 theo xác suất tỷ lệ kích thước cụm
17.             Chọn x_0 là tâm cụm c1 (XS 0.4) hoặc cá thể ngẫu nhiên thuộc c1
18.         ELSE
19.             Chọn 2 cụm khác nhau c1, c2; chọn trọng số w ~ U(0, 1)
20.             Chọn x_0 = w * x_a + (1 - w) * x_b (tâm cụm với XS 0.5 hoặc cá thể ngẫu nhiên)
21.         END IF
22.         σ_t ← U(0, 1) * L_t;  z ~ N(0, I_D)
23.         x_new ← clip_bounds(x_0 + σ_t * z, L, U)
24.         f_new ← f(x_new);  evals ← evals + 1
25.         IF f_new < f(x_i) THEN x_i ← x_new; f(x_i) ← f_new END IF
26.         IF f_new < f(x*) THEN x* ← x_new END IF
27.         Ghi nhận lịch sử hội tụ tại các mốc bội số 1.500 evaluations
28.     END FOR
29. END WHILE
30. RETURN x*, f(x*)
```
