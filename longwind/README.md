# Longwind · Sea of Clouds

Game bay mecha 3D chạy trên trình duyệt (Three.js + Vite, JavaScript thuần, không backend). Bản build là trang tĩnh trong `dist/`.

## Chạy

```bash
cd longwind
npm install
npm run dev      # http://localhost:5173
npm run build    # ra dist/ (trang tĩnh)
npm test         # unit test (Vitest)
```

Yêu cầu WebGL 2. Không có thì game hiện màn hình "Hãy bật WebGL 2 và tăng tốc phần cứng".

## Tham số URL (để thử nhanh)

| Tham số | Ý nghĩa |
|---|---|
| `?q=smooth\|balanced\|fine\|cinematic\|ultimate` | Mức chất lượng |
| `?spawn=1..4\|gate\|overview` | Điểm xuất phát: 4 sân bay, Thiên Môn, toàn cảnh |
| `?t=17.5` | Giờ trong ngày |
| `?lang=vi\|en\|zh` | Ngôn ngữ |
| `?debug=0` | Ẩn bảng dev (trên điện thoại bảng dev tắt sẵn; `?debug=1` để bật) |
| `?touch=1\|0` | Bật / tắt hẳn nút cảm ứng (mặc định: tự bật trên màn hình cảm ứng) |
| `?ui=0` | Ẩn overlay |
| `?mode=fighter\|hybrid\|mech` | Dạng xuất phát (mặc định: dạng đã chọn trong Xưởng lắp ráp) |
| `?hangar=1` | Mở thẳng Xưởng lắp ráp sau khi tải |
| `?cam=cockpit\|far\|orbit` | Camera xuất phát |
| `?free=1` | Camera tự do (giai đoạn 1) thay cho camera bám |
| `?cam=x,y,z,yawDeg,pitchDeg` | Camera tự do đặt chính xác (chụp ảnh kiểm tra) |
| `?timescale=4` | (dev) chạy mô phỏng nhanh gấp N lần |

## Điều khiển

| Phím | Tác dụng |
|---|---|
| W / S | Tăng / giảm ga (S khi ga = 0: phanh) |
| A / D | Nghiêng và rẽ |
| Chuột hoặc ↑ / ↓ | Chúc / ngóc (nhấp vào màn hình để khóa con trỏ; nếu không khóa được thì giữ chuột và kéo) |
| Space / Z | Bay lên / xuống thẳng đứng (Ctrl cũng hạ được, nhưng Ctrl+W/S/D trùng phím tắt trình duyệt) |
| Shift | Đốt sau (tốn thanh năng lượng, tự hồi) |
| B | Phanh gió |
| Q / E | Lộn tránh trái / phải |
| T | Biến hình: Chiến cơ → Bán biến → Cơ giáp |
| F | Tự hạ cánh xuống sân bay gần nhất (bấm lần nữa hoặc chạm cần lái để hủy) |
| G | Bay hành trình: giữ hướng, độ cao, tốc độ; tự vượt địa hình |
| C | Camera: bám sau → bám xa → buồng lái → quay quanh |
| H | Ẩn / hiện hướng dẫn |
| Esc | Cài đặt và tạm dừng (khi đang khóa chuột, Esc đầu tiên chỉ nhả chuột) |
| 1–4, 5, 0 | (dev) về đường băng sân bay 1–4, trước Thiên Môn, toàn cảnh |

Tab (bản đồ) và M (âm thanh) chỉ hiện thông báo; có ở giai đoạn 5 và 6.

### Điện thoại / máy tính bảng

Nút cảm ứng tự hiện trên thiết bị có màn hình cảm ứng làm con trỏ chính (hoặc ngay lần chạm đầu tiên trên laptop cảm ứng). Nên xoay ngang máy.

| Vùng | Tác dụng |
|---|---|
| Nửa trái, chạm ở đâu cần gạt hiện ở đó | Kéo lên/xuống: ngóc/chúc mũi · sang ngang: nghiêng rẽ (có vùng chết ở giữa) |
| Thanh dọc sát mép phải | Ga tuyệt đối 0–100 % (kéo lên để cất cánh); khi đang bay hành trình thì đặt tốc độ hành trình |
| Lên / Xuống (giữ) | Bay thẳng đứng như Space / Z |
| Đốt sau (giữ) | Như Shift; vạch sáng dưới nút là năng lượng (đỏ = đang khóa chờ hồi) |
| Phanh (giữ) | Phanh gió |
| Né trái / Né phải | Lộn tránh (Q / E) |
| Hàng nút trên | Biến hình · Hành trình · Hạ cánh (sáng viền khi đang bật) · Camera · Cài đặt (trong đó có nút Xưởng lắp ráp) |

Chế độ chất lượng "Tự động" chọn Mượt (Smooth) trên thiết bị cảm ứng, Cân bằng (Balanced) trên máy tính.

## HUD và cài đặt

| Vị trí (máy tính) | Nội dung |
|---|---|
| Trên trái | Logo, tên vùng (hiện lại khi bay sang vùng khác) |
| Trên giữa | La bàn băng cuộn (B/Đ/N/T, độ), dấu thoi vàng chỉ hướng thắng cảnh kế tiếp (ở mép = nằm ngoài tầm la bàn), tên và khoảng cách; dòng tự lái khi bật |
| Dưới trái | Tốc độ km/h, dạng, thanh ga, thanh đốt sau (đỏ = đang khóa chờ hồi), trạng thái |
| Dưới phải | Độ cao, tốc độ lên/xuống, cách mặt đất, quãng đã bay |
| Giữa | Cảnh báo: KÉO LÊN (sắp đâm đất), THẤT TỐC (chiến cơ quá chậm), rìa bản đồ |
| Dưới giữa | FPS · draw call · tam giác · giờ (tắt được trong Cài đặt) |
| Trên phải | Nút cờ lê (Xưởng lắp ráp) và bánh răng (Cài đặt); trên điện thoại hai nút này nằm trong hàng nút cảm ứng / bảng Cài đặt |

Trên điện thoại hai ô tốc độ / độ cao chuyển lên hai góc trên để nhường chỗ cho nút cảm ứng; la bàn nằm giữa logo và hàng nút, màn hẹp thì xuống hàng thứ hai.

"Thắng cảnh kế tiếp" chọn trong 4 sân bay, Thanh Nhai Thiên Môn, hồ Lôi Trì và đỉnh cao nhất Vân Châu: ưu tiên nơi ở phía trước (nơi ngay sau lưng tính như xa gấp 4), bỏ qua nơi đang đứng, giữ lựa chọn cũ cho tới khi có nơi tốt hơn rõ rệt. Giai đoạn 5 sẽ thay bằng cổng kế tiếp của lộ trình.

**Cài đặt** (nút bánh răng hoặc Esc; game tạm dừng khi mở): chất lượng hình (Tự động / Mượt / Cân bằng / Đẹp / Điện ảnh / Tối đa — đổi ngay, riêng độ mịn địa hình đổi sau khi tải lại), ngôn ngữ (Tiếng Việt / English / 中文), đảo chiều ngóc/chúc (áp dụng cho chuột, phím mũi tên và cần gạt cảm ứng), hiện FPS, hướng dẫn, toàn màn hình (khi trình duyệt cho phép). Lưu trong localStorage.

## Xưởng lắp ráp (giai đoạn 4)

Mở bằng nút cờ lê trên HUD, nút "Xưởng lắp ráp" trong Cài đặt, hoặc `?hangar=1`. Game tạm dừng; mecha đứng trên bàn xoay trong một cảnh riêng, có hiệu ứng lắp ráp khi mở.

- **Xem**: kéo để xoay (một ngón trên điện thoại), cuộn chuột hoặc chụm hai ngón để phóng to / thu nhỏ. Để yên 4 giây thì bàn tự xoay chậm. Hình được dời sang phần màn hình bảng chọn không che (bảng bên phải trên máy tính và điện thoại ngang, nửa dưới khi điện thoại dọc).
- **Thân**: dạng xuất kích (Chiến cơ / Bán biến / Cơ giáp, kèm tốc độ tối đa và đốt sau) — đổi dạng thì mô hình biến hình ngay trên bàn; bật / tắt dải lụa đỏ và vệt hơi đầu cánh.
- **Sơn**: 6 bộ màu (Nguyên bản và một bộ theo mỗi vùng: Tuyết Lĩnh, Vân Châu, Lôi Trì, Thanh Nhai, Hoàng hôn) và 4 ô màu riêng — màu chính, phụ, nhấn, dải lụa — mỗi ô có bảng màu mẫu và nút "+" để tự chọn màu bất kỳ.
- **Giáp**: Kim loại (ánh kim, phản chiếu trời), Nhám (không lóa), Gốm (bóng như men sứ).
- **Mặc định** đưa bản nháp về cấu hình gốc; **Hủy** (hoặc Esc) bỏ mọi thay đổi và quay lại bay; **Lắp ráp** chạy hiệu ứng tháo – lắp, lưu vào localStorage (`longwind.hangar.v1`), sơn lại mecha ngoài thế giới và biến sang dạng đã chọn nếu khác dạng đang bay. Lần tải sau game bắt đầu bằng dạng đó.

Mọi thay đổi trong xưởng chỉ là bản nháp trên mecha của xưởng cho tới khi bấm Lắp ráp. Dữ liệu lưu bị hỏng hoặc thiếu trường thì từng trường tự về mặc định.

## Mecha và vật lý bay

| Dạng | Tốc độ tối đa (đốt sau) | Đặc điểm |
|---|---|---|
| Chiến cơ | 1080 km/h (1690) | Cần tốc độ để bay, dưới ~200 km/h thì chòng chành và chìm dần; cất cánh trên đường băng |
| Bán biến | 594 km/h (880) | Lơ lửng tại chỗ, cất/hạ thẳng đứng |
| Cơ giáp | 342 km/h (540) | Lơ lửng, quay tại chỗ, đứng thẳng và nghiêng người theo tốc độ |

- **Mô hình**: 3 file GLB người dùng cung cấp (`models/`; `npm run models` đóng gói thành `public/models/*.json` dạng base64 vì một số nơi host tĩnh không phục vụ đuôi `.glb` — tự chạy trước `dev`/`build`/`test`), xoay Z-up → Y-up, phóng ×2,2 (chiến cơ dài ~14,6 m), gộp theo ô màu sơn → 6–8 draw call mỗi dạng. Thiếu file thì dùng mô hình khối dựng sẵn (`fallbackModels.js`).
- **Biến hình** 1,1 s: các mảnh của dạng cũ co về thân, mảnh dạng mới mọc ra (vòng ngoài sau cùng) kèm ánh xanh, làm trong vertex shader; thông số bay chuyển dần giữa hai dạng.
- **Vật lý** (arcade): lực đẩy theo ga, lực cản tăng theo bình phương tốc độ, trọng lực theo góc leo, nghiêng tự rẽ. Va địa hình / cột đá / đảo bay thì bật lại và mất tốc độ, không chết. Chạm đất nhẹ (chìm chậm, cánh gần thăng bằng) thì hạ cánh.
- **Tự lái**: chiến cơ bay tới điểm tiếp cận cách đường băng 2,6 km, xuống theo dốc 4°, vê đầu, chạm bánh, phanh; Bán biến / Cơ giáp bay tới bãi tròn rồi hạ thẳng. Hành trình nhìn trước ~10 giây đường bay để leo qua núi và cột đá.
- **Hiệu ứng**: lửa động cơ (cộng sáng, bloom), vệt hơi đầu cánh khi rẽ gắt / bay rất nhanh, dải lụa đỏ mô phỏng chuỗi 20 điểm (Verlet + ràng buộc follow-the-leader + lực cản không khí), vỏ kim loại phản chiếu bầu trời (PMREM nhỏ, cập nhật khi trời đổi màu).

## Cấu trúc

```
src/
  core/      Game loop, renderer + bloom, quality presets, settings, noise, rng
  world/     Heightmap (worker), terrain quadtree, sky/day cycle, height fog,
             water, clouds + cloud sea, storm, trees, pillars, islands,
             airports, stone gate, colliders
  camera/    Chase camera (4 chế độ), spectator camera (debug)
  mech/      Nạp GLB, vật liệu sơn, biến hình, lửa động cơ, vệt hơi, dải lụa
  flight/    Thông số 3 dạng, mô hình bay, tự lái (hành trình / hạ cánh), điều khiển
  hangar/    Cấu hình xưởng (lưu / đọc / kiểm tra), cảnh bàn xoay + camera quỹ đạo, bảng chọn
  ui/        i18n (vi/en/zh), loading/WebGL screens, HUD, settings panel, touch pad, debug panel
  audio/ missions/   (các giai đoạn sau)
tests/       Vitest: heightfield, colliders, flight + autopilot, mech models, touch, landmarks, hangar
```

## Thế giới

20 × 20 km, tâm ở gốc tọa độ, +X = đông, −Z = bắc.

| Vùng | Vị trí | Đặc trưng | Sân bay |
|---|---|---|---|
| Tuyết Lĩnh | Tây Bắc | ~370 cột đá phủ tuyết, thông tuyết | (−5200, −4800), 270 m |
| Vân Châu | Đông Bắc | Biển mây 5 lớp ở 520 m, 26 đảo nổi, thác nước | Bình nguyên trên mây, 760 m |
| Lôi Trì | Đông Nam | Hồ bão, sét, mưa, trời tối | Bờ hồ (2700, 3900), 18 m |
| Thanh Nhai | Tây Nam | Vách bậc thang, rừng thông, Thanh Nhai Thiên Môn | (−5600, 5000), 210 m |

## Kỹ thuật chính

- **Heightmap** 2048² (~9.8 m/ô) sinh bằng Web Worker song song, cùng hàm độ cao với CPU (va chạm). Mức Smooth dùng 1024².
- **Địa hình**: quadtree 6 tầng (20 km → 625 m), một lưới dùng chung, vertex shader nâng theo heightmap → vài chục draw call, vẽ được cả bản đồ.
- **Fog theo độ cao** thay cho fog mặc định của three.js (ghi đè ShaderChunk), áp dụng cho mọi vật liệu.
- **Cây**: InstancedMesh theo chunk 1 km, 2 mức LOD, chỉ dựng quanh camera.
- **Mây**: billboard instanced sắp xếp xa→gần; biển mây 5 lớp noise có tự đổ bóng theo hướng mặt trời.
