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
| `?debug=0` | Ẩn bảng dev |
| `?ui=0` | Ẩn overlay |
| `?cam=x,y,z,yawDeg,pitchDeg` | Đặt camera chính xác (chụp ảnh kiểm tra) |

## Điều khiển (giai đoạn 1: camera tự do)

W/S/A/D di chuyển · chuột (nhấp để khóa con trỏ, hoặc kéo) hay phím mũi tên để nhìn · Space/Ctrl (hoặc Z) lên/xuống · Shift tăng tốc · cuộn chuột chỉnh tốc độ · 1–4 tới sân bay · 5 Thiên Môn · 0 toàn cảnh · C đổi camera (tự do / quay quanh) · H ẩn/hiện hướng dẫn.

## Cấu trúc

```
src/
  core/      Game loop, renderer + bloom, quality presets, settings, noise, rng
  world/     Heightmap (worker), terrain quadtree, sky/day cycle, height fog,
             water, clouds + cloud sea, storm, trees, pillars, islands,
             airports, stone gate, colliders
  camera/    Spectator camera (giai đoạn 1)
  ui/        i18n (vi/en/zh), loading/WebGL screens, overlay, debug panel
  mech/ flight/ audio/ missions/   (các giai đoạn sau)
tests/       Vitest: heightfield, colliders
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
