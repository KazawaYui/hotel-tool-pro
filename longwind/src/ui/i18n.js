// Vietnamese / English / Chinese strings.
const STRINGS = {
  vi: {
    title: 'Longwind · Biển Mây',
    loading: 'Đang tạo thế giới…',
    'stage.terrain': 'Dựng địa hình',
    'stage.sky': 'Bầu trời và ánh sáng',
    'stage.landmarks': 'Sân bay và thắng cảnh',
    'stage.forest': 'Rừng thông',
    'stage.clouds': 'Mây và thời tiết',
    'stage.ready': 'Sẵn sàng',
    'stage.shaders': 'Biên dịch shader',
    'region.snow': 'Tuyết Lĩnh',
    'region.cloud': 'Vân Châu',
    'region.thunder': 'Lôi Trì',
    'region.green': 'Thanh Nhai',
    gate: 'Thanh Nhai Thiên Môn',
    webgl2: 'Hãy bật WebGL 2 và tăng tốc phần cứng',
    webgl2Detail: 'Trình duyệt hoặc card đồ họa hiện tại không hỗ trợ WebGL 2. Hãy bật "Hardware acceleration / Tăng tốc phần cứng" trong cài đặt trình duyệt, cập nhật driver đồ họa, rồi tải lại trang.',
    clickToLook: 'Nhấp vào màn hình để điều khiển góc nhìn',
    spectatorHelp: 'W/S/A/D: di chuyển · Chuột/mũi tên: nhìn · Space/Ctrl (hoặc Z): lên/xuống · Shift: tăng tốc · Cuộn: chỉnh tốc độ · 1–4: sân bay · 5: Thiên Môn · C: đổi camera · H: ẩn/hiện',
    altitude: 'Độ cao',
    speed: 'Tốc độ',
    error: 'Có lỗi khi khởi chạy',
  },
  en: {
    title: 'Longwind · Sea of Clouds',
    loading: 'Building the world…',
    'stage.terrain': 'Shaping terrain',
    'stage.sky': 'Sky and light',
    'stage.landmarks': 'Airfields and landmarks',
    'stage.forest': 'Pine forests',
    'stage.clouds': 'Clouds and weather',
    'stage.ready': 'Ready',
    'stage.shaders': 'Compiling shaders',
    'region.snow': 'Snow Ridge',
    'region.cloud': 'Cloud Isles',
    'region.thunder': 'Thunder Mere',
    'region.green': 'Green Cliffs',
    gate: "Green Cliffs Heaven's Gate",
    webgl2: 'Please enable WebGL 2 and hardware acceleration',
    webgl2Detail: 'This browser or GPU does not provide WebGL 2. Turn on "Use hardware acceleration" in your browser settings, update your graphics driver, then reload.',
    clickToLook: 'Click the screen to control the view',
    spectatorHelp: 'W/S/A/D: move · Mouse/arrows: look · Space/Ctrl (or Z): up/down · Shift: boost · Wheel: speed · 1–4: airfields · 5: Heaven\'s Gate · C: camera · H: hide/show',
    altitude: 'Altitude',
    speed: 'Speed',
    error: 'Failed to start',
  },
  zh: {
    title: '长风 · 云海',
    loading: '正在生成世界…',
    'stage.terrain': '生成地形',
    'stage.sky': '天空与光照',
    'stage.landmarks': '机场与地标',
    'stage.forest': '松林',
    'stage.clouds': '云与天气',
    'stage.ready': '就绪',
    'stage.shaders': '编译着色器',
    'region.snow': '雪岭',
    'region.cloud': '云洲',
    'region.thunder': '雷池',
    'region.green': '青崖',
    gate: '青崖天门',
    webgl2: '请启用 WebGL 2 和硬件加速',
    webgl2Detail: '当前浏览器或显卡不支持 WebGL 2。请在浏览器设置中开启“使用硬件加速”，更新显卡驱动后重新加载页面。',
    clickToLook: '点击画面以控制视角',
    spectatorHelp: 'W/S/A/D：移动 · 鼠标/方向键：视角 · 空格/Ctrl（或 Z）：升/降 · Shift：加速 · 滚轮：调速 · 1–4：机场 · 5：天门 · C：切换镜头 · H：隐藏/显示',
    altitude: '高度',
    speed: '速度',
    error: '启动失败',
  },
};

let current = 'vi';
const listeners = new Set();

export const LANGS = ['vi', 'en', 'zh'];
export function setLang(lang) {
  if (!STRINGS[lang]) return;
  current = lang;
  document.documentElement.lang = lang === 'zh' ? 'zh-CN' : lang;
  listeners.forEach((fn) => fn(lang));
}
export function getLang() { return current; }
export function onLangChange(fn) { listeners.add(fn); return () => listeners.delete(fn); }
export function t(key) { return STRINGS[current][key] ?? STRINGS.en[key] ?? key; }
