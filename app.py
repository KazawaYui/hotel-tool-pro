import streamlit as st
import pandas as pd
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from copy import copy
import xlrd, datetime, io, zipfile, base64, os, json
from pypdf import PdfReader, PdfWriter
from reportlab.pdfgen import canvas as rl_canvas
from reportlab.lib.colors import white, black

# Server host (Streamlit Cloud...) chạy giờ UTC, khách sạn ở Việt Nam (UTC+7,
# không có giờ mùa hè) — mọi mốc giờ hiển thị/ghi log trong app PHẢI dùng
# now_vn()/today_vn() bên dưới, KHÔNG dùng thẳng datetime.datetime.now() hay
# datetime.date.today() (trả về giờ server, sai múi giờ thực tế của khách sạn).
VN_TZ = datetime.timezone(datetime.timedelta(hours=7))
def now_vn():
    return datetime.datetime.now(VN_TZ)
def today_vn():
    return now_vn().date()

# ── Chế độ giao diện (sáng/tối) — chọn tay hoặc tự động theo giờ Việt Nam.
# Mốc 6h-18h coi là ban ngày (giao diện sáng), ngoài khoảng đó là ban đêm
# (giao diện tối) — có thể chỉnh 2 số này nếu muốn đổi mốc giờ.
THEME_DAY_START_HOUR = 6
THEME_NIGHT_START_HOUR = 18

def _compute_effective_theme():
    mode = st.session_state.get('theme_mode', 'auto')
    if mode in ('light', 'dark'):
        return mode
    h = now_vn().hour
    return 'light' if THEME_DAY_START_HOUR <= h < THEME_NIGHT_START_HOUR else 'dark'

# ── Âm lịch Việt Nam ──────────────────────────────────────────────────────
# Dùng để biết hôm nay có phải Tết hay Trung Thu — 2 mốc này theo âm lịch nên
# KHÔNG thể suy ra từ ngày dương. Thuật toán thiên văn tiêu chuẩn (Hồ Ngọc Đức),
# múi giờ +7; tính thẳng nên không cần bảng tra ngày lễ phải cập nhật hằng năm.
def _jd_from_date(dd, mm, yy):
    a = (14 - mm) // 12
    y, m = yy + 4800 - a, mm + 12 * a - 3
    jd = dd + (153 * m + 2) // 5 + 365 * y + y // 4 - y // 100 + y // 400 - 32045
    if jd < 2299161:
        jd = dd + (153 * m + 2) // 5 + 365 * y + y // 4 - 32083
    return jd

def _new_moon_jd(k):
    import math
    T = k / 1236.85
    T2, dr = T * T, math.pi / 180
    T3 = T2 * T
    jd1 = 2415020.75933 + 29.53058868 * k + 0.0001178 * T2 - 0.000000155 * T3
    jd1 += 0.00033 * math.sin((166.56 + 132.87 * T - 0.009173 * T2) * dr)
    M = 359.2242 + 29.10535608 * k - 0.0000333 * T2 - 0.00000347 * T3
    Mpr = 306.0253 + 385.81691806 * k + 0.0107306 * T2 + 0.00001236 * T3
    F = 21.2964 + 390.67050646 * k - 0.0016528 * T2 - 0.00000239 * T3
    c1 = (0.1734 - 0.000393 * T) * math.sin(M * dr) + 0.0021 * math.sin(2 * dr * M)
    c1 -= 0.4068 * math.sin(Mpr * dr) + 0.0161 * math.sin(dr * 2 * Mpr)
    c1 -= 0.0004 * math.sin(dr * 3 * Mpr)
    c1 += 0.0104 * math.sin(dr * 2 * F) - 0.0051 * math.sin(dr * (M + Mpr))
    c1 -= 0.0074 * math.sin(dr * (M - Mpr)) + 0.0004 * math.sin(dr * (2 * F + M))
    c1 -= 0.0004 * math.sin(dr * (2 * F - M)) - 0.0006 * math.sin(dr * (2 * F + Mpr))
    c1 += 0.0010 * math.sin(dr * (2 * F - Mpr)) + 0.0005 * math.sin(dr * (2 * Mpr + M))
    if T < -11:
        dt = (0.001 + 0.000839 * T + 0.0002261 * T2
              - 0.00000845 * T3 - 0.000000081 * T * T3)
    else:
        dt = -0.000278 + 0.000265 * T + 0.000262 * T2
    return jd1 + c1 - dt

def _new_moon_day(k, tz=7):
    return int(_new_moon_jd(k) + 0.5 + tz / 24)

def _sun_longitude_deg6(jdn, tz=7):
    import math
    t = (jdn - 0.5 - tz / 24 - 2451545.0) / 36525
    t2, dr = t * t, math.pi / 180
    M = 357.52910 + 35999.05030 * t - 0.0001559 * t2 - 0.00000048 * t * t2
    L0 = 280.46645 + 36000.76983 * t + 0.0003032 * t2
    dl = (1.914600 - 0.004817 * t - 0.000014 * t2) * math.sin(dr * M)
    dl += (0.019993 - 0.000101 * t) * math.sin(dr * 2 * M) + 0.000290 * math.sin(dr * 3 * M)
    L = (L0 + dl) * dr
    L -= math.pi * 2 * int(L / (math.pi * 2))
    return int(L / math.pi * 6)

def _lunar_month11(yy, tz=7):
    off = _jd_from_date(31, 12, yy) - 2415021
    k = int(off / 29.530588853)
    nm = _new_moon_day(k, tz)
    return _new_moon_day(k - 1, tz) if _sun_longitude_deg6(nm, tz) >= 9 else nm

def _leap_month_offset(a11, tz=7):
    k = int((a11 - 2415021.076998695) / 29.530588853 + 0.5)
    i = 1
    arc = _sun_longitude_deg6(_new_moon_day(k + i, tz), tz)
    while True:
        last, i = arc, i + 1
        arc = _sun_longitude_deg6(_new_moon_day(k + i, tz), tz)
        if arc == last or i >= 14:
            break
    return i - 1

def solar_to_lunar(d, tz=7):
    """Ngày dương (datetime.date) -> (ngày, tháng, năm, có_nhuận) âm lịch."""
    day_number = _jd_from_date(d.day, d.month, d.year)
    k = int((day_number - 2415021.076998695) / 29.530588853)
    month_start = _new_moon_day(k + 1, tz)
    if month_start > day_number:
        month_start = _new_moon_day(k, tz)
    a11 = _lunar_month11(d.year, tz)
    b11 = a11
    if a11 >= month_start:
        lunar_year = d.year
        a11 = _lunar_month11(d.year - 1, tz)
    else:
        lunar_year = d.year + 1
        b11 = _lunar_month11(d.year + 1, tz)
    lunar_day = day_number - month_start + 1
    diff = int((month_start - a11) / 29)
    lunar_leap, lunar_month = 0, diff + 11
    if b11 - a11 > 365:
        leap_off = _leap_month_offset(a11, tz)
        if diff >= leap_off:
            lunar_month = diff + 10
            if diff == leap_off:
                lunar_leap = 1
    if lunar_month > 12:
        lunar_month -= 12
    if lunar_month >= 11 and diff < 4:
        lunar_year -= 1
    return lunar_day, lunar_month, lunar_year, lunar_leap

# ── Mùa / dịp lễ của màn chào ─────────────────────────────────────────────
# Ngày lễ (theo âm lịch hoặc ngày cố định) được ưu tiên ĐÈ LÊN mùa.
SEASON_LABEL = {
    'spring':   '🌸 TIẾT XUÂN',   'summer': '🌊 TIẾT HẠ',
    'autumn':   '🍂 TIẾT THU',    'winter': '🌧️ TIẾT ĐÔNG',
    'tet':      '🎋 TẾT NGUYÊN ĐÁN',
    'trungthu': '🏮 TRUNG THU',   'noel':   '🎄 GIÁNG SINH',
}

def _season_key(d=None):
    d = d or today_vn()
    if d.month == 12 and 20 <= d.day <= 26:
        return 'noel'
    try:
        ld, lm, _, leap = solar_to_lunar(d)
        if not leap:
            if lm == 1 and ld <= 7:          # mùng 1 -> mùng 7 Tết
                return 'tet'
            if lm == 12 and ld >= 28:        # 28, 29, 30 Tết
                return 'tet'
            if lm == 8 and 14 <= ld <= 16:   # rằm tháng 8
                return 'trungthu'
    except Exception:
        pass                                  # lỗi lịch không được làm hỏng màn chào
    return ('spring' if d.month <= 3 else 'summer' if d.month <= 6
            else 'autumn' if d.month <= 9 else 'winter')

def _hour_key(h=None):
    h = now_vn().hour if h is None else h
    return ('dawn' if 5 <= h < 8 else 'day' if 8 <= h < 16
            else 'dusk' if 16 <= h < 19 else 'night')

# ── Tiến độ ca làm việc — lưu trên đĩa server để SỐNG SÓT qua việc tải lại
# trang (F5) trong ngày. LƯU Ý: file này KHÔNG bền vững qua các lần deploy lại
# app (Streamlit Cloud xóa filesystem mỗi lần deploy) — chỉ chống việc mất dữ
# liệu do reload trang trong 1 ngày làm việc, không thay thế backup lâu dài.
# Chỉ lưu tiến độ + số liệu TỔNG HỢP (không tên/hộ chiếu khách).
DATA_DIR = os.path.join(os.path.dirname(__file__), 'data')

def _progress_path(date_iso=None):
    os.makedirs(DATA_DIR, exist_ok=True)
    return os.path.join(DATA_DIR, f'progress_{date_iso or today_vn().isoformat()}.json')

def _default_progress():
    return {'date': today_vn().isoformat(), 'tasks': {}}

def _load_progress():
    p = _progress_path()
    if os.path.exists(p):
        try:
            with open(p, 'r', encoding='utf-8') as f:
                data = json.load(f)
            if data.get('date') == today_vn().isoformat():
                return data
        except Exception:
            pass
    return _default_progress()

def _yesterday_total():
    """Tổng khách HÔM QUA đọc từ file tiến độ ngày hôm trước — dùng để so sánh
    trên thẻ tổng quan. Không có file (hoặc hôm qua chưa chạy công cụ) thì trả
    None và thẻ sẽ không hiện dòng so sánh, KHÔNG suy đoán số."""
    try:
        p = _progress_path((today_vn() - datetime.timedelta(days=1)).isoformat())
        if os.path.exists(p):
            with open(p, 'r', encoding='utf-8') as f:
                data = json.load(f)
            # Cùng nguồn với thẻ tổng quan hôm nay: tổng khách ĐK14 (IH) của hôm qua
            return ((((data.get('tasks', {}) or {}).get('daily', {}) or {}).get('summary', {}) or {})
                    .get('dk14', {}) or {}).get('stay', {}).get('total')
    except Exception:
        pass
    return None

def _atomic_write_json(path, data):
    tmp = path + '.tmp'
    with open(tmp, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    os.replace(tmp, path)

def _progress_update(mutate_fn):
    """Đọc file tiến độ MỚI NHẤT từ đĩa (không phải bản trong session_state) rồi
    mới sửa và ghi lại — giảm rủi ro 2 tab/phiên trong ngày ghi đè mất dữ liệu
    của nhau. Đồng bộ luôn vào session_state để hiển thị ngay trong lượt chạy
    hiện tại."""
    state = _load_progress()
    mutate_fn(state)
    state['last_updated'] = now_vn().strftime('%H:%M:%S')
    try:
        _atomic_write_json(_progress_path(), state)
    except Exception:
        pass  # đĩa lỗi/không ghi được không được làm crash app — tính năng chỉ là tiện ích
    st.session_state.progress = state
    return state

# Load app icon (favicon) từ icon.b64
@st.cache_resource
def _load_app_icon():
    try:
        from PIL import Image
        p = os.path.join(os.path.dirname(__file__), 'icon.b64')
        with open(p, 'r') as f:
            raw = base64.b64decode(f.read())
        img = Image.open(io.BytesIO(raw))
        img.load()  # ép tải đầy đủ ảnh ngay tại đây — tránh lỗi lazy-load khi
                    # st.cache_resource dùng lại ảnh này ở ngữ cảnh/luồng khác
        return img
    except Exception:
        return "🌸"

st.set_page_config(page_title="Tân Hotel", page_icon=_load_app_icon(), layout="wide")

# ── Load embedded templates ──────────────────────────────────────────────
@st.cache_resource
def load_template(name):
    path = os.path.join(os.path.dirname(__file__), f'tmpl_{name}.b64')
    with open(path, 'r') as f:
        return base64.b64decode(f.read())

@st.cache_resource
def _dark_bg_data_uri():
    """Ảnh nền chế độ tối (mèo con ngủ) — nhúng thẳng base64 vào CSS, cùng
    kiểu với load_template() ở trên, không cần hosting/URL ngoài."""
    path = os.path.join(os.path.dirname(__file__), 'bg_dark.b64')
    with open(path, 'r') as f:
        return 'data:image/jpeg;base64,' + f.read().strip()

@st.cache_resource
def _light_bg_data_uri():
    """Ảnh nền chế độ sáng (mèo con chui trong túi giấy) — cùng cơ chế với
    _dark_bg_data_uri() ở trên."""
    path = os.path.join(os.path.dirname(__file__), 'bg_light.b64')
    with open(path, 'r') as f:
        return 'data:image/jpeg;base64,' + f.read().strip()

@st.cache_resource
def _season_bg_data_uri(key, theme):
    """Ảnh nền màn chào theo mùa/dịp lễ (bg_<key>.b64). Mùa nào CHƯA có ảnh
    riêng thì dùng lại ảnh nền sáng/tối sẵn có — không bao giờ để trống."""
    path = os.path.join(os.path.dirname(__file__), f'bg_{key}.b64')
    if os.path.exists(path):
        try:
            with open(path, 'r') as f:
                return 'data:image/jpeg;base64,' + f.read().strip()
        except Exception:
            pass
    return _dark_bg_data_uri() if theme == 'dark' else _light_bg_data_uri()

# ── Lookup tables ─────────────────────────────────────────────────────────
# Full nationality mapping (normalized keys → "CODE - Name") — 350 entries
import unicodedata as _ud, re as _re
def _norm_nat(s):
    s = str(s).lower().strip()
    s = _ud.normalize('NFD', s)
    s = ''.join(c for c in s if _ud.category(c) != 'Mn')
    return _re.sub(r'[^a-z0-9]', '', s)

NAT_NORM = {
    "achentina": "ARG - Argentina",
    "acmenia": "ARM - Armenia",
    "adecbaigian": "AZE - Azerbaijan",
    "africasouth": "ZAF - South Africa",
    "aicap": "EGY - Egypt",
    "ailoan": "TWN - Taiwan",
    "airolen": "IRL - Ireland",
    "aixolen": "ISL - Iceland",
    "albania": "ALB - Albania",
    "anbani": "ALB - Albania",
    "andorra": "AND - Andorra",
    "anggola": "AGO - Angola",
    "angola": "AGO - Angola",
    "anh": "GBR - United Kingdom of Great Britain and Northern Ireland",
    "anmach": "DNK - Denmark",
    "ano": "IND - India",
    "ao": "AUT - Austria",
    "aosip": "CYP - Cyprus",
    "arapthongnhat": "ARE - United Arab Emirates",
    "arapxaui": "SAU - Saudi Arabia",
    "argentina": "ARG - Argentina",
    "armenia": "ARM - Armenia",
    "australia": "AUS - Australia",
    "austria": "AUT - Austria",
    "azerbaijan": "AZE - Azerbaijan",
    "bacbaot": "BRB - Barbados",
    "bahama": "BHS - Bahamas",
    "bahamas": "BHS - Bahamas",
    "bahrain": "BHR - Bahrain",
    "balan": "POL - Poland",
    "bangladesh": "BGD - Bangladesh",
    "banglaet": "BGD - Bangladesh",
    "barain": "BHR - Bahrain",
    "barbados": "BRB - Barbados",
    "becmua": "BMU - Bermuda",
    "belarus": "BLR - Belarus",
    "belarut": "BLR - Belarus",
    "belgium": "BEL - Belgium",
    "belixe": "BLZ - Belize",
    "belize": "BLZ - Belize",
    "benanh": "BEN - Benin",
    "benin": "BEN - Benin",
    "bermuda": "BMU - Bermuda",
    "bhutan": "BTN - Bhutan",
    "bi": "BEL - Belgium",
    "boaonha": "PRT - Portugal",
    "bolivia": "BOL - Bolivia",
    "bosniaandherzegovina": "BIH - Bosnia and Herzegovina",
    "botswana": "BWA - Botswana",
    "botxoana": "BWA - Botswana",
    "boxniahecdegovina": "BIH - Bosnia and Herzegovina",
    "bradin": "BRA - Brazil",
    "brazil": "BRA - Brazil",
    "britishindiaoceanterritory": "IOT - British India Ocean Territory",
    "brunei": "BRN - Bruney",
    "bruneidarussalam": "BRN - Bruney",
    "bruney": "BRN - Bruney",
    "bulgaria": "BGR - Bulgaria",
    "bungari": "BGR - Bulgaria",
    "buockinaphaxo": "BFA - Burkina Faso",
    "burkinafaso": "BFA - Burkina Faso",
    "burundi": "BDI - Burundi",
    "buruni": "BDI - Burundi",
    "butan": "BTN - Bhutan",
    "cambodia": "KHM - Cambodia",
    "cameroon": "CMR - Cameroon",
    "camorun": "CMR - Cameroon",
    "campuchia": "KHM - Cambodia",
    "canada": "CAN - Canada",
    "capeverde": "CPV - Cape Verde",
    "capve": "CPV - Cape Verde",
    "chad": "TCD - Chad",
    "charapxyri": "SYR - Syrian Arab Republic",
    "chdcndlao": "LAO - Lao Peoples Democratic Republic",
    "chdcndtrieutien": "PRK - Korea Democratic Peoples Republic of",
    "chhanquoc": "KOR - Korea (South)",
    "chhoigiaoiran": "IRN - Iran Ilasmic Republic of",
    "chile": "CHL - Chile",
    "china": "CHN - China",
    "chinataiwan": "TWN - Taiwan",
    "chlienbanguc": "D - Germany",
    "chmaxeonia": "MKD - Macedonia",
    "chominicana": "DMA - Dominica",
    "colombia": "COL - Colombia",
    "como": "COM - Comoros",
    "comoros": "COM - Comoros",
    "conggo": "COG - Congo",
    "conghoanamphi": "ZAF - South Africa",
    "conghoasec": "CZE - Czech Republic",
    "congo": "COG - Congo",
    "congquocanora": "AND - Andorra",
    "congquoclichtenxten": "LIE - Liechtenstein",
    "congquocmonaco": "MCO - Monaco",
    "cooet": "KWT - Kuwait",
    "costarica": "CRI - Costa Rica",
    "cotedivoire": "CIV - Cote d' Ivoire",
    "cotivoa": "CIV - Cote d' Ivoire",
    "coxtarica": "CRI - Costa Rica",
    "croatia": "HRV - Croatia",
    "cuba": "CUB - Cuba",
    "cyprus": "CYP - Cyprus",
    "czechrepublic": "CZE - Czech Republic",
    "dailoan": "TWN - Taiwan",
    "dambia": "ZMB - Zambia",
    "denmark": "DNK - Denmark",
    "dimbabue": "ZWE - Zimbabwe",
    "djibouti": "DJI - Djibouti",
    "dominica": "DMA - Dominica",
    "dominicana": "DMA - Dominica",
    "ecuador": "ECU - Ecuador",
    "ecuao": "ECU - Ecuador",
    "egypt": "EGY - Egypt",
    "elsalvador": "SLV - El Salvado",
    "enxanvao": "SLV - El Salvado",
    "equatorialguinea": "GNQ - Equatorial Guinea",
    "eritoria": "ERI - Eritrea",
    "eritrea": "ERI - Eritrea",
    "estonia": "EST - Estonia",
    "ethiopia": "ETH - Ethiopia",
    "etiopia": "ETH - Ethiopia",
    "extonia": "EST - Estonia",
    "fiji": "FJI - Fiji",
    "finland": "FIN - Finland",
    "france": "FRA - France",
    "francemetropolitan": "FRA - France",
    "gabon": "GAB - Gabon",
    "gabong": "GAB - Gabon",
    "gambia": "GMB - Gambia",
    "gana": "GHA - Ghana",
    "georgia": "GEO - Georgia",
    "germany": "D - Germany",
    "ghana": "GHA - Ghana",
    "ghine": "GIN - Guinea",
    "ghinebitxao": "GNB - Guinea-Bissau",
    "ghinexichao": "GNQ - Equatorial Guinea",
    "giamahiriiaaraplibinhandan": "LBY - Libyan Arab Jamahiriya",
    "gibraltar": "GIB - Gibraltar",
    "gibranta": "GIB - Gibraltar",
    "goatemala": "GTM - Guatemala",
    "greece": "GRC - Greece",
    "greenland": "GRL - Greenland",
    "grenaa": "GRD - Grenada",
    "grenada": "GRD - Grenada",
    "grinlon": "GRL - Greenland",
    "grudia": "GEO - Georgia",
    "guatemala": "GTM - Guatemala",
    "guina": "GUY - Guyana",
    "guinea": "GIN - Guinea",
    "guineabissau": "GNB - Guinea-Bissau",
    "guyana": "GUY - Guyana",
    "haiti": "HTI - Haiti",
    "halan": "NLD - Netherland",
    "hanquoc": "KOR - Korea (South)",
    "honduras": "HND - Honduras",
    "hondurat": "HND - Honduras",
    "hongkong": "CHN - China",
    "hungari": "HUN - Hungary",
    "hungary": "HUN - Hungary",
    "hunggari": "HUN - Hungary",
    "hylap": "GRC - Greece",
    "iaphanthuoclienhiepanh": "GBD - United Kingdom British Territories Citizen",
    "ibouti": "DJI - Djibouti",
    "iceland": "ISL - Iceland",
    "india": "IND - India",
    "indonesia": "IDN - Indonesia",
    "inonexia": "IDN - Indonesia",
    "irac": "IRQ - Iraq",
    "iran": "IRN - Iran Ilasmic Republic of",
    "iraq": "IRQ - Iraq",
    "ireland": "IRL - Ireland",
    "israel": "ISR - Israel",
    "italia": "ITA - Italy",
    "italy": "ITA - Italy",
    "ixraen": "ISR - Israel",
    "jamaica": "JAM - Jamaica",
    "japan": "JPN - Japan",
    "jocan": "JOR - Jordan",
    "jordan": "JOR - Jordan",
    "kadacxtan": "KAZ - Kazakhstan",
    "kampuchea": "KHM - Cambodia",
    "kazakhstan": "KAZ - Kazakhstan",
    "kenia": "KEN - Kenya",
    "kenya": "KEN - Kenya",
    "kiecghidia": "KGZ - Kyrgyzstan",
    "kiribati": "KIR - Kiribati",
    "koreademocraticpeoplesrepublic": "PRK - Korea Democratic Peoples Republic of",
    "koreasouth": "KOR - Korea (South)",
    "kosovo": "RKS - Kosovo",
    "kuwait": "KWT - Kuwait",
    "kyrgyzstan": "KGZ - Kyrgyzstan",
    "lao": "LAO - Lao Peoples Democratic Republic",
    "laopdr": "LAO - Lao Peoples Democratic Republic",
    "laopeoplesdemocraticrepublic": "LAO - Lao Peoples Democratic Republic",
    "laos": "LAO - Lao Peoples Democratic Republic",
    "latvia": "LVA - Latvia",
    "lebanon": "LBN - Lebanon",
    "lesotho": "LSO - Lesotho",
    "lexotho": "LSO - Lesotho",
    "liban": "LBN - Lebanon",
    "liberia": "LBR - Liberia",
    "libya": "LBY - Libyan Arab Jamahiriya",
    "liechtenstein": "LIE - Liechtenstein",
    "lienbangnga": "RUS - Russia",
    "lithuania": "LTU - Lithuania",
    "luxembourg": "LUX - Luxembourg",
    "luychxembua": "LUX - Luxembourg",
    "maagaxca": "MDG - Madagascar",
    "macao": "CHN - China",
    "macau": "CHN - China",
    "macedonia": "MKD - Macedonia",
    "madagascar": "MDG - Madagascar",
    "malaixia": "MYS - Malaysia",
    "malauy": "MWI - Malawi",
    "malawi": "MWI - Malawi",
    "malaysia": "MYS - Malaysia",
    "maldives": "MDV - Maldives",
    "mali": "MLI - Mali",
    "malta": "MLT - Malta",
    "manivo": "MDV - Maldives",
    "manta": "MLT - Malta",
    "maroc": "MAR - Morocco",
    "marshallislands": "MHL - Marshall Islands",
    "mauritania": "MRT - Mauritania",
    "mauritius": "MUS - Mauritius",
    "mexico": "MEX - Mexico",
    "mianma": "MMR - Myanmar",
    "micronesia": "FSM - Micronesia",
    "modambich": "MOZ - Mozambique",
    "moldova": "MDA - Moldova",
    "monaco": "MCO - Monaco",
    "mongco": "MNG - Mongolia",
    "mongolia": "MNG - Mongolia",
    "monova": "MDA - Moldova",
    "montenegro": "MNE - Montenegro",
    "montserrat": "MSR - Montserrat",
    "monxerat": "MSR - Montserrat",
    "moratani": "MRT - Mauritania",
    "morixo": "MUS - Mauritius",
    "morocco": "MAR - Morocco",
    "mozambique": "MOZ - Mozambique",
    "my": "USA - United States of America",
    "myanmarburma": "MMR - Myanmar",
    "namibia": "NAM - Namibia",
    "namphi": "ZAF - South Africa",
    "nauru": "NRU - Nauru",
    "nauy": "NOR - Norway",
    "nepal": "NPL - Nepal",
    "nepan": "NPL - Nepal",
    "netherland": "NLD - Netherland",
    "netherlandantilles": "NLD - Netherland",
    "newzealand": "NZL - New Zealand",
    "nga": "RUS - Russia",
    "nhatban": "JPN - Japan",
    "nicaragoa": "NIC - Nicaragua",
    "nicaragua": "NIC - Nicaragua",
    "niger": "NER - Niger",
    "nigeria": "NGA - Nigeria",
    "nigie": "NER - Niger",
    "nigieria": "NGA - Nigeria",
    "niudilan": "NZL - New Zealand",
    "norway": "NOR - Norway",
    "oman": "OMN - Oman",
    "ominica": "DMA - Dominica",
    "ongtimo": "TLS - Timor Leste",
    "oxtraylia": "AUS - Australia",
    "pakistan": "PAK - Pakistan",
    "pakixtan": "PAK - Pakistan",
    "palau": "PLW - Palau",
    "palestine": "PSE - Palestine",
    "palextin": "PSE - Palestine",
    "panama": "PAN - Panama",
    "papuanewguinea": "PNG - Papua New Guinea",
    "papuaniughine": "PNG - Papua New Guinea",
    "paragoay": "PRY - Paraguay",
    "paraguay": "PRY - Paraguay",
    "peru": "PER - Peru",
    "phanlan": "FIN - Finland",
    "phap": "FRA - France",
    "philippin": "PHL - Philippines",
    "philippine": "PHL - Philippines",
    "philippines": "PHL - Philippines",
    "poland": "POL - Poland",
    "portugal": "PRT - Portugal",
    "qatar": "QAT - Qatar",
    "quanaoantithuochalan": "NLD - Netherland",
    "quanaomacsan": "MHL - Marshall Islands",
    "quanaonamgrudiavanamsanuych": "GEO - Georgia",
    "quanaoxaysen": "SYC - Seychelles",
    "quata": "QAT - Qatar",
    "romania": "ROU - Romania",
    "ruana": "RWA - Rwanda",
    "rumani": "ROU - Romania",
    "russia": "RUS - Russia",
    "russianfederation": "RUS - Russia",
    "rwanda": "RWA - Rwanda",
    "saintlucia": "LCA - Saint Lucia",
    "sanmarino": "SMR - San Marino",
    "sat": "TCD - Chad",
    "saudiarabia": "SAU - Saudi Arabia",
    "scotland": "SC- - Scotland",
    "senegal": "SEN - Senegal",
    "serbia": "SRB - Serbia",
    "seychelles": "SYC - Seychelles",
    "singapore": "SGP - Singapore",
    "slovakia": "SVK - Slovakia",
    "slovenia": "SVN - Slovenia",
    "somalia": "SOM - Somalia",
    "southafrica": "ZAF - South Africa",
    "southgeorgiaandthesouths": "GEO - Georgia",
    "spain": "ESP - Spain",
    "srilanka": "LKA - Sri Lanka",
    "sudan": "SDN - Sudan",
    "suriname": "SUR - Suriname",
    "swaziland": "SWZ - Swaziland",
    "sweden": "SWE - Sweden",
    "switzerland": "CHE - Switzerland",
    "syria": "SYR - Syrian Arab Republic",
    "tagikixtan": "TJK - Tajikistan",
    "taiwan": "TWN - Taiwan",
    "tajikistan": "TJK - Tajikistan",
    "taybannha": "ESP - Spain",
    "thailan": "THA - Thailand",
    "thailand": "THA - Thailand",
    "thonhiky": "TUR - Turkey",
    "thuyien": "SWE - Sweden",
    "thuysi": "CHE - Switzerland",
    "timorleste": "TLS - Timor Leste",
    "tochucdantocthongnhat": "UNO - United Nations Organization",
    "togo": "TGO - Togo",
    "tonga": "TON - Tonga",
    "trungquoc": "CHN - China",
    "trungquocailoan": "TWN - Taiwan",
    "tunidi": "TUN - Tunisia",
    "tunisia": "TUN - Tunisia",
    "tuocmenixtan": "TKM - Turkmenistan",
    "turkey": "TUR - Turkey",
    "turkmenistan": "TKM - Turkmenistan",
    "tuvalu": "TUV - Tuvalu",
    "uc": "D - Germany",
    "ucraina": "UKR - Ukraine",
    "udobekixtan": "UZB - Uzbekistan",
    "uganda": "UGA - Uganda",
    "ukraine": "UKR - Ukraine",
    "unitedarabemirates": "ARE - United Arab Emirates",
    "unitedkingdom": "GBR - United Kingdom of Great Britain and Northern Ireland",
    "unitednationsorganization": "UNO - United Nations Organization",
    "unitedstates": "USA - United States of America",
    "urugoay": "URY - Uruguay",
    "uruguay": "URY - Uruguay",
    "uzbekistan": "UZB - Uzbekistan",
    "vanuatu": "VUT - Vanuatu",
    "vaticancity": "VAT - Holy See (Vatican City State )",
    "vaticang": "VAT - Holy See (Vatican City State )",
    "veneduela": "VEN - Venezuela",
    "venezuela": "VEN - Venezuela",
    "vietnam": "VNM - Viet Nam",
    "vungatthuocanhoanoduong": "IOT - British India Ocean Territory",
    "vungthuophap": "FRA - France",
    "vuongquocnauy": "NOR - Norway",
    "westernsamoa": "WSM - Western Samoa",
    "xamoa": "WSM - Western Samoa",
    "xanhluxia": "LCA - Saint Lucia",
    "xanmarino": "SMR - San Marino",
    "xcolent": "SC- - Scotland",
    "xecbia": "SRB - Serbia",
    "xenegan": "SEN - Senegal",
    "xingapo": "SGP - Singapore",
    "xlovakia": "SVK - Slovakia",
    "xoadilen": "SWZ - Swaziland",
    "xomali": "SOM - Somalia",
    "xrilanca": "LKA - Sri Lanka",
    "xuang": "SDN - Sudan",
    "xurinam": "SUR - Suriname",
    "y": "ITA - Italy",
    "yemen": "YEM - Yemen",
    "zambia": "ZMB - Zambia",
    "zimbabwe": "ZWE - Zimbabwe"
}

def lookup_nat_kbtt(raw):
    """Khớp thông minh: chuẩn hóa dấu/khoảng trắng để tìm mã quốc tịch."""
    if not raw: return ''
    raw = str(raw).strip()
    key = _norm_nat(raw)
    # "Đức" và "Úc" cùng chuẩn hoá thành "uc" (chữ Đ không có dạng tách dấu nên bị bỏ) → nhìn chữ Đ gốc để phân biệt:
    # có Đ = Đức (Germany, theo bảng); không có Đ = Úc (Australia). Trước đây khách Úc bị ra "D - Germany".
    # Chữ "Ð" (Eth, U+00D0) nhìn y hệt "Đ" và chính PMS dùng nó trong tiêu đề cột ("NGÀY ÐI") → cũng phải tính là Đ.
    if key == 'uc' and not any(c in raw.lower() for c in 'đð'):
        return NAT_NORM['australia']
    if key in NAT_NORM:
        return NAT_NORM[key]
    # already in CODE - Name form?
    if _re.match(r'^[A-Z][A-Z-]{0,2} - ', raw):
        return raw
    return raw  # unknown -> keep original (sẽ hiện cảnh báo)

NAT_DK14 = {
    'AFG':'Afganistan  ( Ap-ga-ni-xtan )','ZAF':'Africa (South)  ( Nam Phi )',
    'ALB':'Albania  ( An-ba-ni )','DZA':'Algieria  ( An-giê-ri )',
    'ASM':'American Samoa  ( Đông Sa-moa )','AND':'Andorra  ( Công quốc An-đơ-ra )',
    'ATA':'Antarctica  ( Nam Cực )','AGO':'Angola  ( Ăng-gô-la )',
    'AIA':'Anguilla  ( Ăng-gui-la )','ARG':'Argentina  ( Ac-hen-ti-na )',
    'ARM':'Armenia  ( Ac-mê-ni-a )','ABW':'Aruba  ( A-ru-ba )',
    'AUS':'Australia  ( Ô-xtrây-li-a )','AUT':'Austria  ( áo )',
    'AZE':'Azerbaijan  ( A-déc-bai-gian )','BHS':'Bahamas  ( Ba-ha-ma )',
    'BHR':'Bahrain  ( Ba-ra-in )','BGD':'Bangladesh  ( Băng-la-đét )',
    'BRB':'Barbados  ( Bác-ba-đốt )','BLR':'Belarus  ( Bê-la-rút )',
    'BEL':'Belgium  ( Bỉ )','BLZ':'Belize  ( Bê-li-xê )',
    'BEN':'Benin  ( Bê-nanh )','BMU':'Bermuda  ( Béc-mu-đa )',
    'BTN':'Bhutan  ( Bu-tan )','BOL':'Bolivia  ( Bô-li-vi-a )',
    'BIH':'Bosnia and Herzegovina  ( Bô-xni-a Héc-dê-gô-vi-na )','BWA':'Botswana  ( Bốt-xoa-na )',
    'BRA':'Brazil  ( Bra-din )','BRN':'Brunei Darussalam  ( Đa-ru-xa-lem thuộc Brunei )',
    'BGR':'Bulgaria  ( Bun-ga-ri )','BFA':'Burkina Faso  ( Buốc-ki-na Pha-xô )',
    'BDI':'Burundi  ( Bu-run-đi )','CMR':'Cameroon  ( Ca-mơ-run )',
    'CAN':'Canada  ( Ca-na-da )','COL':'Colombia  ( Cô-lôm-bi-a )',
    'COM':'Comoros  ( Cô-mo )','COG':'Congo  ( Công-gô )',
    'COK':'Cook Islands  ( Quần đảo Cúc )','CRI':'Costa Rica  ( Cô-xta Ri-ca )',
    'HRV':'Croatia  ( Crô-a-ti-a )','CUB':'Cuba  ( Cu Ba )',
    'CYP':'Cyprus  ( Đảo Síp )','CZE':'Czech Republic  ( Cộng hoà Séc )',
    'TCD':'Chad  ( Sát )','CHL':'Chile  ( Chi-lê )',
    'CHN':'China  ( Trung Quốc )','TWN':'China (Taiwan)  ( Trung Quốc (Đài Loan) )',
    'DNK':'Denmark  ( Đan Mạch )','DJI':'Djibouti  ( Đi-bô-u-ti )',
    'DMA':'Dominica  ( Đô-mi-ni-ca )','ECU':'Ecuador  ( Ê-cu-a-đo )',
    'EGY':'Egypt  ( Ai Cập )','SLV':'El Salvador  ( En Xan-va-đo )',
    'GNQ':'Equatorial Guinea  ( Ghi-nê Xích đạo )','ERI':'Eritrea  ( Ê-ri-tơ-ri-a )',
    'EST':'Estonia  ( Ê-xtô-ni-a )','ETH':'Ethiopia  ( Ê-ti-ô-pi-a )',
    'FJI':'Fiji  ( Fi-ji )','FIN':'Finland  ( Phần Lan )',
    'FRA':'France  ( Pháp )','GAB':'Gabon  ( Ga-bông )',
    'GMB':'Gambia  ( Găm-bi-a )','GEO':'Georgia  ( Gru-di-a )',
    'DEU':'Germany  ( CH Liên bang Đức )','GHA':'Ghana  ( Ga-na )',
    'GRC':'Greece  ( Hy Lạp )','GRL':'Greenland  ( Grin-lơn )',
    'GTM':'Guatemala  ( Goa-tê-ma-la )','GIN':'Guinea  ( Ghi-nê )',
    'GNB':'Guinea-Bissau  ( Ghi-nê Bít-xao )','GUY':'Guyana  ( Gui-na )',
    'HTI':'Haiti  ( Ha-i-ti )','HND':'Honduras  ( Hon-du-rat )',
    'HKG':'HongKong  ( Hồng-Kông )','HUN':'Hungari  ( Hung-ga-ri )',
    'ISL':'Iceland  ( Ai-xơ-len )','IND':'India  ( Ân Độ )',
    'IDN':'Indonesia  ( In-đô-nê-xi-a )','IRN':'Iran  ( CH Hồi giáo I-ran )',
    'IRQ':'Iraq  ( I-rắc )','IRL':'Ireland  ( Ai-rơ-len )',
    'ISR':'Israel  ( I-xra-en )','ITA':'Italy  ( I-ta-li-a )',
    'JAM':'Jamaica  ( Ja-mai-ca )','JPN':'Japan  ( Nhật Bản )',
    'JOR':'Jordan  ( Joc-đan )','CAP':'Kampuchea  ( Căm-pu-chia )',
    'KAZ':'Kazakhstan  ( Ka-dắc-xtan )','KEN':'Kenya  ( Kê-ni-a )',
    'KOR':'Korea (South)  ( CH Hàn Quốc )','PRK':'Korea Democratic Peoples Republic  ( CHDCND Triều Tiên )',
    'KWT':'Kuwait  ( Cô-oét )','KGZ':'Kyrgyzstan  ( Kiếc-ghi-di-a )',
    'LAO':'Laos  ( CHDCND Lào )','LVA':'Latvia  ( Lát-vi-a )',
    'LBN':'Lebanon  ( Li-ban )','LSO':'Lesotho  ( Lê-xô-thô )',
    'LBR':'Liberia  ( Li-bê-ri-a )','LBY':'Libya  ( Gia-ma-hi-ri-i-a A-rập Li-bi Nhân dân )',
    'LIE':'Liechtenstein  ( Công quốc Lích-ten-xtên )','LTU':'Lithuania  ( Lit-hua-ni-a )',
    'LUX':'Luxembourg  ( Luých-xem-bua )','MAC':'Macau  ( Ma Cao )',
    'MDG':'Madagascar  ( Ma-đa-ga-xca )','MWI':'Malawi  ( Ma-la-uy )',
    'MYS':'Malaysia  ( Ma-lai-xi-a )','MDV':'Maldives  ( Man-đi-vơ )',
    'MLI':'Mali  ( Ma-li )','MLT':'Malta  ( Man-ta )',
    'MHL':'Marshall Islands  ( Quần đảo Mác-san )','MRT':'Mauritania  ( Mô-ra-ta-ni )',
    'MUS':'Mauritius  ( Mô-ri-xơ )','MEX':'Mexico  ( Mê-xi-cô )',
    'MDA':'Moldova  ( Môn-đô-va )','MCO':'Monaco  ( Công quốc Mô-na-cô )',
    'MNE':'Montenegro  ( Môn-tê-nê-grô )','MNG':'Mongolia  ( Mông Cổ )',
    'MAR':'Morocco  ( Ma-rốc )','MOZ':'Mozambique  ( Mô-dăm-bích )',
    'MMR':'Myanmar (Burma)  ( Mi-an-ma )','NAM':'Namibia  ( Na-mi-bi-a )',
    'NPL':'Nepal  ( Nê-pan )','NLD':'Netherland  ( Hà Lan )',
    'NZL':'New Zealand  ( Niu Di-lân )','NIC':'Nicaragua  ( Ni-ca-ra-goa )',
    'NER':'Niger  ( Ni-giê )','NGA':'Nigeria  ( Ni-giê-ri-a )',
    'NOR':'Norway  ( Vương quốc Na-uy )','OMN':'Oman  ( Ô-man )',
    'PAK':'Pakistan  ( Pa-ki-xtan )','PLW':'Palau  ( Pa-lau )',
    'PSE':'Palestine  ( Pa-le-xtin )','PAN':'Panama  ( Pa-na-ma )',
    'PNG':'Papua New Guinea  ( Pa-pua Niu Ghi-nê )','PRY':'Paraguay  ( Pa-ra-goay )',
    'PER':'Peru  ( Pê-ru )','POL':'Poland  ( Ba Lan )',
    'PRT':'Portugal  ( Bồ Đào Nha )','PRI':'Puerto Rico  ( Pu-éc-tô Ri-cô )',
    'PHL':'Philippine  ( Phi-líp-pin )','QAT':'Qatar  ( Qua-ta )',
    'ROU':'Romania  ( Ru-ma-ni )','RUS':'Russia  (Liên bang Nga)',
    'RWA':'Rwanda  ( Ru-an-đa )','LCA':'Saint Lucia  ( Xanh Lu-xi-a )',
    'SMR':'San Marino  ( Xan Ma-ri-nô )','SAU':'Saudi Arabia  ( A-rập Xau-đi )',
    'GBR':'United Kingdom  ( Liên hiệp Vương quốc Anh và Bắc Ailen )',
    # Một số hệ thống PMS ghi Vương quốc Anh là GBS thay vì GBR — nhận cả hai
    'GBS':'United Kingdom  ( Liên hiệp Vương quốc Anh và Bắc Ailen )',
    'SEN':'Senegal  ( Xe-ne-gan )',
    'SRB':'Serbia  ( Xéc-bi-a )','SYC':'Seychelles  ( Quần đảo Xây-sen )',
    'SGP':'Singapore  ( Xin-ga-po )','SVK':'Slovakia  ( Xlô-va-ki-a )',
    'SVN':'Slovenia  ( Slo-vê-ni-a )','SOM':'Somalia  ( Xô-ma-li )',
    'ESP':'Spain  ( Tây Ban Nha )','LKA':'Srilanka  ( Xri-Lan-ca )',
    'SDN':'Sudan  ( Xu-đăng )','SWE':'Sweden  ( Thuỵ Điển )',
    'CHE':'Switzerland  ( Thuỵ Sĩ )','TJK':'Tajikistan  ( Ta-gi-ki-xtan )',
    'TGO':'Togo  ( Tô-gô )','TON':'Tonga  ( Tôn-ga )',
    'TUN':'Tunisia  ( Tu-ni-di )','TUR':'Turkey  ( Thổ Nhĩ Kỳ )',
    'TKM':'Turkmenistan  ( Tuốc-mê-ni-xtan )','TUV':'Tuvalu  ( Tu-va-lu )',
    'THA':'Thailand  ( Thái Lan )','UGA':'Uganda  ( U-gan-da )',
    'UKR':'Ukraine  ( U-crai-na )','ARE':'United Arab Emirates  ( A-rập thống nhất )',
    'TZA':'United Republic of Tanzania  ( CH thống nhất Tan-da-ni-a )',
    'USA':'United States  ( Mỹ )','URY':'Uruguay  ( U-ru-goay )',
    'UZB':'Uzbekistan  ( U-dơ-bê-ki-xtan )','VUT':'Vanuatu  ( Va-nu-a-tu )',
    'VEN':'Venezuela  ( Vê-nê-du-ê-la )','VNM':'Vietnam  ( Việt Nam )',
    'YEM':'Yemen  ( Y-ê-men )','ZMB':'Zambia  ( Dăm-bi-a )',
    'ZWE':'Zimbabwe  ( Dim-ba-bu-ê )',
}
LOAI_GIAY = {
    'Căn cước công dân':'8 - Thẻ Căn Cước','Hộ chiếu':'4 - Hộ chiếu',
    'Chứng minh nhân dân':'2 - Thẻ CMND','Căn cước':'1 - Thẻ CCCD',
    'Giấy khai sinh':'5 - Giấy khai sinh',
}
TINH = {
    'DAK LAK':'605 - Đắk Lắk','DAK NONG':'607 - Đắk Nông','PHU YEN':'509 - Phú Yên',
    'HO CHI MINH':'701 - TP. Hồ Chí Minh','THP HO CHI MINH':'701 - TP. Hồ Chí Minh',
    'HCM':'701 - TP. Hồ Chí Minh','TP HCM':'701 - TP. Hồ Chí Minh',
    'GIA LAI':'603 - Gia Lai','QUANG NGAI':'505 - Quảng Ngãi','LAM DONG':'703 - Lâm Đồng',
    'LAM DONG.':'703 - Lâm Đồng','KHANH HOA':'511 - Khánh Hòa','BEN TRE':'817 - Bến Tre',
    'VINH LONG':'809 - Vĩnh Long','NINH THUAN':'513 - Ninh Thuận','DONG NAI':'713 - Đồng Nai',
    'TIEN GIANG':'807 - Tiền Giang','LONG AN':'801 - Long An','BINH DUONG':'707 - Bình Dương',
    'BINH THUAN':'705 - Bình Thuận','CAN THO':'815 - TP. Cần Thơ','DA NANG':'501 - TP. Đà Nẵng',
    'HA NOI':'101 - TP. Hà Nội','BA RIA VUNG TAU':'711 - Bà Rịa - Vũng Tàu',
    'DONG THAP':'803 - Đồng Tháp','AN GIANG':'805 - An Giang','KIEN GIANG':'819 - Kiên Giang',
    'HA TINH':'407 - Hà Tĩnh','BINH DINH':'507 - Bình Định','VIET NAM':'',
}

# ── Helpers ───────────────────────────────────────────────────────────────
def fmt(v):
    if v is None or str(v) in ('NaT','nan',''): return ''
    if hasattr(v,'strftime'): return v.strftime('%d/%m/%Y')
    return str(v).strip()[:10]

def make_code(prefix, ns):
    if not ns: return prefix
    p = ns.replace('-','/').split('/')
    return f"{prefix}{p[0].zfill(2)}{p[1].zfill(2)}{p[2][-2:]}" if len(p)==3 else prefix

def cp(src, dst):
    for a in ('font','fill','border','alignment'):
        v = getattr(src,a)
        if v: setattr(dst,a,copy(v))
    dst.number_format = src.number_format

def serial2date(s):
    if not s: return None
    try: return datetime.datetime(1899,12,30)+datetime.timedelta(days=int(s))
    except: return None

def wb_to_bytes(wb):
    buf = io.BytesIO(); wb.save(buf); return buf.getvalue()

# ── Tiện ích nghiệp vụ lễ tân (tỷ giá, kiểm tra dữ liệu, visa, báo cáo) ──
@st.cache_data(ttl=600, show_spinner=False)
def fetch_vcb_rates():
    """Lấy tỷ giá CHUYỂN KHOẢN USD/EUR → VND từ Vietcombank (cache 10 phút).
    Chỉ là tiện ích — lễ tân vẫn nhập tay được nếu mạng/VCB lỗi."""
    import urllib.request
    import xml.etree.ElementTree as ET
    url = 'https://portal.vietcombank.com.vn/Usercontrols/TVPortal.TyGia/pXML.aspx'
    req = urllib.request.Request(url, headers={'User-Agent': 'Mozilla/5.0'})
    with urllib.request.urlopen(req, timeout=10) as resp:
        root = ET.fromstring(resp.read())
    rates = {}
    for ex in root.iter('Exrate'):
        code = (ex.get('CurrencyCode') or '').upper()
        if code in ('USD', 'EUR'):
            try:
                rates[code] = float((ex.get('Transfer') or '').replace(',', ''))
            except ValueError:
                pass
    if 'USD' not in rates:
        raise ValueError('không đọc được tỷ giá USD trong dữ liệu VCB')
    return rates, now_vn().strftime('%H:%M %d/%m/%Y')

def _gv(row, *names):
    """Lấy giá trị đầu tiên khác rỗng theo danh sách tên cột (chịu biến thể tên cột)."""
    for n in names:
        if n in row.index:
            v = row[n]
            if pd.notna(v) and str(v).strip() != '':
                return v
    return None

def _fmt_room(v):
    """Số phòng/số điện thoại đọc từ Excel đôi khi ra dạng số thực (103.0)
    → trả về '103'. Dùng `v or ''` sẽ SAI với NaN (NaN truthy trong Python)
    → lọt chuỗi "nan" ra file; phải chặn None/NaN riêng trước."""
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ''
    s = str(v).strip()
    if s.endswith('.0') and s[:-2].isdigit():
        s = s[:-2]
    return s

def _txt(v):
    """Ô văn bản đọc qua pandas: ô trống là NaN (float) → str(nan) = 'nan' sẽ lọt
    thẳng vào file nộp (vd cột ĐỊA CHỈ CHI TIẾT của VNM). Trả '' cho None/NaN/NaT."""
    if v is None:
        return ''
    try:
        if pd.isna(v):
            return ''
    except (TypeError, ValueError):
        pass
    return str(v).strip()

def _to_date(v):
    """Đọc ngày linh hoạt (datetime / chuỗi dd/mm/yyyy) → datetime.date hoặc None."""
    if v is None:
        return None
    if hasattr(v, 'year') and not isinstance(v, str):
        try:
            return datetime.date(v.year, v.month, v.day)
        except Exception:
            return None
    t = pd.to_datetime(str(v).strip(), dayfirst=True, errors='coerce')
    return None if pd.isna(t) else t.date()

STAR_MSG_NAME = 'Tên có dấu * — app không tự sửa, sửa ở file gốc trước khi nộp'
STAR_MSG_ID = 'Số giấy tờ có dấu *: "{}" — app không tự sửa, sửa ở file gốc trước khi nộp'

def validate_guests(df):
    """Kiểm tra chất lượng dữ liệu khách TRƯỚC khi nộp hồ sơ KBTT/VNM/ĐK14.
    🔴 = lỗi dễ khiến công an trả hồ sơ · 🟡 = nên kiểm tra lại trước khi nộp."""
    issues = []
    for idx, row in df.iterrows():
        line = idx + 2  # số dòng trên Excel gốc (dòng 1 là header)
        ht = str(_gv(row, 'HỌ TÊN ', 'HỌ TÊN') or '').strip()
        sp = _fmt_room(_gv(row, 'SỐ PHÒNG'))
        intl = str(_gv(row, 'LOẠI KHÁCH') or '').strip() == 'Quốc tế'
        def add(sev, msg):
            issues.append({'Mức độ': sev, 'Dòng': line, 'Họ tên': ht or '(trống)',
                           'Phòng': sp, 'Vấn đề': msg})
        # Hồ sơ được tách theo giá trị ĐÚNG NGUYÊN VĂN của cột này → giá trị khác thì khách
        # không vào KBTT lẫn VNM; phải báo, không để rơi khách trong im lặng.
        if row.get('LOẠI KHÁCH') not in ('Quốc tế', 'Việt Nam'):
            add('🔴', f'LOẠI KHÁCH "{_txt(row.get("LOẠI KHÁCH"))}" không phải "Quốc tế"/"Việt Nam" '
                     '— khách KHÔNG có trong file KBTT lẫn VNM')
        if not ht:
            add('🔴', 'Thiếu họ tên')
        # Dấu * trong tên / số giấy tờ (đánh dấu nội bộ của PMS…) — CHỈ BÁO, không tự sửa: lễ tân sửa ở file gốc
        elif '*' in ht:
            add('🔴', STAR_MSG_NAME)
        sg = str(_gv(row, 'SỐ GIẤY TỜ') or '').strip()
        if not sg:
            add('🔴' if intl else '🟡',
                'Thiếu số giấy tờ' + (' (hộ chiếu bắt buộc cho KBTT)' if intl else ''))
        elif '*' in sg:
            add('🔴', STAR_MSG_ID.format(sg))
        elif intl and not _re.fullmatch(r'[A-Za-z0-9]{4,15}', sg.replace(' ', '')):
            add('🟡', f'Số hộ chiếu có ký tự lạ: "{sg}"')
        if _gv(row, 'NGÀY SINH') is None:
            add('🟡', 'Thiếu ngày sinh')
        if str(_gv(row, 'GIỚI TÍNH') or '').strip() not in ('Nam', 'Nữ'):
            add('🟡', 'Giới tính trống/không chuẩn (cần "Nam" hoặc "Nữ")')
        if not sp:
            add('🟡', 'Thiếu số phòng')
        nd = _to_date(_gv(row, 'NGÀY ĐẾN'))
        ni = _to_date(_gv(row, 'NGÀY ÐI', 'NGÀY ĐI'))
        if nd and ni and ni < nd:
            add('🔴', f'Ngày đi {ni.strftime("%d/%m/%Y")} TRƯỚC ngày đến {nd.strftime("%d/%m/%Y")}')
        if intl:
            qt = str(_gv(row, 'QUỐC TỊCH') or '').strip()
            if not qt:
                add('🔴', 'Thiếu quốc tịch')
            elif not _re.match(r'^[A-Z][A-Z-]{0,2} - ', str(lookup_nat_kbtt(qt))):   # mã 1–3 ký tự như danh mục KBTT: "D - Germany", "SC- - Scotland"
                add('🟡', f'Quốc tịch chưa có mã: "{qt}"')
    return pd.DataFrame(issues, columns=['Mức độ', 'Dòng', 'Họ tên', 'Phòng', 'Vấn đề'])

def star_hits(issues_df, dk14_issues):
    """Gom các dòng có dấu * trong tên / số giấy tờ từ file khách (bảng kiểm tra) và file IH (nhật ký ĐK14)
    thành 1 danh sách để báo riêng ở đầu kết quả. Chỉ đọc lại thông báo đã có — không sửa dữ liệu."""
    out = []
    def _where(msg):
        w = ['Tên'] if STAR_MSG_NAME in msg else []
        w += [f'Số giấy tờ "{m}"' for m in _re.findall(r'Số giấy tờ có dấu \*: "(.*?)"', msg)]
        return ' · '.join(w)
    if issues_df is not None and len(issues_df):
        for _, r in issues_df.iterrows():
            if 'dấu *' in str(r['Vấn đề']):
                out.append({'File': 'File khách (XLSX)', 'Dòng': r['Dòng'], 'Phòng': r['Phòng'] or '—',
                            'Họ tên': r['Họ tên'], 'Có dấu * ở': _where(str(r['Vấn đề']))})
    for kind, line, name, msg in (dk14_issues or []):
        if 'dấu *' in str(msg):
            out.append({'File': 'File IH (ĐK14)', 'Dòng': line, 'Phòng': '—', 'Họ tên': name, 'Có dấu * ở': _where(str(msg))})
    # file khách: tên và số giấy tờ là 2 thông báo riêng → gộp thành 1 dòng cho mỗi khách
    merged = {}
    for h in out:
        k = (h['File'], h['Dòng'])
        if k in merged:
            merged[k]['Có dấu * ở'] += ' · ' + h['Có dấu * ở']
        else:
            merged[k] = h
    return list(merged.values())

def check_visa_expiry(df_intl, visa_map=None):
    """Gom hạn tạm trú/visa từng khách quốc tế — CHỈ tin dữ liệu từ file Visa
    rời do lễ tân chủ động upload (khớp theo hộ chiếu trước, tên là dự phòng).
    KHÔNG tự đọc cột 'TẠM TRÚ'/'TẠM TRÚ ĐẾN NGÀY' có sẵn trong file dữ liệu
    khách (customer.xls) nữa — cột đó thường do PMS tự điền mặc định, không
    phải visa đã xác nhận thật, tin nhầm có thể điền sai lên hồ sơ khai báo
    công an. → list dict ngày dạng ISO, lưu được vào session để lọc lại theo
    số ngày cảnh báo mà không cần xử lý lại."""
    visa_map = visa_map or {}
    by_pp = visa_map.get('by_pp', {}) if isinstance(visa_map, dict) else {}
    by_name = visa_map.get('by_name', {}) if isinstance(visa_map, dict) else {}
    out = []
    for _, row in df_intl.iterrows():
        ht = str(_gv(row, 'HỌ TÊN ', 'HỌ TÊN') or '').strip()
        sg = str(_gv(row, 'SỐ GIẤY TỜ') or '').strip()
        vd_raw = None
        if by_pp or by_name:
            vd_raw = by_pp.get(_norm_pp(sg)) or by_name.get(_norm_name(ht))
        vd = _to_date(vd_raw)
        if vd is None:
            continue
        ni = _to_date(_gv(row, 'NGÀY ÐI', 'NGÀY ĐI'))
        out.append({'name': ht, 'room': _fmt_room(_gv(row, 'SỐ PHÒNG')),
                    'nat': str(_gv(row, 'QUỐC TỊCH') or '').strip(),
                    'visa': vd.isoformat(), 'dep': ni.isoformat() if ni else None})
    return out

def build_daily_report(date_str, daily, arr_stats):
    """Báo cáo ngày 1 trang (Excel) cho quản lý — tổng hợp mọi số liệu các công cụ
    đã chạy trong phiên; phần nào chưa chạy thì tự bỏ qua."""
    wb = Workbook(); ws = wb.active; ws.title = 'Bao cao ngay'
    thin = Side(style='thin'); bdr = Border(left=thin, right=thin, top=thin, bottom=thin)
    for col, w in zip('AB', [40, 22]):
        ws.column_dimensions[col].width = w
    bold = Font(name='Times New Roman', size=11, bold=True)
    norm = Font(name='Times New Roman', size=11)
    fill_h = PatternFill('solid', fgColor='DDEBF7')
    ws.merge_cells('A1:B1')
    t = ws.cell(1, 1); t.value = f"BÁO CÁO NGÀY {date_str} — TÂN HOTEL (FRONT OFFICE)"
    t.font = Font(name='Times New Roman', size=14, bold=True)
    t.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 28
    r = 3
    def section(title):
        nonlocal r
        ws.merge_cells(f'A{r}:B{r}')
        c = ws.cell(r, 1); c.value = title; c.font = bold; c.fill = fill_h; c.border = bdr
        ws.cell(r, 2).border = bdr
        r += 1
    def kv(label, value):
        nonlocal r
        a = ws.cell(r, 1); a.value = label; a.font = norm; a.border = bdr
        b = ws.cell(r, 2); b.value = value; b.font = bold; b.border = bdr
        b.alignment = Alignment(horizontal='center')
        r += 1
    if daily:
        section('1. KHÁCH LƯU TRÚ (file dữ liệu khách)')
        kv('Tổng khách', daily.get('total'))
        kv('Khách quốc tế', daily.get('intl'))
        kv('Khách Việt Nam', daily.get('vn'))
        if daily.get('rooms_cnt'):
            kv('Số phòng có khách', daily.get('rooms_cnt'))
        if daily.get('avg_nights'):
            kv('Số đêm lưu trú bình quân', daily.get('avg_nights'))
        kv('Trẻ em (GKS) + Giấy bảo lãnh (GBL)', f"{daily.get('gks', 0)} + {daily.get('gbl', 0)}")
        r += 1
        if daily.get('nat_top'):
            section('2. TOP QUỐC TỊCH')
            for nat, cnt in daily['nat_top']:
                kv(nat, cnt)
            r += 1
    if arr_stats:
        section('3. BOOKING ĐẾN & THANH TOÁN (file ARR)')
        kv('Số booking arrival', arr_stats.get('bookings'))
        kv('Số phòng arrival', arr_stats.get('rooms'))
        if arr_stats.get('ota') is not None:
            kv('Booking qua OTA', arr_stats.get('ota'))
        kv('Cần cà thẻ (CÀ THẺ)', arr_stats.get('ca_the'))
        kv('Cần thu tiền (THU TIỀN)', arr_stats.get('thu_tien'))
        kv('Xem lại BU', arr_stats.get('xem_lai_bu'))
        kv('FOC Late C/O', arr_stats.get('foc_lco'))
        r += 1
    r += 1
    f = ws.cell(r, 1)
    f.value = f"Xuất lúc {now_vn().strftime('%H:%M %d/%m/%Y')} — Hotel Tool Pro"
    f.font = Font(name='Times New Roman', size=9, italic=True, color='FF888888')
    return wb

# ── Cặp phòng connecting — tự động chia đều ĐƠN GIÁ khi 1 phòng bị bỏ trống ──
# Danh sách cố định theo sơ đồ tầng khách sạn (nguồn: C_p_CNT.xlsx — 13 tầng
# 5→17, mỗi tầng 6 cặp = 78 cặp; toà nhà không có tầng 13). Đây là kết cấu vật
# lý của toà nhà, gần như không đổi — để hằng số thay vì nạp file mỗi lần, dễ
# đối chiếu/sửa khi khách sạn cải tạo.
# CHỈ áp dụng cho các cặp có TRONG danh sách này — cặp phòng nào phát sinh
# ngoài danh sách (VD: tầng chưa được liệt kê) thì GIỮ NGUYÊN giá, không đoán.
# Mỗi dòng dưới đây = 1 dòng trong file nguồn; 2 dòng liên tiếp là 1 cặp
# connecting (đúng theo các ô đã gộp A5:A6, A7:A8… trong file).
#            F5   F6   F7   F8   F9   F10   F11   F12   F12A     F14   F15   F16   F17
_CNT_FLOOR_ROWS = [
    (538, 638, 738, 838, 934, 1034, 1134, 1230, '12A30', 1428, 1528, 1628, 1728),
    (540, 640, 740, 840, 936, 1036, 1136, 1232, '12A32', 1430, 1530, 1630, 1730),
    (542, 642, 742, 842, 938, 1038, 1138, 1234, '12A34', 1432, 1532, 1632, 1732),
    (544, 644, 744, 844, 940, 1040, 1140, 1236, '12A36', 1434, 1534, 1634, 1734),
    (546, 646, 746, 846, 942, 1042, 1142, 1238, '12A38', 1436, 1536, 1636, 1736),
    (548, 648, 748, 848, 944, 1044, 1144, 1240, '12A40', 1438, 1538, 1638, 1738),
    (541, 641, 741, 841, 937, 1037, 1137, 1233, '12A33', 1433, 1529, 1629, 1729),
    (543, 643, 743, 843, 939, 1039, 1139, 1235, '12A35', 1435, 1531, 1631, 1731),
    (545, 645, 745, 845, 941, 1041, 1141, 1237, '12A37', 1437, 1533, 1633, 1733),
    (547, 647, 747, 847, 943, 1043, 1143, 1239, '12A39', 1439, 1535, 1635, 1735),
    (549, 649, 749, 849, 945, 1045, 1145, 1241, '12A41', 1440, 1537, 1637, 1737),
    (550, 650, 750, 850, 946, 1046, 1146, 1242, '12A42', 1441, 1539, 1639, 1739),
]
# So khớp bằng chữ HOA: PMS xuất số phòng chữ thường ("12a30") còn sơ đồ tầng
# ghi hoa ("12A30") — không chuẩn hoá thì cặp tầng 12A không bao giờ khớp.
CONNECTING_ROOM_PAIRS = []
for _fi in range(len(_CNT_FLOOR_ROWS[0])):  # duyệt hết số cột tầng, không cắt bớt
    for _pi in range(0, len(_CNT_FLOOR_ROWS), 2):  # 2 dòng liên tiếp = 1 cặp
        CONNECTING_ROOM_PAIRS.append(
            (_fmt_room(_CNT_FLOOR_ROWS[_pi][_fi]).upper(),
             _fmt_room(_CNT_FLOOR_ROWS[_pi + 1][_fi]).upper()))

def split_connecting_room_prices(xlsx_bytes):
    """Tự động chia đều ĐƠN GIÁ cho cặp phòng connecting khi CHUNG MÃ CHECKIN
    (cùng 1 lượt đặt) mà chỉ 1 phòng được ghi giá, phòng kia bằng 0 — PMS
    thường gộp giá cả 2 phòng connecting vào 1 phòng khi đặt chung.

    Quy tắc CHỈ áp dụng khi cả 2 điều kiện đúng:
    1. Cặp (roomA, roomB) có TRONG CONNECTING_ROOM_PAIRS (không đoán ngoài
       danh sách — cặp phát sinh ngoài ý muốn thì GIỮ NGUYÊN giá).
    2. Cả 2 phòng CHUNG 1 MÃ CHECKIN, và đúng 1 phòng có tổng giá > 0, phòng
       còn lại tổng giá = 0.

    Tổng lẻ (không chia hết 2) thì phòng SỐ NHỎ HƠN nhận phần làm tròn XUỐNG,
    phòng SỐ LỚN HƠN nhận phần làm tròn LÊN — cộng lại đúng bằng tổng ban đầu
    (đối chiếu đúng theo file QLLT mẫu đã tách tay: VD 8.313.043 → 4.156.521 +
    4.156.522). Trả về (bytes file đã sửa, danh sách bản ghi đã chia để hiển
    thị minh bạch cho người dùng kiểm tra lại)."""
    wb = load_workbook(io.BytesIO(xlsx_bytes))
    ws = wb.active
    headers = [c.value for c in ws[1]]
    headers_norm = [_norm_nat(h) if h else None for h in headers]

    def _col(name):
        target = _norm_nat(name)
        return next((i + 1 for i, hn in enumerate(headers_norm) if hn == target), None)

    ci_checkin, ci_room, ci_gia = _col('MÃ CHECKIN'), _col('SỐ PHÒNG'), _col('ĐƠN GIÁ')
    if not (ci_checkin and ci_room and ci_gia):
        return xlsx_bytes, []  # thiếu cột cần thiết — không đụng vào file

    # Gom danh sách dòng theo (mã checkin, số phòng) để tính tổng giá mỗi phòng
    # và biết CHÍNH XÁC dòng nào đang giữ giá trị > 0 cần sửa.
    groups = {}  # (checkin, room) -> list các dòng (row index)
    for r in range(2, ws.max_row + 1):
        checkin = ws.cell(r, ci_checkin).value
        room = _fmt_room(ws.cell(r, ci_room).value).upper()
        if checkin is None or str(checkin).strip() == '' or not room:
            continue
        checkin = str(checkin).strip()
        groups.setdefault((checkin, room), []).append(r)

    rooms_by_checkin = {}
    for (checkin, room) in groups:
        rooms_by_checkin.setdefault(checkin, set()).add(room)

    report = []
    for checkin, rooms in rooms_by_checkin.items():
        for room_a, room_b in CONNECTING_ROOM_PAIRS:
            if room_a not in rooms or room_b not in rooms:
                continue
            rows_a = groups[(checkin, room_a)]
            rows_b = groups[(checkin, room_b)]

            def _total(rows):
                s = 0
                for r in rows:
                    v = ws.cell(r, ci_gia).value
                    if isinstance(v, (int, float)) and not pd.isna(v):
                        s += v
                return s

            total_a, total_b = _total(rows_a), _total(rows_b)
            if not ((total_a > 0) != (total_b > 0)):
                continue  # cả 2 đều có giá, hoặc cả 2 đều 0 — không đụng vào
            # Giá của phòng nằm rải trên NHIỀU dòng khách → không có dòng nào giữ đủ tổng để
            # sửa; nếu vẫn điền phần chia cho phòng kia thì tổng tiền bị đội lên → giữ nguyên.
            if not any(ws.cell(r, ci_gia).value == (total_a or total_b)
                       for r in (rows_a if total_a > 0 else rows_b)):
                continue
            nonzero_room, nonzero_rows, nonzero_total = (
                (room_a, rows_a, total_a) if total_a > 0 else (room_b, rows_b, total_b))
            zero_room, zero_rows = (room_b, rows_b) if nonzero_room == room_a else (room_a, rows_a)

            lower, higher = sorted([room_a, room_b])
            half_floor = int(nonzero_total) // 2
            half_ceil = int(nonzero_total) - half_floor
            new_val = {lower: half_floor, higher: half_ceil}

            # Dòng đang giữ giá trị > 0 → sửa thành phần chia của chính phòng đó.
            # Dòng ĐẦU TIÊN của phòng đang 0 → điền phần chia còn lại. Các dòng
            # khác (khách đi cùng phòng) giữ nguyên 0 — không đụng.
            for r in nonzero_rows:
                v = ws.cell(r, ci_gia).value
                if isinstance(v, (int, float)) and v == nonzero_total:
                    ws.cell(r, ci_gia).value = new_val[nonzero_room]
                    break
            ws.cell(zero_rows[0], ci_gia).value = new_val[zero_room]

            report.append({'checkin': checkin, 'room_a': room_a, 'room_b': room_b,
                           'total': int(nonzero_total),
                           'split_a': new_val[room_a], 'split_b': new_val[room_b]})

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue(), report

# ── Processing ────────────────────────────────────────────────────────────
def process_xlsx(xlsx_bytes, rate):
    """Điền dữ liệu file đầu vào lên FILE MẪU customer (QLLT) — giữ nguyên 100%
    template: sheet 'customer' + sheet 'Danh-muc', định dạng header, style ô dữ liệu.
    Map cột theo tên (không phân biệt hoa thường / dấu / khoảng trắng), quy đổi
    ĐƠN GIÁ (USD → VND, tô vàng ô đã đổi), đánh lại STT."""
    src_wb = load_workbook(io.BytesIO(xlsx_bytes))
    src_ws = src_wb.active

    # Map header nguồn (chuẩn hóa) → chỉ số cột nguồn
    src_map = {}
    for c in src_ws[1]:
        if c.value is not None and str(c.value).strip():
            src_map.setdefault(_norm_nat(c.value), c.column)

    # Nạp template QLLT (customer + Danh-muc), dòng 2 là mẫu định dạng ô dữ liệu
    wb = load_workbook(io.BytesIO(load_template('customer')))
    ws = wb['customer']
    n_cols = ws.max_column
    ref = [ws.cell(2, ci) for ci in range(1, n_cols + 1)]
    ref_styles = [(copy(c.font), copy(c.fill), copy(c.border), copy(c.alignment), c.number_format) for c in ref]

    # Với mỗi cột template, tìm cột nguồn tương ứng theo tên
    headers = [ws.cell(1, ci).value for ci in range(1, n_cols + 1)]
    headers_norm = [_norm_nat(h) if h else None for h in headers]
    col_src = [src_map.get(hn) if hn else None for hn in headers_norm]
    # Khớp tên tuyệt đối thất bại với 1 số cột nếu file nguồn đặt tên rút gọn
    # hơn mẫu QLLT (vd nguồn "CỬA KHẨU" ↔ mẫu "CỬA KHẨU NHẬP CẢNH", nguồn
    # "TẠM TRÚ" ↔ mẫu "TẠM TRÚ ĐẾN NGÀY") → mất trắng dữ liệu cột đó dù có
    # trong file nguồn. Với cột còn thiếu, thử khớp NỚI LỎNG: 1 trong 2 tên là
    # phần đầu của tên còn lại (đủ dài để tránh khớp nhầm với tên ngắn/mơ hồ),
    # mỗi cột nguồn chỉ được dùng khớp 1 lần để tránh nhầm giữa 2 cột đích.
    _used_src_cols = {c for c in col_src if c}
    for i, hn in enumerate(headers_norm):
        if col_src[i] or not hn:
            continue
        for src_key, src_col in src_map.items():
            if src_col in _used_src_cols:
                continue
            if len(src_key) >= 4 and (hn.startswith(src_key) or src_key.startswith(hn)):
                col_src[i] = src_col
                _used_src_cols.add(src_col)
                break
    don_gia_idx = next((i + 1 for i, h in enumerate(headers) if h and _norm_nat(h) == _norm_nat('ĐƠN GIÁ')), None)

    ws.delete_rows(2)  # bỏ dòng mẫu

    conv = 0
    er = 1
    for row in src_ws.iter_rows(min_row=2, max_row=src_ws.max_row):
        if all(c.value is None or str(c.value).strip() == '' for c in row):
            continue
        er += 1
        for ci in range(1, n_cols + 1):
            cell = ws.cell(er, ci)
            f, fl, b, a, nf = ref_styles[ci - 1]
            cell.font = copy(f); cell.fill = copy(fl); cell.border = copy(b)
            cell.alignment = copy(a); cell.number_format = nf
            sc = col_src[ci - 1]
            if sc is not None and row[sc - 1].value is not None:
                cell.value = row[sc - 1].value
        ws.cell(er, 1).value = er - 1  # STT đánh lại
        if don_gia_idx:
            dg = ws.cell(er, don_gia_idx)
            if dg.value and isinstance(dg.value, (int, float)) and 0 < dg.value < 1000:
                dg.value = round(dg.value * rate)
                conv += 1
    return wb, conv

def split_wb(wb, loai):
    wb2 = load_workbook(io.BytesIO(wb_to_bytes(wb)))
    ws2 = wb2.active
    lc = next(c.column for c in ws2[1] if c.value=='LOẠI KHÁCH')
    dels = [row[0].row for row in ws2.iter_rows(min_row=2,max_row=ws2.max_row)
            if row[lc-1].value != loai]
    for r in reversed(dels): ws2.delete_rows(r)
    for i, row in enumerate(ws2.iter_rows(min_row=2,max_row=ws2.max_row),1): row[0].value=i
    return wb2

def _norm_name(s):
    """Chuẩn hóa tên để khớp giữa 2 file: bỏ dấu, hoa thường, gộp khoảng trắng."""
    s = str(s).lower().strip()
    s = _ud.normalize('NFD', s)
    s = ''.join(c for c in s if _ud.category(c) != 'Mn')
    return _re.sub(r'\s+', ' ', _re.sub(r'[^a-z0-9 ]', '', s)).strip()

def parse_visa_file(visa_bytes):
    """Đọc file thô visa/quản lý người nước ngoài → dict {"by_pp": {...}, "by_name": {...}}.
    Hỗ trợ 2 định dạng cột:
    1) File "Trang quản lý người nước ngoài" thật: 'HỌ TÊN' (tên đầy đủ 1 cột),
       'SỐ HỘ CHIẾU', và 'THỜI HẠN ĐƯỢC PHÉP TẠM TRÚ TẠI VIỆT NAM'.
    2) File cũ dạng Last Name / First Name / Visa date.
    Khớp theo SỐ HỘ CHIẾU trước (chính xác nhất, không sợ trùng tên/sai thứ tự),
    tên đã chuẩn hóa dùng làm dự phòng khi không có/không khớp số hộ chiếu.
    Tự động BỎ QUA khách Việt Nam (nếu file có cột quốc tịch) — công dân VN
    không có "thời hạn tạm trú tại Việt Nam" nên không cần đưa vào visa_map."""
    df = pd.read_excel(io.BytesIO(visa_bytes))
    def _find(*names):
        for n in names:
            for c in df.columns:
                if _norm_nat(c) == _norm_nat(n):
                    return c
        return None
    c_full  = _find('HỌ TÊN', 'HO TEN', 'Họ và tên', 'Full Name', 'FullName')
    c_last  = _find('Last Name', 'LastName', 'Họ')
    c_first = _find('First Name', 'FirstName', 'Tên')
    c_pp    = _find('SỐ HỘ CHIẾU', 'So Ho Chieu', 'Passport', 'Passport Number', 'PassportNo')
    c_nat   = _find('QUỐC TỊCH', 'MÃ QUỐC TỊCH', 'Nationality', 'LOẠI KHÁCH')
    c_date  = _find('Visa date', 'Visadate', 'Thời hạn tạm trú',
                     'THỜI HẠN ĐƯỢC PHÉP TẠM TRÚ TẠI VIỆT NAM',
                     'Thoi han duoc phep tam tru tai Viet Nam', 'Tam tru den')
    if c_date is None:
        raise ValueError("File visa không có cột ngày visa/thời hạn tạm trú. Vui lòng kiểm tra lại file.")

    def _is_vn(val):
        """Nhận diện khách Việt Nam qua cột quốc tịch/loại khách (nếu có)."""
        s = _norm_nat(val)
        return s in ('vnm', 'viet nam', 'vietnam') or s.startswith('vnm') or s == 'viet nam'

    by_pp = {}
    by_name = {}
    n_skipped_vn = 0
    for _, r in df.iterrows():
        # Bỏ qua khách Việt Nam nếu nhận diện được qua cột quốc tịch/loại khách
        if c_nat and pd.notna(r[c_nat]) and _is_vn(r[c_nat]):
            n_skipped_vn += 1
            continue
        d = r[c_date]
        if pd.isna(d):
            continue
        # Cột ngày đọc THẲNG (month=tháng thật, day=ngày thật) — KHÔNG đảo như
        # cột Departure. Đã kiểm chứng: có ngày 25/26/31 nên day chính là ngày thật.
        if hasattr(d, 'year') and not isinstance(d, str):
            dstr = f"{d.day:02d}/{d.month:02d}/{d.year}"
        else:
            s = str(d).strip()
            p = s.split('/')
            if len(p) == 3:
                dd, mm, yy = p
                if len(yy) == 2: yy = '20' + yy
                try:
                    dstr = f"{int(dd):02d}/{int(mm):02d}/{yy}"
                except Exception:
                    continue
            else:
                try:
                    t = pd.to_datetime(s, dayfirst=True)
                    dstr = f"{t.day:02d}/{t.month:02d}/{t.year}"
                except Exception:
                    continue

        # Khớp theo số hộ chiếu — ưu tiên, chính xác nhất
        if c_pp and pd.notna(r[c_pp]):
            pp_key = _norm_pp(r[c_pp])
            if pp_key:
                by_pp.setdefault(pp_key, dstr)

        # Khớp theo tên — dự phòng khi không có/không khớp số hộ chiếu
        if c_full and pd.notna(r[c_full]):
            key = _norm_name(str(r[c_full]))
            if key:
                by_name.setdefault(key, dstr)
        else:
            ln = str(r[c_last]).strip() if c_last and pd.notna(r[c_last]) else ''
            fn = str(r[c_first]).strip() if c_first and pd.notna(r[c_first]) else ''
            # Lưu cả 2 thứ tự để khớp linh hoạt dù file NNN đảo Họ/Tên
            for combo in ((ln + ' ' + fn), (fn + ' ' + ln)):
                key = _norm_name(combo)
                if key:
                    by_name.setdefault(key, dstr)
    return {"by_pp": by_pp, "by_name": by_name, "skipped_vn": n_skipped_vn}

def build_kbtt(df_intl, visa_map=None):
    """Điền mẫu KBTT. Dòng 3 là dòng "[TEST] SAMPLE" BẮT BUỘC giữ nguyên (không
    bị ghi đè) — dữ liệu khách thật được điền bắt đầu từ dòng 4 trở xuống.
    Cột L 'THỜI HẠN ĐƯỢC PHÉP TẠM TRÚ TẠI VIỆT NAM' CHỈ điền khi có visa_map
    từ file Visa rời do lễ tân chủ động upload (khớp theo SỐ HỘ CHIẾU trước,
    tên là dự phòng). KHÔNG tự đọc cột 'TẠM TRÚ'/'TẠM TRÚ ĐẾN NGÀY' có sẵn
    trong file dữ liệu khách nữa — cột đó thường do PMS tự điền mặc định
    (vd trùng ngày đi), không phải visa đã xác nhận thật; tin nhầm có thể
    khai sai thời hạn tạm trú lên hồ sơ chính thức nộp công an.
    Trả về (wb, danh_sách_tên_không_khớp, nguồn_visa, invalid_ids)."""
    visa_map = visa_map or {}
    # Tương thích ngược: nếu visa_map là dict phẳng {tên: ngày} kiểu cũ, coi như by_name
    if isinstance(visa_map, dict) and ("by_pp" in visa_map or "by_name" in visa_map):
        by_pp = visa_map.get("by_pp", {})
        by_name = visa_map.get("by_name", {})
    else:
        by_pp = {}
        by_name = visa_map
    unmatched = []
    invalid_ids = []  # khách có SỐ GIẤY TỜ chỉ là mã tạm nội bộ (GKS/GBL...), đã bị để trống
    wb = load_workbook(io.BytesIO(load_template('kbtt')))
    ws = wb['KBTT']
    # Cấu trúc mẫu: dòng 1 = ô merge A1:L1 (tiêu đề + chú ý đỏ), dòng 2 = header,
    # dòng 3 = "[TEST] SAMPLE" BẮT BUỘC giữ nguyên, dữ liệu khách thật từ dòng 4.
    ref = [ws.cell(3,c) for c in range(1,13)]   # dùng style dòng 3 làm mẫu định dạng cho các dòng khách
    n = len(df_intl)
    # Xóa dòng dữ liệu thừa (nếu có), luôn giữ tối thiểu tới dòng 3 (dòng TEST)
    last_data_row = 3 + n
    if ws.max_row > last_data_row:
        ws.delete_rows(last_data_row + 1, ws.max_row - last_data_row)
    for i,(_,row) in enumerate(df_intl.iterrows(),1):
        er=i+3   # dữ liệu khách thật bắt đầu dòng 4 (dòng 3 là TEST, giữ nguyên)
        ht=_txt(row.get('HỌ TÊN ',row.get('HỌ TÊN','')))
        ns=fmt(row['NGÀY SINH']); nd=fmt(row['NGÀY ĐẾN']); ni=fmt(row.get('NGÀY ÐI',row.get('NGÀY ĐI','')))
        ni=_fix_departure_swap(ni, nd)
        gt='M - Nam' if str(row.get('GIỚI TÍNH','')).strip()=='Nam' else 'F - Nữ'
        qt=lookup_nat_kbtt(_txt(row.get('QUỐC TỊCH','')))
        sh=_txt(row.get('SỐ GIẤY TỜ','')); sp=_txt(row.get('SỐ PHÒNG',''))
        # SỐ GIẤY TỜ chỉ là mã tạm nội bộ (GKS/GBL/GKA/GBS = trẻ em dùng giấy
        # khai sinh/giấy bảo lãnh, chưa có hộ chiếu thật) — KHÔNG được nộp lên
        # hồ sơ KBTT như số hộ chiếu thật, để trống + cảnh báo thay vì điền sai.
        if sh.upper() in ('GKS','GBL','GKA','GBS'):
            invalid_ids.append(ht); sh=''
        # Cột L (12) — THỜI HẠN ĐƯỢC PHÉP TẠM TRÚ TẠI VIỆT NAM — CHỈ điền từ
        # file Visa rời (upload thủ công), khớp theo SỐ HỘ CHIẾU trước, tên là dự phòng
        vd = ''
        if by_pp or by_name:
            vd = by_pp.get(_norm_pp(sh), '') or by_name.get(_norm_name(ht), '')
            if not vd:
                unmatched.append(ht)
        vals=[i,ht,ns,'D - Ngày',gt,qt,sh,sp,nd,ni,ni,vd]
        for ci,val in enumerate(vals,1):
            cell=ws.cell(er,ci); cell.value=val if isinstance(val,int) else str(val)
            cp(ref[ci-1],cell)
    # Bảo toàn ô merge tiêu đề + chiều cao dòng 1 (phòng khi delete_rows làm xê dịch)
    if 'A1:L1' not in [str(m) for m in ws.merged_cells.ranges]:
        try: ws.merge_cells('A1:L1')
        except Exception: pass
    ws.row_dimensions[1].height = 41.1
    # Khôi phục rich text ô A1: tiêu đề (đen) + dòng chú ý (ĐỎ) — openpyxl làm mất khi save
    try:
        from openpyxl.cell.rich_text import CellRichText, TextBlock
        from openpyxl.cell.text import InlineFont
        from openpyxl.styles.colors import Color
        from openpyxl.styles import Alignment
        a1 = ws.cell(1,1)
        a1.value = CellRichText(
            TextBlock(InlineFont(rFont='Times New Roman', sz=16, b=True),
                      'DANH SÁCH HỒ SƠ KBTT\r\n'),
            TextBlock(InlineFont(rFont='Times New Roman', sz=16, b=True, color=Color(rgb='FFFF0000')),
                      '(*Lưu ý: Người khai báo chịu trách nhiệm trước pháp luật về các nội dung thông tin cung cấp)')
        )
        a1.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    except Exception:
        pass
    # Cập nhật vùng Table1 cho khớp số dòng thực (header + dòng TEST + dữ liệu khách)
    if 'Table1' in ws.tables:
        ws.tables['Table1'].ref = f"A2:L{3 + n}"
    return wb, unmatched, ('file' if (by_pp or by_name) else None), invalid_ids

def build_vnm(df_vn):
    wb = load_workbook(io.BytesIO(load_template('vnm')))
    wsn = next((s for s in wb.sheetnames if 'KHACH' in s or 'DS' in s), wb.sheetnames[0])
    ws = wb[wsn]
    ref = [ws.cell(5,c) for c in range(1,ws.max_column+1)]
    for r in range(ws.max_row,4,-1): ws.delete_rows(r)
    gks_cnt=0; gbl_cnt=0
    ward_unmatched=[]  # (tên khách, phường/xã gốc) không tự tra được mã — giữ raw, cần lễ tân kiểm tra
    _CUTRU_MAP={'thuongtru':'1 - Thường trú','tamtru':'2 - Tạm trú'}
    for i,(_,row) in enumerate(df_vn.iterrows(),1):
        er=i+4
        ht=_txt(row.get('HỌ TÊN ',row.get('HỌ TÊN','')))
        ns=fmt(row['NGÀY SINH']); nd=fmt(row['NGÀY ĐẾN']); ni=fmt(row.get('NGÀY ÐI',row.get('NGÀY ĐI','')))
        ni=_fix_departure_swap(ni, nd)
        gt='F - Nữ' if str(row.get('GIỚI TÍNH','')).strip()=='Nữ' else 'M - Nam'
        sg_raw=_txt(row.get('SỐ GIẤY TỜ',''))   # _txt: ô trống = NaN → '' (str(nan) = "nan" bị coi là số hộ chiếu)
        lg_raw=_txt(row.get('LOẠI GIẤY TỜ',''))
        is_gks='GKS' in sg_raw.upper(); is_gbl='GBL' in sg_raw.upper()
        ten_giay=''
        if is_gks:
            # Mã tạm nội bộ (chưa có giấy khai sinh thật cấp số) — theo đúng
            # danh mục DANH_MUC của mẫu, KHÔNG dùng "5 - Giấy khai sinh" (mã
            # đó dành cho giấy khai sinh CÓ số thật), ghi "9 - Giấy Tờ Khác"
            # + nêu rõ loại trong TÊN GIẤY TỜ để tránh khai sai giấy tờ.
            sg=make_code('GKS',ns); lg='9 - Giấy Tờ Khác'; ten_giay='giấy khai sinh'; gks_cnt+=1
        elif is_gbl:
            sg=make_code('GBL',ns); lg='9 - Giấy Tờ Khác'; ten_giay='giấy bảo lãnh'; gbl_cnt+=1
        elif sg_raw and sg_raw[0].isalpha():
            # Số giấy tờ bắt đầu bằng chữ cái (vd: P02628567) → là hộ chiếu
            sg=sg_raw; lg='4 - Hộ chiếu'
        else:
            sg=sg_raw; lg=LOAI_GIAY.get(lg_raw,lg_raw)
        # Dùng _fmt_room (không phải str(x).strip() thẳng) vì ô trống trong
        # Excel đọc qua pandas ra NaN (float) — str(nan)='nan' vẫn là chuỗi
        # KHÔNG rỗng nên lọt qua điều kiện "if tinh_raw" và bị tra cứu/in ra
        # chữ "nan" thẳng vào file VNM, dù thực chất khách đó không có dữ liệu.
        tinh_raw=_fmt_room(row.get('TP/TỈNH',''))
        tinh=lookup_province_vnm(tinh_raw) if tinh_raw else ''
        phuong_raw=_fmt_room(row.get('PHƯỜNG/XÃ',''))
        phuong, ward_ok, inferred_prov = lookup_ward_vnm(phuong_raw, tinh or None)
        if phuong_raw and not ward_ok:
            ward_unmatched.append((ht, phuong_raw))
        if inferred_prov and not tinh:
            tinh = inferred_prov
        dc=_txt(row.get('ÐỊA CHỈ',row.get('ĐỊA CHỈ','')))
        sp=_txt(row.get('SỐ PHÒNG',''))
        dt=_fmt_room(row.get('SỐ ĐIỆN THOẠI',''))  # phòng vệ thêm nếu cột vẫn lọt qua dạng số (mất số 0 đầu)
        cutru=_CUTRU_MAP.get(_norm_nat(row.get('THƯỜNG TRÚ / TẠM TRÚ','')),'1 - Thường trú')
        vals=[i,ht,ns,gt,'VNM - Viet Nam',lg,ten_giay,sg,dt,cutru,tinh,phuong,dc,nd,ni,sp,'1 - Du lịch','','']
        for ci,val in enumerate(vals,1):
            cell=ws.cell(er,ci); cell.value=val if isinstance(val,int) else str(val)
            if ci<=len(ref): cp(ref[ci-1],cell)
    return wb, gks_cnt, gbl_cnt, ward_unmatched

def _dk_map_gender(g):
    """Chuẩn hóa giới tính về 'Nam'/'Nữ' — chấp nhận cả chữ cái đơn (M/F, kể
    cả không hoa) lẫn tiếng Việt đầy đủ (Nam/Nữ), khác bản cũ chỉ nhận đúng
    ký tự 'M'/'F' (sai hoàn toàn nếu nguồn ghi 'Nam'/'Nữ' như mọi cột GIỚI
    TÍNH khác trong app — khi đó ngày sinh sẽ không vào được cột nào)."""
    s = str(g or '').strip().lower()
    if s in ('nam', 'm', 'male'):
        return 'Nam'
    if s in ('nữ', 'nu', 'f', 'female'):
        return 'Nữ'
    return str(g or '').strip()

def _dk_is_dummy(name, room):
    """Nhận diện dòng dummy/test — không phải khách lưu trú thật, không đưa
    vào sổ ĐK14 chính thức nộp công an."""
    n = str(name or '').strip().lower()
    if not n:
        return True, 'Tên trống'
    if 'dummy' in n:
        return True, 'Tên là dummy'
    if 'pending' in n:
        return True, 'Tên là pending'
    if 'water sport' in n:
        return True, 'Không phải khách lưu trú'
    if _re.fullmatch(r'[A-Za-z\s]+\d{4,}', str(name or '').strip()):
        return True, 'Tên chứa mã đặt phòng'
    digits = _re.sub(r'\D', '', str(room or ''))
    if digits and int(digits) >= 9000:
        return True, f'Phòng {room} ≥ 9000 (phòng ảo/posting master)'
    return False, ''

# ── ĐK14: chuẩn hoá giá trị đọc từ file nguồn ─────────────────────────────
# xlrd/openpyxl trả ô ngày về SỐ SERIAL Excel (không phải datetime) khi đọc
# thô — cố tình đọc thô vì mọi thư viện đọc sẵn kiểu ngày đều có nguy cơ lệch
# múi giờ; công thức (serial - 25569) * 86400 giây quy đổi thẳng nên không lệch.
def _dk_cell_str(v):
    """Ô số nguyên (số giấy tờ, số phòng...) bị đọc thành float — bỏ đuôi '.0'
    để không ghi '123456789.0' vào sổ nộp công an."""
    if v is None:
        return ''
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()

def _dk_to_date(v):
    """Mọi kiểu ô ngày (serial Excel, datetime, chuỗi dd/mm/yyyy) → date."""
    if v is None or v == '':
        return None
    if isinstance(v, datetime.datetime):
        return v.date()
    if isinstance(v, datetime.date):
        return v
    if isinstance(v, (int, float)):
        try:
            return (datetime.datetime(1970, 1, 1)
                    + datetime.timedelta(seconds=round((float(v) - 25569) * 86400))).date()
        except Exception:
            return None
    m = _re.match(r'^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$', str(v).strip())
    if m:
        try:
            return datetime.date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
        except ValueError:
            return None
    return None

def _dk_fmt_date(v):
    d = _dk_to_date(v)
    return d.strftime('%d/%m/%Y') if d else ''

def _dk_is_invalid_id(v):
    """Mã giấy tờ CHƯA CẤP (không phải số thật) — xoá khỏi sổ. GKS/GBL được xử
    lý riêng ở nơi gọi vì đó là dữ liệu hợp lệ (giấy khai sinh / giấy bảo lãnh)."""
    s = str(v or '').strip().upper()
    return len(s) <= 4 and bool(_re.fullmatch(r'[A-Z]{2,4}', s)) and s in ('GKS', 'GBL', 'GKA', 'GBS')

def _dk_detect_columns(rows):
    """Tự dò dòng tiêu đề (trong 5 dòng đầu) và vị trí từng cột theo TÊN tiêu
    đề, thay vì bám chỉ số cột cứng — file IH đổi thứ tự/thêm cột vẫn chạy đúng."""
    header_row, headers = -1, None
    for i in range(min(5, len(rows))):
        r = rows[i] or []
        has_name = any(c is not None and _re.match(r'^(họ và tên|name|full name)', str(c).strip(), _re.I) for c in r)
        has_dob = any(c is not None and _re.search(r'(ngày sinh|date of birth|ngày tháng năm sinh|dob)', str(c), _re.I) for c in r)
        if has_name or has_dob:
            header_row, headers = i, r
            break
    if header_row == -1:
        header_row, headers = 0, (rows[0] if rows else [])
    cols = {'headerRow': header_row, 'dataStart': header_row + 1}
    for idx, cell in enumerate(headers or []):
        if cell is None:
            continue
        s = str(cell).lower().strip()
        if not s:
            continue
        if s in ('stt', 'no', 'no.', 'số tt') or s.startswith('stt '):
            cols['stt'] = idx
        elif _re.search(r'họ và tên (khách|kh)', s) or s in ('họ và tên', 'name', 'full name', 'guest name'):
            cols['name'] = idx
        elif _re.search(r'(ngày sinh|date of birth|ngày tháng năm sinh|dob)', s) and 'thông báo' not in s:
            cols['dob'] = idx
        elif _re.fullmatch(r'(giới tính|gender|sex)', s) or s.startswith('giới tính') or s.startswith('gender'):
            cols['gender'] = idx
        elif 'quốc tịch' in s:
            cols['nationality'] = idx
        elif 'quốc gia' in s and 'nationality' not in cols:
            cols['country'] = idx
        elif _re.search(r'country.*residence|residence.*country|nationality', s):
            cols['nationality'] = idx
        elif 'country' in s and 'nationality' not in cols:
            cols['country'] = idx
        elif _re.match(r'^(số giấy tờ|passport|cccd|cmnd|id card)', s) or _re.search(r'(passport|id card)', s):
            cols['id'] = idx
        elif s.startswith('loại giấy tờ'):
            cols['docType'] = idx
        elif s.startswith('tên giấy tờ'):
            cols['docName'] = idx
        elif _re.search(r'(số điện thoại|phone|tel|mobile)', s):
            cols['phone'] = idx
        elif 'loại cư trú' in s:
            cols['cuTru'] = idx
        elif _re.match(r'^(tỉnh|tp|province|city)', s) or s.startswith('tỉnh/'):
            cols['tinh'] = idx
        elif _re.match(r'^(quận|huyện|district)', s) or s.startswith('quận/'):
            cols['quan'] = idx
        elif _re.match(r'^(phường|xã|ward|commune)', s) or s.startswith('phường/'):
            cols['phuong'] = idx
        elif _re.search(r'(địa chỉ chi tiết|address line|^address$)', s):
            cols['addressDetail'] = idx
        elif s.startswith('địa chỉ') and 'addressDetail' not in cols:
            cols['addressDetail'] = idx
        elif _re.search(r'(arrival|ngày đến|thời gian.*đến|check.in)', s) or s.startswith('đến'):
            cols['arrival'] = idx
        elif _re.search(r'(depature|departure|ngày đi|thời gian.*đi|check.out)', s) or s.startswith('đi'):
            cols['departure'] = idx
        elif _re.search(r'(số buồng|số phòng|^phòng|room\s*#|^room$|room number)', s) or 'phòng/khoa' in s:
            cols['room'] = idx
        elif _re.search(r'(người thông báo|notifier|reporter)', s):
            cols['notifier'] = idx
    return cols, (headers or [])

def _dk_addr_from_parts(cu_tru, tinh, quan, phuong, detail, iso):
    """File IH không có cột địa chỉ gộp thì ghép từ các cột rời. CHỈ ghép cho
    khách Việt Nam — khách nước ngoài để trống theo đúng mẫu ĐK14."""
    if iso != 'VNM':
        return '   '
    cu_tru = str(cu_tru or '').strip()
    segs = [str(p or '').strip() for p in (detail, phuong, quan, tinh)]
    segs = [p for p in segs if p and p not in ('null', 'undefined', 'nan')]
    addr = ', '.join(segs)
    if not addr and not cu_tru:
        return '   '
    if cu_tru:
        return f'{cu_tru}: {addr}' if addr else cu_tru
    return addr

def _dk_read_rows(file_bytes):
    """Đọc file nguồn IH ở dạng THÔ (ô ngày giữ nguyên số serial). Nhận cả .xls
    (xlrd) lẫn .xlsx (openpyxl) — nhận diện bằng chữ ký file, không theo đuôi."""
    if file_bytes[:2] == b'PK':
        wb = load_workbook(io.BytesIO(file_bytes), data_only=True)
        ws = wb[wb.sheetnames[0]]
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        wb.close()
        return rows
    wb = xlrd.open_workbook(file_contents=file_bytes)
    ws = wb.sheet_by_index(0)
    return [[ws.cell_value(r, c) for c in range(ws.ncols)] for r in range(ws.nrows)]

def _dk_transform(rows, default_notifier, default_checkin):
    """IH → các dòng dữ liệu ĐK14, kèm nhật ký từng dòng đã sửa/bỏ qua."""
    cols, headers = _dk_detect_columns(rows)
    issues, skipped, data = [], [], []
    missing = [k for k in ('name', 'dob') if k not in cols]
    if missing:
        issues.append(('warn', cols['headerRow'] + 1, '(tiêu đề)',
                       'Không tìm thấy cột: ' + ', '.join(missing)))

    def get(row, key):
        i = cols.get(key)
        return row[i] if i is not None and i < len(row) else None

    seen_ids, stt = set(), 0
    for i in range(cols['dataStart'], len(rows)):
        row = rows[i] or []
        if all(c is None or str(c).strip() == '' for c in row):
            continue
        raw_name = get(row, 'name')
        name_str = str(raw_name or '')
        room = _dk_cell_str(get(row, 'room'))
        is_dummy, reason = _dk_is_dummy(name_str, room)
        if is_dummy:
            skipped.append((name_str.strip() or '(trống)', reason))
            issues.append(('skip', i + 1, name_str.strip() or '(trống)', f'Bỏ qua — {reason}'))
            continue
        stt += 1
        note = []
        name = name_str.strip()
        if name_str != name:
            note.append('Trim khoảng trắng tên')
        if '*' in name:                                  # chỉ báo, giữ nguyên tên trong sổ
            note.append(STAR_MSG_NAME)
        gender = _dk_map_gender(get(row, 'gender'))
        dob = _dk_fmt_date(get(row, 'dob'))
        if not dob:
            note.append('Thiếu ngày sinh')
        if gender not in ('Nam', 'Nữ'):
            note.append('Thiếu/không xác định giới tính')
        iso = _dk_cell_str(get(row, 'nationality') or get(row, 'country')).upper()
        nat = NAT_DK14.get(iso, iso)
        if iso and iso not in NAT_DK14:
            note.append(f'Mã quốc tịch "{iso}" không có trong danh mục')

        id_num = _dk_cell_str(get(row, 'id'))
        id_up = id_num.upper()
        if id_up in ('GKS', 'GBL'):
            # Giấy khai sinh (GKS) / giấy bảo lãnh (GBL) — dữ liệu HỢP LỆ (khách
            # dùng thay CCCD/hộ chiếu). Giữ nguyên, không xoá, không tính trùng
            # vì nhiều khách có thể cùng dùng chung 1 mã.
            pass
        elif _dk_is_invalid_id(id_num):
            note.append(f'Số giấy tờ "{id_num}" chưa cấp → xóa')
            id_num = ''
        elif not id_num:
            note.append('Thiếu số giấy tờ')
        elif id_num in seen_ids:
            note.append(f'Số giấy tờ "{id_num}" trùng dòng trước')
        else:
            seen_ids.add(id_num)
        if '*' in id_num:                                # chỉ báo, giữ nguyên số giấy tờ trong sổ
            note.append(STAR_MSG_ID.format(id_num))

        if 'addressDetail' in cols:
            addr = _dk_cell_str(get(row, 'addressDetail')).strip() or '   '
        else:
            addr = _dk_addr_from_parts(get(row, 'cuTru'), get(row, 'tinh'), get(row, 'quan'),
                                       get(row, 'phuong'), get(row, 'addressDetail'), iso)

        arr = _dk_to_date(get(row, 'arrival'))
        if arr is None:
            arr = default_checkin
            if 'arrival' in cols:
                note.append('Thiếu ngày đến → dùng ngày mặc định')
        dep = _dk_to_date(get(row, 'departure'))
        if dep is None:
            note.append('Thiếu ngày đi')

        notifier = _dk_cell_str(get(row, 'notifier')).strip() or default_notifier

        if note:
            # có dấu * thì luôn là "Cần xem" (kể cả khi dòng đó cũng có chỗ đã tự sửa như trim khoảng trắng)
            kind = ('warn' if any('dấu *' in x for x in note)
                    else 'fix' if any('→' in x or 'Trim' in x for x in note) else 'warn')
            issues.append((kind, i + 1, name, ' · '.join(note)))
        data.append([stt, name,
                     dob if gender == 'Nam' else '', dob if gender == 'Nữ' else '',
                     nat, id_num, addr, arr, dep, room, notifier, '', ''])
    return data, issues, skipped, cols, headers

def _dk_guest_stats(data, today):
    """Phân loại khách + phòng từ các dòng ĐK14 (file IH = khách ĐANG Ở, gồm cả
    khách trả phòng hôm nay): 'stay' = tất cả, 'cout' = ngày đi trùng `today`.
    Việt Nam = quốc tịch VNM; có quốc tịch khác = quốc tế; để trống = 'unk'
    (không đoán bừa, báo riêng). MỖI PHÒNG chỉ thuộc 1 nhóm — nhóm có nhiều
    khách hơn trong phòng (phòng lẫn Việt/ngoại mà ngang nhau thì xếp quốc tế;
    phòng chỉ có khách chưa rõ quốc tịch thì xếp 'unk') — nên số phòng Việt Nam
    + quốc tế (+ chưa rõ) luôn bằng tổng phòng."""
    vn_nat = NAT_DK14['VNM']
    guests = {s: {'vn': 0, 'intl': 0, 'unk': 0} for s in ('stay', 'cout')}
    rooms = {s: {} for s in ('stay', 'cout')}      # phòng -> số khách từng nhóm
    for r in data:
        nat, dep, room = r[4], r[8], str(r[9] or '').strip()
        kind = 'vn' if nat == vn_nat else ('intl' if nat else 'unk')
        for scope in (('stay', 'cout') if dep == today else ('stay',)):
            guests[scope][kind] += 1
            if room:
                rooms[scope].setdefault(room, {'vn': 0, 'intl': 0, 'unk': 0})[kind] += 1
    out = {'date': today.isoformat()}
    for scope in ('stay', 'cout'):
        n = {'vn': 0, 'intl': 0, 'unk': 0}
        for c in rooms[scope].values():
            n['unk' if c['vn'] + c['intl'] == 0 else 'vn' if c['vn'] > c['intl'] else 'intl'] += 1
        g = guests[scope]
        out[scope] = {'total': sum(g.values()), 'vn': g['vn'], 'intl': g['intl'], 'unk': g['unk'],
                      'rooms': len(rooms[scope]), 'vn_rooms': n['vn'], 'intl_rooms': n['intl']}
    return out

# ── ĐK14: ghi file bằng cách CHÈN THẲNG XML vào mẫu ──────────────────────
# Chỉ thay phần <sheetData> từ dòng 18 trở đi, giữ nguyên byte mọi thứ còn lại
# của file mẫu (kiểu ô, viền, font, gộp ô, khổ giấy, hình vẽ, cấu hình in...).
# Cách này giữ được nhiều hơn so với dựng lại workbook bằng openpyxl — openpyxl
# không giữ hình vẽ và cấu hình máy in.
_DK_COLS = 'ABCDEFGHIJKLM'
_DK_DEFAULT_STYLES = {'A': '8', 'B': '8', 'C': '19', 'D': '19', 'E': '8', 'F': '13',
                      'G': '8', 'H': '8', 'I': '8', 'J': '8', 'K': '8', 'L': '8', 'M': '8'}
_DK_DEFAULT_ROW_ATTRS = 's="4" customFormat="1" ht="14.25" x14ac:dyDescent="0.15"'

def _dk_esc(s):
    return (str(s).replace('&', '&amp;').replace('<', '&lt;')
            .replace('>', '&gt;').replace('"', '&quot;'))

def _dk_template_styles(xml):
    """Lấy kiểu ô/thuộc tính dòng từ chính các dòng dữ liệu mẫu (18–25) để dòng
    sinh ra trông y hệt mẫu; thiếu thì dùng bộ mặc định của mẫu TT30/2026."""
    col_styles, row_attrs = {}, ''
    for test_row in range(18, 26):
        m = _re.search(r'<row([^>]*\br="%d"[^>]*)>(.*?)</row>' % test_row, xml, _re.S)
        if not m:
            continue
        if not row_attrs:
            attrs = [f'{k}="{v}"' for k, v in _re.findall(r'(\w+(?::\w+)?)="([^"]*)"', m.group(1))
                     if k not in ('r', 'spans')]
            row_attrs = ' '.join(attrs)
        for col, cattr in _re.findall(r'<c\s+r="([A-Z]+)%d"([^>/]*)' % test_row, m.group(2)):
            sm = _re.search(r'\ss="(\d+)"', cattr)
            if sm and col not in col_styles:
                col_styles[col] = sm.group(1)
    for col, style in _DK_DEFAULT_STYLES.items():
        col_styles.setdefault(col, style)
    return col_styles, (row_attrs or _DK_DEFAULT_ROW_ATTRS)

def _dk_row_xml(row_num, values, col_styles, row_attrs):
    out = [f'<row r="{row_num}" spans="1:13" {row_attrs}>']
    for ci, col in enumerate(_DK_COLS):
        val = values[ci] if ci < len(values) else ''
        ref = f'{col}{row_num}'
        s_attr = f' s="{col_styles[col]}"' if col_styles.get(col) else ''
        if val is None or val == '':
            out.append(f'<c r="{ref}"{s_attr}/>')
        elif isinstance(val, (datetime.date, datetime.datetime)):
            # Ghi ngày dạng CHỮ "dd/mm/yyyy" thay vì số serial: số serial chỉ hiện
            # đúng khi ô có định dạng ngày, mà mẫu không đảm bảo điều đó.
            out.append(f'<c r="{ref}"{s_attr} t="inlineStr"><is><t>'
                       f'{val.strftime("%d/%m/%Y")}</t></is></c>')
        elif isinstance(val, int) and not isinstance(val, bool):
            out.append(f'<c r="{ref}"{s_attr}><v>{val}</v></c>')
        else:
            sv = str(val)
            t_attr = ' xml:space="preserve"' if sv != sv.strip() else ''
            out.append(f'<c r="{ref}"{s_attr} t="inlineStr"><is><t{t_attr}>'
                       f'{_dk_esc(sv)}</t></is></c>')
    out.append('</row>')
    return ''.join(out)

def _dk_set_cell_text(xml, ref, text):
    """Ghi đè 1 ô của mẫu bằng chuỗi (kể cả ô đang trỏ tới sharedStrings)."""
    esc = _dk_esc(text)
    t_attr = ' xml:space="preserve"' if text != text.strip() else ''
    def _sub(m):
        attrs = _re.sub(r'\s+t="[^"]*"', '', m.group(1))
        return f'<c r="{ref}"{attrs} t="inlineStr"><is><t{t_attr}>{esc}</t></is></c>'
    return _re.sub(r'<c\s+r="%s"([^>/]*?)(?:/>|>.*?</c>)' % ref, _sub, xml, flags=_re.S)

def build_dk14(xls_bytes, default_notifier='', default_checkin=None):
    """IH → file ĐK14 .xlsx. Trả (bytes file, số khách, danh sách bỏ qua,
    nhật ký dòng, thông tin cột đã dò được, thống kê khách/phòng đang ở và
    trả phòng hôm nay — chỉ để hiện ở Tổng quan ca trực)."""
    rows = _dk_read_rows(xls_bytes)
    data, issues, skipped, cols, headers = _dk_transform(rows, default_notifier, default_checkin)

    src = io.BytesIO(load_template('dk14'))
    out = io.BytesIO()
    sheet_path = 'xl/worksheets/sheet1.xml'
    with zipfile.ZipFile(src) as zin:
        if sheet_path not in zin.namelist():
            raise ValueError('Mẫu ĐK14 không có xl/worksheets/sheet1.xml')
        xml = zin.read(sheet_path).decode('utf-8')

        col_styles, row_attrs = _dk_template_styles(xml)
        deps = [r[8] for r in data if isinstance(r[8], datetime.date)]
        xml = _dk_set_cell_text(xml, 'J11',
                                'Từ ngày: ' + (default_checkin.strftime('%d/%m/%Y') if default_checkin else ''))
        xml = _dk_set_cell_text(xml, 'J12',
                                'Đến ngày: ' + (max(deps).strftime('%d/%m/%Y') if deps else ''))

        new_rows = ''.join(_dk_row_xml(18 + i, r, col_styles, row_attrs) for i, r in enumerate(data))
        end = xml.index('</sheetData>')
        start = -1
        for m in _re.finditer(r'<row\s+r="(\d+)"[^>]*>', xml):
            if int(m.group(1)) >= 18:
                start = m.start()
                break
        xml = (xml[:end] if start == -1 else xml[:start]) + new_rows + xml[end:]

        last_row = max(17 + len(data), 18)
        xml = _re.sub(r'<dimension\s+ref="[^"]*"\s*/>', f'<dimension ref="A1:M{last_row}"/>', xml)

        with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                zout.writestr(item, xml.encode('utf-8') if item.filename == sheet_path
                              else zin.read(item.filename))
    return (out.getvalue(), len(data), skipped, issues, (cols, headers),
            dict(_dk_guest_stats(data, today_vn()), time=now_vn().strftime('%H:%M:%S')))


# ── Regcard PDF builder ───────────────────────────────────────────────────
# ── Đếm khách + phòng CHECK-IN từ Arrival List (tính năng của Xử lý hàng ngày) ─────────────
# Cách đếm của công cụ "Đếm Khách & Phòng" (tool HTML riêng) chuyển nguyên sang Python để số liệu khớp nhau:
#  • gom các dòng cùng Folio thành 1 nhóm = 1 phòng (dòng không có Folio, hoặc Folio = 0, tự thành 1 nhóm riêng);
#  • số khách của nhóm = giá trị #Gst đầu tiên trong nhóm; không có #Gst thì đếm số dòng tên;
#  • loại phòng dummy khỏi MỌI số đếm: số phòng toàn chữ số ≥ 9000, hoặc cột Type có "**";
#  • nhóm không có số phòng (đoàn chưa gán phòng): vẫn tính khách, KHÔNG tính phòng;
#  • Arrival List không có cột quốc tịch → tách Việt Nam / nước ngoài chỉ dựa vào họ tên, nên mang tính tương đối:
#    VN = có họ Việt và mọi âm tiết đều là họ / đệm / tên Việt phổ biến · nước ngoài = không có họ Việt (hoặc Mr/Mrs/Ms) ·
#    chưa rõ = có họ Việt nhưng còn âm tiết lạ, hoặc nhóm lẫn nhiều loại · đoàn = tên có *GROUP*.
# PDF: đọc đúng khuôn "Arrival List" như tool gốc (cột theo toạ độ, mỗi dòng neo theo số Confirm 5–8 chữ số).
# Excel/CSV: như tool gốc nhưng chắc hơn ở 3 chỗ — đọc cả cột Type, bỏ dòng không có số phòng/Folio/tên và dòng tổng
# không thuộc booking nào, so tiêu đề không phân biệt hoa/thường/khoảng trắng. Họ tên có dấu được bỏ dấu trước khi so.
_CIN_DUMMY_FROM = 9000
_CIN_UNSET = object()
_CIN_VN_SURNAMES = frozenset({
    'NGUYEN', 'TRAN', 'LE', 'PHAM', 'HOANG', 'HUYNH', 'PHAN', 'VU', 'VO', 'DANG', 'BUI', 'DO', 'HO', 'NGO', 'DUONG',
    'LY', 'TRUONG', 'DINH', 'LUONG', 'MAI', 'TRINH', 'DAM', 'TA', 'CAO', 'CHU', 'LAM', 'DOAN', 'VUONG', 'KHONG',
    'HA', 'QUACH', 'KIEU', 'TO', 'CHAU', 'LAI', 'THAI', 'TANG', 'LA', 'DIEP', 'DAO', 'TONG', 'NINH', 'LUU',
    'NGHIEM', 'GIANG', 'CHE', 'LONG', 'TRIEU', 'TU', 'AU', 'GIAP', 'HUA', 'KHUC', 'NHU', 'QUAN', 'QUYEN', 'TAO',
    'THACH', 'TIEU', 'TRANG', 'UNG', 'VY'
})
_CIN_VN_SYLLABLES = frozenset({
    'AN', 'ANH', 'BAO', 'BANG', 'BICH', 'BINH', 'CAM', 'CAN', 'CANH', 'CAT', 'CHAU', 'CHI', 'CHINH', 'CONG', 'CUC',
    'CUONG', 'DAN', 'DANG', 'DANH', 'DAO', 'DAT', 'DIEM', 'DIEP', 'DIEU', 'DINH', 'DOAN', 'DUC', 'DUNG', 'DUY',
    'DUYEN', 'GIA', 'GIANG', 'GIAO', 'HA', 'HAI', 'HAN', 'HANG', 'HANH', 'HAO', 'HAU', 'HIEN', 'HIEU', 'HOA',
    'HOAI', 'HOAN', 'HOANG', 'HONG', 'HUONG', 'HUNG', 'HUU', 'HUY', 'HUYEN', 'KHA', 'KHAI', 'KHANG', 'KHANH',
    'KHOA', 'KHOI', 'KHUE', 'KIEM', 'KIET', 'KIEU', 'KIM', 'KY', 'LAM', 'LAN', 'LE', 'LIEM', 'LIEN', 'LINH', 'LOAN',
    'LOC', 'LONG', 'LUAN', 'LUAT', 'LUC', 'LUU', 'LUYEN', 'LY', 'MAI', 'MANH', 'MINH', 'MY', 'NAM', 'NGA', 'NGAN',
    'NGHI', 'NGHIA', 'NGOAN', 'NGOC', 'NGUYET', 'NHAN', 'NHAT', 'NHI', 'NHU', 'NHUNG', 'NINH', 'OANH', 'PHAP',
    'PHAT', 'PHI', 'PHONG', 'PHUC', 'PHUONG', 'PHUOC', 'QUAN', 'QUANG', 'QUE', 'QUOC', 'QUY', 'QUYEN', 'QUYNH',
    'SANG', 'SINH', 'SON', 'SUONG', 'TAI', 'TAM', 'TAN', 'TANG', 'TAO', 'THA', 'THACH', 'THAI', 'THAN', 'THANG',
    'THANH', 'THAO', 'THI', 'THIEN', 'THINH', 'THO', 'THOA', 'THOAI', 'THOM', 'THONG', 'THU', 'THUAN', 'THUC',
    'THUY', 'THUONG', 'TIEN', 'TIN', 'TOAN', 'TRI', 'TRIEU', 'TRINH', 'TRUC', 'TRUNG', 'TRUONG', 'TU', 'TUAN',
    'TUE', 'TUNG', 'TUOI', 'TUONG', 'TUYEN', 'TUYET', 'TY', 'UYEN', 'VAN', 'VI', 'VIET', 'VIEN', 'VINH', 'VU',
    'VUONG', 'VY', 'XUAN', 'XUYEN', 'YEN', 'BA', 'MIEN', 'AI', 'BACH', 'NHA', 'SONG', 'HIEP', 'CHIEN'
})
_CIN_NATION = {'VN': 'Việt Nam', 'FOREIGN': 'Nước ngoài', 'UNCERTAIN': 'Chưa rõ', 'GROUP': 'Đoàn/Group'}
# Khuôn PDF "Arrival List" của Aquamarine (toạ độ x theo point, đo từ mép trái trang) — y hệt tool gốc
_CIN_PDF_COLS = {'room': (30, 71), 'confirm': (71, 113), 'folio': (113, 142), 'name': (142, 237),
                 'type': (271, 300), 'gst': (595, 620)}
_CIN_ROW_TOL = 2.6          # chênh lệch dọc tối đa để coi là cùng 1 dòng
_CIN_NAME_WRAP_BELOW = 11   # cột tên có thể xuống dòng thứ 2 thấp hơn ~10pt


def _cin_fold(s):
    """HOA + bỏ dấu tiếng Việt (Đ → D) để so họ tên."""
    s = _ud.normalize('NFD', str(s).upper())
    return ''.join(c for c in s if _ud.category(c) != 'Mn').replace('Đ', 'D')


def _cin_classify_name(raw):
    if not raw:
        return 'UNCERTAIN'
    if _re.search(r'\*group\*', raw, _re.I):
        return 'GROUP'
    s = _cin_fold(raw).strip()
    if _re.match(r'(MR|MRS|MS)\.?\s', s):                # "Mr Zafer", "Ms. Mubeccel…" → khách nước ngoài
        return 'FOREIGN'
    toks = []
    for t in s.split():
        t = t.replace('.', '').replace(',', '')
        if t in ('', 'MR', 'MRS', 'MS') or _re.fullmatch(r'[0-9]+(Y|YRS|T)', t):   # bỏ danh xưng và tuổi trẻ em (7Y, 10YRS, 2T)
            continue
        toks.append(t)
    if not toks:
        return 'UNCERTAIN'
    has_surname = any(t in _CIN_VN_SURNAMES for t in toks)
    all_known = all(t in _CIN_VN_SURNAMES or t in _CIN_VN_SYLLABLES for t in toks)
    return 'VN' if has_surname and all_known else ('UNCERTAIN' if has_surname else 'FOREIGN')


def _cin_classify_group(names):
    kinds = {_cin_classify_name(n) for n in names}
    return kinds.pop() if len(kinds) == 1 else 'UNCERTAIN'


def _cin_int(s):
    """parseInt(s, 10) của JS: lấy số nguyên ở đầu chuỗi; không có thì None (= NaN)."""
    m = _re.match(r'\s*([+-]?[0-9]+)', s)
    return int(m.group(1)) if m else None


def _cin_is_dummy(room, typ, dummy_from=_CIN_DUMMY_FROM):
    return bool((room.isascii() and room.isdigit() and int(room) >= dummy_from) or '**' in (typ or ''))


def _cin_group(rows):
    """rows: danh sách dict {room, folio, name, gst, type} (đều là chuỗi) → các nhóm theo Folio, đúng thứ tự xuất hiện."""
    groups, n_nofolio = {}, 0
    for r in rows:
        folio = r.get('folio') or ''
        if folio in ('', '0'):
            n_nofolio += 1
            key = f'NOFOLIO_{n_nofolio}'
        else:
            key = f'F_{folio}'
        g = groups.setdefault(key, {'folio': folio, 'room': '', 'names': [], 'gst': _CIN_UNSET, 'type': ''})
        g['names'].append(r.get('name') or '(không tên)')
        if r.get('room') and not g['room']:
            g['room'] = r['room']
        if r.get('gst') and g['gst'] is _CIN_UNSET:
            g['gst'] = _cin_int(r['gst'])      # None (không đọc được số) vẫn "chiếm chỗ": dòng sau không ghi đè — như tool gốc
        if r.get('type') and not g['type']:
            g['type'] = r['type']
    return list(groups.values())


def _cin_count(rows, dummy_from=_CIN_DUMMY_FROM):
    """Đếm theo đúng cách của công cụ Đếm Khách & Phòng. Trả (số liệu, chi tiết từng nhóm)."""
    total = n_rooms = n_dummy = n_noroom = 0
    by = {k: {'guests': 0, 'rooms': 0} for k in _CIN_NATION}
    detail = []
    for g in _cin_group(rows):
        room = g['room'].strip()
        guests = g['gst'] if isinstance(g['gst'], int) else len(g['names'])
        nation = _cin_classify_group(g['names'])
        row = {'Phòng': room or '(không có số phòng)', 'Folio#': g['folio'], 'Tên khách': ' / '.join(g['names']),
               'Số khách': guests, 'Quốc tịch': _CIN_NATION[nation], 'Ghi chú': ''}
        if _cin_is_dummy(room, g['type'], dummy_from):
            n_dummy += 1
            row.update({'Phòng': room or '(trống)', 'Quốc tịch': '—', 'Ghi chú': 'Phòng dummy — đã loại'})
        else:
            total += guests
            by[nation]['guests'] += guests
            if room:
                n_rooms += 1
                by[nation]['rooms'] += 1
            else:
                n_noroom += 1
                row['Ghi chú'] = 'Đoàn/nhóm không gán phòng cụ thể'
        detail.append(row)
    return {'total': total, 'rooms': n_rooms, 'dummy': n_dummy, 'noroom': n_noroom, 'by': by}, detail


# ── PDF: dựng lại các "mẩu chữ" như getTextContent() của pdf.js (tool gốc dùng pdf.js) từ toạ độ từng ký tự ──
def _cin_pdf_items(data):
    try:
        from pdfminer.pdfpage import PDFPage
        from pdfminer.pdfinterp import PDFResourceManager, PDFPageInterpreter
        from pdfminer.converter import PDFPageAggregator
        from pdfminer.layout import LTChar, LTContainer
    except ImportError:
        raise ValueError("Máy chủ chưa cài thư viện đọc PDF (pdfminer.six) — tạm dùng file Excel/CSV của Arrival List.")
    rsrc = PDFResourceManager()
    dev = PDFPageAggregator(rsrc, laparams=None)       # không gom bố cục: lấy từng ký tự theo đúng thứ tự vẽ
    interp = PDFPageInterpreter(rsrc, dev)
    items = []
    for pno, page in enumerate(PDFPage.get_pages(io.BytesIO(data)), 1):
        page.rotate = 0                                    # toạ độ gốc của trang, giống pdf.js khi lấy transform
        mx0, my0, mx1, my1 = page.mediabox
        cb = page.cropbox or page.mediabox
        vx0, vy0, vx1, vy1 = max(mx0, cb[0]), max(my0, cb[1]), min(mx1, cb[2]), min(my1, cb[3])
        interp.process_page(page)
        chars = []

        def _walk(o):
            for ch in o:
                if isinstance(ch, LTChar):
                    chars.append(ch)
                elif isinstance(ch, LTContainer):
                    _walk(ch)
        _walk(dev.get_result())
        cur = None

        def _flush():
            if cur and cur['str']:
                items.append({'page': pno, 'x0': cur['x0'], 'top': (vy1 - vy0) - cur['y0'], 'str': cur['str']})
        for c in chars:
            t = c.get_text()
            x, y = c.matrix[4] + mx0, c.matrix[5] + my0          # gốc ký tự (đường chân chữ), toạ độ thật của trang
            w, fs = c.x1 - c.x0, (c.size or 1.0)
            if x + w < vx0 or x > vx1 or y < vy0 or y > vy1:      # ngoài vùng trang: pdf.js bỏ qua
                continue
            font = (c.fontname, round(fs, 3))
            if cur is not None and font != cur['font']:           # đổi font / cỡ chữ: pdf.js tách mẩu mới
                _flush(); cur = None
            if not t.strip():                                     # dấu cách không thêm vào chữ; khoảng trống tính ở ký tự sau
                continue
            if cur is not None:
                dx, dy = x - cur['end'], y - cur['y']
                if dx < -0.2 * fs or abs(dy) > fs or dx > 0.6 * fs:   # lùi lại / sang dòng / cách xa → mẩu mới
                    _flush(); cur = None
                else:
                    if dx > 0.102 * fs and not cur['str'].endswith(' '):
                        cur['str'] += ' '                         # khoảng hở vừa phải → 1 dấu cách
                    if abs(dy) > 0.25 * fs:                       # lệch dòng nhẹ → pdf.js vẫn tách mẩu mới
                        _flush(); cur = None
            if cur is None:
                cur = {'x0': x, 'y0': y, 'str': '', 'font': font}
            cur['str'] += t
            cur['end'], cur['y'] = x + w, y
        _flush()
    return items


def _cin_pdf_rows(items):
    """buildArrRows của tool gốc: mỗi số Confirm (5–8 chữ số) ở cột Confirm là 1 dòng; lấy các cột theo toạ độ."""
    pages = {}
    for it in items:
        pages.setdefault(it['page'], []).append(it)
    rows = []
    for pn in sorted(pages):
        its = pages[pn]
        C = _CIN_PDF_COLS
        for a in [i for i in its if C['confirm'][0] <= i['x0'] < C['confirm'][1]
                  and _re.fullmatch(r'[0-9]{5,8}', i['str'].strip())]:
            top = a['top']

            def near(rng, below=0):
                return [i for i in its if rng[0] <= i['x0'] < rng[1]
                        and -_CIN_ROW_TOL <= i['top'] - top <= _CIN_ROW_TOL + below and i['str'].strip()]
            gst = [i for i in near(C['gst']) if _re.fullmatch(r'[0-9]+', i['str'].strip())]
            rows.append({
                'room': ''.join(i['str'].strip() for i in near(C['room'])).strip(),
                'folio': ''.join(i['str'].strip() for i in near(C['folio'])).strip(),
                'name': ' '.join(i['str'].strip() for i in sorted(near(C['name'], _CIN_NAME_WRAP_BELOW),
                                                                  key=lambda i: (i['top'], i['x0']))).strip(),
                'type': ''.join(i['str'].strip() for i in near(C['type'])).strip(),
                'gst': gst[0]['str'].strip() if gst else '',
            })
    return rows


def _cin_col(low, exact=(), contains=(), skip=()):
    """Tìm cột theo tiêu đề (đã chuẩn hoá): ưu tiên khớp nguyên chữ, sau đó khớp một phần."""
    for e in exact:
        if e in low:
            return low.index(e)
    for c in contains:
        for i, h in enumerate(low):
            if c in h and not any(s in h for s in skip):
                return i
    return -1


def _cin_table_rows(df):
    """Bảng Excel/CSV (đọc header=None) → (rows, ngày đến nếu cả file chỉ có 1 ngày, có cột #Gst không)."""
    cells = lambda i: [str(v).strip() if pd.notna(v) else '' for v in df.iloc[i]]
    nz = lambda c: _re.sub(r'\s+', '', c.lower())          # "# Gst" = "#Gst", "Conf #" = "Conf#"
    hdr = next((i for i in range(min(10, len(df))) if 'conf#' in [nz(c) for c in cells(i)]), None)
    if hdr is None:   # như tool gốc: dòng đầu tiên có từ 3 ô có chữ trở lên
        hdr = next((i for i in range(len(df)) if sum(1 for c in cells(i) if c) >= 3), None)
    if hdr is None:
        raise ValueError("Không tìm thấy dòng tiêu đề trong file.")
    low = [nz(c) for c in cells(hdr)]
    c_room = _cin_col(low, exact=('rm', 'room', 'rm#', 'room#', 'roomno', 'roomno.', 'sốphòng', 'sophong', 'phòng'),
                      contains=('room', 'sốphòng', 'sophong'))
    c_gst = _cin_col(low, exact=('#gst', 'gst', '#guests', 'guests', '#pax', 'pax', 'sốkhách', 'sokhach'),
                     contains=('#gst', '#pax'))
    c_folio = _cin_col(low, contains=('folio',))
    c_name = _cin_col(low, exact=('name', 'guestname', 'tênkhách', 'tenkhach', 'họtên', 'hoten', 'tên'),
                      contains=('name', 'tên'), skip=('company', 'rate', 'agent', 'group'))
    c_type = _cin_col(low, exact=('type', 'rmtype', 'roomtype'))
    c_conf = _cin_col(low, exact=('conf#', 'confirm', 'confirm#', 'confirmation'))
    c_arr = _cin_col(low, exact=('arrival', 'arr', 'arrivaldate'))
    if c_room < 0:
        raise ValueError("Không tìm thấy cột số phòng (Rm / Room) trong file.")
    rows, days, cur_conf = [], set(), None
    for _, r in df.iloc[hdr + 1:].iterrows():
        cell = lambda c: r.iloc[c] if c >= 0 else None
        room, folio, name = _fmt_room(cell(c_room)), _fmt_room(cell(c_folio)), _txt(cell(c_name))
        if not (room or folio or name):
            continue                                  # dòng trống / chỉ có ghi chú
        if c_conf >= 0:
            own = _txt(cell(c_conf))
            cur_conf = own or cur_conf
            if cur_conf is None or (not own and not (room or folio)):
                continue                              # dòng phụ trước booking đầu tiên, hoặc dòng tổng cuối bảng
        g = cell(c_gst)
        gst = '' if (g is None or (not isinstance(g, str) and (pd.isna(g) or g == 0)) or not str(g).strip()) else str(g).strip()
        typ = _txt(cell(c_type))
        rows.append({'room': room, 'folio': folio, 'name': name, 'gst': gst, 'type': typ})
        if c_arr >= 0 and not _cin_is_dummy(room, typ):
            d = _fix_date(cell(c_arr))
            if d is not None:
                days.add(d.date())
    return rows, (next(iter(days)) if len(days) == 1 else None), c_gst >= 0


def count_checkin_file(filename, data):
    """Đếm Check-in từ Arrival List (PDF / XLSX / XLS / CSV). Trả (số liệu tổng hợp để lưu, chi tiết từng nhóm).
    Số liệu tổng hợp KHÔNG có tên khách — được ghi vào file tiến độ trong ngày để hiện ở Tổng quan."""
    ext = filename.lower().rsplit('.', 1)[-1]
    arr_day, has_gst = None, True
    if ext == 'pdf':
        try:
            items = _cin_pdf_items(data)
        except Exception as e:
            if 'pdfminer' in str(e):
                raise
            raise ValueError("Không đọc được file PDF (file hỏng hoặc có mật khẩu) — thử xuất lại PDF, "
                             "hoặc dùng file Excel/CSV của Arrival List.") from e
        if not items:
            raise ValueError("PDF không có chữ đọc được (có thể là bản scan) — dùng file Excel/CSV của Arrival List.")
        if not any(_re.search(r'ARRIVAL LIST|DANH SÁCH KH', i['str'], _re.I) or '#Gst' in i['str'] for i in items):
            raise ValueError("Không nhận ra đây là PDF Arrival List chuẩn của Aquamarine — kiểm tra lại file, "
                             "hoặc xuất sang Excel rồi tải lên.")
        rows = _cin_pdf_rows(items)
        if not rows:
            raise ValueError("Nhận ra PDF Arrival List nhưng không lấy được dòng khách nào — mẫu PDF có thể đã đổi.")
    elif ext in ('xlsx', 'xls', 'csv'):
        try:
            if ext == 'csv':
                try:
                    df = pd.read_csv(io.BytesIO(data), header=None, dtype=object, encoding='utf-8-sig')
                except UnicodeDecodeError:
                    df = pd.read_csv(io.BytesIO(data), header=None, dtype=object, encoding='latin-1')
            else:
                df = pd.read_excel(io.BytesIO(data), header=None, dtype=object)
        except Exception as e:
            raise ValueError(f"Không đọc được file {ext.upper()} (file hỏng hoặc sai định dạng).") from e
        if df.empty:
            raise ValueError("File không có dữ liệu.")
        rows, arr_day, has_gst = _cin_table_rows(df)
    else:
        raise ValueError("Định dạng chưa hỗ trợ — dùng .pdf, .xlsx, .xls hoặc .csv.")
    stats, detail = _cin_count(rows)
    stats.update({'source': ext, 'lines': len(rows), 'method': 'gst' if has_gst else 'names',
                  'arr_date': arr_day.isoformat() if arr_day else None,
                  'day': today_vn().isoformat(), 'time': now_vn().strftime('%H:%M')})
    return stats, detail


def checkin_detail_xlsx(detail):
    """Bảng chi tiết từng phòng → file Excel (như nút "Xuất Excel" của tool gốc)."""
    buf = io.BytesIO()
    pd.DataFrame(detail, columns=['Phòng', 'Folio#', 'Tên khách', 'Số khách', 'Quốc tịch', 'Ghi chú']).to_excel(
        buf, index=False, sheet_name='Chi tiết')
    return buf.getvalue()


@st.cache_resource
def load_regcard_template():
    path = os.path.join(os.path.dirname(__file__), 'tmpl_regcard.b64')
    with open(path, 'r') as f:
        return base64.b64decode(f.read())

def load_group_template():
    path = os.path.join(os.path.dirname(__file__), 'tmpl_group.b64')
    with open(path, 'r') as f:
        return base64.b64decode(f.read())

def _grp_date(d):
    """Ngày cho regcard group: dd/mm/yyyy (như mẫu 24/07/2026)."""
    if pd.isna(d): return ''
    if hasattr(d, 'strftime'):
        return f"{d.day:02d}/{d.month:02d}/{d.year}"
    s = str(d).strip()
    if '/' in s:
        p = s.split('/')
        if len(p) == 3:
            dd, mm, yy = p
            if len(yy) == 2: yy = '20' + yy
            return f"{int(dd):02d}/{int(mm):02d}/{yy}"
        return s
    # Chuỗi ISO yyyy-mm-dd
    try:
        t = pd.to_datetime(s)
        return f"{t.day:02d}/{t.month:02d}/{t.year}"
    except Exception:
        return s

def _rc_clean_name(n):
    if pd.isna(n): return ''
    return str(n).strip().rstrip(',').strip()

def _rc_conf(c):
    if pd.isna(c): return ''
    return str(int(c)) if isinstance(c,(int,float)) else str(c)

def _rc_date(d):
    if pd.isna(d): return ''
    if hasattr(d,'strftime') and not isinstance(d, str):
        return f"{d.day:02d}/{d.month:02d}/{d.year}"   # dd/mm/yyyy
    s=str(d).strip()
    if '/' in s:
        p=s.split('/')
        if len(p)==3:
            dd,mm,yy=p
            if len(yy)==2: yy='20'+yy
            return f"{int(dd):02d}/{int(mm):02d}/{yy}"   # pad 7/8 → 07/08
        return s
    try:
        t=pd.to_datetime(s)                            # ISO yyyy-mm-dd
        return f"{t.day:02d}/{t.month:02d}/{t.year}"
    except Exception:
        return s

def _rc_nights(arr, dep):
    """Số đêm = Departure - Arrival. Xử lý cả datetime lẫn chuỗi dd/mm/yyyy."""
    def _to_ts(v):
        if pd.isna(v): return None
        if hasattr(v, 'year') and not isinstance(v, str):
            return pd.Timestamp(v)          # datetime/Timestamp — giữ nguyên
        s = str(v).strip()
        if '/' in s:                        # chuỗi dd/mm/yyyy hoặc dd/mm/yy
            p = s.split('/')
            if len(p) == 3:
                dd, mm, yy = p
                if len(yy) == 2: yy = '20' + yy
                try:
                    return pd.Timestamp(year=int(yy), month=int(mm), day=int(dd))
                except Exception:
                    return None
        try:
            return pd.to_datetime(s)        # ISO yyyy-mm-dd hoặc dạng khác
        except Exception:
            return None
    a, d = _to_ts(arr), _to_ts(dep)
    if a is None or d is None:
        return ''
    n = (d - a).days
    return str(n) if n >= 0 else ''

def build_group_regcard(grp_df, tmpl_bytes):
    """Vẽ 1 Registration Card for Group từ các dòng cùng 1 mã Group.
    Trả về trang PDF đã merge. Bảng Kind of rooms để trống (điền tay)."""
    H = 841.0
    FONT = "Times-Roman"; SIZE = 11
    first = grp_df.iloc[0]

    # Group Code = giá trị cột Group
    gcode = first.get('Group')
    if pd.notna(gcode):
        gcode = str(int(gcode)) if isinstance(gcode, (int, float)) else str(gcode)
    else:
        gcode = ''

    # Số phòng: đếm phòng unique, loại phòng ảo 9xxx
    rooms = set()
    for r in grp_df['Rm'].dropna():
        s = str(r).strip()
        if s.endswith('.0'): s = s[:-2]
        if s and not _re.fullmatch(r'9\d{3}', s):
            rooms.add(s.upper())
    n_rooms = len(rooms)

    # Số pax = tổng Adt + Chl + Enf
    def _sum(col):
        return int(grp_df[col].fillna(0).sum()) if col in grp_df.columns else 0
    n_pax = _sum('Adt') + _sum('Chl') + _sum('Enf')

    data = {
        'arrival':   (155.6, 181.2, _grp_date(first.get('Arrival'))),
        'departure': (436.9, 181.2, _grp_date(first.get('Departure'))),
        'gcode':     (48.2,  261.6, gcode),
        'gname':     (165.7, 263.9, _rc_clean_name(first.get('Name'))),
        'agent':     (364.4, 263.9, str(first.get('Company')) if pd.notna(first.get('Company')) else ''),
        'nrooms':    (50.9,  330.6, str(n_rooms)),
        'npax':      (187.2, 326.2, str(n_pax)),
    }

    # Mẫu PDF có sẵn dữ liệu ví dụ in cứng (đoàn 21168 / MINH QUANG CO. LTD /
    # CONG TY TNHH MINH QUANG / 7 phòng / 14 khách / 30.09-02.10.2026). Không
    # che thì chữ mới vẽ ĐÈ LÊN chữ cũ, phiếu in ra chồng hai lớp chữ, số đọc
    # không ra — regcard cá nhân đã có bước che này từ đầu (BLANK ở dưới),
    # regcard đoàn bị bỏ sót.
    # Toạ độ (x0, trên, x1, dưới) đo bằng cách render mẫu ở 1px/1điểm rồi dò
    # vị trí chữ và đường kẻ bảng — ô che phải nằm GỌN GIỮA hai đường dọc
    # (x = 31, 291 chỉ hàng đầu, 155, 357, 553), lấn ra là xoá mất khung.
    BLANK_GROUP = [
        (150, 166, 289, 184),     # Arrival Date      (nhãn hết x=106, ô → 291)
        (433, 166, 551, 184),     # Departure Date    (ô 292 → 553)
        (33, 246, 153, 266),      # Group Code        (ô  31 → 155)
        (157, 246, 355, 267),     # Group Name        (ô 155 → 357)
        (359, 246, 551, 267),     # Travel Agent      (ô 357 → 553)
        (33, 312, 153, 333),      # No of rooms       (ô  31 → 155)
        (157, 310, 355, 330),     # No of pax         (ô 155 → 357)
    ]

    buf = io.BytesIO()
    c = rl_canvas.Canvas(buf, pagesize=(595, 841))
    c.setFillColor(white)
    for x0, top, x1, bot in BLANK_GROUP:
        c.rect(x0, H - bot, (x1 - x0), (bot - top), fill=1, stroke=0)
    c.setFillColor(black)
    c.setFont(FONT, SIZE)
    for key, (x, bottom, val) in data.items():
        if not val:
            continue
        # thu nhỏ nếu tên đoàn / hãng quá dài
        maxw = {'gname': 185, 'agent': 175}.get(key)
        fs = SIZE
        if maxw:
            while fs > 7 and c.stringWidth(val, FONT, fs) > maxw:
                fs -= 0.3
        c.setFont(FONT, fs)
        c.drawString(x, H - bottom, val)
        c.setFont(FONT, SIZE)
    c.save(); buf.seek(0)

    base = PdfReader(io.BytesIO(tmpl_bytes))
    overlay = PdfReader(buf)
    page = base.pages[0]
    page.merge_page(overlay.pages[0])
    return page


def _fix_date(v):
    """Chuẩn hóa ngày về pd.Timestamp đúng nghĩa dd/mm.

    File Smile export bị lỗi: ngày dạng dd/mm với ngày ≤ 12 (vd '7/8/2026' = 7 tháng 8)
    bị Excel hiểu nhầm kiểu Mỹ mm/dd → lưu thành datetime(month=7, day=8) kèm format
    mm-dd-yy. Khi đọc lại, cần HOÁN month↔day để khôi phục: datetime(y,7,8) → 7 tháng 8.
    Ngày ≥ 13 thì Excel không nhầm được nên giữ dạng text dd/mm bình thường.
    """
    if v is None or (not isinstance(v, str) and pd.isna(v)):
        return None
    # datetime từ Excel → đã bị đảo month/day, khôi phục bằng cách hoán lại
    if hasattr(v, 'year') and not isinstance(v, str):
        try:
            return pd.Timestamp(year=v.year, month=v.day, day=v.month)
        except Exception:
            return pd.Timestamp(v)   # day>12: không đảo được, giữ nguyên
    s = str(v).strip()
    if '/' in s:
        p = s.split('/')
        if len(p) == 3:
            dd, mm, yy = p
            if len(yy) == 2: yy = '20' + yy
            try:
                return pd.Timestamp(year=int(yy), month=int(mm), day=int(dd))
            except Exception:
                return None
    try:
        return pd.to_datetime(s, dayfirst=True)
    except Exception:
        return None

def _fix_departure_swap(ni_str, nd_str):
    """Nếu NGÀY ĐI (dd/mm/yyyy) đọc ra TRƯỚC NGÀY ĐẾN — thường do lỗi đảo
    dd/mm khi cả 2 số ≤12 — thử hoán dd↔mm; dùng bản đã hoán nếu nó không còn
    trước ngày đến nữa. Không đụng các trường hợp khác (giữ nguyên nếu không
    chắc chắn). Cùng heuristic đã kiểm chứng ở ARR/XNC Converter."""
    if not ni_str or not nd_str:
        return ni_str
    try:
        dep = datetime.datetime.strptime(ni_str, '%d/%m/%Y')
        arr = datetime.datetime.strptime(nd_str, '%d/%m/%Y')
    except Exception:
        return ni_str
    if dep >= arr:
        return ni_str
    m = _re.match(r'^(\d{1,2})/(\d{1,2})/(\d{4})$', ni_str)
    if not m:
        return ni_str
    dd, mm, yy = int(m.group(1)), int(m.group(2)), m.group(3)
    if dd > 12 or mm > 12 or dd == mm:
        return ni_str
    swapped = f"{mm:02d}/{dd:02d}/{yy}"
    try:
        sw = datetime.datetime.strptime(swapped, '%d/%m/%Y')
    except Exception:
        return ni_str
    return swapped if sw >= arr else ni_str

def _norm_addr(s):
    """Chuẩn hóa tên tỉnh/phường để so khớp: bỏ dấu, hoa/thường, bỏ tiền tố
    Xã/Phường/Thị trấn/Đặc khu/Tỉnh/TP..., bỏ ký tự không phải chữ/số."""
    s = str(s or '').strip()
    s = _ud.normalize('NFD', s)
    s = ''.join(c for c in s if _ud.category(c) != 'Mn')
    s = s.lower()
    s = _re.sub(r'^(xa|phuong|thi tran|dac khu|tinh|thanh pho|tp\.?)\s+', '', s)
    s = _re.sub(r'[^a-z0-9 ]', ' ', s)
    s = _re.sub(r'\s+', ' ', s).strip()
    return s

@st.cache_resource(show_spinner=False)
def load_vn_admin_lookup():
    """Đọc bảng TINH_THANH + PHUONG_XA nhúng sẵn trong chính mẫu VNM (đúng
    danh mục dropdown DANH_MUC đang dùng, không phải bảng ngoài) → dict tra
    cứu theo tên đã chuẩn hóa, dùng để tự điền mã Tỉnh/Thành + Phường/Xã
    thay vì bỏ trống như trước."""
    wb = load_workbook(io.BytesIO(load_template('vnm')))
    prov_by_norm = {}
    prov_by_code = {}
    for row in wb['TINH_THANH'].iter_rows(min_row=2, values_only=True):
        matt, tentt, display = row[0], row[1], row[2]
        if not matt or not display:
            continue
        prov_by_code[str(matt)] = display
        prov_by_norm.setdefault(_norm_addr(tentt), display)
    ward_by_norm = {}
    for row in wb['PHUONG_XA'].iter_rows(min_row=2, values_only=True):
        ma, ten, matt, display = row[0], row[1], row[2], row[3]
        if not ma or not display:
            continue
        ward_by_norm.setdefault(_norm_addr(ten), []).append((str(matt), display))
    return prov_by_norm, prov_by_code, ward_by_norm

def lookup_province_vnm(raw):
    """Mã Tỉnh/Thành cho cột 'TỈNH/ THÀNH PHỐ' của mẫu VNM — khớp đúng tên
    trong chính mẫu (TINH_THANH) trước, dự phòng bảng TINH cũ (alias/viết
    tắt như 'TP HCM'), giữ nguyên raw nếu không khớp được (không đoán bừa)."""
    raw = str(raw or '').strip()
    if not raw:
        return ''
    prov_by_norm, _, _ = load_vn_admin_lookup()
    hit = prov_by_norm.get(_norm_addr(raw))
    if hit:
        return hit
    legacy = TINH.get(raw.upper())
    if legacy:
        return legacy
    return raw

def lookup_ward_vnm(raw, prov_display=None):
    """Mã Phường/Xã cho cột 'PHƯỜNG/ XÃ/ ĐẶC KHU' của mẫu VNM. Tên phường có
    thể trùng giữa nhiều tỉnh, nên khi đã biết tỉnh (prov_display dạng
    '101 - TP. Hà Nội') sẽ ưu tiên khớp đúng phường thuộc tỉnh đó. Không tự
    suy đoán khi mơ hồ — trả lại raw để lễ tân tự kiểm tra thay vì điền sai.
    Trả về (giá_trị_để_điền, đã_khớp: bool, tỉnh_suy_ra_được: str|None)."""
    raw = str(raw or '').strip()
    if not raw:
        return '', False, None
    _, prov_by_code, ward_by_norm = load_vn_admin_lookup()
    cands = ward_by_norm.get(_norm_addr(raw)) or []
    if not cands:
        return raw, False, None
    prov_code = None
    if prov_display:
        m = _re.match(r'^(\d+)\s*-', str(prov_display))
        if m:
            prov_code = m.group(1)
    if prov_code:
        scoped = [d for c, d in cands if c == prov_code]
        if len(scoped) > 1:
            # Cùng tỉnh có các xã chỉ khác nhau ở DẤU (Cẩm Giang / Cẩm Giàng, Thanh An / Thạnh An)
            # → so lại CÓ DẤU; vẫn không ra đúng 1 kết quả thì trả raw, không đoán.
            def _accented(x):
                x = _ud.normalize('NFC', str(x)).lower().replace('ð', 'đ')
                x = _re.sub(r'^\s*\d+\s*-\s*', '', x)
                return _re.sub(r'^(xã|phường|thị trấn|đặc khu)\s+', '', x.strip()).strip()
            scoped = [d for d in scoped if _accented(d) == _accented(raw)]
            if len(scoped) != 1:
                return raw, False, None
        if scoped:
            return scoped[0], True, None
    if len(cands) == 1:
        c, d = cands[0]
        return d, True, (None if prov_display else prov_by_code.get(c))
    return raw, False, None

def build_regcards(xlsx_bytes, only_main=True):
    """Tạo PDF regcard hàng loạt, gộp theo Conf# (đoàn nhiều phòng → 1 regcard,
    các số phòng gộp chung vào ô Room No)."""
    df = pd.read_excel(io.BytesIO(xlsx_bytes))
    # Chuẩn hóa ngày (sửa lỗi Excel đảo dd/mm↔mm/dd với ngày ≤12 từ Smile export)
    for _dc in ('Arrival', 'Departure'):
        if _dc in df.columns:
            df[_dc] = df[_dc].map(_fix_date)
    H = 841.0
    FONT = "Times-Roman"; SIZE = 9.8
    # Baseline chính xác (bottom) đo từ dữ liệu mẫu gốc — chữ trùng khít 100%
    POS = {
        'name':(125.50,109.60),'conf':(526.75,108.52),'arrival':(119.90,144.22),
        'departure':(329.90,144.22),'nights':(500.30,144.22),'type':(113.60,179.92),
        'rm':(360.60,179.92),'company':(221.40,216.32),
        'special':(137.40,288.40),
    }
    # Ô che dữ liệu mẫu in sẵn trên template (Bao Uyen / 2025606 / 12a15 /
    # AQUAMARINE BY SWANDOR...) — vừa khít vùng chữ, không lấn đường kẻ bảng
    # (đường dọc x = 22.6, 215.4, 576.6; hàng Visa Card có thêm x = 278.4)
    BLANK = [
        (125,99,250,110.5),(522,98,568,109.5),(119,133.5,168,145.2),
        (329,133.5,378,145.2),(490,133.5,512,145.2),(113,169,145,180.9),
        (355,169,410,180.9),(221,205.5,570,217.3),
        (135,277,575,289.4),   # che dòng "AI Lunch, AI Dinner..." in sẵn trên template
        (140,444,272,456.5),   # che "20/1/0 UAI PCK, RC FOC" in sẵn cạnh ô Visa Card
    ]

    # ── Gộp theo Conf# ──
    # Điền mã Conf# xuống các dòng trống (khách đi cùng booking),
    # rồi gộp TẤT CẢ dòng cùng 1 mã Conf# thành 1 regcard, gộp mọi số phòng.
    def _clean_room(r):
        s = str(r).strip()
        if s.endswith('.0'): s = s[:-2]
        return s

    df = df.copy()
    df['_conf_ff'] = df['Conf#'].ffill()

    # ── Tách các booking ĐOÀN (có mã Group) để dùng mẫu Registration Card for Group ──
    # KHÔNG ffill cột Group — chỉ dòng có sẵn mã Group mới thuộc đoàn.
    # Các dòng cùng Conf# trong đoàn: điền Group xuống theo từng Conf# nếu dòng đầu có Group.
    if 'Group' in df.columns:
        # Điền mã Group xuống các dòng cùng Conf# (đoàn nhiều phòng, chỉ dòng đầu có Group)
        df['_group_ff'] = df.groupby('_conf_ff')['Group'].transform(
            lambda s: s.ffill().bfill() if s.notna().any() else s)
    else:
        df['_group_ff'] = pd.NA
    has_group = df['_group_ff'].notna()
    df_group = df[has_group].copy()

    writer = PdfWriter()
    count = 0

    tmpl_bytes = load_regcard_template()
    grp_tmpl = None  # nạp lười khi gặp đoàn đầu tiên
    _rendered_groups = set()  # tránh vẽ trùng 1 đoàn khi trải nhiều Conf#

    # Duyệt theo ĐÚNG THỨ TỰ xuất hiện trong file (gộp theo Conf#).
    # Nhóm nào có mã Group → vẽ 1 trang Registration Card for Group (gộp cả đoàn);
    # nhóm thường → regcard thường như cũ.
    for conf_val, grp in df.groupby('_conf_ff', sort=False):
        main_rows = grp[grp['Conf#'].notna()]
        if len(main_rows) == 0:
            continue
        main = main_rows.iloc[0]

        # ── Nếu booking này thuộc ĐOÀN → dùng mẫu group ──
        gid = grp['_group_ff'].dropna().iloc[0] if grp['_group_ff'].notna().any() else None
        if gid is not None:
            if gid in _rendered_groups:
                continue  # đoàn đã vẽ ở lần gặp trước
            _rendered_groups.add(gid)
            if grp_tmpl is None:
                grp_tmpl = load_group_template()
            gdf = df_group[df_group['_group_ff'] == gid]
            page = build_group_regcard(gdf, grp_tmpl)
            writer.add_page(page)
            count += 1
            continue

        # ── Booking thường → regcard thường ──
        rooms = []
        for r in grp['Rm']:
            if pd.notna(r):
                rs = _clean_room(r)
                # Bỏ phòng ảo đầu 9 dạng 9000-9999 (9002, 9005, 9010, 9040... — posting master)
                if rs and rs not in rooms and not _re.fullmatch(r'9\d{3}', rs):
                    rooms.append(rs)
        # Gom mã Specials của cả nhóm (để bắt CN/EB dù nằm ở dòng nào)
        spec_codes = set()
        if 'Specials' in grp.columns:
            for sv in grp['Specials'].dropna():
                for code in str(sv).split(','):
                    code = code.strip().upper()
                    if code:
                        spec_codes.add(code)
        g = {'main': main, 'rooms': rooms, 'specials': spec_codes}
        row = g['main']
        name = _rc_clean_name(row.get('Name'))
        if not name:
            continue
        company = str(row.get('Company')) if pd.notna(row.get('Company')) else ''
        # ── Ô SPECIAL REQUEST ──
        # Mặc định: AI Lunch, AI Dinner, Minibar set up.
        # CELERIS → thêm ( EUR ) sau Lunch & Dinner.
        # Specials có CN → thêm Connecting Room; có EB → thêm Extra Bed.
        if _norm_nat(company).startswith('celeris'):
            sr = 'AI Lunch ( EUR ), AI Dinner ( EUR ), Minibar set up'
        else:
            sr = 'AI Lunch, AI Dinner, Minibar set up'
        _spec = g.get('specials', set())
        if 'CN' in _spec:
            sr += ', Connecting Room'
        if 'EB' in _spec:
            sr += ', Extra Bed'

        data = {
            'name': name,
            'conf': _rc_conf(row.get('Conf#')),
            'arrival': _rc_date(row.get('Arrival')),
            'departure': _rc_date(row.get('Departure')),
            'nights': _rc_nights(row.get('Arrival'), row.get('Departure')),
            'type': str(row.get('Type')) if pd.notna(row.get('Type')) else '',
            'rm': ', '.join(g['rooms']),   # gộp các số phòng
            'company': company,
            'special': sr,
        }
        buf = io.BytesIO()
        c = rl_canvas.Canvas(buf, pagesize=(595,841))
        c.setFillColor(white)
        for x0,top,x1,bot in BLANK:
            c.rect(x0, H-bot, (x1-x0), (bot-top), fill=1, stroke=0)
        c.setFillColor(black)
        c.setFont(FONT, SIZE)
        MAXW = {'name': 300, 'company': 200}  # ô 1 dòng: thu nhỏ nếu tràn
        for key,(x,bottom) in POS.items():
            val = data[key]
            if not val:
                continue
            if key == 'rm':
                # Ô số phòng: 1 phòng → vị trí chuẩn như mẫu gốc.
                # Nhiều phòng → căn giữa CHÍNH XÁC giữa 2 nhãn (đo từ 2 ảnh crop độc lập,
                # sai lệch <1pt): nhãn "ROOM NO./(Số phòng)" kết thúc ~261pt,
                # nhãn "ROOM RATE/(Giá phòng)" bắt đầu ~441pt.
                # → Vùng vẽ 266–436pt, TÂM = 351pt, rộng 170pt
                #   (đủ ~8 phòng/dòng ở cỡ chữ nguyên vẹn 9.8pt → 24 phòng/3 dòng).
                rooms = [s.strip() for s in val.split(',') if s.strip()]
                RM_X0, RM_X1 = 266.0, 436.0
                RM_CX = (RM_X0 + RM_X1) / 2        # = 351.0
                RM_MAXW = RM_X1 - RM_X0            # = 170pt mỗi dòng
                def _wrap(items, fs):
                    lines=[]; cur=''
                    for it in items:
                        test = (cur + ', ' + it) if cur else it
                        if c.stringWidth(test, FONT, fs) <= RM_MAXW:
                            cur = test
                        else:
                            if cur: lines.append(cur)
                            cur = it
                    if cur: lines.append(cur)
                    return lines
                if len(rooms) <= 1:
                    c.drawString(x, H - bottom, val)
                else:
                    fs = SIZE
                    lines = _wrap(rooms, fs)
                    if len(lines) <= 3:
                        gap = fs + 1.6             # tới ~24 phòng: cỡ chữ 9.8pt nguyên vẹn
                    else:
                        gap = fs + 0.6             # 4 dòng sát nhau, vẫn nguyên cỡ chữ (~32 phòng)
                        while len(lines) > 4 and fs > 7:
                            fs -= 0.3              # chống tràn tuyệt đối cho case phi thực tế
                            lines = _wrap(rooms, fs)
                    c.setFont(FONT, fs)
                    for i, ln in enumerate(lines):
                        c.drawCentredString(RM_CX, H - bottom - i*gap, ln)
                    c.setFont(FONT, SIZE)
            else:
                maxw = MAXW.get(key)
                if key == 'special':
                    # Ô special: vẽ từ x=137.4, giới hạn mép phải bảng ~573 → rộng ~436pt.
                    # Thu nhỏ nhẹ nếu quá dài (hiếm), giữ nguyên baseline dòng in sẵn.
                    SP_MAXW = 573 - x
                    fs = SIZE
                    while fs > 7 and c.stringWidth(val, FONT, fs) > SP_MAXW:
                        fs -= 0.2
                    c.setFont(FONT, fs)
                    c.drawString(x, H - bottom, val)
                    c.setFont(FONT, SIZE)
                elif maxw:
                    fs = SIZE
                    while fs > 6 and c.stringWidth(val, FONT, fs) > maxw:
                        fs -= 0.3
                    c.setFont(FONT, fs)
                    c.drawString(x, H-bottom, val)
                    c.setFont(FONT, SIZE)
                else:
                    c.drawString(x, H-bottom, val)
        c.save(); buf.seek(0)
        base = PdfReader(io.BytesIO(tmpl_bytes))
        overlay = PdfReader(buf)
        page = base.pages[0]
        page.merge_page(overlay.pages[0])
        writer.add_page(page)
        count += 1
    out = io.BytesIO()
    writer.write(out)
    return out.getvalue(), count

# ── Chuẩn hoá số hộ chiếu (dùng khi khớp file visa với khách KBTT) ────────
def _norm_pp(p):
    """Chuẩn hóa số hộ chiếu."""
    if pd.isna(p): return ''
    s = str(p).strip().upper().replace(' ','')
    if s.endswith('.0'): s = s[:-2]
    return s


# ── UI ────────────────────────────────────────────────────────────────────

# Giao diện Neumorphism/soft UI — đơn sắc sáng, đổ bóng nổi-chìm
if not st.session_state.get("_app_scripts_injected"):
    st.session_state["_app_scripts_injected"] = True
    # Toàn bộ lớp giao diện Neumorphism (CSS + hoa anh đào nền + hiệu ứng chữ
    # + màn khởi động) gộp trong 1 lệnh st.iframe duy nhất, tiêm đúng 1 lần
    # mỗi phiên — mọi animation chỉ dùng transform/opacity (chạy trên GPU
    # compositor), không backdrop-filter, không chạy lại khi rerun.
    # ── Việt hoá chữ do Streamlit tự sinh (khung tải file, gợi ý ô nhập, lịch, nhãn truy cập) ─────────────────────
    # Script này được gắn vào <head> của TRANG CHA (xem _boot_script) chứ không chạy trong iframe: iframe tiêm một lần
    # bị gỡ ở lượt rerun kế tiếp nên MutationObserver tạo trong đó sẽ chết theo, còn script ở trang cha sống suốt phiên.
    # Chỉ đổi nội dung chữ / thuộc tính aria-label của nút, KHÔNG thay nút DOM của React; mọi phép đổi đều "lũy đẳng"
    # (chạy lại không đổi thêm) nên không gây vòng lặp. Streamlit đổi cấu trúc thì chỉ mất hiệu lực, không làm vỡ trang.
    _UI_FIX_JS = r'''
(function () {
    if (window.__tanUiFix) return;
    window.__tanUiFix = true;
    var D = document;
    var ATTR = {
        'Decrement': 'Giảm', 'Increment': 'Tăng', 'Choose date': 'Chọn ngày', 'Sidebar': 'Thanh bên',
        'Collapse sidebar': 'Thu gọn thanh bên', 'Expand sidebar': 'Mở thanh bên', 'file upload': 'Tải file lên',
        'Add files': 'Thêm file', 'Previous month': 'Tháng trước', 'Next month': 'Tháng sau', 'Next': 'Tiếp',
        'month': 'Chọn tháng', 'year': 'Chọn năm', 'Show/hide columns': 'Hiện/ẩn cột', 'Download as CSV': 'Tải về CSV',
        'Search': 'Tìm kiếm', 'Fullscreen': 'Toàn màn hình', 'Close fullscreen': 'Đóng toàn màn hình'
    };
    var TIP = {'Show/hide columns': 'Hiện/ẩn cột', 'Download as CSV': 'Tải về CSV', 'Search': 'Tìm kiếm',
               'Fullscreen': 'Toàn màn hình', 'Close fullscreen': 'Đóng toàn màn hình'};
    var WD = {Sunday: 'Chủ nhật', Monday: 'Thứ hai', Tuesday: 'Thứ ba', Wednesday: 'Thứ tư', Thursday: 'Thứ năm',
              Friday: 'Thứ sáu', Saturday: 'Thứ bảy'};
    var MO = {January: 1, February: 2, March: 3, April: 4, May: 5, June: 6, July: 7, August: 8, September: 9,
              October: 10, November: 11, December: 12};
    var DOW = ['CN', 'T2', 'T3', 'T4', 'T5', 'T6', 'T7'];
    var SEG = {day: 'ngày', month: 'tháng', year: 'năm'};

    function trAttr(v) {
        if (ATTR.hasOwnProperty(v)) return ATTR[v];
        var m;
        if ((m = /^Help for (.+)$/.exec(v))) return 'Trợ giúp: ' + m[1];
        if ((m = /^Remove (.+)$/.exec(v))) return 'Xoá ' + m[1];
        if ((m = /^(day|month|year), (.+)$/.exec(v))) return SEG[m[1]] + ', ' + m[2];
        if ((m = /^Choose date, ([A-Za-z]+) (\d{4})$/.exec(v)) && MO[m[1]]) return 'Chọn ngày, tháng ' + MO[m[1]] + ' năm ' + m[2];
        if ((m = /^(Today, )?([A-Za-z]+), ([A-Za-z]+) (\d{1,2}), (\d{4})( selected)?$/.exec(v)) && WD[m[2]] && MO[m[3]])
            return (m[1] ? 'Hôm nay, ' : '') + WD[m[2]] + ', ' + m[4] + ' tháng ' + MO[m[3]] + ', ' + m[5] + (m[6] ? ' (đang chọn)' : '');
        return v;
    }
    function setText(node, v) { if (node && node.nodeValue !== v) node.nodeValue = v; }
    function firstText(e) {
        for (var c = e.firstChild; c; c = c.nextSibling) { if (c.nodeType === 3 && c.nodeValue.trim()) return c; }
        return null;
    }
    function each(sel, fn, root) {
        (root || D).querySelectorAll(sel).forEach(function (e) { var t = firstText(e); if (t) fn(t, t.nodeValue.trim(), e); });
    }

    function fixAttrs() {
        D.querySelectorAll('[aria-label],[title]').forEach(function (e) {
            ['aria-label', 'title'].forEach(function (a) {
                var v = e.getAttribute(a);
                if (!v) return;
                var t = trAttr(v);
                if (t !== v) e.setAttribute(a, t);
            });
        });
    }
    function fixText() {
        each('[data-testid="stSkipToContent"]', function (t, s) { if (s === 'Skip to main content') setText(t, 'Bỏ qua tới nội dung chính'); });
        each('[data-testid="stFileUploaderDropzone"] button p, [data-testid="stFileUploaderDropzone"] button span',
             function (t, s) { if (s === 'Upload') setText(t, 'Chọn file'); });
        // dòng "100MB per file • XLS, XLSX" do React dựng thành NHIỀU nút chữ trong cùng một thẻ span → gộp vào nút đầu, xoá phần còn lại
        D.querySelectorAll('[data-testid="stFileUploaderDropzoneInstructions"] span').forEach(function (e) {
            var m = /^(?:Limit )?(\d+(?:\.\d+)?\s?[KMGT]?B) per file(?:\s*[•·]\s*([A-Za-z0-9 ,]+))?$/i.exec(e.textContent.trim());
            if (!m) return;
            var types = m[2] ? ' · ' + m[2].split(/\s*,\s*/).map(function (x) { return '.' + x.toLowerCase(); }).join(', ') : '';
            var nodes = [];
            for (var c = e.firstChild; c; c = c.nextSibling) { if (c.nodeType === 3) nodes.push(c); }
            if (!nodes.length) return;
            setText(nodes[0], 'hoặc kéo thả vào đây · tối đa ' + m[1] + '/file' + types);
            for (var i = 1; i < nodes.length; i++) setText(nodes[i], '');
        });
        each('[data-testid="InputInstructions"], [data-testid="InputInstructions"] *', function (t, s) {
            if (s === 'Press Enter to apply') setText(t, 'Nhấn Enter để áp dụng');
        });
        each('[data-testid="stTooltipContent"], [data-testid="stTooltipContent"] *', function (t, s) { if (TIP.hasOwnProperty(s)) setText(t, TIP[s]); });
        D.querySelectorAll('[data-testid="stDateInputCalendar"]').forEach(function (c) {
            c.querySelectorAll('th').forEach(function (th, i) {
                var t = firstText(th);
                if (t && DOW[i] && /^[A-Z]$/.test(t.nodeValue.trim())) setText(t, DOW[i]);
            });
            each('button[aria-label="month"], button[aria-label="Chọn tháng"]', function (t, s) { if (MO[s]) setText(t, 'Tháng ' + MO[s]); }, c);
            each('h2', function (t, s) {
                var m = /^(Choose date, )?([A-Za-z]+) (\d{4})$/.exec(s);
                if (m && MO[m[2]]) setText(t, (m[1] ? 'Chọn ngày, ' : '') + 'tháng ' + MO[m[2]] + ' năm ' + m[3]);
            }, c);
        });
        each('[role="listbox"] [role="option"]', function (t, s) { if (MO[s]) setText(t, 'Tháng ' + MO[s]); });
    }

    // ── Cấu trúc cho trình đọc màn hình (không đổi hình dáng): ngôn ngữ trang, tiêu đề thật, vùng điều hướng, mục đang mở ──
    function fixStructure() {
        var h = D.documentElement;
        if (h.getAttribute('lang') !== 'vi') h.setAttribute('lang', 'vi');
        // tên panel Tổng quan là mục cấp 2 (không nhảy cấp h1 → h3)
        [['.tan-h1', '1'], ['.section-label', '2'], ['.pan-t', '2']].forEach(function (p) {
            D.querySelectorAll(p[0]).forEach(function (e) {
                if (e.getAttribute('role') !== 'heading') e.setAttribute('role', 'heading');
                if (e.getAttribute('aria-level') !== p[1]) e.setAttribute('aria-level', p[1]);
            });
        });
        // biểu tượng Material trong HTML của app chỉ để trang trí: không để trình đọc đọc tên biểu tượng ("settings Cài đặt")
        D.querySelectorAll('.mi:not([aria-hidden])').forEach(function (e) { e.setAttribute('aria-hidden', 'true'); });
        var nav = D.querySelector('.st-key-nav');
        if (nav) {
            if (nav.getAttribute('role') !== 'navigation') nav.setAttribute('role', 'navigation');
            if (nav.getAttribute('aria-label') !== 'Điều hướng chính') nav.setAttribute('aria-label', 'Điều hướng chính');
        }
        ['dashboard', 'daily', 'regcard'].forEach(function (k) {
            var b = D.querySelector('.st-key-nav_' + k + ' button');
            if (!b) return;
            if (b.getAttribute('kind') === 'primary') { if (b.getAttribute('aria-current') !== 'page') b.setAttribute('aria-current', 'page'); }
            else if (b.hasAttribute('aria-current')) b.removeAttribute('aria-current');
        });
        // huy hiệu số cạnh "Xử lý hàng ngày" được vẽ bằng CSS (::after) nên trình đọc không biết nghĩa của nó → gắn nhãn
        var db = D.querySelector('.st-key-nav_daily button');
        if (db) {
            var m = /^["'](\d+)["']$/.exec(getComputedStyle(db, '::after').content || '');
            var lab = m ? 'Xử lý hàng ngày, đã xử lý ' + m[1] + ' khách' : null;
            if (lab && db.getAttribute('aria-label') !== lab) { db.setAttribute('aria-label', lab); db.setAttribute('title', 'Đã xử lý ' + m[1] + ' khách'); db.setAttribute('data-tan-badge', '1'); }
            else if (!lab && db.hasAttribute('data-tan-badge')) { db.removeAttribute('aria-label'); db.removeAttribute('title'); db.removeAttribute('data-tan-badge'); }
        }
    }

    function sweep() { fixAttrs(); fixText(); fixStructure(); }
    var pend = false;
    function sched() {
        if (pend) return;
        pend = true;
        (window.requestAnimationFrame || window.setTimeout)(function () { pend = false; try { sweep(); } catch (e) {} });
    }
    var mo = new MutationObserver(sched);
    mo.observe(D.body, {childList: true, subtree: true, characterData: true, attributes: true,
                        attributeFilter: ['aria-label', 'title', 'kind']});
    mo.observe(D.head, {childList: true, subtree: true, characterData: true});   // huy hiệu số nằm trong <style id="tan-badge-style">
    sched();
})();
'''

    _boot_script = """
<script>
(function(){
    var doc = window.parent.document;
    // Đặt theme NGAY từ khối này để màn chào không bị chớp sáng khi đang ở
    // chế độ tối (khối gán data-theme mỗi lần rerun chạy sau khối này)
    doc.documentElement.setAttribute('data-theme', '__GREET_THEME__');
    if (doc.getElementById('main-app-style')) return;
    var css = doc.createElement('style');
    css.id = 'main-app-style';
    css.textContent = `
    #MainMenu {visibility: hidden;}
    footer {visibility: hidden;}
    header[data-testid="stHeader"] {background: transparent;}

    /* ── Hệ màu (light mặc định) — khai báo ở html để lớp popover/dropdown
       render NGOÀI .stApp cũng kế thừa được, và khai báo lại ở .stApp vì
       khai báo trực tiếp trên phần tử luôn thắng giá trị kế thừa. ── */
    html, .stApp {
        --ease: cubic-bezier(0.4, 0, 0.2, 1);
        --bg: #f6f7fa; --surf: #ffffff; --surf2: #fafbfc;
        --line: #e7e9ef; --line2: #f0f2f6; --chip: #f2f4f8;
        --tx: #0f172a; --tx2: #475467; --tx3: #667085;
        --acc: #4f46e5; --acc2: #7c3aed;
        --ok: #0d9668; --warn: #d97706; --err: #dc2626; --info: #2563eb;
        /* màu CHỮ trên nền chip nhạt (đậm hơn màu nền/viền để đạt ≥4.5:1) */
        --ok-tx: #067a55; --warn-tx: #a14a06; --err-tx: #b91c1c;
        --sh: 0 1px 2px rgba(15,23,42,.05), 0 8px 24px rgba(15,23,42,.05);
        --sh-lg: 0 2px 6px rgba(15,23,42,.06), 0 14px 36px rgba(15,23,42,.09);
        --r-lg: 16px; --r-md: 12px; --r-sm: 8px; --r-pill: 999px;   /* bo góc theo bậc: khung ngoài 16 → ô 12 → dòng/ô nhập 8 */
        /* thang chữ (1 bộ duy nhất): 12 chỉ cho huy hiệu · 14 chữ phụ · 16 chữ chính/nút · 20 tiêu đề mục · 24 tiêu đề trang · 28 số liệu · 40 số lớn */
        --fs-xs: 12px; --fs-sm: 14px; --fs-md: 16px; --fs-lg: 20px; --fs-xl: 24px; --fs-2xl: 28px; --fs-3xl: 40px;
        --dash-gap: 24px;   /* khe giữa các ô ở Tổng quan (chuẩn 24–32px) */
        --ctl-bd: #818b9e;   /* viền điều khiển (ô nhập, nút phụ, khung tải file, expander): 3.4:1 trên nền trắng, 3.2:1 trên nền trang — WCAG 1.4.11 */
    }
    html[data-theme="dark"], html[data-theme="dark"] .stApp {
        --bg: #12151d; --surf: #1a1f2b; --surf2: #161b25;
        --line: #262d3b; --line2: #212734; --chip: #242b39;
        --tx: #eef2fa; --tx2: #a3adc2; --tx3: #8a94ab;
        --acc: #8b93f8; --acc2: #a78bfa;
        --ok: #34d399; --warn: #fbbf24; --err: #f87171; --info: #60a5fa;
        --ok-tx: #34d399; --warn-tx: #fbbf24; --err-tx: #f87171;
        --ctl-bd: #66708a;   /* viền ô nhập: ≥3:1 so với nền thẻ (#1a1f2b) và nền ô (#161b25) — WCAG 1.4.11 */
        --sh: 0 1px 2px rgba(0,0,0,.3), 0 10px 30px rgba(0,0,0,.32);
        --sh-lg: 0 2px 8px rgba(0,0,0,.35), 0 18px 44px rgba(0,0,0,.42);
    }
    .stApp {
        background-color: var(--bg);
        color: var(--tx);
        background-image: linear-gradient(rgba(246,247,250,.80), rgba(246,247,250,.93)),
                           url("__LIGHT_BG_DATA_URI__");
        background-size: cover; background-position: center center;
        background-repeat: no-repeat; background-attachment: fixed;
    }
    html[data-theme="dark"] .stApp {
        background-image: linear-gradient(rgba(18,21,29,.78), rgba(18,21,29,.92)),
                           url("__DARK_BG_DATA_URI__");
    }

    /* ── Sidebar ── */
    section[data-testid="stSidebar"] {
        background: var(--surf); border-right: 1px solid var(--line); box-shadow: none;
    }
    section[data-testid="stSidebar"] .stButton button {
        background: transparent; border: 1px solid transparent;
        border-radius: var(--r-sm);
        color: var(--tx2); font-weight: 600; text-align: left;
        justify-content: flex-start; padding: 0.5rem 0.6rem;
        box-shadow: none; transition: background 0.12s var(--ease), color 0.12s var(--ease);
    }
    section[data-testid="stSidebar"] .stButton button:hover {
        background: var(--chip); color: var(--tx);
    }
    section[data-testid="stSidebar"] .stButton button[kind="primary"] {
        background: linear-gradient(135deg, rgba(99,91,255,.12), rgba(167,139,250,.10)) !important;
        color: var(--tx) !important; font-weight: 700;
        border-color: rgba(120,110,250,.28) !important; box-shadow: none !important;
    }
    /* Icon mỗi mục nav nằm trong ô chip; mục đang mở thì chip đổi sang gradient */
    section[data-testid="stSidebar"] .stButton button [data-testid="stIconMaterial"] {
        background: var(--chip); border-radius: var(--r-sm); padding: 4px;
        width: 23px; height: 23px; display: inline-flex; align-items: center;
        justify-content: center; font-size: var(--fs-sm) !important; margin-right: 2px;
    }
    section[data-testid="stSidebar"] .stButton button[kind="primary"] [data-testid="stIconMaterial"] {
        background: linear-gradient(135deg, var(--acc), var(--acc2)); color: #fff;
    }
    /* Biểu tượng + nhãn 3 mục điều hướng thẳng cột trái (mặc định Streamlit căn giữa nội dung nút) */
    :is(.st-key-nav_dashboard, .st-key-nav_daily, .st-key-nav_regcard) button > div,
    :is(.st-key-nav_dashboard, .st-key-nav_daily, .st-key-nav_regcard) button > div > span {
        justify-content: flex-start !important; width: 100%;
    }
    /* Badge số bên phải mục nav (số điền động ở khối style tiêm mỗi lần rerun) */
    section[data-testid="stSidebar"] .stButton button::after {
        margin-left: auto; font-size: var(--fs-xs); font-weight: 700; color: var(--tx2);
        background: var(--chip); padding: 1px 7px; border-radius: var(--r-pill);
    }
    /* Khung nền cho cụm nút gạt giao diện (hàng cột duy nhất trong sidebar) */
    section[data-testid="stSidebar"] div[data-testid="stHorizontalBlock"] {
        background: var(--chip); border-radius: var(--r-md); padding: 3px; gap: 3px !important;
    }
    section[data-testid="stSidebar"] div[data-testid="stHorizontalBlock"] .stButton button {
        justify-content: center; text-align: center; padding: 0.36rem 0.2rem;
        font-size: var(--fs-xs); font-weight: 600; border: none;
    }
    section[data-testid="stSidebar"] div[data-testid="stHorizontalBlock"] .stButton button[kind="primary"] {
        background: var(--surf) !important; color: var(--tx) !important;
        border-color: transparent !important; box-shadow: 0 1px 3px rgba(15,23,42,.16) !important;
    }
    .sb-brand {padding: 0.1rem 0.3rem 0.9rem; border-bottom: 1px solid var(--line2); margin-bottom: 0.5rem;}
    .sb-mascot {background: linear-gradient(140deg,#ff8fb1,#c084fc); border-radius: var(--r-sm);
        padding: 4px; box-shadow: 0 4px 12px rgba(200,120,220,.35);}
    .sb-brand-title {color: var(--tx); font-weight: 700; font-size: var(--fs-md); letter-spacing: -.015em;}
    .sb-mascot {display:inline-block; width:22px; height:22px; vertical-align:-5px; margin-right:5px;
        animation: flowerSway 3.4s ease-in-out infinite;}
    .sb-mascot svg {width:100%; height:100%;}
    .sb-brand-sub {color: var(--tx3); font-size: var(--fs-sm); margin-top: 1px;}
    .sb-section {color: var(--tx3); font-size: var(--fs-sm); font-weight: 700;
        text-transform: uppercase; letter-spacing: 0.1em; padding: 0.8rem 0.55rem 0.3rem;}
    .sb-user {display:flex; align-items:center; gap:9px; padding-top:0.8rem;
        margin-top:0.5rem; border-top: 1px solid var(--line2);}
    .sb-av {width:28px; height:28px; border-radius:50%; flex-shrink:0; color:#0f172a;   /* chữ tối trên nền tím nhạt (≥5:1); chữ trắng chỉ ~2.8:1 */
        background: linear-gradient(135deg,#818cf8,#c084fc);
        display:flex; align-items:center; justify-content:center; font-size:var(--fs-xs); font-weight:700;}
    .sb-un {font-size: var(--fs-md); font-weight: 600; color: var(--tx);}
    .sb-ur {font-size: var(--fs-sm); color: var(--tx3);}
    @keyframes flowerSway {
        0%, 100% {transform: rotate(-8deg);}
        50%      {transform: rotate(8deg);}
    }

    /* ── Nội dung hiện dần so le sau khi màn chào tan ── */
    @keyframes tanReveal {
        from {opacity: 0; transform: translateY(10px);}
        to   {opacity: 1; transform: none;}
    }
    .tan-rv {opacity: 0; animation: tanReveal 0.42s var(--ease) forwards;}

    /* ── Chuyển màn mượt khi đổi công cụ (sidebar) — TRƯỚC đây đổi công cụ là
       cắt cứng, không có hiệu ứng gì, khác hẳn màn chào mượt mà lúc mở web.
       Lớp .tan-page-in được JS thêm vào mỗi khi menu thực sự đổi (xem khối
       script ở cuối app.py) — chỉ 1 lần mờ+trượt nhẹ, không so le từng khối
       như màn chào vì lặp lại mỗi cú click sẽ thấy chậm/rườm. */
    @keyframes tanPageIn {
        from {opacity: 0; transform: translateY(7px);}
        to   {opacity: 1; transform: none;}
    }
    .tan-page-in {animation: tanPageIn 0.26s var(--ease);}
    @media (prefers-reduced-motion: reduce) {
        .tan-page-in {animation: none !important;}
    }

    /* ── Top bar: breadcrumb + trạng thái ── */
    .tan-topbar {
        display: flex; align-items: center; gap: 8px; flex-wrap: wrap;
        font-size: var(--fs-sm); color: var(--tx); padding: 0.15rem 0 0.15rem;
    }
    /* Thanh top bar: nền liền khối + viền dưới, tràn ra sát 2 mép khung nội dung */
    /* Khung nội dung có padding 4.6rem trên / 1.5rem hai bên — kéo âm đúng bằng đó
       để thanh chạy sát mép, cộng width bù lại phần margin âm hai bên.
       (lề trong của thanh đặt riêng ở khối "Bố cục" bên dưới: 12×16px) */
    .st-key-tan_topbar {
        background: var(--surf); border-bottom: 1px solid var(--line);
        margin: -4.6rem -1.5rem 1.1rem !important; width: calc(100% + 3rem) !important;
        max-width: none !important;
    }
    /* Nút "Xuất báo cáo" trên thanh là nút phụ (nút chính là Xử lý hàng ngày) */
    .st-key-tb_report_dl button, .st-key-tb_report_off button {
        background: var(--surf) !important; color: var(--tx) !important;
        border: 1px solid var(--ctl-bd) !important; box-shadow: none !important;
        font-weight: 600;
    }
    .tan-crumb {color: var(--tx3);}
    .tan-sep {color: var(--tx3); opacity: .6;}
    .tan-topbar-r {margin-left: auto; display: flex; align-items: center; gap: 7px;}
    .tan-h1 {font-size: var(--fs-xl); font-weight: 700; letter-spacing: -.03em; color: var(--tx);}
    .tan-h1sub { font-weight: 400;font-size: var(--fs-sm); color: var(--tx3); margin: 2px 0 1.5rem;}

    /* ── Ô số liệu nhỏ: nằm ngang, 2 ô xếp chồng cạnh thẻ hero (cao bằng đúng hero) ── */
    .tan-kpis {display: grid; grid-template-rows: 1fr 1fr; gap: var(--dash-gap);}
    .tan-kpi {display: flex; align-items: center; gap: 14px; padding: 0 20px; background: var(--surf);
        border: 1px solid var(--line); border-radius: var(--r-md); box-shadow: var(--sh);}
    .tan-kpi-m {flex: 1; min-width: 0;}
    .kpi-lab {font-size: var(--fs-sm); color: var(--tx2); font-weight: 600;}
    .kpi-ic {flex: none; width: 40px; height: 40px; border-radius: var(--r-md); display: inline-flex;
        align-items: center; justify-content: center; font-size: var(--fs-md); background: var(--chip);}
    .kpi-ic.err {background: rgba(239,68,68,.14);}
    .kpi-ic.ok {background: rgba(16,185,129,.14);}
    .kpi-ic.acc {background: rgba(99,91,240,.14);}
    .kpi-val {font-size: var(--fs-2xl); font-weight: 700; letter-spacing: -.035em; line-height: 1;
        margin-left: auto; color: var(--tx); font-variant-numeric: tabular-nums;}
    .kpi-val.err {color: var(--err);}
    .kpi-sub {font-size: var(--fs-sm); color: var(--tx3); font-weight: 400; margin-top: 2px;}

    /* ── Panel (thẻ có tiêu đề + danh sách dòng) ── */
    .pan-h {display: flex; align-items: center; gap: 8px; padding-bottom: .55rem;
        margin-bottom: .5rem; border-bottom: 1px solid var(--line2);}
    .pan-t {font-size: var(--fs-md); font-weight: 700; letter-spacing: -.015em; color: var(--tx);}
    .pan-row {display: flex; align-items: center; gap: 8px; flex-wrap: wrap; font-size: var(--fs-sm);}
    .pan-task {display: flex; align-items: center; gap: 9px; padding: .62rem .1rem;
        font-size: var(--fs-md); border-bottom: 1px solid var(--line2);}
    .pan-task:last-of-type {border-bottom: 0;}
    .pan-time {margin-left: auto; font-size: var(--fs-sm); color: var(--tx3); font-weight: 400;
        font-variant-numeric: tabular-nums;}
    .pan-rt {color: var(--tx); font-weight: 600;}
    .pan-mut {font-size: var(--fs-sm); color: var(--tx3); font-weight: 400;}
    .pan-line {display: flex; align-items: center; justify-content: space-between;
        gap: 10px; padding: .48rem 0; font-size: var(--fs-sm); color: var(--tx2);
        border-bottom: 1px solid var(--line2);}
    .pan-line:last-child {border-bottom: 0;}
    .pan-v {font-weight: 700; color: var(--tx); font-variant-numeric: tabular-nums;}
    .pan-empty {font-size: var(--fs-sm); color: var(--tx3); line-height: 1.55; padding: .3rem 0 .7rem;}
    .pan-foot {margin-top: auto; padding-top: .35rem;}
    /* Hộp cảnh báo trong panel (đúng kiểu ô nhắc việc của bản dựng) */
    .pan-al {display: flex; gap: 9px; padding: .6rem .65rem; border-radius: var(--r-sm);
        margin-bottom: .45rem; border: 1px solid;}
    .pan-al.r {background: rgba(239,68,68,.10); border-color: rgba(239,68,68,.26);}
    .pan-al.a {background: rgba(245,158,11,.10); border-color: rgba(245,158,11,.26);}
    .pan-al-ic {font-size: var(--fs-sm); line-height: 1.2;}
    .pan-al-t {font-size: var(--fs-md); font-weight: 600; color: var(--tx); line-height: 1.35;}
    .pan-al-m {font-size: var(--fs-sm); color: var(--tx3); margin-top: 2px; line-height: 1.35;}

    /* ── Nhãn mục ── */
    .section-label {
        font-size: var(--fs-lg); font-weight: 700; color: var(--tx);
        letter-spacing: -.01em; margin-bottom: 0.75rem; display: flex; align-items: center;
    }
    .section-label .mi {font-size: var(--fs-2xl); margin-right: 8px; color: var(--acc);}

    /* ── Thẻ nội dung (st.container(border=True)) ──
       Bản Streamlit này KHÔNG còn testid "stVerticalBlockBorderWrapper";
       khối có viền là stVerticalBlock mang thêm thuộc tính overflow (các khối
       thường không có). Giữ cả selector cũ cho bản Streamlit đời trước. */
    div[data-testid="stVerticalBlock"][overflow],
    div[data-testid="stVerticalBlockBorderWrapper"] {
        background: var(--surf); border: 1px solid var(--line) !important;
        border-radius: var(--r-md) !important; box-shadow: var(--sh);
        transition: box-shadow 0.15s var(--ease);
    }
    div[data-testid="stVerticalBlock"][overflow]:hover,
    div[data-testid="stVerticalBlockBorderWrapper"]:hover {box-shadow: var(--sh-lg);}

    /* ── Thẻ HERO (ảnh mèo làm nền, phủ tối dần để chữ luôn nổi) ── */
    .tan-hero {
        position: relative; overflow: hidden; color: #fff;
        border-radius: var(--r-lg); padding: 1.15rem 1.35rem;
        min-height: 200px; display: flex; flex-direction: column; justify-content: center;
        background-image: linear-gradient(100deg, rgba(22,18,48,.95) 0%, rgba(34,26,66,.74) 46%, rgba(48,36,84,.26) 100%),
                           url("__LIGHT_BG_DATA_URI__");
        background-size: cover, cover; background-position: center, center right;
        box-shadow: 0 12px 32px rgba(30,25,70,.28);
        container-type: inline-size;   /* để @container đổi lưới ô con theo bề rộng thẻ */
    }
    html[data-theme="dark"] .tan-hero {
        background-image: linear-gradient(100deg, rgba(16,14,32,.95) 0%, rgba(26,22,50,.74) 46%, rgba(40,32,72,.24) 100%),
                           url("__DARK_BG_DATA_URI__");
        box-shadow: 0 14px 36px rgba(0,0,0,.45);
    }
    .tan-hero-lab {font-size: var(--fs-sm); font-weight: 600; opacity: .88;}
    .tan-hero-val {font-size: var(--fs-3xl); font-weight: 700; letter-spacing: -.04em; line-height: 1; margin-top: .35rem;}
    .tan-hero-sub {font-size: var(--fs-sm); opacity: .85; font-weight: 400; margin-top: .45rem;}
    .tan-hero-split {display: grid; grid-template-columns: minmax(0, 1fr) minmax(0, 1fr) auto auto; gap: 1rem;   /* Check-in, Check-out rộng theo chữ (mỗi dòng QT/VN không bị gãy) */
        margin-top: .9rem; padding-top: .75rem; border-top: 1px solid rgba(255,255,255,.22);}
    @container (max-width: 470px) {.tan-hero-split {grid-template-columns: repeat(2, minmax(0, 1fr));}}
    .tan-hero-ks {font-size: var(--fs-sm); opacity: .8; font-weight: 400; margin-top: 1px; overflow-wrap: anywhere;}
    .tan-hero-k {font-size: var(--fs-sm); opacity: .82; font-weight: 600;}
    .tan-hero-v {font-size: var(--fs-lg); font-weight: 700; margin-top: 1px; letter-spacing: -.02em;}

    /* ── Chip trạng thái ── */
    .tan-chip {display:inline-block; font-size: var(--fs-xs); font-weight: 600; padding:2px 8px;
        border-radius: var(--r-pill); background: var(--chip); color: var(--tx2);}
    .tan-chip.ok {background: rgba(16,185,129,.14); color: var(--ok-tx);}
    .tan-chip.warn {background: rgba(245,158,11,.15); color: var(--warn-tx);}
    .tan-chip.err {background: rgba(239,68,68,.13); color: var(--err-tx);}

    /* ── Ô nhập ── */
    [data-testid="stTextInputRootElement"],
    [data-testid="stTextAreaRootElement"],
    [data-testid="stNumberInputContainer"] {
        background: var(--surf2) !important; border-radius: var(--r-md) !important;
    }
    .stTextInput input, .stNumberInput input, .stTextArea textarea {
        background: var(--surf2) !important; border: 1px solid var(--line) !important;
        border-radius: var(--r-md) !important; color: var(--tx) !important;
        box-shadow: none !important; transition: border-color 0.12s var(--ease), box-shadow 0.12s var(--ease);
    }
    .stTextInput input:focus, .stNumberInput input:focus, .stTextArea textarea:focus {
        border-color: var(--acc) !important;
        box-shadow: 0 0 0 3px rgba(99,91,240,.16) !important;
    }
    div[data-testid="stNumberInput"] button {border: none; background: transparent; color: var(--tx2) !important;}
    [data-testid="stNumberInputStepDown"], [data-testid="stNumberInputStepUp"],
    button[aria-label="Open"], button[aria-label="Show password"], button[aria-label="Hide password"] {
        color: var(--tx2) !important;
    }
    div[data-testid="stSelectbox"] [role="group"] {
        background: var(--surf2) !important; border-radius: var(--r-md) !important;
    }
    div[data-testid="stSelectbox"] input[role="combobox"] {color: var(--tx) !important;}
    div:has(> [role="listbox"]) {background: var(--surf) !important;}
    [role="option"] {color: var(--tx) !important;}
    [role="option"][aria-selected="true"], [role="option"]:hover {background: var(--chip) !important;}
    [data-testid="stWidgetLabel"] p {color: var(--tx2) !important; font-weight: 600 !important; font-size: var(--fs-sm) !important;}

    /* ── st.date_input: khung ô nhập của BaseWeb hardcode nền sáng
       (rgb(237,240,245)), không kế thừa theme — vẫn trắng dù đã bật tối. ── */
    [data-testid="stDateInput"] [data-baseweb="input"] {
        background: var(--surf2) !important; border: 1px solid var(--line) !important;
        border-radius: var(--r-md) !important;
    }
    [data-testid="stDateInputField"] {
        background: transparent !important; color: var(--tx) !important;
        caret-color: var(--tx) !important;
    }
    [data-testid="stDateInputField"]::placeholder {color: var(--tx3) !important;}
    /* Lịch chọn ngày hiện trong portal NGOÀI .stApp — không kế thừa biến màu
       của .stApp nên khai báo riêng ở đây (giống khối html[data-theme] khác).
       Khung popover bọc ngoài lịch cũng hardcode nền sáng — sửa luôn. */
    [data-baseweb="popover"] {background: var(--surf) !important;}
    div[data-baseweb="calendar"] {background: var(--surf) !important; color: var(--tx) !important;}
    /* Thanh "‹ Tháng Năm ›" và hàng tên thứ (Su Mo Tu...) là 2 div thường,
       không có data-baseweb riêng — cũng bị hardcode nền sáng như trên. */
    div[data-baseweb="calendar"] div:has(> button[aria-label="Previous month."]),
    div[data-baseweb="calendar"] div[role="presentation"] {
        background: var(--surf) !important; color: var(--tx) !important;
    }
    div[data-baseweb="calendar"] [role="presentation"] {color: var(--tx2) !important;}
    div[data-baseweb="calendar"] button {color: var(--tx) !important; background: transparent !important;}
    div[data-baseweb="calendar"] button[aria-disabled="true"] {color: var(--tx3) !important;}
    /* Ô trống đầu/cuối lưới (ngày thuộc tháng trước/sau) là gridcell RỖNG
       (không có div con chứa số) — tự vẽ nền bằng ::after màu sáng hardcode.
       Chỉ nhắm đúng ô rỗng (:empty) — ô có số (kể cả ô đang chọn, cũng vẽ
       vòng tròn tô màu bằng ::after) phải giữ nguyên, không bị vạ lây. */
    div[data-baseweb="calendar"] [role="gridcell"]:empty::after {background: transparent !important;}

    /* ── st.code(): nền pre/code hardcode sáng, không kế thừa theme ── */
    [data-testid="stCode"] pre {background: var(--surf2) !important; border: 1px solid var(--line) !important;}
    [data-testid="stCode"] code {color: var(--tx) !important;}
    /* Nút "Copy to clipboard" nổi góc trên code block: khung bọc nút cũng
       hardcode nền sáng (nút tự thân trong suốt nên trước đó không thấy). */
    div:has(> [data-testid="stElementToolbarButton"]) {background: var(--surf2) !important;}
    [data-testid="stElementToolbarButton"] svg {color: var(--tx2) !important;}
    div[data-baseweb="calendar"] div[aria-selected="true"] button {
        background: var(--acc) !important; color: #fff !important;
    }

    /* ── Tải file ── */
    div[data-testid="stFileUploader"] {
        background: var(--surf2); border: 1px dashed var(--ctl-bd); border-radius: var(--r-md);
        padding: 0.5rem; box-shadow: none;
        transition: border-color 0.12s var(--ease);
    }
    div[data-testid="stFileUploader"]:hover {border-color: var(--acc);}
    /* Lưới 2 × 2 ô tải file ở Xử lý hàng ngày: 2 ô cùng hàng luôn cao bằng nhau (ô đã chọn file không thấp hơn ô trống bên cạnh) */
    .st-key-daily_upl [data-testid="stColumn"] > [data-testid="stVerticalBlock"] {height: 100%;}
    .st-key-daily_upl [data-testid="stColumn"] [data-testid="stElementContainer"]:has(> [data-testid="stFileUploader"]) {
        flex: 1 1 auto; display: flex; flex-direction: column;}
    .st-key-daily_upl [data-testid="stFileUploader"] {flex: 1 1 auto;}
    div[data-testid="stFileUploader"] section {background: transparent; border: none;}
    div[data-testid="stFileUploader"] button {
        background: var(--surf) !important; color: var(--tx) !important;
        border: 1px solid var(--ctl-bd) !important; box-shadow: none !important;
        border-radius: var(--r-sm) !important; font-weight: 600;
    }

    /* ── Nút ── */
    div[data-testid="stMainBlockContainer"] .stButton button, .stDownloadButton button {
        border-radius: var(--r-md); font-weight: 600; border: 1px solid var(--ctl-bd);
        background: var(--chip); color: var(--tx);
        box-shadow: none;
        transition: background 0.12s var(--ease), border-color 0.12s var(--ease), transform 0.1s var(--ease);
    }
    div[data-testid="stMainBlockContainer"] .stButton button:hover, .stDownloadButton button:hover {
        background: var(--line); border-color: var(--ctl-bd);
    }
    div[data-testid="stMainBlockContainer"] .stButton button:active, .stDownloadButton button:active {
        transform: scale(0.985);
    }
    div[data-testid="stMainBlockContainer"] .stButton button[kind="primary"], .stDownloadButton button {
        background: linear-gradient(135deg, var(--acc), var(--acc2));
        color: #ffffff; border: none;
        box-shadow: 0 6px 18px rgba(99,91,240,.32);
    }
    div[data-testid="stMainBlockContainer"] .stButton button[kind="primary"]:hover, .stDownloadButton button:hover {
        filter: brightness(1.06); background: linear-gradient(135deg, var(--acc), var(--acc2));
    }
    /* Giao diện tối: nền nút là tím nhạt nên chữ phải tối (6.5:1) thay vì trắng (2.75:1) */
    html[data-theme="dark"] div[data-testid="stMainBlockContainer"] .stButton button[kind="primary"] *,
    html[data-theme="dark"] .stDownloadButton button * {color: #0f172a !important;}

    /* ── Metric ── */
    div[data-testid="stMetric"] {
        background: var(--surf); border: 1px solid var(--line); border-radius: var(--r-md);
        padding: 12px 16px; box-shadow: var(--sh);
        transition: box-shadow 0.15s var(--ease);
    }
    div[data-testid="stMetric"]:hover {box-shadow: var(--sh-lg);}
    div[data-testid="stMetricValue"], div[data-testid="stMetricValue"] * {
        font-weight: 700 !important; color: var(--tx) !important; letter-spacing: -.03em;
        font-variant-numeric: tabular-nums;
    }
    div[data-testid="stMetricLabel"], div[data-testid="stMetricLabel"] * {
        font-size: var(--fs-xs) !important; color: var(--tx2) !important; font-weight: 600 !important;
    }

    /* ── Cảnh báo ── */
    div[data-testid="stAlert"] {border-radius: var(--r-md); border: 1px solid transparent;}

    /* ── Form / expander / bảng ── */
    div[data-testid="stForm"] {
        background: var(--surf); border: 1px solid var(--line);
        border-radius: var(--r-md); padding: 1rem 1.1rem; box-shadow: var(--sh);
    }
    div[data-testid="stExpander"] {background: var(--surf); border-radius: var(--r-md);}
    /* Streamlit tô nền xám sáng cho summary khi expander ĐANG MỞ — ở chế độ tối
       thành chữ trắng trên nền sáng, không đọc được. Ép trong suốt cả 2 trạng thái. */
    div[data-testid="stExpander"] summary,
    div[data-testid="stExpander"] details[open] > summary {
        color: var(--tx) !important; background: transparent !important;
    }
    div[data-testid="stDataFrame"] {
        border-radius: var(--r-md); overflow: hidden; border: 1px solid var(--line);
    }

    /* ── Chữ nền tối: ép màu cho phần Streamlit tự đặt màu tĩnh ── */
    html[data-theme="dark"] .stApp p, html[data-theme="dark"] .stApp span,
    html[data-theme="dark"] .stApp label, html[data-theme="dark"] .stApp li,
    html[data-theme="dark"] .stApp h1, html[data-theme="dark"] .stApp h2,
    html[data-theme="dark"] .stApp h3, html[data-theme="dark"] .stApp h4,
    html[data-theme="dark"] [data-testid="stMarkdownContainer"] {color: var(--tx);}
    html[data-theme="dark"] [data-testid="stCaptionContainer"],
    html[data-theme="dark"] [data-testid="stCaptionContainer"] * {color: var(--tx3) !important;}
    html[data-theme="dark"] [data-testid="stCheckbox"] label,
    html[data-theme="dark"] [data-testid="stRadio"] label {color: var(--tx) !important;}
    /* Thẻ hero luôn nền tối nên chữ bên trong luôn trắng ở cả 2 chế độ */
    .tan-hero, .tan-hero * {color: #fff !important;}

    /* ── Giao diện tối: bảng màu riêng cho các thành phần Streamlit tự vẽ ──
       Giao diện tối của app chỉ là lớp CSS phủ lên chủ đề SÁNG gốc của Streamlit (config.toml: base="light"),
       nên thành phần nào Streamlit tự tô màu vẫn mang nền sáng của chủ đề gốc, trong khi chữ đã bị ép sang
       màu sáng ở trên. Streamlit 1.67 còn đổi nền hộp thông báo từ trong suốt sang pastel ĐẶC (#F1FBF6,
       #EDF5FF, #FFFAE5, #FFF1F2) → chữ sáng trên nền pastel, độ tương phản ~1:1 (không đọc được).
       Khai báo màu tường minh cho từng thành phần để không phụ thuộc phiên bản Streamlit. */
    /* Hộp thông báo (st.success/info/warning/error/exception): nền tối pha màu theo loại + viền mảnh
       (viền = bóng trong để không đổi chiều cao hộp), chữ sáng, icon theo màu loại. Ngoài màu, mỗi loại
       còn có icon riêng và nội dung chữ nên không dựa vào màu để truyền nghĩa. */
    html[data-theme="dark"] [data-testid="stAlertContainer"] {color: var(--tx) !important;}
    html[data-theme="dark"] [data-testid="stAlertContainer"] pre {border-color: var(--line) !important;}
    html[data-theme="dark"] [data-testid="stAlertContainer"]:has([data-testid="stAlertContentSuccess"]) {
        background: rgba(52,211,153,.12) !important; box-shadow: inset 0 0 0 1px rgba(52,211,153,.32);}
    html[data-theme="dark"] [data-testid="stAlertContainer"]:has([data-testid="stAlertContentInfo"]) {
        background: rgba(96,165,250,.12) !important; box-shadow: inset 0 0 0 1px rgba(96,165,250,.32);}
    html[data-theme="dark"] [data-testid="stAlertContainer"]:has([data-testid="stAlertContentWarning"]) {
        background: rgba(251,191,36,.12) !important; box-shadow: inset 0 0 0 1px rgba(251,191,36,.32);}
    html[data-theme="dark"] [data-testid="stAlertContainer"]:has([data-testid="stAlertContentError"]) {
        background: rgba(248,113,113,.13) !important; box-shadow: inset 0 0 0 1px rgba(248,113,113,.34);}
    html[data-theme="dark"] [data-testid="stAlertContainer"]:has([data-testid="stAlertContentSuccess"]) [data-testid="stAlertDynamicIcon"] {color: var(--ok) !important;}
    html[data-theme="dark"] [data-testid="stAlertContainer"]:has([data-testid="stAlertContentInfo"]) [data-testid="stAlertDynamicIcon"] {color: var(--info) !important;}
    html[data-theme="dark"] [data-testid="stAlertContainer"]:has([data-testid="stAlertContentWarning"]) [data-testid="stAlertDynamicIcon"] {color: var(--warn) !important;}
    html[data-theme="dark"] [data-testid="stAlertContainer"]:has([data-testid="stAlertContentError"]) [data-testid="stAlertDynamicIcon"] {color: var(--err) !important;}
    /* Chú giải (tooltip) của dấu ? ở widget: nền sáng + chữ sáng → không đọc được */
    html[data-theme="dark"] [data-testid="stTooltipContent"] {
        background: var(--surf2) !important; color: var(--tx) !important; box-shadow: inset 0 0 0 1px var(--line);}
    /* Thanh tiến độ: phần chưa chạy là vệt gần trắng */
    html[data-theme="dark"] [data-testid="stProgressBarTrack"] {background: var(--line) !important;}
    /* Vòng xoay st.spinner: cung xoay lấy màu chữ gốc (#3d4451) → xám tối trên nền tối (1.6:1), gần như vô hình */
    html[data-theme="dark"] [data-testid="stSpinner"] span > span {
        border-color: rgba(238,242,250,.22) !important; border-top-color: var(--acc) !important;}
    /* Chip tên file vừa chọn trong ô tải file: nền xám sáng → nền chip tối, chữ rõ */
    html[data-theme="dark"] [data-testid="stFileChip"] {background: var(--chip) !important;}
    html[data-theme="dark"] [data-testid="stFileChipName"] {color: var(--tx) !important;}
    html[data-theme="dark"] [data-testid="stFileChipName"] + div {color: var(--tx2) !important;}
    /* Chú thích (st.caption): Streamlit hạ độ đục xuống 0.6 → chữ #8a94ab thành ~2.8:1; để đủ rõ thì trả về 1 */
    html[data-theme="dark"] [data-testid="stCaptionContainer"] {opacity: 1;}
    /* Bảng st.dataframe vẽ bằng canvas theo chủ đề sáng gốc nên CSS màu không với tới: đảo màu cả vùng lưới
       (nền sáng → tối, chữ tối → sáng) rồi xoay sắc độ 180° để các màu đỏ/vàng/xanh giữ nguyên sắc. */
    html[data-theme="dark"] [data-testid="stDataFrameResizable"] {filter: invert(1) hue-rotate(180deg);}
    /* Biểu tượng mục điều hướng đang mở: ô nền tím nhạt ở giao diện tối nên glyph phải tối (như nút chính) */
    html[data-theme="dark"] section[data-testid="stSidebar"] .stButton button[kind="primary"] [data-testid="stIconMaterial"] {color: #0f172a !important;}
    /* Popover (vd. "Tải riêng từng file"): khung nội dung nằm trong portal NGOÀI .stApp, nền sáng của chủ đề gốc → nền thẻ */
    html[data-theme="dark"] [data-testid="stPopoverBody"] {background: var(--surf) !important; color: var(--tx) !important; border: 1px solid var(--line) !important;}
    /* Viền ô nhập: Streamlit giữ viền "gần trắng" #EDF0F5 của chủ đề sáng (1.14:1 ở nền sáng — gần như vô hình; ở nền tối
       thành đường trắng chói). Đổi sang xám xanh ≥3:1 cho CẢ HAI chế độ; trạng thái focus (viền màu chủ đạo) giữ nguyên nhờ :not(:focus-within). */
    :is([data-testid="stTextInputRootElement"], [data-testid="stTextAreaRootElement"],
        [data-testid="stNumberInputContainer"], [data-testid="stDateInputField"]):not(:focus-within) {border-color: var(--ctl-bd) !important;}
    /* Expander: viền #D5DAE4 của chủ đề sáng (1.4:1) → cùng màu viền điều khiển ≥3:1; đường kẻ ngăn bên trong giữ màu nhạt của thẻ */
    [data-testid="stExpander"] details {border-color: var(--ctl-bd) !important;}
    html[data-theme="dark"] [data-testid="stExpanderDetails"] {border-top-color: var(--line) !important;}
    /* Lịch chọn ngày (st.date_input): Streamlit mới không còn dùng BaseWeb nên các quy tắc div[data-baseweb="calendar"]
       ở trên hết tác dụng — khung lịch (nằm trong portal NGOÀI .stApp) vẫn nền sáng + chữ tối của chủ đề gốc */
    html[data-theme="dark"] [data-testid="stDateInputCalendar"] {background: var(--surf) !important; color: var(--tx) !important;}
    html[data-theme="dark"] [data-testid="stDateInputCalendar"] :is(h2, th, button, [role="button"]) {color: var(--tx) !important;}
    html[data-theme="dark"] [data-testid="stDateInputCalendar"] [role="button"][data-outside-month] {color: var(--tx3) !important;}
    html[data-theme="dark"] [data-testid="stDateInputCalendar"] [role="button"][data-selected] {background: var(--acc) !important; color: #0f172a !important;}
    /* Các popup của bảng (menu cột bấm ⋮, Statistics, Format, Show/hide columns) cũng nền sáng + chữ tối. Nội dung
       của chúng là DOM thường (chữ + biểu tượng + vạch ngăn + ô tick) nên đảo màu phần nội dung thay vì dò từng
       phần tử; khung ngoài tô riêng để bóng đổ không bị đảo thành quầng sáng. Chọn theo tiền tố/hậu tố testid
       để popup mới cùng họ cũng được phủ. */
    html[data-theme="dark"] [data-testid^="stDataFrame"][data-testid$="Menu"] {background: var(--surf) !important; border-color: var(--line) !important;}
    html[data-theme="dark"] [data-testid^="stDataFrame"][data-testid$="Menu"] > * {filter: invert(1) hue-rotate(180deg);}
    /* Xem bảng toàn màn hình (nút ⛶): khung phủ kín màn hình mang nền sáng của chủ đề gốc */
    html[data-theme="dark"] [data-testid="stFullScreenFrame"]:has([aria-label="Close fullscreen"], [aria-label="Đóng toàn màn hình"]) {background: var(--surf) !important;}
    /* "Xuất báo cáo" trên thanh trên là nút PHỤ (nền --surf, có viền): quy tắc "chữ tối cho nút tải" ở trên là
       dành cho nút chính nền tím nhạt, áp vào đây thành chữ tối trên nền tối (1.08:1) — trả về chữ sáng */
    html[data-theme="dark"] .st-key-tb_report_dl button, html[data-theme="dark"] .st-key-tb_report_dl button * {color: var(--tx) !important;}

    /* ── Bố cục ── */
    div[data-testid="stMainBlockContainer"] {max-width: 1320px; padding: 4.6rem 1.5rem 2.5rem;}
    section[data-testid="stSidebar"] {width: 252px !important; min-width: 252px !important;}
    /* Thu gọn thanh bên phải NHẢ chỗ: luật 252px ở trên giữ nguyên bề rộng cả khi đã thu gọn nên cột trống 252px
       vẫn chiếm chỗ, nút thu gọn không có tác dụng (nội dung không rộng ra). */
    section[data-testid="stSidebar"][data-collapsed="true"] {width: 0 !important; min-width: 0 !important; border-right-width: 0 !important;}
    /* Khe giữa các cột/thẻ ngang = 16px (lưới 4px; trùng khe dọc mặc định của Streamlit) */
    [data-testid="stMain"] div[data-testid="stHorizontalBlock"] {gap: 1rem;}
    /* Lề trong thẻ có viền: lề ngoài PHẢI lớn hơn khe giữa các phần tử (16px) thì nhóm mới tách rõ —
       khung trang 32px · thẻ con 24px · thanh trên 12×16px (spacing-principles: outer padding > inner gap). */
    div[data-testid="stVerticalBlock"][overflow] {
        padding: 24px !important; display: flex; flex-direction: column;
    }
    div[data-testid="stVerticalBlock"][overflow]:has(.tan-h1) {padding: 32px !important;}
    div[data-testid="stVerticalBlock"][overflow].st-key-tan_topbar {padding: 12px 16px !important;}
    /* Link "Xem tất cả" ở đầu panel: nút nhưng nhìn như link, đúng bản dựng */
    .st-key-dash_seeall button {
        background: transparent !important; border: none !important; box-shadow: none !important;
        color: var(--acc) !important; font-size: var(--fs-sm) !important; font-weight: 600 !important;
        padding: 0 !important; justify-content: flex-end !important; min-height: 44px !important;   /* vùng bấm ≥44px */
    }
    .st-key-dash_seeall button > div {justify-content: flex-end !important; width: 100%;}
    .st-key-dash_seeall button:hover {background: transparent !important; text-decoration: underline;}
    /* Chân panel tiến độ nằm liền sát danh sách (2 panel cùng hàng đã cao bằng nhau nên không cần ghim đáy) */
    .st-key-dash_tasks > div[data-testid="stElementContainer"]:last-child {margin-top: 0.5rem;}

    /* ── Tổng quan: lưới 2 cột, khe 24px, lề khung ngoài 32px ──
       Hàng 1 là MỘT khối HTML (lưới CSS) nên thẻ hero và cụm 2 ô số liệu luôn cao bằng nhau, cạnh dưới
       thẳng hàng; hàng 2 là 2 cột Streamlit cùng độ rộng nên rãnh dọc trùng hàng 1. */
    div[data-testid="stVerticalBlock"][overflow]:has(.tan-row1) {padding: 2rem !important;}
    .tan-row1 {display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: var(--dash-gap);
        margin-bottom: 1rem;}   /* bù margin-bottom -16px mặc định của stMarkdownContainer */
    div[data-testid="stHorizontalBlock"]:has(.st-key-dash_tasks) {gap: var(--dash-gap) !important; margin-top: 0.5rem;}
    div[data-testid="stHorizontalBlock"]:has(.st-key-dash_tasks) > div[data-testid="stColumn"] {
        flex: 1 1 calc(50% - var(--dash-gap) / 2) !important; width: calc(50% - var(--dash-gap) / 2) !important;
        min-width: calc(50% - var(--dash-gap) / 2) !important;
    }
    .st-key-dash_tasks [data-testid="stHorizontalBlock"], .st-key-dash_alerts [data-testid="stHorizontalBlock"] {
        min-height: 44px; align-items: center; gap: 0.5rem !important;   /* tiêu đề 2 panel cùng trục */
    }
    @media (min-width: 641px) {
        .st-key-dash_tasks [data-testid="stHorizontalBlock"], .st-key-dash_alerts [data-testid="stHorizontalBlock"] {flex-wrap: nowrap !important;}
        .st-key-dash_tasks [data-testid="stColumn"], .st-key-dash_alerts [data-testid="stColumn"] {min-width: 0 !important;}
    }
    /* Khổ vừa (máy tính bảng, hoặc cửa sổ hẹp khi thanh bên đang mở): hero chiếm cả hàng, 2 ô số liệu cạnh nhau, 2 panel xếp dọc */
    @media (max-width: 1100px) {
        .tan-row1 {grid-template-columns: 1fr;}
        .tan-kpis {grid-template-rows: none; grid-template-columns: 1fr 1fr;}
        .tan-kpi {padding: 16px 20px;}
        div[data-testid="stHorizontalBlock"]:has(.st-key-dash_tasks) {row-gap: var(--dash-gap) !important;}
        div[data-testid="stHorizontalBlock"]:has(.st-key-dash_tasks) > div[data-testid="stColumn"] {
            flex: 1 1 100% !important; width: 100% !important; min-width: 100% !important;
        }
    }
    .tan-row1 {container-type: inline-size;}
    @container (max-width: 600px) {.tan-kpis {grid-template-columns: 1fr;}}   /* hàng hẹp (thanh bên mở ở 820px): thẻ KPI không bị bóp còn ~210px, chữ không gãy 5 dòng */
    @media (min-width: 641px) and (max-width: 1100px) {   /* thanh trên: nút giữ đủ nhãn, bỏ chip ngày (đã có ở dòng phụ tiêu đề) */
        .st-key-tan_topbar [data-testid="stColumn"]:first-child {flex: 1 1 0 !important; min-width: 0 !important; width: auto !important;}
        .st-key-tan_topbar [data-testid="stColumn"]:not(:first-child) {flex: 0 0 auto !important; min-width: 0 !important; width: auto !important;}
        .st-key-tan_topbar .stButton button, .st-key-tan_topbar .stDownloadButton button {white-space: nowrap;}
        .tan-topbar-r {display: none;}
    }
    @media (max-width: 1100px) {
        div[data-testid="stVerticalBlock"][overflow]:has(.tan-h1) {padding: 24px !important;}
    }
    @media (max-width: 640px) {   /* điện thoại: thanh trên 1 hàng (tên trang + nút biểu tượng 44px) thay vì 3 hàng xếp chồng cao 161px */
        .st-key-tan_topbar [data-testid="stHorizontalBlock"] {flex-wrap: nowrap !important; align-items: center !important; gap: 8px !important;}
        .st-key-tan_topbar [data-testid="stColumn"] {flex: 0 0 auto !important; width: auto !important; min-width: 0 !important;}
        .st-key-tan_topbar [data-testid="stColumn"]:first-child {flex: 1 1 0 !important;}
        .st-key-tan_topbar .stButton button, .st-key-tan_topbar .stDownloadButton button {
            position: relative; width: 44px !important; min-width: 44px !important; padding: 0 !important;}
        /* ẩn chữ nút bằng cách thu về 1px (KHÔNG dùng display:none) để trình đọc màn hình vẫn đọc được tên nút */
        .st-key-tan_topbar button p {position: absolute; width: 1px; height: 1px; margin: -1px; overflow: hidden;
            clip: rect(0 0 0 0); white-space: nowrap;}
        .tan-topbar-r {display: none;}
    }
    @media (max-width: 640px) {
        /* điện thoại: lề khung trang 20px (> khe 16px); thẻ con 16px với khe 12px để lề vẫn lớn hơn khe */
        div[data-testid="stVerticalBlock"][overflow]:has(.tan-h1) {padding: 20px !important;}
        div[data-testid="stVerticalBlock"][overflow]:not(:has(.tan-h1)):not(.st-key-tan_topbar) {padding: 16px !important; gap: 12px !important;}
        .tan-kpis {grid-template-columns: 1fr;}
    }
    div[data-testid="stElementContainer"]:has(iframe[height="1"]) {display: none;}
    div[data-testid="stMainBlockContainer"] hr {border-color: var(--line);}

    /* Viền focus bàn phím: màu đặc --acc (≥3:1 trên cả nền sáng lẫn tối), dày 2px, cách 2px */
    .stApp a:focus-visible, .stApp button:focus-visible, .stApp summary:focus-visible,
    .stApp [role="tab"]:focus-visible, .stApp [role="button"]:focus-visible {
        outline: 2px solid var(--acc) !important; outline-offset: 2px !important;
    }

    @media (max-width: 768px) {
        div[data-testid="stMainBlockContainer"] {padding-left: 1rem; padding-right: 1rem;}
        .st-key-tan_topbar {margin: -4.6rem -1rem 0.9rem !important; width: calc(100% + 2rem) !important;}
        div[data-testid="stVerticalBlock"][overflow].st-key-tan_topbar {padding: 8px 16px !important;}
        .tan-hero-val {font-size: var(--fs-2xl);}
        .tan-hero-split {gap: 1.1rem;}
        div[data-testid="stMetric"] {padding: 8px 12px;}
    }

    /* ── Luồng "xử lý xong → kết quả lên đầu" (Xử lý hàng ngày + Regcard): 3 bước, dòng "Đã dùng", thanh hành động dính ── */
    .flow-steps {display: flex; align-items: center; gap: 12px; flex-wrap: wrap; margin-bottom: 1rem;}   /* margin-bottom bù -16px mặc định của stMarkdownContainer */
    .flow-step {display: inline-flex; align-items: center; gap: 8px; font-size: var(--fs-sm); font-weight: 600; color: var(--tx2);}
    .flow-step span {display: inline-flex; align-items: center; justify-content: center; width: 24px; height: 24px;
        border-radius: 50%; font-size: var(--fs-xs); font-weight: 700; background: var(--chip); color: var(--tx2);}
    .flow-step.done span {background: var(--ok-tx); color: var(--surf);}   /* --ok-tx: nền xanh đủ đậm để dấu ✓ trắng ≥4.5:1 (--ok chỉ 3.8:1) */
    .flow-step.now {color: var(--tx);}
    .flow-step.now span {background: linear-gradient(135deg, var(--acc), var(--acc2)); color: #fff;}
    html[data-theme="dark"] .flow-step.now span {color: #0f172a;}
    html[data-theme="dark"] .flow-step.done span {color: var(--surf);}   /* quy tắc chữ chung của chế độ tối (span → màu chữ sáng) đè lên dấu ✓ → 1.7:1; trả về chữ tối trên nền xanh */
    .flow-sep {width: 32px; height: 2px; background: var(--line); border-radius: 2px;}
    /* khung đặt chỗ (đầu trang / form) chỉ để sắp thứ tự hiển thị — không phải thẻ: bỏ viền, nền, lề để khỏi thành "thẻ trong thẻ" */
    div[data-testid="stVerticalBlock"][overflow]:is(.st-key-daily_head, .st-key-daily_form, .st-key-rc_head, .st-key-rc_form, .st-key-nav) {
        background: transparent; border: none !important; border-radius: 0 !important; box-shadow: none; padding: 0 !important;}
    div[data-testid="stVerticalBlock"][overflow]:is(.st-key-daily_sum, .st-key-rc_sum) {padding: 12px 16px !important;}
    .flow-sum {display: flex; align-items: center; gap: 8px; flex-wrap: wrap; margin-bottom: 1rem;}
    .flow-sum-t {font-size: var(--fs-md); font-weight: 700; color: var(--tx); margin-right: 4px;}
    .flow-pill {display: inline-flex; align-items: center; gap: 6px; padding: 4px 12px; background: var(--chip);
        border-radius: var(--r-pill); font-size: var(--fs-sm); color: var(--tx2); overflow-wrap: anywhere;}
    .flow-pill b {color: var(--tx); font-weight: 600;}
    .flow-status {display: flex; align-items: center; gap: 8px; flex-wrap: wrap; font-size: var(--fs-md); font-weight: 700; color: var(--ok-tx); margin-bottom: 1rem;}
    .flow-status .mi {margin: 0; font-size: 24px;}
    /* nút mở popover ("Tải riêng từng file") không phải .stButton nên không dính luật nút phụ (ở chế độ tối thành ô sáng, chữ không đọc được) — dựng cùng kiểu */
    [data-testid="stPopoverButton"] {background: var(--chip) !important; color: var(--tx) !important; border: 1px solid var(--ctl-bd) !important;
        border-radius: var(--r-md) !important; box-shadow: none !important; min-height: 44px;}
    [data-testid="stPopoverButton"]:hover {background: var(--line) !important;}
    [data-testid="stPopoverButton"] * {color: var(--tx) !important;}
    [data-testid="stPopoverButton"] p {font-size: var(--fs-md) !important; font-weight: 600 !important;}
    /* thanh hành động: dính ở đầu khung cuộn (đặt sticky cả trên khối lẫn lớp bọc của nó vì lớp bọc mới là con trực tiếp của thẻ trang) */
    div[data-testid="stVerticalBlock"][overflow]:is(.st-key-daily_bar, .st-key-rc_bar):has(.flow-status) {
        box-shadow: var(--sh-lg); padding: 12px 16px !important; position: sticky; top: 12px; z-index: 30;}
    div[data-testid="stLayoutWrapper"]:has(> :is(.st-key-daily_bar, .st-key-rc_bar) .flow-status) {position: sticky; top: 12px; z-index: 30;}
    :is(.st-key-daily_bar, .st-key-rc_bar):not(:has(.flow-status)) {display: none !important;}
    div[data-testid="stLayoutWrapper"]:has(> :is(.st-key-daily_bar, .st-key-rc_bar):not(:has(.flow-status))) {display: none;}
    /* bố cục thanh hành động / dòng "Đã dùng" theo bề rộng THẬT của thẻ (không theo cửa sổ): cột hẹp quá thì xuống hàng, không bị bóp chữ */
    :is(.st-key-daily_bar, .st-key-rc_bar, .st-key-daily_sum, .st-key-rc_sum) [data-testid="stHorizontalBlock"] {flex-wrap: wrap !important; gap: 8px 16px !important;}
    :is(.st-key-daily_bar, .st-key-rc_bar) [data-testid="stColumn"]:first-child {flex: 3 1 min(260px, 100%) !important; min-width: min(260px, 100%) !important; width: auto !important;}
    :is(.st-key-daily_bar, .st-key-rc_bar) [data-testid="stColumn"]:not(:first-child) {flex: 1 1 170px !important; min-width: 170px !important; width: auto !important;}
    :is(.st-key-daily_sum, .st-key-rc_sum) [data-testid="stColumn"]:first-child {flex: 5 1 min(320px, 100%) !important; min-width: min(320px, 100%) !important; width: auto !important;}
    :is(.st-key-daily_sum, .st-key-rc_sum) [data-testid="stColumn"]:last-child {flex: 1 1 160px !important; min-width: 160px !important; width: auto !important;}
    /* form gập lại khi đã có kết quả — các ô vẫn nằm trong trang (chỉ ẩn bằng CSS) nên file đã tải không mất */
    div[data-testid="stElementContainer"]:has(.flow-collapsed) {display: none;}
    [data-testid="stMain"]:has(.flow-collapsed) :is(.st-key-daily_form, .st-key-rc_form) {display: none;}
    [data-testid="stMain"]:has(.flow-collapsed) div[data-testid="stLayoutWrapper"]:has(> :is(.st-key-daily_form, .st-key-rc_form)) {display: none;}
    @media (max-width: 640px) {
        .flow-sep {width: 16px;}
        /* ô số liệu: 2 cột thay vì 1 cột dài */
        [data-testid="stMain"] [data-testid="stHorizontalBlock"]:has([data-testid="stMetric"]) {flex-wrap: wrap !important; gap: 8px !important;}
        [data-testid="stMain"] [data-testid="stHorizontalBlock"]:has([data-testid="stMetric"]) > [data-testid="stColumn"] {
            flex: 1 1 calc(50% - 4px) !important; min-width: calc(50% - 4px) !important; width: calc(50% - 4px) !important;}
        /* thanh hành động gọn: trạng thái 1 hàng, 2 nút tải cạnh nhau */
        div[data-testid="stVerticalBlock"][overflow]:is(.st-key-daily_bar, .st-key-rc_bar):has(.flow-status) {padding: 12px !important; top: 8px;}
        div[data-testid="stLayoutWrapper"]:has(> :is(.st-key-daily_bar, .st-key-rc_bar) .flow-status) {top: 8px;}
        :is(.st-key-daily_bar, .st-key-rc_bar) [data-testid="stHorizontalBlock"] {flex-wrap: wrap !important; gap: 8px !important;}
        :is(.st-key-daily_bar, .st-key-rc_bar) [data-testid="stColumn"]:first-child {flex: 1 1 100% !important; min-width: 100% !important; width: 100% !important;}
        :is(.st-key-daily_bar, .st-key-rc_bar) [data-testid="stColumn"]:not(:first-child) {
            flex: 1 1 calc(50% - 4px) !important; min-width: calc(50% - 4px) !important; width: calc(50% - 4px) !important;}
        div[data-testid="stVerticalBlock"][overflow]:is(.st-key-daily_sum, .st-key-rc_sum) {padding: 12px !important;}
    }

    /* ── Biểu tượng Material Symbols dùng trong HTML (thay emoji; font đã được Streamlit nạp sẵn) ── */
    .mi {font-family: "Material Symbols Rounded"; font-weight: 400; font-style: normal; font-size: 1.3em; line-height: 1;
        letter-spacing: normal; text-transform: none; display: inline-block; white-space: nowrap; direction: ltr;
        font-feature-settings: 'liga'; -webkit-font-smoothing: antialiased; vertical-align: -0.24em; margin-right: 6px;
        font-variation-settings: 'FILL' 0, 'wght' 500, 'GRAD' 0, 'opsz' 24;}
    .kpi-ic .mi {margin: 0; font-size: 22px; vertical-align: middle;}
    .pan-al-ic .mi {margin: 0; font-size: 22px; vertical-align: top;}
    .tan-chip .mi {font-size: 14px; margin-right: 4px;}

    /* ── Thang chữ + vùng bấm ≥44px cho thanh bên, thanh trên và widget Streamlit ── */
    section[data-testid="stSidebar"] .stButton button {min-height: 44px;}
    section[data-testid="stSidebar"] .stButton button p {font-size: var(--fs-md); font-weight: 600;}
    :is(.st-key-theme_btn_auto, .st-key-theme_btn_light, .st-key-theme_btn_dark) button p {font-size: var(--fs-sm) !important;}
    .st-key-tan_topbar button p {font-size: var(--fs-md); font-weight: 600;}
    div[data-testid="stMainBlockContainer"] .stButton button p, .stDownloadButton button p {font-size: var(--fs-md) !important; font-weight: 600 !important;}
    div[data-testid="stMainBlockContainer"] .stButton button, .stDownloadButton button {min-height: 44px;}
    /* nhãn nút dài (khổ hẹp, tên file dài) phải xuống dòng, không bị cắt thành "chuyể…"; thanh trên giữ 1 dòng như cũ */
    div[data-testid="stMainBlockContainer"] :is(.stButton, .stDownloadButton, [data-testid="stPopover"]) button :is([data-testid="stMarkdownContainer"], [data-testid="stMarkdownContainer"] p) {
        white-space: normal !important; overflow: visible !important; text-overflow: clip !important; overflow-wrap: anywhere; text-align: center;}
    div[data-testid="stMainBlockContainer"] .st-key-tan_topbar button :is([data-testid="stMarkdownContainer"], [data-testid="stMarkdownContainer"] p) {
        white-space: nowrap !important; overflow: hidden !important; text-overflow: ellipsis !important;}
    .st-key-dash_seeall button p {font-size: var(--fs-sm) !important;}
    [data-testid="stCaptionContainer"], [data-testid="stCaptionContainer"] * {font-size: var(--fs-sm) !important;}
    .stTextInput input, .stNumberInput input, .stTextArea textarea, [data-testid="stDateInputField"] {font-size: var(--fs-md) !important;}
    [data-testid="stFileUploaderDropzone"] *, [data-testid="stFileUploaderFile"] * {font-size: var(--fs-sm) !important;}
    [data-testid="stAlert"] p, [data-testid="stAlert"] li {font-size: var(--fs-md) !important;}
    [data-testid="stExpander"] summary p {font-size: var(--fs-md) !important; font-weight: 600 !important;}
    [data-testid="stMetricValue"], [data-testid="stMetricValue"] * {font-size: var(--fs-2xl) !important; font-weight: 700 !important;}
    /* bo góc theo bậc: khung ngoài của trang 16 → thẻ/ô 12 → hộp tải file 8 */
    div[data-testid="stMainBlockContainer"] > div[data-testid="stVerticalBlock"] > div[data-testid="stLayoutWrapper"] > div[data-testid="stVerticalBlock"][overflow] {border-radius: var(--r-lg) !important;}
    [data-testid="stFileUploaderDropzone"] {border-radius: var(--r-sm) !important;}

    /* ── Vùng bấm của các nút nhỏ do Streamlit dựng (dấu ?, ×, +, lịch, −/+, thu gọn thanh bên): chỉ 16–32px → mở rộng bằng
       ::after trong suốt, KHÔNG đổi hình dáng. Chỗ có nút/ô khác sát cạnh chỉ mở tới 32px (không đè vùng bấm của nhau;
       WCAG 2.5.8 cần ≥24px), chỗ trống mới mở tới 44px. ── */
    :is([data-testid="stTooltipHoverTarget"] button, [data-testid="stDateInputCalendarButton"],
        [data-testid="stFileChip"] [data-testid="stBaseButton-minimal"], [data-testid="stBaseButton-borderlessIcon"],
        [data-testid="stNumberInputStepDown"], [data-testid="stNumberInputStepUp"],
        [data-testid="stSidebarCollapseButton"] button, [data-testid="stExpandSidebarButton"]) {position: relative; overflow: visible;}
    :where([data-testid="stTooltipHoverTarget"] button, [data-testid="stDateInputCalendarButton"],
        [data-testid="stFileChip"] [data-testid="stBaseButton-minimal"], [data-testid="stBaseButton-borderlessIcon"],
        [data-testid="stNumberInputStepDown"], [data-testid="stNumberInputStepUp"],
        [data-testid="stSidebarCollapseButton"] button, [data-testid="stExpandSidebarButton"])::after {
        content: ""; position: absolute; left: 50%; top: 50%; width: 32px; height: 32px; transform: translate(-50%, -50%);}   /* :where → độ ưu tiên thấp để các dòng chỉnh riêng bên dưới thắng */
    [data-testid="stDateInputCalendarButton"]::after {width: 32px; height: 44px;}   /* cao bằng ô ngày; không lấn sang số năm bên cạnh */
    :is([data-testid="stNumberInputStepDown"], [data-testid="stNumberInputStepUp"])::after {width: 100%; height: 44px;}
    :is([data-testid="stSidebarCollapseButton"] button, [data-testid="stExpandSidebarButton"])::after {width: 44px; height: 44px;}
    [data-testid="stBaseButton-borderlessIcon"]::after {left: -5px; right: 0; top: -5px; bottom: -5px; width: auto; height: auto; transform: none;}   /* sát mép phải khung cuộn: không mở sang phải */
    [data-testid="stExpander"] summary {min-height: 44px;}
    /* Chữ hướng dẫn trong khung tải file (đã Việt hoá, dài hơn bản gốc) và nhãn ô số liệu: xuống dòng thay vì bị cắt thành "…" khi hàng hẹp */
    [data-testid="stFileUploaderDropzoneInstructions"], [data-testid="stFileUploaderDropzoneInstructions"] :is(div, span) {
        white-space: normal !important; overflow: visible !important; text-overflow: clip !important; overflow-wrap: anywhere;
        color: var(--tx2) !important;}   /* chữ hướng dẫn: xám của Streamlit chỉ 4.1:1 → màu chữ phụ của app (7.4:1) */
    [data-testid="stMetricLabel"], [data-testid="stMetricLabel"] :is(div, p), [data-testid="stMetricValue"] :is(div, p) {
        white-space: normal !important; overflow: visible !important; text-overflow: clip !important; overflow-wrap: anywhere;}   /* giá trị "0 + 0" ở 820px: chữ giãn thì xuống dòng, không bị cắt thành "…" */
    /* Giãn chữ (WCAG 1.4.12): nhãn nút gạt "Tự động | Sáng | Tối" và nút thu gọn thanh bên co giãn theo chữ, không bị cắt */
    section[data-testid="stSidebar"] div[data-testid="stHorizontalBlock"] .stButton button :is([data-testid="stMarkdownContainer"], [data-testid="stMarkdownContainer"] p) {
        white-space: normal !important; overflow: visible !important; text-overflow: clip !important; overflow-wrap: anywhere;}
    [data-testid="stSidebarCollapseButton"] button {height: auto; min-height: 28px; line-height: 1;}   /* hàng tiêu đề expander cao ≥44px (trước 38px) */
    /* Biểu tượng dấu ? và nút lịch: Streamlit tô cứng rgba(61,68,81,.6) → ở nền tối gần như vô hình (≈1.7:1), ở nền sáng chỉ ≈3.3:1 */
    [data-testid="stTooltipHoverTarget"] svg {stroke: var(--tx2) !important;}
    [data-testid="stDateInputCalendarButton"] {color: var(--tx2) !important;}
    [data-testid="stDateInputCalendarButton"] svg {fill: var(--tx2) !important;}
    /* ô nhập cao 44px = cao bằng nút (ui-principles: hàng ô nhập + nút cùng chiều cao; vùng bấm ≥44px) */
    :is([data-testid="stTextInputRootElement"], [data-testid="stNumberInputContainer"], [data-testid="stDateInputField"]) {min-height: 44px;}
    :is([data-testid="stTextInputRootElement"], [data-testid="stNumberInputContainer"]) input {min-height: 42px;}

    @media (prefers-reduced-motion: reduce) {
        .sb-mascot, #bg-sakura-layer .petal,
        #boot-splash .bs-pt, #boot-splash .bs-bg, #boot-splash .bs-moon,
        #boot-splash .bs-blink {
            animation: none !important;
        }
        .tan-rv, #boot-splash .bs-card, #boot-splash .bs-corner,
        #boot-splash .bs-strip, #boot-splash .bs-enter, #boot-splash .bs-hint2 {
            animation: none !important; opacity: 1 !important; transform: none !important;
        }
        #boot-splash .bs-card { transform: translateY(-50%) !important; }
        .stApp *, #boot-splash {transition-duration: 0.01ms !important;}
    }
    `;
    doc.head.appendChild(css);
    // Việt hoá chữ tự sinh + trợ năng: script gắn vào <head> TRANG CHA nên sống suốt phiên (xem _UI_FIX_JS)
    var uiFix = doc.createElement('script');
    uiFix.id = 'tan-ui-fix';
    uiFix.textContent = __UI_FIX_JS__;
    doc.head.appendChild(uiFix);

    // ── Hoa anh đào rơi liên tục ở nền — thuần transform/opacity, vô hại hiệu năng ──
    if (!doc.getElementById('bg-sakura-layer')) {
        var css2 = doc.createElement('style');
        css2.id = 'bg-sakura-style';
        css2.textContent = `
          #bg-sakura-layer { position: fixed; inset: 0; pointer-events: none; overflow: hidden; z-index: 0; }
          #bg-sakura-layer .petal {
              position: absolute; top: -20px; opacity: 0.55; will-change: transform;
              animation-name: bgSakuraFall; animation-timing-function: linear; animation-iteration-count: infinite;
          }
          @keyframes bgSakuraFall {
              0%   { transform: translate(0,0) rotate(0deg); }
              100% { transform: translate(var(--drift), 112vh) rotate(360deg); }
          }
        `;
        doc.head.appendChild(css2);
        var layer = doc.createElement('div');
        layer.id = 'bg-sakura-layer';
        var colors = ['#f6a8c9', '#f293bc', '#f9c1d9'];
        for (var i = 0; i < 10; i++) {
            var p = doc.createElement('div');
            p.className = 'petal';
            var size = 8 + Math.random()*6;
            var dur = 11 + Math.random()*8;
            p.style.left = (Math.random()*100) + 'vw';
            p.style.width = size + 'px';
            p.style.height = size + 'px';
            p.style.borderRadius = '0 60% 0 60%';
            p.style.background = 'radial-gradient(circle at 30% 30%, #fff, ' + colors[i % 3] + ' 70%)';
            p.style.setProperty('--drift', (Math.random()*160 - 80) + 'px');
            p.style.animationDuration = dur + 's';
            p.style.animationDelay = (-Math.random()*dur) + 's';
            layer.appendChild(p);
        }
        doc.body.insertBefore(layer, doc.body.firstChild);
    }

    // ── Màn chào ca trực (bản phối B+C) ──────────────────────────────────
    // Ảnh nền tràn màn hình đổi theo MÙA và DỊP LỄ, ám sắc trời đổi theo GIỜ,
    // hạt rơi theo mùa; lời chào nằm trong thẻ kính bên trái, đồng hồ góc phải,
    // thanh số liệu ở đáy. Sau 2 giây thì DỪNG chờ người dùng bấm Enter (hoặc
    // chạm màn hình) mới vào app — giống màn khoá Windows. Chỉ chào lần đầu
    // mỗi phiên tab; refresh trong cùng tab không phải chào lại.
    var _bsSeen = false;
    try { _bsSeen = window.parent.sessionStorage.getItem('tanBootSplashSeen') === '1'; } catch (e) {}
    if (!_bsSeen && !doc.getElementById('boot-splash')) {
        try { window.parent.sessionStorage.setItem('tanBootSplashSeen', '1'); } catch (e) {}
        var css3 = doc.createElement('style');
        css3.id = 'boot-splash-style';
        css3.textContent = `
          #boot-splash {
            position: fixed; inset: 0; z-index: 999999; overflow: hidden;
            background: #07090f; cursor: pointer; user-select: none;
            transition: opacity 0.5s ease;
            font-family: -apple-system, "Segoe UI", Roboto, "Helvetica Neue", sans-serif;
          }
          #boot-splash.bs-hide { opacity: 0; pointer-events: none; }

          /* Lớp 1 — ảnh nền theo mùa, phóng rất chậm cho đỡ tĩnh */
          #boot-splash .bs-bg {
            position: absolute; inset: 0; background-size: cover; background-position: center 55%;
            background-image: url('__GREET_PHOTO__');
            animation: bsKen 34s ease-in-out infinite alternate;
          }
          @keyframes bsKen {
            from { transform: scale(1.02) translate(0.6%, 0); }
            to   { transform: scale(1.09) translate(-1.2%, -1.2%); }
          }
          /* Lớp 2 — ám sắc trời theo giờ (soft-light nên ảnh giữ nguyên chi tiết) */
          #boot-splash .bs-hour { position: absolute; inset: 0; mix-blend-mode: soft-light; }
          #boot-splash[data-h="dawn"]  .bs-hour { background: linear-gradient(180deg,#2a3d6b,#ff9d5c 68%,#ffd9a8); }
          #boot-splash[data-h="day"]   .bs-hour { background: linear-gradient(180deg,#4e97dc,#cfe6f7); }
          #boot-splash[data-h="dusk"]  .bs-hour { background: linear-gradient(180deg,#3a1c58,#e0724a 62%,#ffb066); }
          #boot-splash[data-h="night"] .bs-hour { background: linear-gradient(180deg,#070c1e,#1c2352 68%,#2c2f60); }
          /* Lớp 3 — ám sắc mùa */
          #boot-splash .bs-season { position: absolute; inset: 0; mix-blend-mode: overlay; opacity: .5; }
          #boot-splash[data-s="spring"]   .bs-season { background: linear-gradient(120deg,#ffb3d9,#c9a8ff); }
          #boot-splash[data-s="summer"]   .bs-season { background: linear-gradient(120deg,#7fd4ff,#b9f0e0); }
          #boot-splash[data-s="autumn"]   .bs-season { background: linear-gradient(120deg,#e09a4a,#c96a2b); }
          #boot-splash[data-s="winter"]   .bs-season { background: linear-gradient(120deg,#8fb8e0,#cfe2f5); }
          #boot-splash[data-s="tet"]      .bs-season { background: linear-gradient(120deg,#e03a3a,#ffc93a); opacity: .34; }
          #boot-splash[data-s="trungthu"] .bs-season { background: linear-gradient(120deg,#ffb347,#ff7a45); opacity: .40; }
          #boot-splash[data-s="noel"]     .bs-season { background: linear-gradient(120deg,#4a8fd4,#e05a5a); opacity: .42; }
          /* Lớp 4 — scrim giữ chữ luôn đọc được trên mọi ảnh */
          #boot-splash .bs-scrim {
            position: absolute; inset: 0;
            background: linear-gradient(96deg,rgba(6,8,14,.76) 0%,rgba(6,8,14,.40) 40%,rgba(6,8,14,.06) 66%,rgba(6,8,14,.34) 100%),
                        linear-gradient(0deg,rgba(6,8,14,.88) 0%,rgba(6,8,14,.18) 34%,transparent 52%);
          }
          /* Lớp 5 — trăng rằm, chỉ dịp Trung Thu */
          #boot-splash .bs-moon {
            position: absolute; z-index: 3; right: 31%; top: 15%; display: none;
            width: 132px; height: 132px; border-radius: 50%;
            background: radial-gradient(circle at 60% 36%, #fffdf0 58%, #f2e2b8);
            animation: bsMoon 6s ease-in-out infinite;
          }
          #boot-splash[data-s="trungthu"] .bs-moon { display: block; }
          @keyframes bsMoon {
            0%,100% { box-shadow: 0 0 110px 38px rgba(255,225,150,.36); }
            50%     { box-shadow: 0 0 140px 54px rgba(255,225,150,.52); }
          }
          /* Lớp 6 — hạt rơi theo mùa */
          #boot-splash .bs-pt { position: absolute; z-index: 2; will-change: transform; pointer-events: none; }
          @keyframes bsFall { to { transform: translate(var(--dx), 118vh) rotate(700deg); } }
          @keyframes bsRise { to { transform: translate(var(--dx), -118vh) rotate(24deg); } }

          /* Thẻ kính chứa lời chào */
          #boot-splash .bs-card {
            position: absolute; left: 80px; top: calc(50% - 44px); transform: translateY(-50%); z-index: 6;
            width: 498px; max-width: calc(100vw - 48px); padding: 32px 34px 28px; border-radius: 24px;
            background: rgba(255,255,255,.10); backdrop-filter: blur(26px) saturate(150%);
            border: 1px solid rgba(255,255,255,.20);
            box-shadow: 0 30px 90px rgba(0,0,0,.5), inset 0 1px 0 rgba(255,255,255,.24);
            animation: bsCard .75s cubic-bezier(.34,1.32,.64,1) both;
          }
          @keyframes bsCard {
            from { opacity: 0; transform: translateY(-50%) translateX(-30px); }
            to   { opacity: 1; transform: translateY(-50%); }
          }
          #boot-splash .bs-top { display: flex; align-items: center; gap: 12px; }
          #boot-splash .bs-logo {
            width: 42px; height: 42px; border-radius: 14px; flex-shrink: 0;
            background: linear-gradient(140deg,#ff8fb1,#a78bfa);
            display: flex; align-items: center; justify-content: center;
            box-shadow: 0 10px 24px rgba(190,110,220,.45);
          }
          #boot-splash .bs-logo svg { width: 27px; height: 27px; }
          #boot-splash .bs-bn { font-size: .9rem; font-weight: 760; color: #fff; }
          #boot-splash .bs-bs { font-size: .7rem; color: rgba(255,255,255,.58); }
          #boot-splash .bs-kick {
            margin-left: auto; font-size: .68rem; font-weight: 750; letter-spacing: .06em; color: #fff;
            padding: 5px 11px; border-radius: 999px; white-space: nowrap;
            background: rgba(255,255,255,.14); border: 1px solid rgba(255,255,255,.2);
          }
          #boot-splash .bs-hi {
            margin-top: 22px; font-size: 2.05rem; font-weight: 840; letter-spacing: -.04em;
            color: #fff; line-height: 1.1;
          }
          #boot-splash .bs-hi em {
            font-style: normal; background: linear-gradient(100deg,#ffc9de,#c4b5fd 55%,#93c5fd);
            -webkit-background-clip: text; background-clip: text; color: transparent;
          }
          #boot-splash .bs-sub { margin-top: 9px; font-size: .815rem; font-weight: 600; color: rgba(255,255,255,.7); }
          #boot-splash .bs-enter {
            margin-top: 26px; display: flex; align-items: center; gap: 9px;
            font-size: .82rem; font-weight: 600; color: rgba(255,255,255,.78);
            opacity: 0; animation: bsFade .45s ease 2s forwards;
          }
          #boot-splash .bs-enter kbd {
            font: inherit; font-weight: 800; color: #fff; background: rgba(255,255,255,.2);
            border: 1px solid rgba(255,255,255,.3); border-radius: 8px; padding: 4px 12px;
          }
          #boot-splash .bs-hint2 {
            margin-top: 9px; font-size: .72rem; color: rgba(255,255,255,.6);
            opacity: 0; animation: bsFade .45s ease 2.3s forwards;
          }
          @keyframes bsFade { to { opacity: 1; } }
          #boot-splash .bs-blink { animation: bsBlink 1.6s ease-in-out infinite; }
          @keyframes bsBlink { 0%,100% { opacity: .4; } 50% { opacity: 1; } }

          /* Đồng hồ + ngày, góc phải trên */
          #boot-splash .bs-corner {
            position: absolute; right: 74px; top: 60px; z-index: 6; text-align: right;
            animation: bsRight .8s cubic-bezier(.34,1.3,.64,1) .18s both;
          }
          @keyframes bsRight { from { opacity: 0; transform: translateX(26px); } to { opacity: 1; transform: none; } }
          #boot-splash .bs-clock {
            font-size: 3.9rem; font-weight: 250; color: #fff; letter-spacing: -.04em; line-height: 1;
            font-variant-numeric: tabular-nums; text-shadow: 0 6px 40px rgba(0,0,0,.5);
          }
          #boot-splash .bs-date { margin-top: 7px; font-size: .85rem; font-weight: 600; color: rgba(255,255,255,.7); }

          /* Thanh số liệu ở đáy */
          #boot-splash .bs-strip {
            position: absolute; left: 0; right: 0; bottom: 0; z-index: 6; height: 84px;
            display: flex; align-items: center; padding: 0 80px;
            background: linear-gradient(0deg,rgba(6,8,14,.72),rgba(6,8,14,.14));
            border-top: 1px solid rgba(255,255,255,.13); backdrop-filter: blur(14px);
            animation: bsUp .6s ease .45s both;
          }
          @keyframes bsUp { from { opacity: 0; transform: translateY(20px); } to { opacity: 1; transform: none; } }
          #boot-splash .bs-cell { flex: 1; display: flex; flex-direction: column; gap: 3px; position: relative; }
          #boot-splash .bs-cell + .bs-cell { padding-left: 32px; }
          #boot-splash .bs-cell + .bs-cell::before {
            content: ""; position: absolute; left: 0; top: 5px; bottom: 5px; width: 1px;
            background: rgba(255,255,255,.14);
          }
          #boot-splash .bs-k { font-size: .7rem; font-weight: 640; letter-spacing: .05em; color: rgba(255,255,255,.55); }
          #boot-splash .bs-v {
            font-size: 1.36rem; font-weight: 800; color: #fff;
            font-variant-numeric: tabular-nums; letter-spacing: -.02em;
          }
          #boot-splash .bs-v.warn { color: #ffd07a; }
          #boot-splash .bs-v.mut { color: rgba(255,255,255,.4); font-weight: 600; }

          /* Màn hẹp (điện thoại): bỏ đồng hồ, thẻ kính tràn ngang, thanh số liệu gọn lại */
          @media (max-width: 820px) {
            #boot-splash .bs-corner { display: none; }
            #boot-splash .bs-card { left: 24px; right: 24px; width: auto; padding: 24px 22px 22px; }
            #boot-splash .bs-hi { font-size: 1.6rem; }
            #boot-splash .bs-strip { padding: 0 22px; height: 74px; }
            #boot-splash .bs-cell:nth-child(n+4) { display: none; }
            #boot-splash .bs-cell + .bs-cell { padding-left: 18px; }
            #boot-splash .bs-k {
                font-size: .61rem; white-space: nowrap; overflow: hidden; text-overflow: ellipsis;
            }
            #boot-splash .bs-v { font-size: 1.15rem; }
          }
        `;
        doc.head.appendChild(css3);

        var el = doc.createElement('div');
        el.id = 'boot-splash';
        el.setAttribute('data-h', '__GREET_HOUR__');
        el.setAttribute('data-s', '__GREET_SEASON__');
        el.innerHTML =
            '<div class="bs-bg"></div><div class="bs-hour"></div><div class="bs-season"></div>' +
            '<div class="bs-scrim"></div><div class="bs-moon"></div>' +
            '<div class="bs-card">' +
              '<div class="bs-top">' +
                '<div class="bs-logo"><svg viewBox="0 0 100 100" xmlns="http://www.w3.org/2000/svg"><g>' +
                  '<path d="M50 50 C38 36 40 14 46 9 C48 7 52 7 54 9 C60 14 62 36 50 50 Z" fill="#fff"/>' +
                  '<path d="M50 50 C38 36 40 14 46 9 C48 7 52 7 54 9 C60 14 62 36 50 50 Z" fill="#ffe8f1" transform="rotate(72 50 50)"/>' +
                  '<path d="M50 50 C38 36 40 14 46 9 C48 7 52 7 54 9 C60 14 62 36 50 50 Z" fill="#fff" transform="rotate(144 50 50)"/>' +
                  '<path d="M50 50 C38 36 40 14 46 9 C48 7 52 7 54 9 C60 14 62 36 50 50 Z" fill="#ffe8f1" transform="rotate(216 50 50)"/>' +
                  '<path d="M50 50 C38 36 40 14 46 9 C48 7 52 7 54 9 C60 14 62 36 50 50 Z" fill="#fff" transform="rotate(288 50 50)"/>' +
                  '<circle cx="50" cy="50" r="7" fill="#ffd6e6"/>' +
                '</g></svg></div>' +
                '<div><div class="bs-bn">Tân Hotel</div><div class="bs-bs">Front Office toolkit</div></div>' +
                '<span class="bs-kick">__GREET_SEASON_LABEL__</span>' +
              '</div>' +
              '<div class="bs-hi">Chào <em>__GREET_SHIFT__</em>, Tân __GREET_EMOJI__</div>' +
              '<div class="bs-sub">__GREET_SUB__</div>' +
              '<div class="bs-enter"><span class="bs-blink">&#9654;</span> Nhấn <kbd>Enter</kbd> để vào</div>' +
              '<div class="bs-hint2">hoặc chạm/bấm chuột vào màn hình</div>' +
            '</div>' +
            '<div class="bs-corner">' +
              '<div class="bs-clock">__GREET_CLOCK__</div>' +
              '<div class="bs-date">__GREET_DATE__</div>' +
            '</div>' +
            '<div class="bs-strip">__GREET_CELLS__</div>';
        doc.body.appendChild(el);
        // Ngữ nghĩa hộp thoại cho trình đọc màn hình (trước đây là một lớp phủ không tên, không nhận tiêu điểm)
        el.setAttribute('role', 'dialog');
        el.setAttribute('aria-modal', 'true');
        el.setAttribute('aria-label', 'Màn chào Tân Hotel — nhấn Enter để vào');
        el.setAttribute('tabindex', '-1');
        try { el.focus({preventScroll: true}); } catch (e) {}

        // ── Hạt rơi theo mùa — thuần transform/opacity, chạy trên GPU ──
        var BS_PT = {
          spring:   {n: 26, col: ['#f6a8c9','#f293bc','#f9c1d9'], r: '0 60% 0 60%', sz: [10,18],  dur: [5,9],   a: 'bsFall'},
          summer:   {n: 32, col: ['#fff4c0','#ffffff','#bff0ff'], r: '50%',         sz: [3,8],    dur: [6,11],  a: 'bsRise'},
          autumn:   {n: 24, col: ['#e0913f','#c96a2b','#e8b45a'], r: '0 70% 0 70%', sz: [11,19],  dur: [6,10],  a: 'bsFall'},
          winter:   {n: 70, col: ['rgba(200,225,250,.85)'],       r: '2px',         sz: [1.6,2.8],dur: [1.0,1.9],a: 'bsFall', tall: 9},
          tet:      {n: 26, col: ['#ffd24a','#ffc107','#ffe27a'], r: '0 60% 0 60%', sz: [10,17],  dur: [5,9],   a: 'bsFall'},
          trungthu: {n: 13, col: ['#ff9f43','#ffb86b','#ff7f50'], r: '34% 34% 42% 42%', sz: [16,26], dur: [11,18], a: 'bsRise', glow: true},
          noel:     {n: 80, col: ['#ffffff','#eaf4ff'],           r: '50%',         sz: [3,7],    dur: [6,12],  a: 'bsFall'}
        }['__GREET_SEASON__'];
        if (BS_PT) {
            for (var j = 0; j < BS_PT.n; j++) {
                var pt = doc.createElement('div');
                pt.className = 'bs-pt';
                var sz = BS_PT.sz[0] + Math.random() * (BS_PT.sz[1] - BS_PT.sz[0]);
                var du = BS_PT.dur[0] + Math.random() * (BS_PT.dur[1] - BS_PT.dur[0]);
                var col = BS_PT.col[j % BS_PT.col.length];
                var fill = (BS_PT.r === '50%')
                    ? 'radial-gradient(circle,' + col + ',transparent 72%)'
                    : 'radial-gradient(circle at 30% 30%,#fff,' + col + ' 72%)';
                if (BS_PT.glow) fill = 'radial-gradient(circle at 50% 38%,#fff2c0,' + col + ' 72%)';
                pt.style.cssText = (BS_PT.a === 'bsRise' ? 'top:112vh;' : 'top:-42px;') +
                    'left:' + (Math.random() * 100) + 'vw;' +
                    'width:' + sz + 'px;height:' + (BS_PT.tall ? sz * BS_PT.tall : sz * (BS_PT.glow ? 1.3 : 1)) + 'px;' +
                    'background:' + fill + ';border-radius:' + BS_PT.r + ';' +
                    (BS_PT.glow ? 'box-shadow:0 0 18px 4px rgba(255,170,80,.55);' : '') +
                    '--dx:' + (Math.random() * 180 - 90) + 'px;' +
                    'animation:' + BS_PT.a + ' ' + du + 's linear ' + (-Math.random() * du) + 's infinite';
                el.appendChild(pt);
            }
        }

        // ── Nội dung app hiện dần so le sau khi màn chào tan ──
        function bsRevealApp() {
            var seq = [];
            var sb = doc.querySelector('section[data-testid="stSidebar"]');
            if (sb) seq.push(sb);
            var blk = doc.querySelector('div[data-testid="stMainBlockContainer"] > div[data-testid="stVerticalBlock"]');
            if (blk && blk.children.length) {
                Array.prototype.forEach.call(blk.children, function(c){ seq.push(c); });
            } else {
                var m = doc.querySelector('[data-testid="stMain"]');
                if (m) seq.push(m);
            }
            seq.forEach(function(node, i){
                node.style.animationDelay = (i * 0.06) + 's';
                node.classList.add('tan-rv');
            });
            // Gỡ lớp hiệu ứng sau khi chạy xong để không ảnh hưởng các lần rerun sau
            window.parent.setTimeout(function(){
                seq.forEach(function(node){
                    node.classList.remove('tan-rv');
                    node.style.animationDelay = '';
                });
            }, 2200);
        }

        // ── Cổng Enter: chỉ mở sau 2 giây, bấm sớm hơn không có tác dụng ──
        var bsArmed = false, bsDone = false;
        window.parent.setTimeout(function(){ bsArmed = true; }, 2000);

        function bsDismiss() {
            if (bsDone || !bsArmed) return;
            bsDone = true;
            doc.removeEventListener('keydown', bsKey, true);
            document.removeEventListener('keydown', bsKey, true);
            el.classList.add('bs-hide');
            bsRevealApp();
            window.parent.setTimeout(function(){
                if (el.parentNode) el.parentNode.removeChild(el);
            }, 600);
        }
        function bsKey(ev) {
            if (ev.key === 'Enter' || ev.key === ' ' || ev.key === 'Spacebar' || ev.key === 'Escape') {
                ev.preventDefault();
                bsDismiss();
            }
        }
        // Bắt phím ở CẢ tài liệu cha lẫn iframe này — tuỳ nơi con trỏ đang focus
        doc.addEventListener('keydown', bsKey, true);
        document.addEventListener('keydown', bsKey, true);
        el.addEventListener('click', bsDismiss);
        el.addEventListener('touchstart', bsDismiss, {passive: true});
        try { window.parent.focus(); } catch (e) {}
    }
})();
</script>
"""
    _boot_script = _boot_script.replace('__UI_FIX_JS__', json.dumps(_UI_FIX_JS))
    _boot_script = _boot_script.replace('__DARK_BG_DATA_URI__', _dark_bg_data_uri())
    _boot_script = _boot_script.replace('__LIGHT_BG_DATA_URI__', _light_bg_data_uri())

    # ── Nội dung màn chào: lấy từ SỐ LIỆU THẬT đã lưu trong ngày. Chưa chạy
    # công cụ nào thì ô số liệu hiện dấu "—", KHÔNG bịa con số. ──
    _g_now = now_vn()
    _g_theme = _compute_effective_theme()
    _g_season, _g_hourkey = _season_key(), _hour_key()
    _g_thu = ['Thứ Hai', 'Thứ Ba', 'Thứ Tư', 'Thứ Năm', 'Thứ Sáu', 'Thứ Bảy', 'Chủ Nhật'][_g_now.weekday()]
    if THEME_DAY_START_HOUR <= _g_now.hour < 14:
        _g_shift, _g_hours, _g_emo = 'ca sáng', '06:00 – 14:00', '🌅'
    elif 14 <= _g_now.hour < 22:
        _g_shift, _g_hours, _g_emo = 'ca chiều', '14:00 – 22:00', '☀️' if _g_hourkey == 'day' else '🌇'
    else:
        _g_shift, _g_hours, _g_emo = 'ca đêm', '22:00 – 06:00', '🌙'

    _g_tasks = (_load_progress().get('tasks') or {})
    _g_sum = ((_g_tasks.get('daily') or {}).get('summary') or {})
    _g_todo = sum(1 for _k in ('daily', 'regcard')
                  if not (_g_tasks.get(_k) or {}).get('done'))
    _g_todo_txt = (f'còn {_g_todo} việc chưa xong' if _g_todo
                   else 'đã xong các việc trong ngày')

    def _g_cell(label, value, cls=''):
        _mut = ' mut' if value is None else (f' {cls}' if cls else '')
        return (f'<div class="bs-cell"><div class="bs-k">{label}</div>'
                f'<div class="bs-v{_mut}">{"—" if value is None else value}</div></div>')

    _g_stay = (_g_sum.get('dk14') or {}).get('stay') or {}   # số khách lấy từ ĐK14 (IH)
    _g_cin = _g_sum.get('checkin') or {}                     # số khách Check-in đếm từ Arrival List (cùng số với Tổng quan)
    _g_cells = (_g_cell('KHÁCH LƯU TRÚ', _g_stay.get('total'))
                + _g_cell('QUỐC TẾ', _g_stay.get('intl'))
                + _g_cell('VIỆT NAM', _g_stay.get('vn'))
                + _g_cell('CHECK-IN HÔM NAY', _g_cin.get('total') if _g_cin.get('day') == today_vn().isoformat() else None)
                + _g_cell('VIỆC CHƯA XONG', _g_todo, 'warn' if _g_todo else ''))

    for _ph, _val in (
        ('__GREET_PHOTO__', _season_bg_data_uri(_g_season, _g_theme)),
        ('__GREET_HOUR__', _g_hourkey),
        ('__GREET_SEASON_LABEL__', SEASON_LABEL[_g_season]),
        ('__GREET_SEASON__', _g_season),
        ('__GREET_SHIFT__', _g_shift),
        ('__GREET_EMOJI__', _g_emo),
        ('__GREET_SUB__', f'{_g_thu}, {_g_now.strftime("%d/%m/%Y")} · {_g_hours} · {_g_todo_txt}'),
        ('__GREET_CLOCK__', _g_now.strftime('%H:%M')),
        ('__GREET_DATE__', f'{_g_thu}, {_g_now.strftime("%d/%m/%Y")}'),
        ('__GREET_CELLS__', _g_cells),
        ('__GREET_THEME__', _g_theme),
    ):
        _boot_script = _boot_script.replace(_ph, _val)
    st.iframe(_boot_script, height=1)

# ── Chế độ giao diện: áp dụng data-theme lên <html> mỗi lần rerun (khác khối
# CSS phía trên chỉ tiêm 1 lần/phiên) — vì hiệu lực có thể đổi giữa các lần
# rerun khi ở chế độ "Tự động" (qua giờ) hoặc khi người dùng đổi lựa chọn.
if 'theme_mode' not in st.session_state:
    st.session_state.theme_mode = 'auto'
_effective_theme = _compute_effective_theme()
# Badge số bên phải mục nav (số khách đã xử lý): số thay
# đổi mỗi lần rerun nên tiêm qua CSS ::after ở đây, không nhét vào khối CSS tĩnh.
_bd = st.session_state.get('daily_results') or {}
_bd_n = _bd.get('total') or (st.session_state.get('progress', {})
                             .get('tasks', {}).get('daily', {}).get('summary', {}) or {}).get('total')
_badge_css = ''
if _bd_n:
    _badge_css += f'.st-key-nav_daily button::after{{content:"{_bd_n}";}}'
st.iframe(f"""
<script>
(function(){{
  var doc = window.parent.document;
  doc.documentElement.setAttribute('data-theme', '{_effective_theme}');
  var s = doc.getElementById('tan-badge-style');
  if (!s) {{ s = doc.createElement('style'); s.id = 'tan-badge-style'; doc.head.appendChild(s); }}
  s.textContent = {_badge_css!r};
}})();
</script>
""", height=1)



# Menu selection (session state)
if "menu" not in st.session_state:
    st.session_state.menu = "dashboard"

MENU_LABELS = {
    'dashboard': 'Tổng quan ca trực', 'daily': 'Xử lý hàng ngày', 'regcard': 'Regcard + ARR',
}
# Phiên cũ có thể còn trỏ tới trang đã gỡ (Đối chiếu, Sổ giao ca) → về Tổng quan
if st.session_state.menu not in MENU_LABELS:
    st.session_state.menu = "dashboard"

# Nạp tiến độ đã lưu trên đĩa cho HÔM NAY — chạy 1 lần khi phiên bắt đầu, và
# tự làm mới nếu phiên mở vắt qua nửa đêm (ngày mới → tiến độ trống lại).
if st.session_state.get('progress_date') != today_vn().isoformat():
    st.session_state.progress_date = today_vn().isoformat()
    st.session_state.progress = _load_progress()

def set_theme_mode(mode):
    st.session_state.theme_mode = mode

def go_menu(name):
    st.session_state.menu = name

# ── Sidebar điều hướng ────────────────────────────────────────────────────
with st.sidebar:
    st.markdown('''
    <div class="sb-brand">
        <div class="sb-brand-title"><span class="sb-mascot">
            <svg viewBox="0 0 100 100" xmlns="http://www.w3.org/2000/svg">
                <g>
                    <path d="M50 50 C38 36 40 14 46 9 C48 7 52 7 54 9 C60 14 62 36 50 50 Z" fill="#ffc2dd"/>
                    <path d="M50 50 C38 36 40 14 46 9 C48 7 52 7 54 9 C60 14 62 36 50 50 Z" fill="#ffb3d1" transform="rotate(72 50 50)"/>
                    <path d="M50 50 C38 36 40 14 46 9 C48 7 52 7 54 9 C60 14 62 36 50 50 Z" fill="#ffc2dd" transform="rotate(144 50 50)"/>
                    <path d="M50 50 C38 36 40 14 46 9 C48 7 52 7 54 9 C60 14 62 36 50 50 Z" fill="#ffb3d1" transform="rotate(216 50 50)"/>
                    <path d="M50 50 C38 36 40 14 46 9 C48 7 52 7 54 9 C60 14 62 36 50 50 Z" fill="#ffc2dd" transform="rotate(288 50 50)"/>
                    <circle cx="50" cy="50" r="7" fill="#fff6ee"/>
                    <circle cx="47" cy="47" r="1.3" fill="#ffcf6b"/>
                    <circle cx="53" cy="47" r="1.3" fill="#ffcf6b"/>
                    <circle cx="50" cy="52.5" r="1.3" fill="#ffcf6b"/>
                </g>
            </svg>
        </span> Tân Hotel</div>
        <div class="sb-brand-sub">Front Office toolkit</div>
    </div>
    ''', unsafe_allow_html=True)

    st.markdown('<div class="sb-section">Công cụ</div>', unsafe_allow_html=True)
    with st.container(key="nav"):   # khối có khoá để script gắn role="navigation" (vùng điều hướng) + aria-current cho mục đang mở
        st.button("Tổng quan ca trực", key="nav_dashboard", use_container_width=True,
                  icon=":material/dashboard:",
                  type="primary" if st.session_state.menu == "dashboard" else "secondary",
                  on_click=go_menu, args=("dashboard",))
        st.button("Xử lý hàng ngày", key="nav_daily", use_container_width=True,
                  icon=":material/checklist:",
                  type="primary" if st.session_state.menu == "daily" else "secondary",
                  on_click=go_menu, args=("daily",))
        st.button("Regcard + ARR", key="nav_regcard", use_container_width=True,
                  icon=":material/print:",
                  type="primary" if st.session_state.menu == "regcard" else "secondary",
                  on_click=go_menu, args=("regcard",))

    st.markdown('<div class="sb-section">Giao diện</div>', unsafe_allow_html=True)
    # Nút gạt 3 trạng thái (segmented) thay cho ô chọn — nhìn gọn và bấm 1 lần
    _tcols = st.columns(3, gap="small")
    for _tci, (_tk, _tlbl) in enumerate([('auto', 'Tự động'), ('light', 'Sáng'), ('dark', 'Tối')]):
        _tcols[_tci].button(_tlbl, key=f"theme_btn_{_tk}", use_container_width=True,
                            type="primary" if st.session_state.get('theme_mode') == _tk else "secondary",
                            on_click=set_theme_mode, args=(_tk,))

    _sb_shift = ('Ca sáng · 06:00–14:00' if 6 <= now_vn().hour < 14
                 else 'Ca chiều · 14:00–22:00' if 14 <= now_vn().hour < 22 else 'Ca đêm · 22:00–06:00')
    st.markdown(
        f'<div class="sb-user"><div class="sb-av">T</div>'
        f'<div><div class="sb-un">Tân</div><div class="sb-ur">{_sb_shift}</div></div></div>',
        unsafe_allow_html=True)

# ── Thanh top bar: breadcrumb + trạng thái + hành động (thay banner "Welcome") ──
_page_name = MENU_LABELS.get(st.session_state.menu, 'Tổng quan ca trực')
_tb_now = now_vn()
_tb_d = st.session_state.get('daily_results')
_tb_rc = st.session_state.get('rc_results')
# Báo cáo ngày chỉ dựng khi đang ở Tổng quan VÀ đã có ít nhất 1 công cụ chạy
# xong — tránh dựng workbook thừa ở mọi trang, mọi lần rerun.
_tb_report = bool(_tb_d or _tb_rc) and st.session_state.menu == "dashboard"

with st.container(key="tan_topbar"):
    _tbl, _tbm, _tbr = st.columns([4.6, 1.25, 1.35], vertical_alignment="center")
    _tbl.markdown(
        f'<div class="tan-topbar"><span class="tan-crumb">Tân Hotel</span>'
        f'<span class="tan-sep">/</span><b>{_page_name}</b>'
        f'<span class="tan-topbar-r">'
        f'<span class="tan-chip"><span class="mi">calendar_today</span> {_tb_now.strftime("%d/%m/%Y")}</span></span></div>',
        unsafe_allow_html=True)
    if _tb_report:
        _tb_rp_date = (_tb_d or {}).get('date_str') or today_vn().strftime('%d_%m')
        _tb_wb = build_daily_report(_tb_rp_date.replace('_', '/'),
                                    _tb_d if _tb_d and _tb_d.get('has_xlsx') else None,
                                    (_tb_rc or {}).get('arr_stats'))
        _tbm.download_button("Xuất báo cáo", wb_to_bytes(_tb_wb), icon=":material/download:",
                             file_name=f"bao_cao_ngay_{_tb_rp_date}.xlsx",
                             mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                             use_container_width=True, key="tb_report_dl")
    elif st.session_state.menu == "dashboard":
        _tbm.button("Xuất báo cáo", icon=":material/download:", key="tb_report_off", use_container_width=True, disabled=True,
                    help="Mở Tổng quan ca trực và chạy ít nhất một công cụ để xuất báo cáo ngày")
    if st.session_state.menu != "daily":    # đang ở Xử lý hàng ngày thì không cần lối tắt tới chính nó
        _tbr.button("Xử lý hàng ngày", icon=":material/bolt:", key="tb_go_daily", use_container_width=True,
                    type="primary", on_click=go_menu, args=("daily",))

# ── Tạo file ARR từ file Arrival (Book) Smile ──────────────────────────────
def build_arr(book_bytes):
    """Tạo file ARR ĐÚNG định dạng của ARR Converter gốc (tool HTML riêng, không
    phải file mẫu in cũ):
    - 6 cột: Conf# / Arrival / Departure / Company / Notice / [số phòng] — đọc
      cột nguồn theo TÊN (Conf#, Folio#, Type, Arrival, Departure, Company,
      Notice), không theo vị trí cố định như bản cũ.
    - Font Patrick Hand toàn bộ; Conf# cỡ 50 đậm nền cam nhạt; số phòng cỡ 50;
      các ô còn lại cỡ 20. Dòng dữ liệu cao 120, dòng header cao 142.5.
    - Số phòng = số dòng Folio# hợp lệ trùng Conf# (bỏ dòng Type='**' - dummy).
    - Dòng phụ chèn ngay sau booking tương ứng, gộp A:F, nền màu theo loại:
      CÀ THẺ (cam) · THU TIỀN (xanh lá) · XEM LẠI BU (vàng) · FOC LATE C/O (xanh
      dương, tự đọc giờ trong Notice nếu có, vd "FOC LATE C/O 18:00").
    - Nhận diện nghiệp vụ đầy đủ (OTA, từ khóa CÀ THẺ/THU TIỀN/FOC/XEM LẠI BU)
      y hệt bộ từ khóa của ARR Converter gốc.
    """
    import re as _re2
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
    from openpyxl.utils import get_column_letter

    df = pd.read_excel(io.BytesIO(book_bytes), header=None)
    hdr = None
    for i in range(min(5, len(df))):
        if any(str(v).strip() == 'Conf#' for v in df.iloc[i] if pd.notna(v)):
            hdr = i; break
    if hdr is None:
        raise ValueError("Không tìm thấy dòng header chứa \"Conf#\" trong file. Kiểm tra lại file Arrival Smile.")

    headers = [str(v).strip() if pd.notna(v) else '' for v in df.iloc[hdr]]
    col = {}
    for i, h in enumerate(headers):
        if h and h not in col:
            col[h] = i
    data = df.iloc[hdr + 1:].reset_index(drop=True)

    def C(name):
        return col.get(name, -1)

    conf_c, folio_c, type_c = C('Conf#'), C('Folio#'), C('Type')
    arr_c, dep_c, comp_c, notice_c = C('Arrival'), C('Departure'), C('Company'), C('Notice')
    if -1 in (conf_c, folio_c, arr_c, comp_c):
        raise ValueError("File thiếu cột bắt buộc (Conf#, Folio#, Arrival, Company). Kiểm tra lại file.")

    # Sửa lỗi Excel đảo dd/mm↔mm/dd với ngày ≤12 từ Smile export (dùng chung hàm _fix_date)
    def _arr_fmt_date(v):
        fixed = _fix_date(v)
        if fixed is not None:
            return fixed.strftime('%d/%m/%y')
        return str(v).strip() if isinstance(v, str) and v.strip() else ''

    # ── Đếm số phòng (= số dòng Folio# hợp lệ) theo từng Conf#, bỏ dòng Type='**' (dummy) ──
    room_counts = {}
    dummy_count = 0
    for _, row in data.iterrows():
        conf = row.iloc[conf_c] if conf_c >= 0 else None
        folio = row.iloc[folio_c] if folio_c >= 0 else None
        if pd.notna(conf) and pd.notna(folio):
            typ = row.iloc[type_c] if type_c >= 0 else None
            if str(typ).strip() == '**':
                dummy_count += 1
                continue
            room_counts[conf] = room_counts.get(conf, 0) + 1

    # ── Danh sách booking theo ĐÚNG thứ tự xuất hiện, mỗi Conf# 1 dòng ──
    seen = set()
    ordered = []
    for _, row in data.iterrows():
        conf = row.iloc[conf_c] if conf_c >= 0 else None
        folio = row.iloc[folio_c] if folio_c >= 0 else None
        typ = row.iloc[type_c] if type_c >= 0 else None
        arr = row.iloc[arr_c] if arr_c >= 0 else None
        comp = row.iloc[comp_c] if comp_c >= 0 else None
        dep = row.iloc[dep_c] if dep_c >= 0 else None
        notice = row.iloc[notice_c] if notice_c >= 0 else None
        if pd.isna(conf) or pd.isna(folio) or pd.isna(arr) or pd.isna(comp):
            continue
        if str(typ).strip() == '**':
            continue
        if conf in seen:
            continue
        if not room_counts.get(conf):
            continue
        seen.add(conf)
        ordered.append({
            'type': 'bk', 'conf': conf,
            'arrival': _arr_fmt_date(arr),
            'departure': _arr_fmt_date(dep) if pd.notna(dep) else '',
            'company': str(comp).strip(),
            'notice': str(notice).strip() if pd.notna(notice) else '',
            'rooms': room_counts[conf],
        })
    if not ordered:
        raise ValueError("File không có dữ liệu booking hợp lệ nào.")

    # ── Bộ nhận diện nghiệp vụ — y hệt ARR Converter gốc ──
    ARR_OTA = ['EXPEDIA','BOOKING','AGODA','TRIP.COM','CTRIP','AIRBNB','TRAVELOKA',
        'KLOOK','KAYAK','PRICELINE','HOTELS.COM','ORBITZ','TRIVAGO','MAKEMYTRIP',
        'LASTMINUTE','HOSTELWORLD','WOTIF','HOTWIRE','VRBO','HOMEAWAY','IVIVU',
        'MYTOUR','LUXSTAY','VNTRIP','GOTADI','TRAVELPORT','SKYSCANNER','BESTPRICE',
        'LATEROOMS','EASYJET','RYANAIR','JETSTAR','HOTELBEDS','TOURICO','GETAROOM']
    ARR_CA_THE = ['TACC','CC UPON','CHARGE CC','CHARGE CARD','CREDIT CARD','DEBIT CARD',
        'CC AUTH','AUTH CC','AUTHORIZE CC','AUTHORIZE CARD','CC ON ARRIVAL',
        'BILL TO CC','SWIPE CC','SWIPE CARD','PRE-AUTH','PREAUTH','PREPAID CC',
        'CHARGE ON CC','CARD ON ARRIVAL','CC AT CI','CC AT CHECK','PAY BY CARD',
        'CARD PAYMENT','TC UPON','TC ON ARRIVAL','TAKE CC','TAKE CARD']
    ARR_THU_TIEN = ['PAY UPON','PAY ON ARRIVAL','CASH ON ARRIVAL','CASH UPON','COLLECT CASH',
        'COLLECT PAYMENT','COLLECT ON ARRIVAL','PAYMENT ON ARRIVAL','CASH PAYMENT',
        'CASH AT CHECK','CASH AT CI','DUE ON ARRIVAL','PAYABLE ON ARRIVAL',
        'PAY AT CI','PAY AT CHECK','CASH DUE','OUTSTANDING','BALANCE DUE',
        'PAYMENT DUE','COLLECT AT CI','COLLECT AT CHECK',
        'RC UPON','UPON C/I','UPON CI','UPON CHECK-IN','UPON CHECKIN',
        'GOA UPON','ROH UPON','COLLECT UPON']
    ARR_XEM_LAI = ['CASH UPON','CASH ON ARRIVAL','CASH AT CI','CASH PAYMENT',
        'PAY UPON','PAY AT CI','COLLECT CASH','CASH DUE']
    ARR_FOC_LCO = ['FOC LATE CHECK','FOC LATE CHECKOUT','FOC LATE C/O','FOC LCO',
        'LCO FOC','LATE CHECK OUT FOC','LATE CHECKOUT FOC','LATE C/O FOC',
        'COMP LATE CHECK','COMP LATE CHECKOUT','COMP LCO',
        'COMPLIMENTARY LATE CHECK','COMPLIMENTARY LCO',
        'GRATIS LATE CHECK','FREE LATE CHECK']

    def _pay_type(notice, company):
        n = str(notice or '').upper()
        co = str(company or '').upper()
        is_ota = any(o in co for o in ARR_OTA)
        is_ca_the = any(k in n for k in ARR_CA_THE)
        is_thu_tien = any(k in n for k in ARR_THU_TIEN)
        is_foc_lco = any(k in n for k in ARR_FOC_LCO)
        has_foc = 'FOC' in n or 'COMP' in n or 'COMPLIMENTARY' in n
        has_lco = 'LATE CHECK' in n or ' LCO' in n or 'LATE C/O' in n or 'LATE CHECKOUT' in n
        if is_foc_lco or (has_foc and has_lco):
            return 'foc_lco'
        if is_ota and any(k in n for k in ARR_XEM_LAI):
            return 'xem_lai_bu'
        if is_ca_the:
            return 'ca_the'
        if is_thu_tien:
            return 'thu_tien'
        return 'none'

    result = []
    for i, bk in enumerate(ordered):
        result.append(bk)
        if i >= len(ordered) - 1:
            continue
        pt = _pay_type(bk['notice'], bk['company'])
        if pt == 'ca_the':
            result.append({'type': 'sep', 'conf': 'CÀ THẺ'})
        elif pt == 'thu_tien':
            result.append({'type': 'sep', 'conf': 'THU TIỀN'})
        elif pt == 'xem_lai_bu':
            result.append({'type': 'sep', 'conf': 'XEM LẠI BU'})
        elif pt == 'foc_lco':
            m = _re2.search(r'\b(\d{1,2}[:Hh]\d{2})\b', bk['notice'])
            time_str = (' ' + m.group(1).upper()) if m else ''
            result.append({'type': 'sep', 'conf': 'FOC LATE C/O' + time_str})

    # ── Xuất Excel đúng định dạng ARR Converter gốc ──
    wb = Workbook(); ws = wb.active; ws.title = 'Sheet1'
    for i, w in enumerate([39.4, 15.1, 16.0, 21.9, 50.0, 10.3], 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    thin = Side(style='thin')
    border_all = Border(top=thin, bottom=thin, left=thin, right=thin)
    center_wrap = Alignment(horizontal='center', vertical='center', wrap_text=True)
    conf_fill = PatternFill('solid', fgColor='FDEADA')
    fill_colors = {'CÀ THẺ': 'FDEADA', 'THU TIỀN': 'D4F4E8', 'XEM LẠI BU': 'FFF8DC'}

    ws.row_dimensions[1].height = 142.5
    for i, h in enumerate(['Conf#', 'Arrival', 'Departure', 'Company', 'Notice', None], 1):
        cell = ws.cell(1, i)
        cell.value = h
        cell.font = Font(name='Patrick Hand', size=50 if h == 'Conf#' else 20)
        cell.alignment = center_wrap
        cell.border = border_all

    r = 2
    for item in result:
        ws.row_dimensions[r].height = 120.0
        if item['type'] == 'sep':
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
            label = item.get('conf') or 'CÀ THẺ'
            color = fill_colors.get(label) or ('D6EAF8' if label.startswith('FOC LATE C/O') else 'FDEADA')
            cell = ws.cell(r, 1)
            cell.value = label
            cell.font = Font(name='Patrick Hand', size=50)
            cell.alignment = center_wrap
            cell.fill = PatternFill('solid', fgColor=color)
            cell.border = border_all
        else:
            vals = [item['conf'], item['arrival'], item['departure'], item['company'], item['notice'], item['rooms']]
            for ci, v in enumerate(vals, 1):
                cell = ws.cell(r, ci)
                cell.value = v
                cell.font = Font(name='Patrick Hand', size=50 if ci in (1, 6) else 20, bold=(ci == 1))
                cell.alignment = center_wrap
                cell.border = border_all
                if ci == 1:
                    cell.fill = conf_fill
        r += 1

    bookings = [x for x in result if x['type'] == 'bk']
    stats = {
        'bookings': len(bookings),
        'rooms': sum(b['rooms'] for b in bookings),
        'ota': sum(1 for b in bookings if any(o in b['company'].upper() for o in ARR_OTA)),
        'dummy': dummy_count,
        'ca_the': sum(1 for x in result if x['type'] == 'sep' and x['conf'] == 'CÀ THẺ'),
        'thu_tien': sum(1 for x in result if x['type'] == 'sep' and x['conf'] == 'THU TIỀN'),
        'xem_lai_bu': sum(1 for x in result if x['type'] == 'sep' and x['conf'] == 'XEM LẠI BU'),
        'foc_lco': sum(1 for x in result if x['type'] == 'sep' and x['conf'].startswith('FOC LATE C/O')),
    }
    return wb, stats


# ── Dashboard ca trực ─────────────────────────────────────────────────────
@st.fragment
def _render_dashboard():
    _now = now_vn()
    _thu = ['Thứ Hai', 'Thứ Ba', 'Thứ Tư', 'Thứ Năm', 'Thứ Sáu', 'Thứ Bảy', 'Chủ Nhật'][_now.weekday()]
    _shift = ('Ca sáng' if 6 <= _now.hour < 14 else 'Ca chiều' if 14 <= _now.hour < 22 else 'Ca đêm')

    _d = st.session_state.get('daily_results')
    _d_done = bool(_d and (_d.get('has_xlsx') or _d.get('has_dk14')))   # đã ra file hồ sơ (không tính lần chỉ đếm Check-in)
    _rc = st.session_state.get('rc_results')
    # Tiến độ đã lưu trên đĩa cho HÔM NAY — còn nguyên dù tải lại trang hoặc
    # công cụ đó được chạy ở 1 phiên/tab khác trước đó trong ngày.
    _ptasks = st.session_state.get('progress', {}).get('tasks', {})
    _p_daily = _ptasks.get('daily', {})
    _p_regcard = _ptasks.get('regcard', {})

    st.markdown(f'<div class="tan-h1">Tổng quan ca trực</div>'
                f'<div class="tan-h1sub">{_thu}, {_now.strftime("%d/%m/%Y")} · {_shift} · '
                f'cập nhật {_now.strftime("%H:%M")}</div>', unsafe_allow_html=True)

    # Số liệu khách: ưu tiên kết quả phiên hiện tại, dự phòng bản đã lưu trong ngày
    if _d and _d.get('has_xlsx'):
        _iss_d = _d.get('issues')
        _n_red = int((_iss_d['Mức độ'] == '🔴').sum()) if _iss_d is not None and len(_iss_d) else 0
        _n_yel = int((_iss_d['Mức độ'] == '🟡').sum()) if _iss_d is not None and len(_iss_d) else 0
        _hero = {'total': _d['total'], 'intl': _d['intl'], 'vn': _d['vn'], 'red': _n_red, 'yellow': _n_yel,
                 'rooms': _d.get('rooms_cnt'), 'cin': _d.get('checkin_n'), 'cout': _d.get('checkout_n'),
                 'visa_watch': len(_d.get('visa_watch') or []),
                 'unknown_nats': len(_d.get('unknown_nats') or []),
                 'invalid_ids': len(_d.get('kbtt_invalid_ids') or []), 'stale': None}
    elif (_p_daily.get('summary') or {}).get('total') is not None:   # có kết quả XLSX đã lưu
        _ps = _p_daily['summary']
        _hero = {'total': _ps.get('total'), 'intl': _ps.get('intl'), 'vn': _ps.get('vn'),
                 'red': _ps.get('red_issues') or 0, 'yellow': _ps.get('yellow_issues') or 0,
                 'rooms': _ps.get('rooms_cnt'), 'cin': _ps.get('checkin_n'), 'cout': _ps.get('checkout_n'),
                 'visa_watch': _ps.get('visa_watch_count') or 0,
                 'unknown_nats': 0, 'invalid_ids': 0, 'stale': _p_daily.get('time')}
    else:
        _hero = None

    # Số khách + phòng ở thẻ HERO lấy từ file ĐK14 (IH) — là danh sách khách thực
    # tế đang ở và sắp trả phòng, chính xác hơn số đếm từ file XLSX (ARR ngày cũ,
    # khách trong đó đã nằm sẵn trong IH). XLSX vẫn dùng cho kiểm tra dữ liệu,
    # cảnh báo, visa ở các thẻ khác. Check-in lấy từ Arrival List (Xử lý hàng ngày).
    # Tab để mở qua đêm: số trong phiên là của HÔM QUA → bỏ, không hiện dưới nhãn "hôm nay" (như Check-in bên dưới).
    _dk_ses = (_d or {}).get('dk14_stats')
    if _dk_ses and _dk_ses.get('date') != today_vn().isoformat():
        _dk_ses = None
    _cnt = _dk_ses or (_p_daily.get('summary') or {}).get('dk14')
    _cnt_live = bool(_dk_ses)
    # Check-in: đếm từ Arrival List ở Xử lý hàng ngày (cách đếm của công cụ Đếm Khách & Phòng). Chỉ nhận số đếm
    # TRONG HÔM NAY — tab để mở qua đêm không được hiện số của hôm qua.
    _cin = (_d or {}).get('checkin') or (_p_daily.get('summary') or {}).get('checkin')
    if _cin and _cin.get('day') != today_vn().isoformat():
        _cin = None

    def _hero_cell(label, val, sub=''):
        # số luôn dính với đơn vị ("27 phòng"): ô hẹp (điện thoại) chỉ xuống dòng ở chỗ khác, không tách "27 / phòng"
        sub = sub.replace(' khách', ' khách').replace(' phòng', ' phòng')
        _s = f'<div class="tan-hero-ks">{sub}</div>' if sub else ''
        return (f'<div><div class="tan-hero-k">{label}</div>'
                f'<div class="tan-hero-v">{"—" if val is None else val}</div>{_s}</div>')

    def _cin_cell():
        _lab = '<span class="mi">key</span> Check-in'
        if not _cin:
            return _hero_cell(_lab, None, 'tải Arrival List ở Xử lý hàng ngày')
        _by = _cin.get('by') or {}
        _g = lambda k: _by.get(k) or {'guests': 0, 'rooms': 0}
        _ln = [f"QT {_g('FOREIGN')['guests']} khách · {_g('FOREIGN')['rooms']} phòng",
               f"VN {_g('VN')['guests']} khách · {_g('VN')['rooms']} phòng"]
        for _k, _t in (('GROUP', 'Đoàn'), ('UNCERTAIN', 'Chưa rõ')):
            if _g(_k)['guests'] or _g(_k)['rooms']:
                _ln.append(f"{_t} {_g(_k)['guests']} khách" + (f" · {_g(_k)['rooms']} phòng" if _g(_k)['rooms'] else ''))
        _ln.append(f"Tổng {_cin['rooms']} phòng")
        _ad = _cin.get('arr_date')
        if _ad and _ad != today_vn().isoformat():
            _ln.append(f"⚠ file ngày {datetime.date.fromisoformat(_ad):%d/%m}")
        return _hero_cell(_lab, _cin['total'], '<br>'.join(_ln))

    # ── HÀNG 1: thẻ HERO + 2 ô số liệu nằm ngang xếp chồng ──
    # Cả 3 là HTML thuần nên đặt chung 1 khối lưới CSS (.tan-row1): hero và cụm ô số liệu luôn cao bằng
    # nhau, cạnh dưới thẳng hàng, không cần chiều cao cố định.
    if _cnt:
        _stay, _cout = _cnt['stay'], _cnt['cout']
        _yday = _yesterday_total()
        _cmp = ''
        if _yday:
            _delta = _stay['total'] - _yday
            _cmp = (f'▲ {_delta} khách so với hôm qua · ' if _delta > 0 else
                    f'▼ {abs(_delta)} khách so với hôm qua · ' if _delta < 0 else
                    'bằng hôm qua · ')
        _room_txt = f"{_stay['rooms']} phòng có khách · " if _stay['rooms'] else ''
        _unk_txt = f"{_stay['unk']} khách chưa rõ quốc tịch · " if _stay['unk'] else ''
        _stale_txt = ("cập nhật trong phiên này" if _cnt_live
                      else f"số liệu lúc {_cnt.get('time') or '—'}")
        _hero_html = (
            '<div class="tan-hero">'
            '<div class="tan-hero-lab"><span class="mi">bed</span> Tổng khách lưu trú hôm nay</div>'
            f'<div class="tan-hero-val">{_stay["total"]}</div>'
            f'<div class="tan-hero-sub">{_cmp}{_room_txt}{_unk_txt}{_stale_txt}</div>'
            '<div class="tan-hero-split">'
            + _hero_cell('<span class="mi">public</span> Quốc tế', _stay['intl'], f"{_stay['intl_rooms']} phòng")
            + _hero_cell('<span class="mi">flag</span> Việt Nam', _stay['vn'], f"{_stay['vn_rooms']} phòng")
            + _cin_cell()
            + _hero_cell('<span class="mi">logout</span> Check-out', _cout['total'],
                         f"QT {_cout['intl']} khách · {_cout['intl_rooms']} phòng<br>"
                         f"VN {_cout['vn']} khách · {_cout['vn_rooms']} phòng<br>"
                         f"Tổng {_cout['rooms']} phòng")
            + '</div></div>')
    else:
        _hero_html = (
            '<div class="tan-hero">'
            '<div class="tan-hero-lab"><span class="mi">waving_hand</span> Chào ca trực</div>'
            '<div class="tan-hero-val" style="font-size:1.45rem">Chưa có số liệu hôm nay</div>'
            '<div class="tan-hero-sub">Xử lý file <b>IH</b> ở <b>Xử lý hàng ngày</b> (làm ĐK14) '
            '— số khách và phòng đang ở sẽ tự lên đây.</div>'
            '<div class="tan-hero-split">'
            '<div><div class="tan-hero-k"><span class="mi">public</span> Quốc tế</div><div class="tan-hero-v">—</div></div>'
            '<div><div class="tan-hero-k"><span class="mi">flag</span> Việt Nam</div><div class="tan-hero-v">—</div></div>'
            + _cin_cell() +
            '<div><div class="tan-hero-k"><span class="mi">logout</span> Check-out</div><div class="tan-hero-v">—</div></div>'
            '</div></div>')

    _red_n = _hero['red'] if _hero else None
    _cls = 'err' if _red_n else 'ok'
    _rate = st.session_state.get('rate_input') or (_d or {}).get('rate')
    _kpi_html = (
        '<div class="tan-kpis">'
        f'<div class="tan-kpi"><span class="kpi-ic {_cls}"><span class="mi">warning</span></span>'
        '<div class="tan-kpi-m"><div class="kpi-lab">Lỗi dữ liệu</div>'
        f'<div class="kpi-sub">{"cần sửa trước khi nộp" if _red_n else ("dữ liệu sạch" if _hero else "chưa có dữ liệu")}</div></div>'
        f'<div class="kpi-val {"err" if _red_n else ""}">{_red_n if _hero else "—"}</div></div>'
        '<div class="tan-kpi"><span class="kpi-ic acc"><span class="mi">currency_exchange</span></span>'
        '<div class="tan-kpi-m"><div class="kpi-lab">Tỷ giá VCB</div>'
        f'<div class="kpi-sub">{"USD → VNĐ (chuyển khoản)" if _rate else "lấy tỷ giá ở Xử lý hàng ngày"}</div></div>'
        f'<div class="kpi-val">{f"{_rate:,.0f}" if _rate else "—"}</div></div>'
        '</div>')
    st.markdown(f'<div class="tan-row1">{_hero_html}{_kpi_html}</div>', unsafe_allow_html=True)

    # ── HÀNG 2: tiến độ công việc + cảnh báo (2 panel cao bằng nhau theo nội dung) ──
    # Ô tick "xong": nền --ok + dấu tick màu nền thẻ (--surf) → sáng: tick trắng trên xanh đậm, tối: tick tối trên xanh
    # nhạt, đều ≥3:1 (trước đây tick trắng trên dải xanh nhạt #34d399→#059669 chỉ ~2.6:1)
    _TICK_ON = ('<span class="mi" style="margin:0;display:inline-flex;align-items:center;justify-content:center;'
                'width:20px;height:20px;border-radius:var(--r-sm);background:var(--ok);'
                'color:var(--surf);font-size:16px;vertical-align:-5px;">check</span>')
    _TICK_OFF = ('<span style="display:inline-block;width:20px;height:20px;border-radius:var(--r-sm);'
                 'border:1.5px solid var(--line);vertical-align:-5px;"></span>')
    _r2a, _r2b = st.columns(2, gap="medium")

    with _r2a:
        with st.container(border=True, height="stretch", key='dash_tasks'):
            _tasks = [
                # chỉ đếm Check-in (không có file khách / IH) chưa tính là đã xử lý hàng ngày
                ("Xử lý hàng ngày (KBTT · VNM · ĐK14)", _d_done or _p_daily.get('done'),
                 "daily", None if _d_done else _p_daily.get('time')),
                ("Regcard + file ARR", _rc is not None or _p_regcard.get('done'),
                 "regcard", None if _rc else _p_regcard.get('time')),
            ]
            _done_n = sum(1 for _t in _tasks if _t[1])
            _pend = next((_t[2] for _t in _tasks if not _t[1]), None)
            _hc1, _hc2 = st.columns([2.5, 1], vertical_alignment="center")
            _hc1.markdown(f'<div class="pan-h" style="border:0;padding-bottom:0;margin-bottom:0">'
                          f'<span class="pan-t">Tiến độ công việc trong ca</span>'
                          f'<span class="tan-chip">{_done_n}/{len(_tasks)}</span></div>',
                          unsafe_allow_html=True)
            _hc2.button("Xem tất cả →", key="dash_seeall", use_container_width=True,
                        disabled=_pend is None,
                        help="Mở công cụ chưa chạy đầu tiên trong ca",
                        on_click=go_menu, args=(_pend or "daily",))
            st.markdown('<div style="border-bottom:1px solid var(--line2);margin:0 0 .35rem"></div>',
                        unsafe_allow_html=True)
            _row_html = []
            for _label, _done, _target, _stale_time in _tasks:
                _chip = ('<span class="tan-chip ok">Xong</span>' if _done
                         else '<span class="tan-chip">Chưa chạy</span>')
                _tm = _stale_time or ('<span class="mi" style="margin:0">check</span>' if _done else '—')
                _row_html.append(
                    f'<div class="pan-task">{_TICK_ON if _done else _TICK_OFF}'
                    f'<span class="pan-rt">{_label}</span>{_chip}'
                    f'<span class="pan-time">{_tm}</span></div>')
            st.markdown(''.join(_row_html), unsafe_allow_html=True)
            # 2 dòng tóm tắt cuối panel — số booking/phòng đến (khi Regcard + ARR đã chạy)
            _sum_as = (_rc or {}).get('arr_stats') or _p_regcard.get('summary')
            st.markdown(
                f'<div class="pan-foot"><div class="pan-line"><span>Phòng đến trong ngày</span>'
                f'<span class="pan-v">{(_sum_as or {}).get("rooms", "—")}</span></div>'
                f'<div class="pan-line"><span>Booking đã xử lý</span>'
                f'<span class="pan-v">{(_sum_as or {}).get("bookings", "—")}</span></div></div>',
                unsafe_allow_html=True)

    with _r2b:
        with st.container(border=True, height="stretch", key='dash_alerts'):
            _alerts = []
            if _hero:
                if _hero.get('red'):
                    _alerts.append(('r', '<span class="mi" style="color:var(--err)">error</span>', f"{_hero['red']} vấn đề cần sửa",
                                    'phải xử lý trước khi nộp hồ sơ công an'))
                if _hero.get('visa_watch'):
                    _alerts.append(('a', '<span class="mi">badge</span>', f"{_hero['visa_watch']} khách sắp hết hạn tạm trú",
                                    'kiểm tra ở Xử lý hàng ngày'))
                if _hero.get('yellow'):
                    _alerts.append(('a', '<span class="mi" style="color:var(--warn)">warning</span>', f"{_hero['yellow']} vấn đề nên kiểm tra",
                                    'không chặn nộp hồ sơ'))
                if _hero.get('invalid_ids'):
                    _alerts.append(('a', '<span class="mi">id_card</span>', f"{_hero['invalid_ids']} khách chưa có hộ chiếu thật",
                                    'đã để trống số giấy tờ trong KBTT'))
                if _hero.get('unknown_nats'):
                    _alerts.append(('a', '<span class="mi">public</span>', f"{_hero['unknown_nats']} quốc tịch chưa có mã",
                                    'đã giữ nguyên chữ gốc, cần kiểm tra'))
            # cùng cấu trúc hàng tiêu đề + đường kẻ với panel tiến độ để 2 tiêu đề thẳng trục
            _ah1, _ah2 = st.columns([2.5, 1], vertical_alignment="center")
            _ah1.markdown(f'<div class="pan-h" style="border:0;padding-bottom:0;margin-bottom:0">'
                          f'<span class="pan-t"><span class="mi">warning</span> Cảnh báo</span>'
                          f'<span class="tan-chip">{len(_alerts)}</span></div>', unsafe_allow_html=True)
            st.markdown('<div style="border-bottom:1px solid var(--line2);margin:0 0 .35rem"></div>',
                        unsafe_allow_html=True)
            if _alerts:
                st.markdown(''.join(
                    f'<div class="pan-al {_k}"><div class="pan-al-ic">{_ic}</div>'
                    f'<div><div class="pan-al-t">{_t}</div><div class="pan-al-m">{_m}</div></div></div>'
                    for _k, _ic, _t, _m in _alerts), unsafe_allow_html=True)
            elif _hero:
                st.markdown('<div class="pan-empty"><span class="mi" style="color:var(--ok)">check_circle</span> Không có cảnh báo nào — dữ liệu hôm nay sạch.</div>',
                            unsafe_allow_html=True)
            else:
                st.markdown('<div class="pan-empty">Cảnh báo sẽ hiện sau khi chạy '
                            '<b>Xử lý hàng ngày</b>.</div>', unsafe_allow_html=True)

    st.write("")

if st.session_state.menu == "dashboard":
    _render_dashboard()

# ── Luồng "xử lý xong → kết quả lên đầu" (dùng chung cho Xử lý hàng ngày và Regcard + ARR) ────────────
# Form (cài đặt + file) gập lại khi đã có kết quả, nhưng các ô VẪN được dựng trong trang (CSS chỉ ẩn đi) nên file
# đã tải lên không bị mất; nút "Sửa / chạy lại" mở form ra. Đầu trang: 3 bước + dòng "Đã dùng …". Thanh hành động
# (trạng thái + nút tải) dính ở trên khi cuộn nên nút tải luôn trong tầm tay, không phải cuộn xuống cuối trang.
def _flow_toggle(key):
    st.session_state[key] = not st.session_state.get(key, False)


def _flow_head(prefix, steps, pills):
    """Thanh 3 bước + dòng "Đã dùng …" kèm nút Sửa / chạy lại (gọi bên trong khung đầu trang)."""
    from html import escape as _esc
    _editing = st.session_state.get(f'{prefix}_edit', False)
    _s = [f'<div class="flow-step done"><span>✓</span>{_esc(steps[0])}</div>',
          f'<div class="flow-step done"><span>✓</span>{_esc(steps[1])}</div>',
          f'<div class="flow-step now" aria-current="step"><span>3</span>{_esc(steps[2])}</div>']
    st.markdown('<div class="flow-steps">' + '<div class="flow-sep"></div>'.join(_s) + '</div>', unsafe_allow_html=True)
    with st.container(key=f"{prefix}_sum"):
        _l, _r = st.columns([5, 1.4], vertical_alignment="center")
        _l.markdown('<div class="flow-sum"><b class="flow-sum-t">Đã dùng</b>' + ''.join(
            f'<span class="flow-pill">{_esc(k)} <b>{_esc(str(v))}</b></span>' for k, v in pills if v not in (None, ''))
            + '</div>', unsafe_allow_html=True)
        _r.button("Thu gọn" if _editing else "Sửa / chạy lại", key=f"{prefix}_edit_btn", use_container_width=True,
                  icon=":material/expand_less:" if _editing else ":material/edit:",
                  on_click=_flow_toggle, args=(f'{prefix}_edit',))
    if not _editing:   # dấu cho CSS: gập form lại
        st.markdown('<span class="flow-collapsed"></span>', unsafe_allow_html=True)


def _flow_status(msg, chips):
    """Dòng trạng thái của thanh hành động: biểu tượng + câu + chip (chip có chữ rõ nghĩa, không chỉ dựa vào màu)."""
    return ('<div class="flow-status" role="status"><span class="mi">check_circle</span>' + msg + ''.join(
        f'<span class="tan-chip {c}">{t}</span>' for c, t in chips) + '</div>')


def _flow_scroll_top():
    """Kéo khung nội dung về đầu trang (sau khi xử lý xong form gập lại, kết quả nằm trên cùng)."""
    st.iframe("""<script>(function(){var m = window.parent.document.querySelector('[data-testid="stMain"]');
        if (m) { m.scrollTo({top: 0, behavior: 'smooth'}); }})();</script>""", height=1)


def _daily_bar(bar_box, _dr):
    """Thanh hành động dính của Xử lý hàng ngày: trạng thái + "Tải riêng từng file" + "Tải về tất cả (ZIP)"."""
    _chips = []
    _iss = _dr.get('issues')
    if _dr.get('has_xlsx') and _iss is not None:
        _n_red = int((_iss['Mức độ'] == '🔴').sum()) if len(_iss) else 0
        _n_yel = int((_iss['Mức độ'] == '🟡').sum()) if len(_iss) else 0
        _chips += [('err' if _n_red else 'ok', f'{_n_red} lỗi'), ('warn' if _n_yel else 'ok', f'{_n_yel} cảnh báo')]
    if _dr.get('has_dk14'):
        _n_w = sum(1 for t, *_ in (_dr.get('dk14_issues') or []) if t == 'warn')
        _chips.append(('warn', f'ĐK14: {_n_w} cần xem') if _n_w else ('ok', 'ĐK14 sạch'))
    if _dr.get('star_hits'):
        _chips.append(('err', f"{len(_dr['star_hits'])} dòng có dấu *"))
    if _dr.get('checkin_file'):
        _chips.append(('ok', f"Check-in {_dr['checkin']['total']} khách") if _dr.get('checkin')
                      else ('err', 'Check-in: không đọc được'))
    with bar_box:
        if not _dr.get('files'):      # chỉ đếm Check-in: không có file hồ sơ nào để tải
            st.markdown(_flow_status('Xử lý hoàn tất', _chips), unsafe_allow_html=True)
            return
        _c1, _c2, _c3 = st.columns([3.4, 1.4, 1.6], vertical_alignment="center")
        _c1.markdown(_flow_status('Xử lý hoàn tất', _chips), unsafe_allow_html=True)
        with _c2:
            if _dr.get('files'):
                with st.popover("Tải riêng từng file", icon=":material/folder_zip:", use_container_width=True):
                    for _fn, _fb in _dr['files'].items():
                        st.download_button(_fn, _fb, icon=":material/download:", file_name=_fn,
                                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                           use_container_width=True, key=f"dl_single_{_fn}", on_click="ignore")
        _c3.download_button("Tải về tất cả (ZIP)", icon=":material/download:", data=_dr['zip'],
                            file_name=f"hotel_{_dr['date_str']}.zip", mime="application/zip",
                            use_container_width=True, type="primary", key="dl_daily_zip", on_click="ignore")


# ── Daily processing screen ───────────────────────────────────────────────
@st.fragment
def _render_daily():
    # Khung đặt chỗ THEO THỨ TỰ HIỂN THỊ: đầu trang → form → thanh hành động dính; kết quả ghi tiếp ngay bên dưới.
    # Container tạo trước vẫn điền được SAU khi form chạy xong, nhờ vậy kết quả mới lên đầu trang được.
    head_box = st.container(key="daily_head")
    form_box = st.container(key="daily_form")
    bar_box = st.container(key="daily_bar")
    _scroll_top = False
    with head_box:
        st.markdown('<div class="tan-h1">Xử lý hàng ngày</div>'
                    '<div class="tan-h1sub">Tải file khách và file IH, kiểm tra dữ liệu rồi tải về KBTT · VNM · ĐK14 '
                    '· đếm Check-in từ Arrival List</div>',
                    unsafe_allow_html=True)
    with form_box:
        st.markdown('<div class="section-label"><span class="mi">settings</span>Cài đặt</div>', unsafe_allow_html=True)
        with st.container(border=True):
            col1, col2 = st.columns(2)
            with col1:
                if 'rate_input' not in st.session_state:
                    st.session_state.rate_input = 29535.15
                def _apply_vcb_rate():
                    try:
                        _rates, _ts = fetch_vcb_rates()
                        st.session_state.rate_input = _rates['USD']
                        _eur = f" · EUR {_rates['EUR']:,.2f}" if _rates.get('EUR') else ''
                        st.session_state['vcb_note'] = (
                            f"Tỷ giá chuyển khoản VCB lúc {_ts}: USD {_rates['USD']:,.2f}{_eur} "
                            f"— đã điền USD vào ô tỷ giá.")
                    except Exception as _e:
                        st.session_state['vcb_note'] = (
                            f"Không lấy được tỷ giá VCB ({_e}) — nhập tay như bình thường.")
                rate = st.number_input("Tỷ giá USD/EUR → VNĐ", step=0.01, format="%.2f", key="rate_input")
                st.button("Lấy tỷ giá VCB (chuyển khoản)", icon=":material/sync:", on_click=_apply_vcb_rate, key="btn_vcb")
                if st.session_state.get('vcb_note'):
                    st.caption(st.session_state['vcb_note'])
            with col2:
                today = today_vn()
                date_str = st.text_input("Ngày (dùng cho tên file)", value=f"{today.day}_{today.month:02d}")

        st.write("")
        st.markdown('<div class="section-label"><span class="mi">local_police</span>Cài đặt ĐK14</div>', unsafe_allow_html=True)
        with st.container(border=True):
            col_n, col_c = st.columns(2)
            with col_n:
                dk_notifier = st.text_input(
                    "Người thông báo lưu trú", value="Đỗ Duy Tân", key="dk_notifier",
                    help="Điền vào cột (11) khi file nguồn không có sẵn tên. Đổi được tuỳ ý.")
            with col_c:
                dk_checkin = st.date_input(
                    "Ngày check-in mặc định", value=today, key="dk_checkin", format="DD/MM/YYYY",
                    help="Dùng cho ô 'Từ ngày' ở đầu sổ, và cho khách thiếu ngày đến trong file nguồn.")

        st.write("")
        st.markdown('<div class="section-label"><span class="mi">upload_file</span>Tải file lên</div>', unsafe_allow_html=True)
        with st.container(border=True, key="daily_upl"):
            col_x, col_s = st.columns(2)
            with col_x:
                xlsx_file = st.file_uploader("File XLSX — Dữ liệu khách (bắt buộc)", type=['xlsx'], key="daily_xlsx")
            with col_s:
                xls_file = st.file_uploader("File IH — Nguồn ĐK14 (tùy chọn)", type=['xls', 'xlsx'], key="daily_xls")

            # Lưới 2 × 2 cùng nhịp với hàng trên; nhãn ngắn cùng mẫu "File … — … (tùy chọn)", giải thích để trong dấu ?
            col_v, col_a = st.columns(2)
            with col_v:
                visa_file = st.file_uploader(
                    "File Visa — Date visa cho KBTT (tùy chọn)", type=['xlsx'], key="daily_visa",
                    help="Dữ liệu thô date visa — dùng để tự điền cột 'Thời hạn tạm trú tại VN' trong hồ sơ KBTT.")
            with col_a:
                arr_file = st.file_uploader(
                    "File Arrival List — Đếm Check-in (tùy chọn)", type=['pdf', 'xlsx', 'xls', 'csv'], key="daily_arr",
                    help="Đếm khách & phòng Check-in cho Tổng quan, cùng cách đếm của công cụ Đếm Khách & Phòng. "
                         "Nhận PDF Arrival List của PMS, hoặc file Excel/CSV có cột số phòng (Rm), Folio#, tên khách "
                         "và #Gst. Không cần các file khác cũng đếm được.")

        st.write("")

        if st.button("Bắt đầu xử lý", icon=":material/bolt:", type="primary",
                     disabled=(xlsx_file is None and xls_file is None and arr_file is None), use_container_width=True):
            with st.spinner("Đang xử lý..."):
                try:
                    progress = st.progress(0, text="Bắt đầu...")
                    zip_buf = io.BytesIO()
                    files_made = []
                    has_xlsx = xlsx_file is not None
                    has_dk14 = False
                    conv = 0; gks_cnt = 0; gbl_cnt = 0
                    df = None; df_intl = None; df_vn = None
                    visa_map = {}; visa_unmatched = []; visa_source = None
                    cin_stats = cin_detail = cin_err = None
                    kbtt_invalid_ids = []; vnm_ward_unmatched = []; dk14_skipped = []; cnt_report = []
                    # Đọc file visa (nếu có) → map tên → date visa
                    if visa_file is not None:
                        try:
                            visa_map = parse_visa_file(visa_file.read())
                        except Exception as _ve:
                            st.warning(f"Không đọc được file visa: {_ve}", icon=":material/warning:")

                    out_files = {}   # tên file → bytes: dùng cho ZIP + nút tải từng file riêng
                    _issues = None; _visa_watch = []
                    with zipfile.ZipFile(zip_buf, 'w', zipfile.ZIP_DEFLATED) as zf:
                        # ── Xử lý file XLSX (nếu có) ──
                        if has_xlsx:
                            progress.progress(10, text="Quy đổi tỷ giá...")
                            xlsx_bytes = xlsx_file.read()
                            wb, conv = process_xlsx(xlsx_bytes, rate)

                            # Chia giá phòng connecting SAU khi đã quy đổi tỷ giá — ĐƠN GIÁ
                            # nguồn có thể vẫn ở dạng ngoại tệ nhỏ (VD "278.35" EUR) lúc này
                            # còn là số NGUYÊN chưa quy đổi; chia trước rồi mới quy đổi từng
                            # nửa riêng lẻ sẽ làm tròn 2 lần → sai số hàng nghìn đồng so với
                            # quy đổi trước rồi mới chia (đã xảy ra thực tế: 278.35 EUR bị cắt
                            # về 278, chia 139/139, mỗi bên quy đổi ra ~4.150.550đ — lệch hẳn
                            # so với quy đổi cả 278.35 rồi mới chia đúng 8.313.043 → chia đôi).
                            progress.progress(15, text="Chia giá phòng connecting...")
                            wb_bytes_conv = wb_to_bytes(wb)
                            wb_bytes_conv, cnt_report = split_connecting_room_prices(wb_bytes_conv)
                            wb = load_workbook(io.BytesIO(wb_bytes_conv))
                            # Ép các cột dạng mã đọc bằng chuỗi — nếu không, pandas tự suy
                            # diễn cột "trông giống số" thành float, làm mất số 0 đứng đầu
                            # (vd số điện thoại "0912345678" → 912345678.0). An toàn kể cả
                            # khi cột không tồn tại trong file (bỏ qua, không lỗi).
                            _id_cols = {c: str for c in
                                       ('SỐ GIẤY TỜ', 'SỐ ĐIỆN THOẠI', 'SỐ PHÒNG', 'MÃ CHECKIN')}
                            df = pd.read_excel(io.BytesIO(xlsx_bytes), dtype=_id_cols)
                            df_intl = df[df['LOẠI KHÁCH']=='Quốc tế'].reset_index(drop=True)
                            df_vn   = df[df['LOẠI KHÁCH']=='Việt Nam'].reset_index(drop=True)

                            progress.progress(25, text="Kiểm tra chất lượng dữ liệu...")
                            _issues = validate_guests(df)
                            _visa_watch = check_visa_expiry(df_intl, visa_map=visa_map)

                            progress.progress(35, text="Tách file Quốc tế / Việt Nam...")
                            wb_intl = split_wb(wb, 'Quốc tế')
                            wb_vn   = split_wb(wb, 'Việt Nam')

                            progress.progress(50, text="Điền mẫu KBTT...")
                            wb_kbtt, visa_unmatched, visa_source, kbtt_invalid_ids = build_kbtt(df_intl, visa_map=visa_map)

                            progress.progress(65, text="Điền mẫu Thông báo lưu trú VNM...")
                            wb_vnm, gks_cnt, gbl_cnt, vnm_ward_unmatched = build_vnm(df_vn)

                            out_files[f'converted_{date_str}.xlsx']      = wb_to_bytes(wb)
                            out_files[f'KhachQuocTe_{date_str}.xlsx']    = wb_to_bytes(wb_intl)
                            out_files[f'KhachVietNam_{date_str}.xlsx']   = wb_to_bytes(wb_vn)
                            out_files[f'ho_so_KBTT_NNN_{date_str}.xlsx'] = wb_to_bytes(wb_kbtt)
                            out_files[f'thong_bao_luu_tru_VNM_{date_str}.xlsx'] = wb_to_bytes(wb_vnm)
                            files_made += ["converted (file chung)", "KhachQuocTe", "KhachVietNam",
                                           "KBTT NNN", "Thông báo lưu trú VNM"]

                        # ── Xử lý file ĐK14 (độc lập, chỉ cần file nguồn IH) ──
                        if xls_file:
                            progress.progress(85, text="Điền mẫu ĐK14...")
                            xls_bytes = xls_file.read()
                            (dk14_bytes, dk_count, dk14_skipped,
                             dk14_issues, dk14_map, dk14_stats) = build_dk14(xls_bytes, dk_notifier, dk_checkin)
                            out_files[f'dk14_{date_str}.xlsx'] = dk14_bytes
                            has_dk14 = True
                            files_made.append("ĐK14")

                        for _ofn, _ofb in out_files.items():
                            zf.writestr(_ofn, _ofb)

                    # ── Đếm Check-in từ Arrival List (độc lập: lỗi ở đây không làm hỏng các file hồ sơ ở trên) ──
                    if arr_file is not None:
                        progress.progress(95, text="Đếm khách & phòng Check-in...")
                        try:
                            cin_stats, cin_detail = count_checkin_file(arr_file.name, arr_file.getvalue())
                        except Exception as _ce:
                            cin_err = str(_ce)

                    progress.progress(100, text="Hoàn tất!")
                    progress.empty()

                    # Lưu kết quả vào session — kết quả & nút tải không biến mất sau rerun
                    _daily = {'files_made': files_made, 'zip': zip_buf.getvalue(),
                              'files': out_files, 'rate': rate,
                              'used': {'rate': rate, 'date': date_str, 'notifier': dk_notifier,
                                       'files': [_f.name for _f in (xlsx_file, xls_file, visa_file, arr_file) if _f is not None]},
                              'date_str': date_str, 'has_xlsx': has_xlsx, 'has_dk14': has_dk14,
                              'dk14_count': dk_count if has_dk14 else None, 'dk14_skipped': dk14_skipped,
                              'dk14_issues': dk14_issues if has_dk14 else [],
                              'dk14_map': dk14_map if has_dk14 else None,
                              'dk14_stats': dk14_stats if has_dk14 else None,
                              'cnt_report': cnt_report,
                              'checkin_file': arr_file.name if arr_file is not None else None,
                              'checkin': cin_stats, 'checkin_err': cin_err, 'checkin_detail': cin_detail,
                              'checkin_xlsx': checkin_detail_xlsx(cin_detail) if cin_detail else None}
                    if has_xlsx:
                        unknown_nats = []
                        for q in df_intl.get('QUỐC TỊCH', pd.Series([], dtype=str)).dropna().unique():
                            mapped = lookup_nat_kbtt(q)
                            if not _re.match(r'^[A-Z][A-Z-]{0,2} - ', str(mapped)):
                                unknown_nats.append(str(q))
                        # Thống kê phục vụ báo cáo ngày cho quản lý
                        _nat_top = (df.get('QUỐC TỊCH', pd.Series(dtype=str)).dropna().astype(str)
                                    .str.strip().value_counts().head(10))
                        _arr_s = pd.to_datetime(df.get('NGÀY ĐẾN'), dayfirst=True, errors='coerce')
                        _dep_col_d = 'NGÀY ÐI' if 'NGÀY ÐI' in df.columns else ('NGÀY ĐI' if 'NGÀY ĐI' in df.columns else None)
                        _avg_nights = None
                        if _dep_col_d:
                            _dep_s = pd.to_datetime(df[_dep_col_d], dayfirst=True, errors='coerce')
                            _nvals = (_dep_s - _arr_s).dt.days.dropna()
                            _nvals = _nvals[_nvals > 0]
                            if len(_nvals):
                                _avg_nights = round(float(_nvals.mean()), 1)
                        _rooms_cnt = int(df.get('SỐ PHÒNG', pd.Series(dtype=str)).dropna().astype(str)
                                         .str.strip().nunique())
                        # Khách check-in / check-out HÔM NAY — đếm theo ngày đến/đi
                        # trùng ngày hiện tại (giờ Việt Nam), phục vụ thẻ tổng quan.
                        _today_ts = pd.Timestamp(today_vn())
                        _checkin_n = int((_arr_s.dt.normalize() == _today_ts).sum()) if _arr_s is not None else 0
                        _checkout_n = 0
                        if _dep_col_d:
                            _checkout_n = int((pd.to_datetime(df[_dep_col_d], dayfirst=True, errors='coerce')
                                               .dt.normalize() == _today_ts).sum())
                        _daily.update({'issues': _issues, 'visa_watch': _visa_watch,
                                       'nat_top': [(str(k), int(v)) for k, v in _nat_top.items()],
                                       'avg_nights': _avg_nights, 'rooms_cnt': _rooms_cnt or None,
                                       'checkin_n': _checkin_n, 'checkout_n': _checkout_n})
                        _daily.update({'total': len(df), 'intl': len(df_intl), 'vn': len(df_vn),
                                       'gks': gks_cnt, 'gbl': gbl_cnt, 'conv': conv,
                                       'unknown_nats': unknown_nats,
                                       'visa_used': visa_source is not None,
                                       'visa_source': visa_source,
                                       'visa_matched': len(df_intl) - len(visa_unmatched) if visa_source else 0,
                                       'visa_unmatched': visa_unmatched,
                                       'visa_skipped_vn': visa_map.get('skipped_vn', 0) if isinstance(visa_map, dict) else 0,
                                       'kbtt_invalid_ids': kbtt_invalid_ids,
                                       'vnm_ward_unmatched': vnm_ward_unmatched})
                    _daily['star_hits'] = star_hits(_issues, _daily.get('dk14_issues'))
                    st.session_state['daily_results'] = _daily
                    st.session_state['daily_edit'] = False   # xong → gập form, kết quả lên đầu trang
                    _scroll_top = True

                    def _mark_daily_done(state, _daily=_daily, has_xlsx=has_xlsx, has_dk14=has_dk14):
                        _prev = ((state.get('tasks') or {}).get('daily') or {})
                        _prev_sum = _prev.get('summary') or {}
                        # Số Check-in (Arrival List) — chỉ số tổng hợp, không tên khách. Lần chạy không kèm
                        # Arrival List không được làm mất số đã đếm trước đó trong ngày.
                        _cin = _daily.get('checkin') or _prev_sum.get('checkin')
                        if not (has_xlsx or has_dk14):
                            # Chỉ đếm Check-in: KHÔNG tính là đã chạy Xử lý hàng ngày (chưa có file KBTT/VNM/ĐK14),
                            # giữ nguyên trạng thái + số liệu của lần chạy trước, chỉ cập nhật Check-in.
                            task = dict(_prev)
                            if _cin:
                                task['summary'] = dict(_prev_sum, checkin=_cin)
                            state.setdefault('tasks', {})['daily'] = task
                            return
                        task = {'done': True, 'time': now_vn().strftime('%H:%M:%S'),
                                'has_xlsx': has_xlsx, 'has_dk14': has_dk14}
                        summary = None
                        if has_xlsx:
                            iss = _daily.get('issues')
                            summary = {
                                'total': _daily.get('total'), 'intl': _daily.get('intl'), 'vn': _daily.get('vn'),
                                'gks': _daily.get('gks'), 'gbl': _daily.get('gbl'), 'conv': _daily.get('conv'),
                                'red_issues': int((iss['Mức độ'] == '🔴').sum()) if iss is not None and len(iss) else 0,
                                'yellow_issues': int((iss['Mức độ'] == '🟡').sum()) if iss is not None and len(iss) else 0,
                                'visa_watch_count': len(_daily.get('visa_watch') or []),
                                'rooms_cnt': _daily.get('rooms_cnt'),
                                'checkin_n': _daily.get('checkin_n'), 'checkout_n': _daily.get('checkout_n'),
                            }
                        # Số khách/phòng từ ĐK14 (chỉ để hiện ở Tổng quan) — chạy XLSX sau đó
                        # không được làm mất nó.
                        dk = _daily.get('dk14_stats') or (
                            ((state.get('tasks') or {}).get('daily') or {}).get('summary') or {}).get('dk14')
                        if dk:
                            summary = dict(summary or {}, dk14=dk)
                        if _cin:
                            summary = dict(summary or {}, checkin=_cin)
                        if summary is not None:
                            task['summary'] = summary
                        state.setdefault('tasks', {})['daily'] = task
                    _progress_update(_mark_daily_done)
                except Exception as e:
                    st.session_state.pop('daily_results', None)
                    st.error(f"Lỗi: {e}", icon=":material/error:")
                    st.exception(e)

    _dr = st.session_state.get('daily_results')
    if _dr:
        _u = _dr.get('used') or {}
        with head_box:
            _flow_head('daily', ('Cài đặt', 'Tải file', 'Kết quả'), [
                ('Tỷ giá', f"{_u['rate']:,.2f}" if _dr.get('has_xlsx') and _u.get('rate') else None),
                ('Ngày', _u.get('date')),
                ('Người thông báo', _u.get('notifier') if _dr.get('has_dk14') else None),
                (f"{len(_u.get('files') or [])} file", ' · '.join(_u.get('files') or []))])
        _daily_bar(bar_box, _dr)
        if _scroll_top:
            _flow_scroll_top()
        # ── Dấu * trong tên / số giấy tờ: báo riêng ở đầu kết quả, KHÔNG tự sửa (file tạo ra giữ nguyên chữ gốc) ──
        _stars = _dr.get('star_hits') or []
        if _stars:
            st.error(f"**{len(_stars)}** dòng có dấu **\\*** trong tên hoặc số giấy tờ. App **không tự sửa** — các file "
                     "tạo ra vẫn giữ nguyên chữ gốc; hãy sửa trong file gốc rồi chạy lại trước khi nộp hồ sơ.",
                     icon=":material/error:")
            st.dataframe(pd.DataFrame(_stars), use_container_width=True, hide_index=True)
        if _dr['has_xlsx']:
            st.markdown('<div class="section-label"><span class="mi">table_view</span>Kết quả file khách (XLSX)</div>',
                        unsafe_allow_html=True)
            c1,c2,c3,c4 = st.columns(4)
            c1.metric("Tổng khách", _dr['total'])
            c2.metric("Quốc tế", _dr['intl'])
            c3.metric("Việt Nam", _dr['vn'])
            c4.metric("GKS + GBL", f"{_dr['gks']} + {_dr['gbl']}")
            st.info(f"Đã quy đổi tỷ giá cho **{_dr['conv']}** ô (tỷ giá {_dr.get('rate', 0):,.2f})", icon=":material/currency_exchange:")
            _cnt_rep = _dr.get('cnt_report') or []
            if _cnt_rep:
                with st.expander(f"Đã tự động chia giá {len(_cnt_rep)} cặp phòng connecting", icon=":material/call_split:", expanded=False):
                    st.caption("Phòng connecting chung mã checkin nhưng chỉ 1 phòng có giá — đã chia đều "
                               "(lệch 1 đồng thì phòng số nhỏ hơn nhận phần làm tròn xuống).")
                    st.dataframe(pd.DataFrame([
                        {'Mã checkin': r['checkin'], 'Phòng A': r['room_a'], 'Giá A (mới)': r['split_a'],
                         'Phòng B': r['room_b'], 'Giá B (mới)': r['split_b'],
                         'Tổng gốc': r['total']} for r in _cnt_rep]),
                        use_container_width=True, hide_index=True)
            if _dr['unknown_nats']:
                st.warning("Quốc tịch chưa có mã (giữ nguyên tên, cần kiểm tra): " + ", ".join(_dr['unknown_nats']), icon=":material/warning:")
            if _dr.get('visa_used'):
                st.info(f"Đã điền date visa cho **{_dr['visa_matched']}/{_dr['intl']}** khách quốc tế "
                        f"(khớp theo hộ chiếu/tên từ file Visa rời bạn đã upload).", icon=":material/badge:")
                if _dr.get('visa_skipped_vn'):
                    st.caption(f"Đã tự động bỏ qua {_dr['visa_skipped_vn']} khách Việt Nam trong file visa (không cần thời hạn tạm trú).")
                if _dr.get('visa_unmatched'):
                    st.warning("Không tìm thấy date visa cho (cột tạm trú để trống): "
                               + ", ".join(_dr['visa_unmatched']), icon=":material/warning:")
            if _dr.get('kbtt_invalid_ids'):
                st.warning("Số giấy tờ chỉ là mã tạm (chưa có hộ chiếu thật) — đã để trống trong hồ sơ KBTT, "
                           "cần bổ sung số hộ chiếu thật trước khi nộp cho: " + ", ".join(_dr['kbtt_invalid_ids']),
                           icon=":material/warning:")
            if _dr.get('vnm_ward_unmatched'):
                st.warning("Không tự tra được mã Phường/Xã (đã giữ nguyên chữ gốc trong file VNM, "
                           "cần chọn lại theo danh mục): "
                           + ", ".join(f"{n} ('{p}')" for n, p in _dr['vnm_ward_unmatched']),
                           icon=":material/warning:")

            # ── Kiểm tra chất lượng dữ liệu trước khi nộp hồ sơ ──
            _iss = _dr.get('issues')
            if _iss is not None and len(_iss):
                _n_red = int((_iss['Mức độ'] == '🔴').sum())
                _n_yel = int((_iss['Mức độ'] == '🟡').sum())
                st.write("")
                st.markdown('<div class="section-label"><span class="mi">fact_check</span>Kiểm tra dữ liệu trước khi nộp hồ sơ</div>',
                           unsafe_allow_html=True)
                if _n_red:
                    st.error(f"**{_n_red}** vấn đề cần sửa trước khi nộp hồ sơ công an "
                             f"và **{_n_yel}** vấn đề nên kiểm tra lại.", icon=":material/error:")
                else:
                    st.warning(f"**{_n_yel}** vấn đề nên kiểm tra lại (không chặn nộp hồ sơ).", icon=":material/warning:")
                # st.dataframe vẽ bằng canvas; ở giao diện tối app đảo màu cả lưới (xem CSS "Giao diện tối") nên emoji
                # sáng (🟡) bị đảo thành chấm nâu tối → giao diện tối chỉ dùng chữ, giao diện sáng giữ chấm màu.
                _sev_lbl = ({'🔴': 'Lỗi', '🟡': 'Cảnh báo'} if _compute_effective_theme() == 'dark'
                            else {'🔴': '🔴 Lỗi', '🟡': '🟡 Cảnh báo'})
                st.dataframe(_iss.assign(**{'Mức độ': _iss['Mức độ'].map(_sev_lbl).fillna(_iss['Mức độ'])}),
                             use_container_width=True, hide_index=True)
            elif _iss is not None:
                st.success("Kiểm tra dữ liệu: không phát hiện vấn đề nào.", icon=":material/check_circle:")

            # ── Cảnh báo visa/tạm trú sắp hết hạn ──
            _vw = _dr.get('visa_watch') or []
            if _vw:
                st.write("")
                st.markdown('<div class="section-label"><span class="mi">badge</span>Cảnh báo hạn tạm trú / visa</div>', unsafe_allow_html=True)
                _vw_days = st.slider("Cảnh báo khách còn lưu trú mà visa hết hạn trong vòng (ngày)",
                                     1, 30, 3, key="visa_warn_days")
                _cutoff = today_vn() + datetime.timedelta(days=_vw_days)
                _soon = []
                for _v in _vw:
                    _vd = datetime.date.fromisoformat(_v['visa'])
                    _dep = datetime.date.fromisoformat(_v['dep']) if _v.get('dep') else None
                    # chỉ cảnh báo khách còn ở (chưa checkout trước ngày visa hết hạn)
                    if _vd <= _cutoff and (_dep is None or _dep >= today_vn()):
                        _soon.append({'Phòng': _v['room'], 'Họ tên': _v['name'], 'Quốc tịch': _v['nat'],
                                     'Hết hạn tạm trú': _vd.strftime('%d/%m/%Y'),
                                     'Còn': (_vd - today_vn()).days,
                                     'Ngày đi dự kiến': (_dep.strftime('%d/%m/%Y') if _dep else '—')})
                if _soon:
                    _df_soon = pd.DataFrame(_soon).sort_values('Còn')
                    st.error(f"**{len(_soon)}** khách cần gia hạn/rời đi trước khi tạm trú hết hạn:", icon=":material/error:")
                    st.dataframe(_df_soon, use_container_width=True, hide_index=True)
                else:
                    st.success(f"Không có khách nào hết hạn tạm trú trong {_vw_days} ngày tới.", icon=":material/check_circle:")
        elif _dr['has_dk14']:
            st.info("Chỉ tạo file ĐK14 (không có file XLSX dữ liệu khách).", icon=":material/info:")

        if _dr.get('has_dk14'):
            st.write("")
            st.markdown('<div class="section-label"><span class="mi">local_police</span>Kết quả ĐK14 (file IH)</div>',
                        unsafe_allow_html=True)
            _dk_iss = _dr.get('dk14_issues') or []
            _n_skip = len(_dr.get('dk14_skipped') or [])
            _n_fix = sum(1 for t, *_ in _dk_iss if t == 'fix')
            _n_warn = sum(1 for t, *_ in _dk_iss if t == 'warn')
            _m1, _m2, _m3, _m4 = st.columns(4)
            _m1.metric("Tổng khách vào sổ", _dr['dk14_count'])
            _m2.metric("Đã tự sửa", _n_fix)
            _m3.metric("Cần xem lại", _n_warn)
            _m4.metric("Bỏ qua", _n_skip)

            if _dr.get('dk14_map'):
                _dcols, _dheads = _dr['dk14_map']
                _LBL = [('name', 'B — Họ và tên'), ('dob', 'C/D — Ngày sinh (tách Nam/Nữ)'),
                        ('gender', '(dùng để tách ngày sinh Nam/Nữ)'), ('nationality', 'E — Quốc tịch'),
                        ('country', 'E — Quốc tịch (dự phòng)'), ('id', 'F — Số giấy tờ'),
                        ('cuTru', 'G — Loại cư trú'), ('tinh', 'G — Tỉnh'), ('quan', 'G — Quận'),
                        ('phuong', 'G — Phường'), ('addressDetail', 'G — Địa chỉ chi tiết'),
                        ('arrival', 'H — Thời gian đến'), ('departure', 'I — Thời gian đi'),
                        ('room', 'J — Số phòng'), ('notifier', 'K — Người thông báo')]
                with st.expander("Cột đã tự nhận diện trong file nguồn", icon=":material/search:", expanded=False):
                    for _k, _lb in _LBL:
                        _i = _dcols.get(_k)
                        if _i is None:
                            continue
                        _h = str(_dheads[_i]).strip() if _i < len(_dheads) and _dheads[_i] is not None else '(?)'
                        st.markdown(f"- cột **{chr(65 + _i)}** “{_h}” → ĐK14 **{_lb}**")
                    _miss = [k for k in ('name', 'dob', 'gender', 'id', 'arrival', 'departure', 'room')
                             if k not in _dcols]
                    if _miss:
                        st.warning("Không tìm thấy cột: " + ", ".join(_miss), icon=":material/warning:")

            if _dk_iss:
                _ICON = {'fix': 'Đã sửa', 'warn': 'Cần xem', 'skip': 'Bỏ qua'}
                with st.expander(f"Nhật ký {len(_dk_iss)} dòng đã sửa / cần xem lại", icon=":material/list_alt:", expanded=bool(_n_warn)):
                    st.dataframe(pd.DataFrame(
                        [{'Loại': _ICON.get(t, ''), 'Dòng': r, 'Tên': n, 'Nội dung': msg}
                         for t, r, n, msg in _dk_iss]),
                        use_container_width=True, hide_index=True)
            else:
                st.success("ĐK14: không phát hiện vấn đề nào trong dữ liệu nguồn.", icon=":material/check_circle:")

        # ── Check-in từ Arrival List (cách đếm của công cụ Đếm Khách & Phòng) ──
        if _dr.get('checkin_file'):
            st.write("")
            st.markdown('<div class="section-label"><span class="mi">key</span>Check-in hôm nay (Arrival List)</div>',
                        unsafe_allow_html=True)
            _ci = _dr.get('checkin')
            if not _ci:
                st.error(f"Không đếm được Check-in từ file **{_dr['checkin_file']}**: {_dr.get('checkin_err')}",
                         icon=":material/error:")
            else:
                st.success(f"Đã lên ô **Check-in** ở Tổng quan: **{_ci['total']}** khách · **{_ci['rooms']}** phòng.",
                           icon=":material/check_circle:")
                _k1, _k2, _k3, _k4 = st.columns(4)
                _k1.metric("Tổng khách", _ci['total'])
                _k2.metric("Phòng hợp lệ", _ci['rooms'])
                _k3.metric("Phòng dummy đã loại", _ci['dummy'])
                _k4.metric("Đoàn/dòng chưa có phòng", _ci['noroom'])
                _nat = [{'Quốc tịch': _CIN_NATION[_k], 'Số khách': _v['guests'], 'Số phòng': _v['rooms']}
                        for _k, _v in _ci['by'].items() if _v['guests'] or _v['rooms']]
                if _nat:
                    st.dataframe(pd.DataFrame(_nat), use_container_width=True, hide_index=True)
                _ad = _ci.get('arr_date')
                if _ad and _ad != today_vn().isoformat():
                    st.warning(f"Ngày đến trong file là **{datetime.date.fromisoformat(_ad):%d/%m/%Y}**, không phải hôm nay "
                               "— ô Check-in ở Tổng quan đang hiện số của ngày đó.", icon=":material/event_busy:")
                st.caption(("Đếm khách theo cột #Gst (không phải theo số dòng tên)" if _ci.get('method') == 'gst'
                            else "File không có cột #Gst — đếm khách theo số dòng tên của mỗi phòng")
                           + f" · đọc {_ci.get('lines', 0)} dòng từ file {str(_ci.get('source', '')).upper()}"
                           + " · quốc tịch tách theo họ tên nên chỉ mang tính tương đối, dòng “Chưa rõ” nên kiểm tra lại.")
                _det = _dr.get('checkin_detail') or []
                with st.expander(f"Chi tiết từng phòng ({len(_det)} dòng)", icon=":material/list_alt:", expanded=False):
                    st.dataframe(pd.DataFrame(_det), use_container_width=True, hide_index=True)
                    if _dr.get('checkin_xlsx'):
                        st.download_button("Tải chi tiết (Excel)", data=_dr['checkin_xlsx'], icon=":material/download:",
                                           file_name=f"dem_khach_phong_{_dr['date_str']}.xlsx",
                                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                           key="dl_checkin_detail", on_click="ignore")

        if _dr['files_made']:
            st.markdown("**File đã tạo:** " + " · ".join(_dr['files_made']))

if st.session_state.menu == "daily":
    _render_daily()

def _rc_bar(bar_box, _res):
    """Thanh hành động dính của Regcard + ARR: trạng thái + 2 nút tải (PDF, ARR)."""
    with bar_box:
        _c1, _c2, _c3 = st.columns([3.4, 1.5, 1.5], vertical_alignment="center")
        _c1.markdown(_flow_status(f"Đã tạo {_res['count']} regcard" + (" + file ARR" if _res['arr'] else ""), []),
                     unsafe_allow_html=True)
        _c2.download_button(f"Tải {_res['count']} Regcard (PDF)", icon=":material/download:", data=_res['pdf'],
                            file_name=f"regcards_{_res['date']}.pdf", mime="application/pdf",
                            use_container_width=True, type="primary", key="dl_rc_pdf", on_click="ignore")
        if _res['arr']:
            _c3.download_button("Tải file ARR (Excel)", icon=":material/download:", data=_res['arr'],
                                file_name=f"Arr {_res['arr_date']}.xlsx",
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                use_container_width=True, type="primary", key="dl_rc_arr", on_click="ignore")


# ── Regcard screen ────────────────────────────────────────────────────────
@st.fragment
def _render_regcard():
    # Cùng mẫu với Xử lý hàng ngày: khung đặt chỗ theo thứ tự hiển thị (đầu trang → form → thanh hành động dính)
    head_box = st.container(key="rc_head")
    form_box = st.container(key="rc_form")
    bar_box = st.container(key="rc_bar")
    _scroll_top = False
    with head_box:
        st.markdown('<div class="tan-h1">Regcard + ARR</div>'
                    '<div class="tan-h1sub">Tạo Registration Card (PDF) và file ARR từ file Arrival Smile</div>',
                    unsafe_allow_html=True)
        st.caption("Điền dữ liệu từ file Arrival Smile lên mẫu Regcard PDF gốc, đồng thời tạo file ARR "
                   "(đúng định dạng ARR Converter — nhóm Conf# · đếm phòng · Cà Thẻ / Thu Tiền / Xem Lại BU / FOC Late C/O) — ra cùng lúc 2 file.")

    with form_box:
        with st.container(border=True):
            rc_file = st.file_uploader("File Excel dữ liệu booking (.xlsx)", type=['xlsx'], key="rc_xlsx")

            only_main = st.checkbox("Chỉ tạo cho khách chính (có mã Conf#)", value=True,
                                    help="Bỏ chọn để tạo regcard cho tất cả khách, kể cả khách đi cùng phòng")

        st.write("")

        if st.button("Tạo Regcard PDF + file ARR", icon=":material/print:", type="primary", disabled=rc_file is None, use_container_width=True):
            with st.spinner("Đang tạo Regcard PDF và file ARR..."):
                try:
                    rc_bytes = rc_file.read()
                    pdf_data, count = build_regcards(rc_bytes, only_main=only_main)

                    # Tạo file ARR từ cùng file đầu vào (lỗi ARR không làm hỏng PDF)
                    arr_bytes, arr_stats, arr_err = None, None, None
                    try:
                        wb_arr, arr_stats = build_arr(rc_bytes)
                        arr_bytes = wb_to_bytes(wb_arr)
                    except Exception as _e:
                        arr_err = str(_e)

                    st.session_state['rc_results'] = {
                        'pdf': pdf_data, 'count': count,
                        'arr': arr_bytes, 'arr_stats': arr_stats, 'arr_err': arr_err,
                        'date': today_vn().strftime('%d_%m'),
                        'arr_date': today_vn().strftime('%d.%m.%Y'),
                        'used': {'file': rc_file.name, 'only_main': only_main},
                    }
                    st.session_state['rc_edit'] = False   # xong → gập form, kết quả lên đầu trang
                    _scroll_top = True

                    def _mark_regcard_done(state, count=count, arr_stats=arr_stats):
                        task = {'done': True, 'time': now_vn().strftime('%H:%M:%S'), 'regcards': count}
                        if arr_stats:
                            task['summary'] = {k: arr_stats.get(k) for k in
                                               ('bookings', 'rooms', 'ota', 'ca_the', 'thu_tien', 'xem_lai_bu', 'foc_lco')}
                        state.setdefault('tasks', {})['regcard'] = task
                    _progress_update(_mark_regcard_done)
                except Exception as e:
                    st.session_state.pop('rc_results', None)
                    st.error(f"Lỗi: {e}", icon=":material/error:")
                    st.exception(e)

    # Kết quả lưu trong session — các nút tải (ở thanh dính) không biến mất sau khi bấm 1 nút
    _res = st.session_state.get('rc_results')
    if _res:
        if _res['count'] == 0:
            st.warning("Không tìm thấy khách nào để tạo regcard. Kiểm tra lại file.", icon=":material/warning:")
        else:
            _u = _res.get('used') or {}
            with head_box:
                _flow_head('rc', ('Tải file', 'Tạo Regcard', 'Kết quả'), [
                    ('File', _u.get('file')),
                    ('Phạm vi', ('chỉ khách chính' if _u['only_main'] else 'tất cả khách') if 'only_main' in _u else None)])
            _rc_bar(bar_box, _res)
            if _scroll_top:
                _flow_scroll_top()
            if _res['arr_stats']:
                a1, a2, a3, a4, a5 = st.columns(5)
                a1.metric("Regcard", _res['count'])
                a2.metric("Booking", _res['arr_stats']['bookings'])
                a3.metric("Cà Thẻ", _res['arr_stats']['ca_the'])
                a4.metric("Thu Tiền", _res['arr_stats']['thu_tien'])
                a5.metric("Xem Lại BU", _res['arr_stats']['xem_lai_bu'])
                if _res['arr_stats'].get('foc_lco'):
                    st.caption(f"FOC Late C/O: {_res['arr_stats']['foc_lco']} booking")
            else:
                st.metric("Số regcard", _res['count'])

            if _res['arr_err']:
                st.warning(f"Không tạo được file ARR: {_res['arr_err']}", icon=":material/warning:")

if st.session_state.menu == "regcard":
    _render_regcard()

# ── Hiệu ứng mượt khi ĐỔI CÔNG CỤ (sidebar) ─────────────────────────────────
# Đặt Ở CUỐI file (sau mọi khối `if st.session_state.menu == ...`) — không
# phải ngẫu nhiên: đây là lệnh cuối cùng được gửi cho mỗi lượt rerun, nên khi
# JS bên dưới chạy, toàn bộ nội dung trang MỚI (đúng công cụ vừa chuyển sang)
# chắc chắn đã render xong. Đặt sớm hơn (như khối set data-theme ở trên) sẽ
# có nguy cơ JS thao tác nhầm lên nội dung TRANG CŨ vẫn còn trên DOM.
# So sánh menu hiện tại với menu LƯU TRÊN CHÍNH TRANG CHA (không phải session
# JS nội bộ iframe — iframe bị tạo mới mỗi lượt rerun, không nhớ được gì) để
# chỉ phát hiệu ứng khi THỰC SỰ đổi công cụ, không phát khi rerun vì lý do
# khác (gõ chữ, tick ô, mở expander...) — tránh nhấp nháy phiền mỗi thao tác.
st.iframe(f"""
<script>
(function(){{
    var doc = window.parent.document;
    var cur = {st.session_state.menu!r};
    var prev = doc.documentElement.getAttribute('data-tan-menu');
    if (prev !== null && prev !== cur) {{
        var main = doc.querySelector('[data-testid="stMainBlockContainer"]');
        if (main) {{
            main.classList.remove('tan-page-in');
            void main.offsetWidth;
            main.classList.add('tan-page-in');
        }}
    }}
    doc.documentElement.setAttribute('data-tan-menu', cur);
}})();
</script>
""", height=1)


