import streamlit as st
import pandas as pd
import numpy as np
import re
import io
import os
import json
import base64
import requests
from datetime import datetime, date

from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.lib.fonts import addMapping


R_EARTH = 6371.0

# ==================== ФАЙЛЫ-СПРАВОЧНИКИ ====================
SPRAVOCHNIK_FILE = "spravochnik.json"
REGION_RATES_FILE = "region_rates.json"
KF_FILE = "kf.csv"
COEFFICIENTS_FILE = "coefficients.json"

SPRAVOCHNIK_COLUMNS = ["Город", "Широта", "Долгота", "Население",
                       "Градация", "Категория", "Область", "ФО", "СВЗ регион"]
AP_COLUMNS = ["Город", "Область", "Кол-во визитов"]
AP_TEMPLATE_ROWS = [
    {"Город": "Москва", "Область": "Москва", "Кол-во визитов": 10},
    {"Город": "", "Область": "Тверская область", "Кол-во визитов": 5},
]

DEFAULT_COEFFS = {
    "kf_category": {1: 0.0, 2: 0.0, 3: 0.0, 4: 0.0, 5: 0.0, 6: 0.0},
}

GRAD_TO_CAT = {
    "миллионник": 1,
    "от 500 тыс. до 1 млн. человек": 1,
    "от 250 тыс. до 500 тыс. человек": 2,
    "от 100 тыс. до 250 тыс. человек": 3,
    "от 50 тыс. до 100 тыс": 4,
    "от 10 тыс. до 50 тыс": 5,
    "менее 10000": 6,
}

# Пороги «доезда» (км) — как в settlements-category
THRESH_12 = 31   # НП 3-6 → НП 1,2
THRESH_34 = 21   # НП 5-6 → НП 3,4
THRESH_5 = 11    # НП 6   → НП 5

# Таблица соответствия: Регион (область) → Регион short
REGION_TO_SHORT = {
    "МОСКВА": "MC", "МОСКОВСКАЯ ОБЛАСТЬ": "MS", "ТВЕРСКАЯ ОБЛАСТЬ": "TV",
    "СМОЛЕНСКАЯ ОБЛАСТЬ": "SM", "КАЛУЖСКАЯ ОБЛАСТЬ": "KG", "БРЯНСКАЯ ОБЛАСТЬ": "BR",
    "ТУЛЬСКАЯ ОБЛАСТЬ": "TL", "ОРЛОВСКАЯ ОБЛАСТЬ": "OL", "РЯЗАНСКАЯ ОБЛАСТЬ": "RZ",
    "ВЛАДИМИРСКАЯ ОБЛАСТЬ": "VL", "ИВАНОВСКАЯ ОБЛАСТЬ": "IV", "КОСТРОМСКАЯ ОБЛАСТЬ": "KT",
    "ЯРОСЛАВСКАЯ ОБЛАСТЬ": "YS", "КУРСКАЯ ОБЛАСТЬ": "KS", "БЕЛГОРОДСКАЯ ОБЛАСТЬ": "BL",
    "ЛИПЕЦКАЯ ОБЛАСТЬ": "LP", "ВОРОНЕЖСКАЯ ОБЛАСТЬ": "VR", "ТАМБОВСКАЯ ОБЛАСТЬ": "TB",
    "САНКТ-ПЕТЕРБУРГ (ГОР. ФЕД. ЗНАЧЕНИЯ)": "LN", "ЛЕНИНГРАДСКАЯ ОБЛАСТЬ": "LN",
    "НОВГОРОДСКАЯ ОБЛАСТЬ": "NG", "ПСКОВСКАЯ ОБЛАСТЬ": "PS", "ВОЛОГОДСКАЯ ОБЛАСТЬ": "VL",
    "РЕСПУБЛИКА КАРЕЛИЯ": "KI", "МУРМАНСКАЯ ОБЛАСТЬ": "MM", "АРХАНГЕЛЬСКАЯ ОБЛАСТЬ": "AR",
    "НЕНЕЦКИЙ АВТОНОМНЫЙ ОКРУГ (АРХАНГЕЛСКАЯ ОБЛ.)": "NN", "РЕСПУБЛИКА КОМИ": "KO",
    "КАЛИНИНГРАДСКАЯ ОБЛАСТЬ": "KN", "НИЖЕГОРОДСКАЯ ОБЛАСТЬ": "NZ", "КИРОВСКАЯ ОБЛАСТЬ": "KV",
    "РЕСПУБЛИКА МАРИЙ ЭЛ": "ME", "ЧУВАШСКАЯ РЕСПУБЛИКА": "CV", "РЕСПУБЛИКА МОРДОВИЯ": "MR",
    "РЕСПУБЛИКА ТАТАРСТАН": "TT", "УЛЬЯНОВСКАЯ ОБЛАСТЬ": "UL", "ПЕНЗЕНСКАЯ ОБЛАСТЬ": "PZ",
    "САРАТОВСКАЯ ОБЛАСТЬ": "SR", "САМАРСКАЯ ОБЛАСТЬ": "SA", "ПЕРМСКИЙ КРАЙ": "PE",
    "УДМУРТСКАЯ РЕСПУБЛИКА": "UD", "РЕСПУБЛИКА БАШКОРТОСТАН": "BK", "ОРЕНБУРГСКАЯ ОБЛАСТЬ": "OB",
    "ВОЛГОГРАДСКАЯ ОБЛАСТЬ": "VG", "АСТРАХАНСКАЯ ОБЛАСТЬ": "AS", "РЕСПУБЛИКА КАЛМЫКИЯ": "KL",
    "РОСТОВСКАЯ ОБЛАСТЬ": "RO", "КРАСНОДАРСКИЙ КРАЙ": "KD", "РЕСПУБЛИКА АДЫГЕЯ": "AD",
    "РЕСПУБЛИКА КРЫМ": "RK", "СЕВАСТОПОЛЬ (ГОР. ФЕД. ЗНАЧЕНИЯ)": "RK",
    "СТАВРОПОЛЬСКИЙ КРАЙ": "ST", "КАРАЧАЕВО-ЧЕРКЕССКАЯ РЕСПУБЛИКА": "KC",
    "КАБАРДИНО-БАЛКАРСКАЯ РЕСПУБЛИКА": "KB",
    "РЕСПУБЛИКА СЕВЕРНАЯ ОСЕТИЯ - АЛАНИЯ": "NO", "РЕСПУБЛИКА ИНГУШЕТИЯ": "IN",
    "РЕСПУБЛИКА ЧЕЧНЯ": "CN", "РЕСПУБЛИКА ДАГЕСТАН": "DA", "СВЕРДЛОВСКАЯ ОБЛАСТЬ": "SV",
    "ЧЕЛЯБИНСКАЯ ОБЛАСТЬ": "CL", "КУРГАНСКАЯ ОБЛАСТЬ": "KU", "ТЮМЕНСКАЯ ОБЛАСТЬ": "TY",
    "ХАНТЫ-МАНСИЙСКИЙ АВТОНОМНЫЙ ОКРУГ - ЮГРА (ТЮМЕНСКАЯ ОБЛ.)": "KM",
    "ЯМАЛО-НЕНЕЦКИЙ АВТОНОМНЫЙ ОКРУГ (ТЮМЕНСКАЯ ОБЛ.)": "YN",
    "ОМСКАЯ ОБЛАСТЬ": "OM", "ТОМСКАЯ ОБЛАСТЬ": "TO", "НОВОСИБИРСКАЯ ОБЛАСТЬ": "NS",
    "КЕМЕРОВСКАЯ ОБЛАСТЬ": "KE", "АЛТАЙСКИЙ КРАЙ": "AL", "РЕСПУБЛИКА АЛТАЙ": "AL",
    "КРАСНОЯРСКИЙ КРАЙ": "KY", "РЕСПУБЛИКА ХАКАСИЯ": "KK", "РЕСПУБЛИКА ТЫВА": "TU",
    "ИРКУТСКАЯ ОБЛАСТЬ": "IR", "РЕСПУБЛИКА БУРЯТИЯ": "BU", "ЗАБАЙКАЛЬСКИЙ КРАЙ": "ZK",
    "РЕСПУБЛИКА САХА (ЯКУТИЯ)": "SK", "МАГАДАНСКАЯ ОБЛАСТЬ": "MG",
    "ЧУКОТСКИЙ АВТОНОМНЫЙ ОКРУГ": "CK", "КАМЧАТСКИЙ КРАЙ": "KA", "АМУРСКАЯ ОБЛАСТЬ": "AM",
    "ЕВРЕЙСКАЯ АВТОНОМНАЯ ОБЛАСТЬ": "YV", "ХАБАРОВСКИЙ КРАЙ": "KH", "ПРИМОРСКИЙ КРАЙ": "PR",
    "САХАЛИНСКАЯ ОБЛАСТЬ": "SL",
}


# ==================== GITHUB API ====================
def github_get_file(path):
    try:
        cfg = st.secrets["github"]
        token, owner, repo = cfg["token"], cfg["owner"], cfg["repo"]
        branch = cfg.get("branch", "main")
    except Exception:
        return None, None

    url = f"https://api.github.com/repos/{owner}/{repo}/contents/{path}"
    params = {"ref": branch}
    content = None
    try:
        r = requests.get(url, headers={"Authorization": f"token {token}",
                                       "Accept": "application/vnd.github.raw"},
                         params=params, timeout=60)
        if r.status_code == 200:
            content = r.content
    except Exception:
        pass
    if content is None:
        return None, None

    sha = None
    try:
        r2 = requests.get(url, headers={"Authorization": f"token {token}"},
                          params=params, timeout=15)
        if r2.status_code == 200:
            sha = r2.json().get("sha")
    except Exception:
        pass
    return content, sha


def github_put_file(path, content_bytes, commit_message):
    try:
        cfg = st.secrets["github"]
        token, owner, repo = cfg["token"], cfg["owner"], cfg["repo"]
        branch = cfg.get("branch", "main")
    except Exception as e:
        return False, f"Нет настроек github in secrets: {e}"

    url = f"https://api.github.com/repos/{owner}/{repo}/contents/{path}"
    headers = {"Authorization": f"token {token}"}
    params = {"ref": branch}
    sha = None
    try:
        r = requests.get(url, headers=headers, params=params, timeout=15)
        if r.status_code == 200:
            sha = r.json().get("sha")
    except Exception:
        pass

    payload = {"message": commit_message,
               "content": base64.b64encode(content_bytes).decode("utf-8"),
               "branch": branch}
    if sha:
        payload["sha"] = sha
    try:
        r = requests.put(url, headers=headers, json=payload, timeout=30)
        if r.status_code in (200, 201):
            return True, "OK"
        return False, f"HTTP {r.status_code}: {r.text[:200]}"
    except Exception as e:
        return False, str(e)


def github_read_csv(path):
    content, _ = github_get_file(path)
    if content is None:
        return None
    for enc in ("utf-8-sig", "cp1251"):
        try:
            return pd.read_csv(io.BytesIO(content), encoding=enc)
        except Exception:
            continue
    return None


def github_read_json(path):
    content, _ = github_get_file(path)
    if content is None:
        return None
    try:
        return json.loads(content.decode("utf-8"))
    except Exception:
        return None


# ==================== УТИЛИТЫ ====================
def squeeze(s):
    if s is None:
        return ""
    try:
        if pd.isna(s):
            return ""
    except (TypeError, ValueError):
        pass
    return re.sub(r"\s+", " ", str(s).strip())


def find_col(df, target):
    if target is None:
        return None
    target_norm = squeeze(target).lower()
    for c in df.columns:
        if squeeze(c).lower() == target_norm:
            return c
    return None


def is_empty(v):
    if v is None:
        return True
    try:
        if pd.isna(v):
            return True
    except (TypeError, ValueError):
        pass
    if isinstance(v, (datetime, date)):
        return False
    s = str(v).strip()
    return s == "" or s == "-" or s == "—"


def to_float(v):
    if v is None:
        return np.nan
    if isinstance(v, (datetime, date)):
        return np.nan
    try:
        if pd.isna(v):
            return np.nan
    except (TypeError, ValueError):
        pass
    if isinstance(v, (int, float, np.integer, np.floating)):
        return float(v)
    s = str(v).strip()
    if s == "" or s == "-" or s == "—":
        return np.nan
    if s.endswith("%"):
        s = s[:-1].strip()
        try:
            return float(s.replace(",", ".")) / 100.0
        except (ValueError, TypeError):
            return np.nan
    try:
        return float(s.replace(" ", "").replace(",", "."))
    except (ValueError, TypeError):
        return np.nan


def population_to_gradation(pop):
    if pop is None or pd.isna(pop):
        return None
    try:
        pop = float(pop)
    except (ValueError, TypeError):
        return None
    if pop >= 1_000_000:
        return "миллионник"
    if pop >= 500_000:
        return "от 500 тыс. до 1 млн. человек"
    if pop >= 250_000:
        return "от 250 тыс. до 500 тыс. человек"
    if pop >= 100_000:
        return "от 100 тыс. до 250 тыс. человек"
    if pop >= 50_000:
        return "от 50 тыс. до 100 тыс"
    if pop >= 10_000:
        return "от 10 тыс. до 50 тыс"
    return "менее 10000"


def gradation_to_category(grad):
    if grad is None or pd.isna(grad):
        return None
    return GRAD_TO_CAT.get(str(grad).strip(), None)


def read_any(f):
    raw = f.read()
    name = f.name.lower()
    if name.endswith(".csv"):
        try:
            df = pd.read_csv(io.BytesIO(raw), encoding="utf-8-sig")
        except Exception:
            try:
                df = pd.read_csv(io.BytesIO(raw), encoding="cp1251")
            except Exception:
                df = pd.read_excel(io.BytesIO(raw), sheet_name=0)
    else:
        try:
            df = pd.read_excel(io.BytesIO(raw), sheet_name=0)
        except Exception:
            try:
                df = pd.read_csv(io.BytesIO(raw), encoding="utf-8-sig")
            except Exception:
                df = pd.read_csv(io.BytesIO(raw), encoding="cp1251")
    return df.loc[:, ~df.columns.duplicated()]


def df_to_csv_bytes(df):
    buf = io.BytesIO()
    df.to_csv(buf, index=False, encoding="utf-8-sig")
    return buf.getvalue()


def df_to_excel_bytes(df, sheet="Лист1"):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name=sheet, index=False)
    return buf.getvalue()


# ==================== ГЕОМЕТРИЯ (как в settlements-category) ====================
def haversine_matrix(lat1, lon1, lat2, lon2):
    lat1 = np.radians(np.asarray(lat1, dtype=float))[:, None]
    lon1 = np.radians(np.asarray(lon1, dtype=float))[:, None]
    lat2 = np.radians(np.asarray(lat2, dtype=float))[None, :]
    lon2 = np.radians(np.asarray(lon2, dtype=float))[None, :]
    dlat = lat2 - lat1
    dlon = lon2 - lon1
    a = np.sin(dlat / 2) ** 2 + np.cos(lat1) * np.cos(lat2) * np.sin(dlon / 2) ** 2
    a = np.clip(a, 0, 1)
    return 2 * R_EARTH * np.arcsin(np.sqrt(a))


# ==================== ЗАГРУЗКА СПРАВОЧНИКОВ ====================
def load_coefficients():
    data = github_read_json(COEFFICIENTS_FILE)
    if data:
        try:
            cat = data.get("kf_category", {})
            return {"kf_category": {int(k): float(v) for k, v in cat.items()}}
        except Exception:
            pass
    return dict(DEFAULT_COEFFS)


def load_region_rates():
    data = github_read_json(REGION_RATES_FILE)
    if isinstance(data, dict):
        return {str(k).strip().upper(): float(v) for k, v in data.items()}
    return {}


def load_kf():
    df = github_read_csv(KF_FILE)
    if df is None:
        return {}
    col_reg = (find_col(df, "Сценарий (идентификатор)*")
               or find_col(df, "Сценарий (идентификатор)") or df.columns[0])
    col_sl = find_col(df, "КФ сложности по типу регионов") or find_col(df, "КФ сложности")
    col_lk = find_col(df, "КФ локальной сложности") or find_col(df, "КФ локальной")
    result = {}
    for _, r in df.iterrows():
        reg = squeeze(r[col_reg]).upper()
        if not reg:
            continue
        sl = to_float(r[col_sl]) if col_sl else 0.0
        lk = to_float(r[col_lk]) if col_lk else 0.0
        result[reg] = {"slozhnosti": 0.0 if pd.isna(sl) else float(sl),
                       "lokal": 0.0 if pd.isna(lk) else float(lk)}
    return result


def load_spravochnik():
    data = github_read_json(SPRAVOCHNIK_FILE)
    if isinstance(data, list):
        try:
            return pd.DataFrame(data)
        except Exception:
            pass
    return pd.DataFrame(columns=SPRAVOCHNIK_COLUMNS)


def build_city_index(df):
    """(город, область)->record и город->record."""
    by_cr, by_c = {}, {}
    if df is None or len(df) == 0:
        return by_cr, by_c
    c_city = find_col(df, "Город") or df.columns[0]
    c_reg = find_col(df, "Область")
    c_lat = find_col(df, "Широта")
    c_lon = find_col(df, "Долгота")
    c_cat = find_col(df, "Категория")
    c_pop = find_col(df, "Население")
    c_short = find_col(df, "СВЗ регион") or find_col(df, "Регион short")

    for _, r in df.iterrows():
        city = squeeze(r[c_city]).lower()
        if not city:
            continue
        reg = squeeze(r[c_reg]).lower() if c_reg else ""

        cat = None
        if c_cat is not None and not is_empty(r[c_cat]):
            cat = to_float(r[c_cat])
        elif c_pop is not None and not is_empty(r[c_pop]):
            cat = gradation_to_category(population_to_gradation(to_float(r[c_pop])))
        cat = int(cat) if (cat is not None and not pd.isna(cat)) else None

        rec = {
            "lat": to_float(r[c_lat]) if c_lat is not None else np.nan,
            "lon": to_float(r[c_lon]) if c_lon is not None else np.nan,
            "cat": cat,
            "short": squeeze(r[c_short]).upper() if c_short is not None else "",
        }
        if reg:
            by_cr.setdefault((city, reg), rec)
        by_c.setdefault(city, rec)
    return by_cr, by_c


# ==================== КФ ДОЕЗДА (как в settlements-category) ====================
def compute_doezd(rows):
    """rows: список dict с ключами idx, city, region, lat, lon, base_cat, has_coords."""
    pool = [r for r in rows if r.get("has_coords") and r.get("base_cat") is not None]

    city_cat = {}
    for r in pool:
        key = (squeeze(r["city"]).lower(), squeeze(r["region"]).lower())
        city_cat.setdefault(key, r["base_cat"])

    def subset(cats):
        return [r for r in pool if r["base_cat"] in cats]

    g12, g34, g5 = subset([1, 2]), subset([3, 4]), subset([5])
    g3456, g56, g6 = subset([3, 4, 5, 6]), subset([5, 6]), subset([6])

    def nearest(src, tgt):
        m = {}
        if not src or not tgt:
            return m
        D = haversine_matrix([r["lat"] for r in src], [r["lon"] for r in src],
                             [r["lat"] for r in tgt], [r["lon"] for r in tgt])
        idx = D.argmin(axis=1)
        for i, r in enumerate(src):
            j = int(idx[i])
            m[r["idx"]] = (tgt[j]["city"], tgt[j]["region"], float(D[i, j]))
        return m

    n12, n34, n5 = nearest(g3456, g12), nearest(g56, g34), nearest(g6, g5)

    for r in rows:
        base_cat = r.get("base_cat")
        cat_new = base_cat
        matched = None
        i = r["idx"]

        if i in n12 and n12[i][2] < THRESH_12:
            matched = (n12[i][0], n12[i][1])
        elif i in n34 and n34[i][2] < THRESH_34:
            matched = (n34[i][0], n34[i][1])
        elif i in n5 and n5[i][2] < THRESH_5:
            matched = (n5[i][0], n5[i][1])

        if matched is not None:
            key = (squeeze(matched[0]).lower(), squeeze(matched[1]).lower())
            c = city_cat.get(key)
            cat_new = c if c is not None else base_cat

        if cat_new is not None and base_cat is not None and cat_new < base_cat:
            cat_with_kf = cat_new + 0.5
        else:
            cat_with_kf = cat_new

        r["cat_new"] = cat_new
        r["kf_doezd"] = (cat_with_kf - cat_new) if (cat_new is not None) else 0.0


# ==================== PDF ====================
def register_unicode_font():
    reg_path = "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"
    bold_path = "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"
    if os.path.exists(reg_path):
        try:
            pdfmetrics.registerFont(TTFont("DejaVu", reg_path))
            if os.path.exists(bold_path):
                pdfmetrics.registerFont(TTFont("DejaVu-Bold", bold_path))
                addMapping("DejaVu", 1, 0, "DejaVu-Bold")
                return "DejaVu", "DejaVu-Bold"
            addMapping("DejaVu", 1, 0, "DejaVu")
            return "DejaVu", "DejaVu"
        except Exception:
            pass
    return "Helvetica", "Helvetica-Bold"


def build_project_pdf(title, meta_lines, header, rows, total_label, total_value):
    font_reg, font_bold = register_unicode_font()
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4, leftMargin=15 * mm, rightMargin=15 * mm,
                            topMargin=15 * mm, bottomMargin=15 * mm)
    styles = getSampleStyleSheet()
    styles["Title"].fontName = font_bold
    styles["Normal"].fontName = font_reg
    styles["Heading2"].fontName = font_bold

    elements = [Paragraph(title, styles["Title"])]
    for line in meta_lines:
        elements.append(Paragraph(line, styles["Normal"]))
    elements.append(Spacer(1, 6 * mm))

    table = Table([header] + rows, repeatRows=1)
    table.setStyle(TableStyle([
        ("FONTNAME", (0, 0), (-1, -1), font_reg),
        ("FONTNAME", (0, 0), (-1, 0), font_bold),
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#2E5AAC")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTSIZE", (0, 0), (-1, -1), 8),
        ("GRID", (0, 0), (-1, -1), 0.4, colors.grey),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F2F5FA")]),
    ]))
    elements.append(table)
    elements.append(Spacer(1, 6 * mm))
    elements.append(Paragraph(f"<b>{total_label}: {total_value}</b>", styles["Heading2"]))
    doc.build(elements)
    return buf.getvalue()


def ap_template_excel_bytes():
    return df_to_excel_bytes(pd.DataFrame(AP_TEMPLATE_ROWS, columns=AP_COLUMNS), "АП")


def spravochnik_template_excel_bytes():
    return df_to_excel_bytes(pd.DataFrame(columns=SPRAVOCHNIK_COLUMNS), "Справочник")


def money(x):
    return f"{x:,.2f} руб.".replace(",", " ")


# ==================== UI ====================
st.set_page_config(page_title="Адресная программа — стоимость проекта", layout="wide")
st.title("Расчёт стоимости проекта «Адресная программа»")

if "coeffs" not in st.session_state:
    st.session_state["coeffs"] = load_coefficients()
if "region_rates" not in st.session_state:
    st.session_state["region_rates"] = load_region_rates()
if "kf_map" not in st.session_state:
    st.session_state["kf_map"] = load_kf()
if "spravochnik_df" not in st.session_state:
    st.session_state["spravochnik_df"] = load_spravochnik()

tab_main, tab_settings = st.tabs(["Калькулятор", "⚙ Настройки"])


# ==================== НАСТРОЙКИ ====================
with tab_settings:
    st.markdown("## Настройки калькулятора")

    # --- Справочник городов ---
    st.markdown("### Справочник городов (НП)")
    spr_df = st.session_state["spravochnik_df"]
    if len(spr_df):
        st.success(f"✅ Загружен: {len(spr_df)} строк")
    else:
        st.warning("❌ Не загружен")
    st.download_button("⬇ Скачать шаблон справочника (Excel)",
                       spravochnik_template_excel_bytes(),
                       "spravochnik_template.xlsx",
                       "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    spr_file = st.file_uploader(
        "Загрузите справочник НП (Excel/CSV): " + ", ".join(SPRAVOCHNIK_COLUMNS),
        type=["xlsx", "xls", "csv"], key="spr_file")
    if spr_file is not None and st.button("💾 Сохранить справочник в GitHub"):
        df_new = read_any(spr_file)
        records = json.loads(df_new.to_json(orient="records", force_ascii=False))
        ok, msg = github_put_file(SPRAVOCHNIK_FILE,
                                  json.dumps(records, ensure_ascii=False, indent=2).encode("utf-8"),
                                  "Update spravochnik.json")
        if ok:
            st.session_state["spravochnik_df"] = df_new
            st.success(f"Сохранено: {len(df_new)} строк")
            st.rerun()
        else:
            st.error(f"Ошибка: {msg}")

    st.markdown("---")

    # --- Базовые ставки визитов ---
    st.markdown("### Базовые ставки визитов по регионам")
    rates = st.session_state["region_rates"]
    if rates:
      st.success(f"✅ Загружено: {len(rates)}")
    else:
      st.warning("❌ Не загружено")
    rates_file = st.file_uploader(
        "Загрузите справочник ставок (Excel/CSV: «Регион» / «Регион short», «Базовая ставка»)",
        type=["xlsx", "xls", "csv"], key="rates_file")
    if rates_file is not None and st.button("💾 Сохранить ставки в GitHub"):
        df = read_any(rates_file)
        c_reg = find_col(df, "Регион short") or find_col(df, "Регион") or df.columns[0]
        c_rate = (find_col(df, "Базовая ставка") or find_col(df, "Ставка")
                  or (df.columns[1] if len(df.columns) > 1 else None))
        data = {}
        for _, r in df.iterrows():
            reg = squeeze(r[c_reg]).upper()
            rate = to_float(r[c_rate]) if c_rate is not None else np.nan
            if reg:
                data[reg] = 0.0 if pd.isna(rate) else float(rate)
        ok, msg = github_put_file(REGION_RATES_FILE,
                                  json.dumps(data, ensure_ascii=False, indent=2).encode("utf-8"),
                                  "Update region_rates.json")
        if ok:
            st.session_state["region_rates"] = data
            st.success(f"Сохранено: {len(data)}")
            st.rerun()
        else:
            st.error(f"Ошибка: {msg}")

    st.markdown("---")

    # --- КФ по регионам ---
    st.markdown("### КФ по регионам (сложности, локальной)")
    kf_df = github_read_csv(KF_FILE)
    if kf_df is not None:
        st.success(f"✅ Загружен: {len(kf_df)} строк")
    else:
        st.warning("❌ Не загружен")
    kf_file = st.file_uploader(
        "Загрузите КФ (Excel/CSV): «Сценарий (идентификатор)*», "
        "«КФ сложности по типу регионов», «КФ локальной сложности»",
        type=["xlsx", "xls", "csv"], key="kf_file")
    if kf_file is not None and st.button("💾 Сохранить КФ в GitHub"):
        kf_new = read_any(kf_file)
        ok, msg = github_put_file(KF_FILE, df_to_csv_bytes(kf_new), "Update kf.csv")
        if ok:
            st.session_state["kf_map"] = load_kf()
            st.success(f"Сохранено: {len(kf_new)} строк")
            st.rerun()
        else:
            st.error(f"Ошибка: {msg}")

    st.markdown("---")

    # --- КФ категории ---
    st.markdown("### КФ категории")
    kf_cat = st.session_state["coeffs"]["kf_category"]
    new_kf_cat = {}
    for cat in range(1, 7):
        new_kf_cat[cat] = round(st.slider(
            f"Категория {cat}", min_value=0.0, max_value=2.0, step=0.05,
            value=float(kf_cat.get(cat, 0.0)), key=f"kf_cat_{cat}"), 2)
    if st.button("💾 Сохранить коэффициенты в GitHub"):
        payload = {"kf_category": {str(k): v for k, v in new_kf_cat.items()}}
        ok, msg = github_put_file(COEFFICIENTS_FILE,
                                  json.dumps(payload, ensure_ascii=False, indent=2).encode("utf-8"),
                                  "Update coefficients.json")
        if ok:
            st.session_state["coeffs"] = {"kf_category": new_kf_cat}
            st.success("Сохранено")
        else:
            st.error(f"Ошибка: {msg}")

    st.markdown("---")
    st.markdown("### Статус в GitHub")
    if st.button("🔄 Обновить статус"):
        for k in ["coeffs", "region_rates", "kf_map", "spravochnik_df"]:
            st.session_state.pop(k, None)
        st.rerun()
    if st.button("📋 Показать статус файлов"):
        for fname in [SPRAVOCHNIK_FILE, REGION_RATES_FILE, KF_FILE, COEFFICIENTS_FILE]:
            content, _ = github_get_file(fname)
            if content is not None:
                st.caption(f"✅ {fname} — {len(content)} байт")
            else:
                st.caption(f"❌ {fname} — не найден")


# ==================== КАЛЬКУЛЯТОР ====================
def lookup_rate(rates, short, region):
    if short and short.upper() in rates:
        return rates[short.upper()]
    if region and region.upper() in rates:
        return rates[region.upper()]
    return None


with tab_main:
    st.markdown("### Шаг 1. Наличие адресной программы (АП)")
    has_ap = st.radio("Есть ли адресная программа?", ["Есть АП", "Нет АП"],
                      horizontal=True, key="has_ap")

    coeffs = st.session_state["coeffs"]
    region_rates = st.session_state["region_rates"]
    kf_map = st.session_state["kf_map"]
    by_cr, by_c = build_city_index(st.session_state["spravochnik_df"])

    # ---------- ВЕТКА: ЕСТЬ АП (Шаги 2-4, 6) ----------
    if has_ap == "Есть АП":
        st.markdown("### Шаг 2. Загрузка шаблона АП")
        st.caption("Шаблон: «Город», «Область», «Кол-во визитов». Скачивание не обязательно.")
        st.download_button("⬇ Скачать шаблон АП (Excel)", ap_template_excel_bytes(),
                           "address_program_template.xlsx",
                           "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

        ap_file = st.file_uploader("Загрузите заполненный шаблон АП (Excel/CSV)",
                                   type=["xlsx", "xls", "csv"], key="ap_file")

        if ap_file is not None and st.button("2️⃣ Рассчитать стоимость проекта"):
            ap_df = read_any(ap_file)
            c_city, c_reg, c_vis = (find_col(ap_df, "Город"),
                                    find_col(ap_df, "Область"),
                                    find_col(ap_df, "Кол-во визитов"))
            missing = [n for n, c in [("Город", c_city), ("Область", c_reg),
                                      ("Кол-во визитов", c_vis)] if c is None]
            if missing:
                st.error(f"В файле АП нет колонок: {missing}")
            else:
                warnings, rows, stop = [], [], False

                for i, r in ap_df.iterrows():
                    city = squeeze(r[c_city])
                    region = squeeze(r[c_reg])
                    visits = to_float(r[c_vis])
                    visits = 0.0 if pd.isna(visits) else visits

                    rec, base_cat, short = None, None, ""
                    # --- Шаг 3 / Шаг 4 ---
                    if city:
                        rec = by_cr.get((city.lower(), region.lower()))
                        if rec is None:
                            rec = by_c.get(city.lower())
                        if rec is not None:
                            base_cat = rec["cat"]
                            short = rec["short"] or REGION_TO_SHORT.get(region.upper(), "")
                        else:
                            warnings.append(f"Строка {i + 2}: город «{city}» не найден "
                                            f"в справочнике — присвоена категория 4")
                            base_cat = 4
                            short = REGION_TO_SHORT.get(region.upper(), "")
                    else:
                        if region:
                            warnings.append(f"Строка {i + 2}: не заполнен «Город», "
                                            f"есть «Область» — присвоена категория 4")
                            base_cat = 4
                            short = REGION_TO_SHORT.get(region.upper(), "")
                        else:
                            st.error("Расчёт остановлен: в АП есть строка без «Город» "
                                     "и без «Область».")
                            stop = True
                            break

                    if base_cat is None:
                        base_cat = 4

                    lat = rec["lat"] if rec is not None else np.nan
                    lon = rec["lon"] if rec is not None else np.nan
                    has_coords = (not pd.isna(lat)) and (not pd.isna(lon))

                    rows.append({"idx": len(rows), "city": city, "region": region,
                                 "visits": visits, "base_cat": base_cat, "short": short,
                                 "lat": lat, "lon": lon, "has_coords": has_coords})

                if not stop and rows:
                    # --- КФ доезда (геометрия) ---
                    compute_doezd(rows)

                    result = []
                    for r in rows:
                        short = r["short"]
                        kf = kf_map.get(short.upper(), {"slozhnosti": 0.0, "lokal": 0.0})
                        cat_for_kf = r["cat_new"] if r["cat_new"] is not None else r["base_cat"]
                        kf_cat = coeffs["kf_category"].get(int(cat_for_kf), 0.0)
                        kf_itog = kf_cat + r["kf_doezd"] + kf["slozhnosti"] + kf["lokal"]

                        rate = lookup_rate(region_rates, short, r["region"])
                        if rate is None:
                            rate = 0.0
                            warnings.append(f"Регион «{r['region'] or short}»: не найдена базовая ставка")

                        cost_visit = rate * kf_itog
                        row_cost = cost_visit * r["visits"]

                        result.append({
                            "Город": r["city"], "Область": r["region"],
                            "Кол-во визитов": int(r["visits"]) if float(r["visits"]).is_integer() else r["visits"],
                            "Регион short": short,
                            "Категория": r["base_cat"], "Категория new": r["cat_new"],
                            "КФ категории": round(kf_cat, 4),
                            "КФ доезда": round(r["kf_doezd"], 4),
                            "КФ сложности": round(kf["slozhnosti"], 4),
                            "КФ локальной сложности": round(kf["lokal"], 4),
                            "КФ итог": round(kf_itog, 4),
                            "Базовая ставка": round(rate, 2),
                            "Стоимость визита": round(cost_visit, 2),
                            "Стоимость по строке": round(row_cost, 2),
                        })

                    res_df = pd.DataFrame(result)
                    total = float(res_df["Стоимость по строке"].sum())

                    pdf_rows = [[str(x["Город"]), str(x["Область"]), str(x["Кол-во визитов"]),
                                 str(x["Категория"]), str(x["Категория new"]),
                                 f"{x['КФ итог']:.4f}", f"{x['Базовая ставка']:.2f}",
                                 f"{x['Стоимость визита']:.2f}", f"{x['Стоимость по строке']:.2f}"]
                                for x in result]
                    pdf_bytes = build_project_pdf(
                        "Карточка проекта «Адресная программа»",
                        [f"Дата: {datetime.now():%d.%m.%Y %H:%M}", f"Строк: {len(res_df)}"],
                        ["Город", "Область", "Визитов", "Кат.", "Кат.new",
                         "КФ итог", "Ставка", "Стоим. визита", "Стоим. строки"],
                        pdf_rows, "Стоимость проекта", money(total))

                    st.session_state["ap_result"] = res_df
                    st.session_state["ap_warnings"] = warnings
                    st.session_state["ap_total"] = total
                    st.session_state["ap_pdf"] = pdf_bytes
                    st.session_state["ap_excel"] = df_to_excel_bytes(res_df, "Стоимость")

        if "ap_result" in st.session_state:
            res_df = st.session_state["ap_result"]
            for w in st.session_state.get("ap_warnings", []):
                st.warning(w)
            st.markdown("### Результат расчёта (Шаг 6)")
            st.dataframe(res_df, use_container_width=True, hide_index=True)
            st.markdown(f"## Стоимость проекта: **{money(st.session_state['ap_total'])}**")
            st.download_button("⬇ Скачать карточку проекта (PDF)",
                               st.session_state["ap_pdf"], "project_card.pdf", "application/pdf")
            st.download_button("⬇ Скачать результат (Excel)",
                               st.session_state["ap_excel"], "project_price.xlsx",
                               "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    # ---------- ВЕТКА: НЕТ АП (Шаг 5) ----------
    else:
        st.markdown("### Шаг 5. Расчёт стоимости проекта без АП")
        if not region_rates:
            st.info("Нет справочника базовых ставок. Зайдите в «⚙ Настройки».")
        else:
            options = sorted(region_rates.keys())
            selected = st.multiselect("Выберите регионы", options=options, key="no_ap_regions")
            if selected:
                st.markdown("Укажите количество точек (1 точка = 1 визит):")
                inputs = []
                for reg in selected:
                    pts = st.number_input(f"Кол-во точек — {reg}", min_value=0, step=1,
                                          value=0, key=f"pts_{reg}")
                    inputs.append((reg, region_rates[reg], pts))

                if st.button("1️⃣ Рассчитать стоимость проекта"):
                    result = [{"Регион": reg, "Базовая ставка визита": round(rate, 2),
                               "Кол-во точек": int(pts), "Стоимость": round(rate * pts, 2)}
                              for reg, rate, pts in inputs]
                    res_df = pd.DataFrame(result)
                    total = float(res_df["Стоимость"].sum())
                    total_visits = int(res_df["Кол-во точек"].sum())

                    pdf_rows = [[str(x["Регион"]), f"{x['Базовая ставка визита']:.2f}",
                                 str(x["Кол-во точек"]), f"{x['Стоимость']:.2f}"] for x in result]
                    pdf_bytes = build_project_pdf(
                        "Карточка проекта «Адресная программа» (без АП)",
                        [f"Дата: {datetime.now():%d.%m.%Y %H:%M}", f"Регионов: {len(res_df)}",
                         f"Сумма визитов: {total_visits}"],
                        ["Регион", "Базовая ставка", "Кол-во точек", "Стоимость"],
                        pdf_rows, "Стоимость проекта", money(total))

                    st.session_state["noap_result"] = res_df
                    st.session_state["noap_total"] = total
                    st.session_state["noap_pdf"] = pdf_bytes
                    st.session_state["noap_excel"] = df_to_excel_bytes(res_df, "Стоимость")

            if "noap_result" in st.session_state:
                res_df = st.session_state["noap_result"]
                st.markdown("### Результат расчёта (Шаг 5)")
                st.dataframe(res_df, use_container_width=True, hide_index=True)
                st.markdown(f"## Стоимость проекта: **{money(st.session_state['noap_total'])}**")
                st.download_button("⬇ Скачать карточку проекта (PDF)",
                                   st.session_state["noap_pdf"], "project_card.pdf", "application/pdf")
                st.download_button("⬇ Скачать результат (Excel)",
                                   st.session_state["noap_excel"], "project_price.xlsx",
                                   "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
