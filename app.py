# -*- coding: utf-8 -*-
"""
project_price — калькулятор стоимости проекта.

Сценарии:
  • «Есть АП» — расчёт по точкам АП. КФ итог = КФ категории + КФ доезда
                 + КФ сложности + КФ локальной.
  • «Нет АП»  — выбор РФ (одно поле точек) или конкретных округов;
                 расчёт: базовая ставка × КФ округа × кол-во точек.

Базовая ставка визита — одна на всё, хранится в settings.json.
На экран выводится ТОЛЬКО стоимость проекта.
Загрузчики и шаблоны — только Excel (.xlsx).
Карточка проекта (PDF) собирается из «драйверов» (см. collect_card_drivers).
Вкладка «Настройки» защищена паролем.
"""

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

# ==================== КОНСТАНТЫ ====================
R_EARTH = 6371.0

SETTINGS_FILE = "settings.json"
COEFFICIENTS_FILE = "coefficients.json"
KF_FILE = "kf.xlsx"
OKRUG_KF_FILE = "okrug_kf.json"
SPRAVOCHNIK_FILE = "spravochnik.json"

DEFAULT_SETTINGS = {"base_visit_rate": 0.0}
DEFAULT_COEFFS = {"kf_category": {1: 0.0, 2: 0.0, 3: 0.0, 4: 0.0, 5: 0.0, 6: 0.0}}

RF = "РФ"

# Индивидуальные округа (для выбора в калькуляторе)
OKRUGS = [
    "МОСКВА",
    "СПБ",
    "ЦЕНТРАЛЬНЫЙ ФО",
    "СЕВЕРО-ЗАПАДНЫЙ ФО",
    "ПРИВОЛЖСКИЙ ФО",
    "ЮЖНЫЙ ФО",
    "СЕВЕРО-КАВКАЗСКИЙ ФО",
    "УРАЛЬСКИЙ ФО",
    "СИБИРСКИЙ ФО",
    "ДАЛЬНЕВОСТОЧНЫЙ ФО",
    "СНГ",
]

# Список округов для настроек КФ: РФ + индивидуальные округа
OKRUG_KF_KEYS = [RF] + OKRUGS

# Короткие названия округов для интерфейса
OKRUG_DISPLAY = {
    RF: "РФ",
    "МОСКВА": "Москва",
    "СПБ": "СПб",
    "ЦЕНТРАЛЬНЫЙ ФО": "Центр",
    "СЕВЕРО-ЗАПАДНЫЙ ФО": "Северо-Запад",
    "ПРИВОЛЖСКИЙ ФО": "Приволжье",
    "ЮЖНЫЙ ФО": "Юг",
    "СЕВЕРО-КАВКАЗСКИЙ ФО": "Кавказ",
    "УРАЛЬСКИЙ ФО": "Урал",
    "СИБИРСКИЙ ФО": "Сибирь",
    "ДАЛЬНЕВОСТОЧНЫЙ ФО": "Дальний Восток",
    "СНГ": "СНГ",
}

AP_COLUMNS = ["Город", "Область", "Кол-во визитов"]

SPRAVOCHNIK_COLUMNS = [
    "Город", "Широта", "Долгота", "Население",
    "Градация", "Категория", "Область", "ФО", "СВЗ регион",
]

GRAD_TO_CAT = {
    "миллионник": 1,
    "от 500 тыс. до 1 млн. человек": 1,
    "от 250 тыс. до 500 тыс. человек": 2,
    "от 100 тыс. до 250 тыс. человек": 3,
    "от 50 тыс. до 100 тыс": 4,
    "от 10 тыс. до 50 тыс": 5,
    "менее 10000": 6,
}

# (Округ, Регион (полное имя), Регион short)
REGION_TABLE = [
    # Отдельные округа
    ("МОСКВА", "Москва", "MC"),
    ("МОСКВА", "Московская область", "MS"),
    ("СПБ", "Санкт-Петербург (гор. фед. значения)", "LN"),
    ("СПБ", "Ленинградская область", "LN"),
    # Центральный ФО (без Москвы и МО)
    ("ЦЕНТРАЛЬНЫЙ ФО", "Тверская область", "TV"),
    ("ЦЕНТРАЛЬНЫЙ ФО", "Смоленская область", "SM"),
    ("ЦЕНТРАЛЬНЫЙ ФО", "Калужская область", "KG"),
    ("ЦЕНТРАЛЬНЫЙ ФО", "Брянская область", "BR"),
    ("ЦЕНТРАЛЬНЫЙ ФО", "Тульская область", "TL"),
    ("ЦЕНТРАЛЬНЫЙ ФО", "Орловская область", "OL"),
    ("ЦЕНТРАЛЬНЫЙ ФО", "Рязанская область", "RZ"),
    ("ЦЕНТРАЛЬНЫЙ ФО", "Владимирская область", "VL"),
    ("ЦЕНТРАЛЬНЫЙ ФО", "Ивановская область", "IV"),
    ("ЦЕНТРАЛЬНЫЙ ФО", "Костромская область", "KT"),
    ("ЦЕНТРАЛЬНЫЙ ФО", "Ярославская область", "YS"),
    ("ЦЕНТРАЛЬНЫЙ ФО", "Курская область", "KS"),
    ("ЦЕНТРАЛЬНЫЙ ФО", "Белгородская область", "BL"),
    ("ЦЕНТРАЛЬНЫЙ ФО", "Липецкая область", "LP"),
    ("ЦЕНТРАЛЬНЫЙ ФО", "Воронежская область", "VR"),
    ("ЦЕНТРАЛЬНЫЙ ФО", "Тамбовская область", "TB"),
    # Северо-Западный ФО (без СПб и Ленобласти)
    ("СЕВЕРО-ЗАПАДНЫЙ ФО", "Новгородская область", "NG"),
    ("СЕВЕРО-ЗАПАДНЫЙ ФО", "Псковская область", "PS"),
    ("СЕВЕРО-ЗАПАДНЫЙ ФО", "Вологодская область", "VL"),
    ("СЕВЕРО-ЗАПАДНЫЙ ФО", "Республика Карелия", "KI"),
    ("СЕВЕРО-ЗАПАДНЫЙ ФО", "Мурманская область", "MM"),
    ("СЕВЕРО-ЗАПАДНЫЙ ФО", "Архангельская область", "AR"),
    ("СЕВЕРО-ЗАПАДНЫЙ ФО", "Ненецкий автономный округ (Архангелская обл.)", "NN"),
    ("СЕВЕРО-ЗАПАДНЫЙ ФО", "Республика Коми", "KO"),
    ("СЕВЕРО-ЗАПАДНЫЙ ФО", "Калининградская область", "KN"),
    # Приволжский ФО
    ("ПРИВОЛЖСКИЙ ФО", "Нижегородская область", "NZ"),
    ("ПРИВОЛЖСКИЙ ФО", "Кировская область", "KV"),
    ("ПРИВОЛЖСКИЙ ФО", "Республика Марий Эл", "ME"),
    ("ПРИВОЛЖСКИЙ ФО", "Чувашская Республика", "CV"),
    ("ПРИВОЛЖСКИЙ ФО", "Республика Мордовия", "MR"),
    ("ПРИВОЛЖСКИЙ ФО", "Республика Татарстан", "TT"),
    ("ПРИВОЛЖСКИЙ ФО", "Ульяновская область", "UL"),
    ("ПРИВОЛЖСКИЙ ФО", "Пензенская область", "PZ"),
    ("ПРИВОЛЖСКИЙ ФО", "Саратовская область", "SR"),
    ("ПРИВОЛЖСКИЙ ФО", "Самарская область", "SA"),
    ("ПРИВОЛЖСКИЙ ФО", "Пермский край", "PE"),
    ("ПРИВОЛЖСКИЙ ФО", "Удмуртская Республика", "UD"),
    ("ПРИВОЛЖСКИЙ ФО", "Республика Башкортостан", "BK"),
    ("ПРИВОЛЖСКИЙ ФО", "Оренбургская область", "OB"),
    # Южный ФО
    ("ЮЖНЫЙ ФО", "Волгоградская область", "VG"),
    ("ЮЖНЫЙ ФО", "Астраханская область", "AS"),
    ("ЮЖНЫЙ ФО", "Республика Калмыкия", "KL"),
    ("ЮЖНЫЙ ФО", "Ростовская область", "RO"),
    ("ЮЖНЫЙ ФО", "Краснодарский край", "KD"),
    ("ЮЖНЫЙ ФО", "Республика Адыгея", "AD"),
    ("ЮЖНЫЙ ФО", "Республика Крым", "RK"),
    ("ЮЖНЫЙ ФО", "Севастополь (гор. фед. значения)", "RK"),
    # Северо-Кавказский ФО
    ("СЕВЕРО-КАВКАЗСКИЙ ФО", "Ставропольский край", "ST"),
    ("СЕВЕРО-КАВКАЗСКИЙ ФО", "Карачаево-Черкесская Республика", "KC"),
    ("СЕВЕРО-КАВКАЗСКИЙ ФО", "Кабардино-Балкарская Республика", "KB"),
    ("СЕВЕРО-КАВКАЗСКИЙ ФО", "Республика Северная Осетия - Алания", "NO"),
    ("СЕВЕРО-КАВКАЗСКИЙ ФО", "Республика Ингушетия", "IN"),
    ("СЕВЕРО-КАВКАЗСКИЙ ФО", "Республика Чечня", "CN"),
    ("СЕВЕРО-КАВКАЗСКИЙ ФО", "Республика Дагестан", "DA"),
    # Уральский ФО
    ("УРАЛЬСКИЙ ФО", "Свердловская область", "SV"),
    ("УРАЛЬСКИЙ ФО", "Челябинская область", "CL"),
    ("УРАЛЬСКИЙ ФО", "Курганская область", "KU"),
    ("УРАЛЬСКИЙ ФО", "Тюменская область", "TY"),
    ("УРАЛЬСКИЙ ФО", "Ханты-Мансийский автономный округ - Югра (Тюменская обл.)", "KM"),
    ("УРАЛЬСКИЙ ФО", "Ямало-Ненецкий автономный округ (Тюменская обл.)", "YN"),
    # Сибирский ФО
    ("СИБИРСКИЙ ФО", "Омская область", "OM"),
    ("СИБИРСКИЙ ФО", "Томская область", "TO"),
    ("СИБИРСКИЙ ФО", "Новосибирская область", "NS"),
    ("СИБИРСКИЙ ФО", "Кемеровская область", "KE"),
    ("СИБИРСКИЙ ФО", "Алтайский край", "AL"),
    ("СИБИРСКИЙ ФО", "Республика Алтай", "AL"),
    ("СИБИРСКИЙ ФО", "Красноярский край", "KY"),
    ("СИБИРСКИЙ ФО", "Республика Хакасия", "KK"),
    ("СИБИРСКИЙ ФО", "Республика Тыва", "TU"),
    ("СИБИРСКИЙ ФО", "Иркутская область", "IR"),
    # Дальневосточный ФО
    ("ДАЛЬНЕВОСТОЧНЫЙ ФО", "Республика Бурятия", "BU"),
    ("ДАЛЬНЕВОСТОЧНЫЙ ФО", "Забайкальский край", "ZK"),
    ("ДАЛЬНЕВОСТОЧНЫЙ ФО", "Республика Саха (Якутия)", "SK"),
    ("ДАЛЬНЕВОСТОЧНЫЙ ФО", "Магаданская область", "MG"),
    ("ДАЛЬНЕВОСТОЧНЫЙ ФО", "Чукотский автономный округ", "CK"),
    ("ДАЛЬНЕВОСТОЧНЫЙ ФО", "Камчатский край", "KA"),
    ("ДАЛЬНЕВОСТОЧНЫЙ ФО", "Амурская область", "AM"),
    ("ДАЛЬНЕВОСТОЧНЫЙ ФО", "Еврейская автономная область", "YV"),
    ("ДАЛЬНЕВОСТОЧНЫЙ ФО", "Хабаровский край", "KH"),
    ("ДАЛЬНЕВОСТОЧНЫЙ ФО", "Приморский край", "PR"),
    ("ДАЛЬНЕВОСТОЧНЫЙ ФО", "Сахалинская область", "SL"),
    # Прочие (СНГ и пр.)
    ("СНГ", "СНГ", ""),
    ("СНГ", "", "AA"),
    ("СНГ", "", "BA"),
    ("СНГ", "", "ER"),
    ("СИБИРСКИЙ ФО", "", "GA"),
    ("СНГ", "", "HM"),
    ("СЕВЕРО-ЗАПАДНЫЙ ФО", "", "VO"),
    ("СНГ", "", "АА"),
]

# Производные индексы
NAME_TO_SHORT = {}
NAME_TO_OKRUG = {}
SHORT_TO_OKRUG = {}
for _okrug, _name, _short in REGION_TABLE:
    if _name and _short:
        NAME_TO_SHORT[_name.strip().lower()] = _short.upper()
    if _name:
        NAME_TO_OKRUG[_name.strip().lower()] = _okrug
    if _short:
        SHORT_TO_OKRUG.setdefault(_short.upper(), _okrug)

# Перечень регионов по округам (для раскрывающихся списков)
OKRUG_REGIONS = {}
for _okrug, _name, _short in REGION_TABLE:
    if _name:
        OKRUG_REGIONS.setdefault(_okrug, []).append(_name)


# ==================== GITHUB API ====================
def github_get_file(path):
    try:
        cfg = st.secrets["github"]
        token = cfg["token"]
        owner = cfg["owner"]
        repo = cfg["repo"]
        branch = cfg.get("branch", "main")
    except Exception:
        return None, None

    url = f"https://api.github.com/repos/{owner}/{repo}/contents/{path}"
    params = {"ref": branch}

    content = None
    try:
        r = requests.get(
            url,
            headers={"Authorization": f"token {token}",
                     "Accept": "application/vnd.github.raw"},
            params=params,
            timeout=60,
        )
        if r.status_code == 200:
            content = r.content
    except Exception:
        pass

    if content is None:
        return None, None

    sha = None
    try:
        r2 = requests.get(
            url,
            headers={"Authorization": f"token {token}"},
            params=params,
            timeout=15,
        )
        if r2.status_code == 200:
            sha = r2.json().get("sha")
    except Exception:
        pass

    return content, sha


def github_put_file(path, content_bytes, commit_message):
    try:
        cfg = st.secrets["github"]
        token = cfg["token"]
        owner = cfg["owner"]
        repo = cfg["repo"]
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

    payload = {
        "message": commit_message,
        "content": base64.b64encode(content_bytes).decode("utf-8"),
        "branch": branch,
    }
    if sha:
        payload["sha"] = sha

    try:
        r = requests.put(url, headers=headers, json=payload, timeout=30)
        if r.status_code in (200, 201):
            return True, "OK"
        return False, f"HTTP {r.status_code}: {r.text[:200]}"
    except Exception as e:
        return False, str(e)


def github_read_json(path, default):
    content, _ = github_get_file(path)
    if content is None:
        return default
    try:
        return json.loads(content.decode("utf-8"))
    except Exception:
        return default


def github_read_excel(path):
    content, _ = github_get_file(path)
    if content is None:
        return None
    try:
        return pd.read_excel(io.BytesIO(content), sheet_name=0)
    except Exception:
        return None


# ==================== ПАРОЛЬ НАСТРОЕК ====================
def get_settings_password():
    try:
        return str(st.secrets["app"]["settings_password"])
    except Exception:
        return None


# ==================== ЗАГРУЗКА СПРАВОЧНИКОВ ====================
def load_settings():
    data = github_read_json(SETTINGS_FILE, dict(DEFAULT_SETTINGS))
    try:
        rate = float(data.get("base_visit_rate", 0.0))
    except (ValueError, TypeError):
        rate = 0.0
    return {"base_visit_rate": rate}


def load_coefficients():
    data = github_read_json(COEFFICIENTS_FILE, dict(DEFAULT_COEFFS))
    try:
        cat = data.get("kf_category", {})
        cat = {int(k): float(v) for k, v in cat.items()}
    except Exception:
        cat = dict(DEFAULT_COEFFS["kf_category"])
    return {"kf_category": cat}


def load_okrug_kf():
    data = github_read_json(OKRUG_KF_FILE, {})
    out = {}
    if isinstance(data, dict):
        for k, v in data.items():
            try:
                out[str(k)] = float(v)
            except (ValueError, TypeError):
                out[str(k)] = 0.0
    return out


def load_spravochnik():
    data = github_read_json(SPRAVOCHNIK_FILE, [])
    if isinstance(data, list) and data:
        return pd.DataFrame(data)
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
    return squeeze(v) in ("", "-", "—")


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
    s = squeeze(v)
    if s in ("", "-", "—"):
        return np.nan
    s = s.replace(" ", "").replace(",", ".")
    try:
        return float(s)
    except (ValueError, TypeError):
        return np.nan


def find_col(df, target):
    if target is None or df is None:
        return None
    t = squeeze(target).lower()
    for c in df.columns:
        if squeeze(c).lower() == t:
            return c
    return None


def region_short_of(value):
    if is_empty(value):
        return ""
    s = squeeze(value)
    low = s.lower()
    if low in NAME_TO_SHORT:
        return NAME_TO_SHORT[low]
    return s.upper()


# ==================== ГЕОМЕТРИЯ ====================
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


def compute_kf_doezd(lats, lons, cats):
    """КФ доезда: 3-6 → 1-2 (<31 км), 5-6 → 3-4 (<21 км), 6 → 5 (<11 км).
    При улучшении категории КФ доезда = 0.5, иначе 0."""
    lats = np.asarray(lats, dtype=float)
    lons = np.asarray(lons, dtype=float)
    cats = np.asarray(cats, dtype=float)
    n = len(lats)
    kf = np.zeros(n)
    if n == 0:
        return kf
    D = haversine_matrix(lats, lons, lats, lons)
    for i in range(n):
        c = cats[i]
        if pd.isna(c):
            continue
        if c in (3, 4, 5, 6):
            mask = np.isin(cats, [1, 2])
            if mask.any() and D[i][mask].min() < 31:
                kf[i] = 0.5
                continue
        if c in (5, 6):
            mask = np.isin(cats, [3, 4])
            if mask.any() and D[i][mask].min() < 21:
                kf[i] = 0.5
                continue
        if c == 6:
            mask = np.isin(cats, [5])
            if mask.any() and D[i][mask].min() < 11:
                kf[i] = 0.5
                continue
    return kf


# ==================== ИНДЕКС СПРАВОЧНИКА ====================
def build_sprav_index(sprav_df):
    idx = {}
    idx_city = {}

    col_city = find_col(sprav_df, "Город")
    col_reg = find_col(sprav_df, "Область")
    col_short = find_col(sprav_df, "СВЗ регион")
    col_lat = find_col(sprav_df, "Широта")
    col_lon = find_col(sprav_df, "Долгота")
    col_cat = find_col(sprav_df, "Категория")

    if col_city is None:
        return idx, idx_city

    for _, r in sprav_df.iterrows():
        city = squeeze(r[col_city])
        if not city:
            continue
        reg = squeeze(r[col_reg]) if col_reg else ""
        short = region_short_of(r[col_short]) if col_short else ""
        if not short:
            short = region_short_of(reg)

        rec = {
            "Город": city,
            "Область": reg,
            "Широта": to_float(r[col_lat]) if col_lat else np.nan,
            "Долгота": to_float(r[col_lon]) if col_lon else np.nan,
            "Категория": to_float(r[col_cat]) if col_cat else np.nan,
            "short": short,
        }
        idx[(city.lower(), reg.lower())] = rec
        idx.setdefault((city.lower(), short.lower()), rec)
        idx_city.setdefault(city.lower(), rec)

    return idx, idx_city


def lookup_city(idx, idx_city, city, region):
    c = squeeze(city).lower()
    r = squeeze(region).lower()
    if (c, r) in idx:
        return idx[(c, r)]
    rs = region_short_of(region).lower()
    if (c, rs) in idx:
        return idx[(c, rs)]
    return idx_city.get(c)


# ==================== РАСЧЁТ: ЕСТЬ АП ====================
def calculate_ap(ap_df, sprav_df, coeffs, kf_df, base_rate):
    warnings = []
    idx, idx_city = build_sprav_index(sprav_df)

    col_city = find_col(ap_df, "Город")
    col_reg = find_col(ap_df, "Область")
    col_vis = find_col(ap_df, "Кол-во визитов") or find_col(ap_df, "Количество визитов")

    if col_city is None:
        raise ValueError("В АП нет колонки «Город»")

    rows = []
    for _, r in ap_df.iterrows():
        city = squeeze(r[col_city])
        reg = squeeze(r[col_reg]) if col_reg else ""
        vis = to_float(r[col_vis]) if col_vis else 1.0
        if pd.isna(vis) or vis <= 0:
            vis = 1.0

        rec = lookup_city(idx, idx_city, city, reg)
        if rec is None:
            cat = 4.0
            lat = lon = np.nan
            short = region_short_of(reg)
            warnings.append(f"«{city}» ({reg}) не найден в справочнике — присвоена категория 4")
        else:
            cat = rec["Категория"]
            lat = rec["Широта"]
            lon = rec["Долгота"]
            short = rec["short"] or region_short_of(reg)
            if pd.isna(cat):
                cat = 4.0
                warnings.append(f"«{city}» ({reg}) без категории — присвоена категория 4")

        okrug = (NAME_TO_OKRUG.get(reg.lower())
                 or SHORT_TO_OKRUG.get(str(short).upper())
                 or "")

        rows.append({
            "Город": city, "Область": reg, "short": short, "okrug": okrug,
            "lat": lat, "lon": lon, "cat": cat, "visits": vis,
        })

    detail = pd.DataFrame(rows)
    if len(detail) == 0:
        return 0.0, detail, warnings

    # КФ доезда (геометрия, только по точкам с координатами)
    kf_doezd = np.zeros(len(detail))
    valid = detail["lat"].notna() & detail["lon"].notna() & detail["cat"].notna()
    if valid.any():
        sub = detail[valid]
        kf_doezd[valid.values] = compute_kf_doezd(
            sub["lat"].values, sub["lon"].values, sub["cat"].values
        )
    detail["КФ доезда"] = kf_doezd

    # КФ сложности / локальной по «Регион short»
    kf_sl, kf_lk = {}, {}
    if kf_df is not None and len(kf_df) > 0:
        col_reg = (find_col(kf_df, "Сценарий (идентификатор)*")
                   or find_col(kf_df, "Сценарий (идентификатор)")
                   or kf_df.columns[0])
        col_sl = (find_col(kf_df, "КФ сложности по типу регионов")
                  or find_col(kf_df, "КФ сложности"))
        col_lk = (find_col(kf_df, "КФ локальной сложности")
                  or find_col(kf_df, "КФ локальной"))
        for _, rr in kf_df.iterrows():
            key = squeeze(rr[col_reg]).upper()
            if not key:
                continue
            if col_sl:
                v = to_float(rr[col_sl])
                kf_sl[key] = v if not pd.isna(v) else 0.0
            if col_lk:
                v = to_float(rr[col_lk])
                kf_lk[key] = v if not pd.isna(v) else 0.0

    kf_cat_settings = coeffs["kf_category"]
    detail["КФ категории"] = detail["cat"].apply(
        lambda c: kf_cat_settings.get(int(c), 0.0) if not pd.isna(c) else 0.0
    )
    detail["КФ сложности"] = detail["short"].apply(lambda s: kf_sl.get(str(s).upper(), 0.0))
    detail["КФ локальной"] = detail["short"].apply(lambda s: kf_lk.get(str(s).upper(), 0.0))

    detail["КФ итог"] = (
        detail["КФ категории"] + detail["КФ доезда"]
        + detail["КФ сложности"] + detail["КФ локальной"]
    ).round(4)

    detail["Стоимость"] = (base_rate * detail["КФ итог"] * detail["visits"]).round(2)
    total = float(detail["Стоимость"].sum())
    return total, detail, warnings


# ==================== РАСЧЁТ: НЕТ АП ====================
def calculate_no_ap(selected_okrugs, points_map, okrug_kf, base_rate):
    rows = []
    total = 0.0
    for okrug in selected_okrugs:
        pts = float(points_map.get(okrug, 0) or 0)
        kf = float(okrug_kf.get(okrug, 0.0))
        cost = base_rate * kf * pts
        total += cost
        rows.append({
            "Округ": okrug,
            "Кол-во точек": pts,
            "Суммарный КФ": kf,
            "Стоимость": round(cost, 2),
        })
    return float(total), pd.DataFrame(rows)


# ==================== ШРИФТ ====================
def register_unicode_font():
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont

    repo_dir = os.path.dirname(os.path.abspath(__file__))
    candidates = [
        os.path.join(repo_dir, "fonts", "DejaVuSans.ttf"),
        os.path.join(repo_dir, "DejaVuSans.ttf"),
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/usr/share/fonts/dejavu/DejaVuSans.ttf",
        "/Library/Fonts/Arial Unicode.ttf",
        "C:/Windows/Fonts/arial.ttf",
    ]
    for p in candidates:
        if p and os.path.exists(p):
            try:
                pdfmetrics.registerFont(TTFont("DejaVu", p))
                return "DejaVu"
            except Exception:
                continue
    return "Helvetica"


# ==================== КАРТОЧКА ПРОЕКТА ====================
def collect_card_drivers(scenario, ap_file=None, detail=None,
                         mode=None, selected=None, points_map=None):
    """Собирает ВСЕ драйверы карточки проекта в одном месте.
    Драйвер: {"title": str, "lines": [str, ...]}.
    Добавление нового драйвера = добавить dict в `drivers` ниже."""
    drivers = []

    if scenario == "Есть АП":
        total_points = int(detail["visits"].sum()) if detail is not None and len(detail) else 0
        lines = []
        if detail is not None and len(detail):
            grp = detail.groupby("okrug")["visits"].sum()
            lines = [
                f"{OKRUG_DISPLAY.get(k, k)} - {int(v)} точек"
                for k, v in grp.items()
            ]
        drivers.append({
            "title": f"Адресная программа — всего точек: {total_points}",
            "lines": lines,
        })
    else:
        total_points = sum(
            int((points_map or {}).get(ok, 0) or 0) for ok in (selected or [])
        )
        lines = [
            f"{OKRUG_DISPLAY.get(ok, ok)} - {int((points_map or {}).get(ok, 0) or 0)} точек"
            for ok in (selected or [])
        ]
        drivers.append({
            "title": f"Адресная программа — всего точек: {total_points}",
            "lines": lines,
        })

    # ---------- БУДУЩИЕ ДРАЙВЕРЫ ----------
    # drivers.append({"title": "Ротационный — да", "lines": []})

    return drivers


def build_project_pdf(price, drivers):
    """Дизайн: 3 кегля — 24 (заголовок), 16 (заголовки блоков), 12 (детали)."""
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfgen import canvas

    font = register_unicode_font()
    if font == "Helvetica":
        st.warning(
            "Шрифт с кириллицей не найден — PDF может отображаться с артефактами. "
            "Проверьте, что файл fonts/DejaVuSans.ttf добавлен в репозиторий."
        )

    SIZE_TITLE = 24
    SIZE_HEAD = 16
    SIZE_BODY = 12

    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=A4)
    width, height = A4
    x = 50
    y = height - 70

    def new_page():
        nonlocal y
        c.showPage()
        y = height - 70

    # Заголовок — 24
    c.setFont(font, SIZE_TITLE)
    c.drawString(x, y, "Карточка проекта")
    y -= 40

    # Драйверы
    for d in drivers:
        if y < 110:
            new_page()
        c.setFont(font, SIZE_HEAD)
        c.drawString(x, y, str(d["title"]))
        y -= 24
        c.setFont(font, SIZE_BODY)
        for line in d.get("lines", []):
            if y < 80:
                new_page()
                c.setFont(font, SIZE_BODY)
            c.drawString(x + 15, y, str(line))
            y -= 16
        y -= 14

    # Стоимость — 16
    if y < 90:
        new_page()
    c.setFont(font, SIZE_HEAD)
    c.drawString(x, y, f"Стоимость проекта — {price:,.2f} руб".replace(",", " "))

    # Дата — 12, правый нижний угол
    c.setFont(font, SIZE_BODY)
    c.drawRightString(width - 50, 40,
                      f"Дата: {datetime.now().strftime('%d.%m.%Y %H:%M')}")

    c.showPage()
    c.save()
    return buf.getvalue()


# ==================== ФАЙЛЫ (Excel) ====================
def read_excel(f):
    raw = f.read()
    df = pd.read_excel(io.BytesIO(raw), sheet_name=0)
    return df.loc[:, ~df.columns.duplicated()]


def df_to_xlsx_bytes(df):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Sheet1", index=False)
    return buf.getvalue()


def template_ap_bytes():
    df = pd.DataFrame([{"Город": "Москва", "Область": "Московская область", "Кол-во визитов": 1}])
    return df_to_xlsx_bytes(df)


def template_sprav_bytes():
    df = pd.DataFrame([{c: "" for c in SPRAVOCHNIK_COLUMNS}])
    return df_to_xlsx_bytes(df)


def template_kf_bytes():
    col_reg = "Сценарий (идентификатор)*"
    col_sl = "КФ сложности по типу регионов"
    col_lk = "КФ локальной сложности"

    shorts = []
    seen = set()
    for _okrug, _name, _short in REGION_TABLE:
        s = (_short or "").upper()
        if s and s not in seen:
            seen.add(s)
            shorts.append(s)

    df = pd.DataFrame({
        col_reg: shorts,
        col_sl: [None] * len(shorts),
        col_lk: [None] * len(shorts),
    })
    return df_to_xlsx_bytes(df)


# ==================== UI ====================
st.set_page_config(page_title="Стоимость проекта", layout="wide")
st.title("Калькулятор стоимости проекта")

# Кэш данных
if "settings" not in st.session_state:
    st.session_state["settings"] = load_settings()
if "coeffs" not in st.session_state:
    st.session_state["coeffs"] = load_coefficients()
if "okrug_kf" not in st.session_state:
    st.session_state["okrug_kf"] = load_okrug_kf()
if "sprav_df" not in st.session_state:
    _sp = load_spravochnik()
    if _sp is not None:
        st.session_state["sprav_df"] = _sp
if "kf_df" not in st.session_state:
    _kf = github_read_excel(KF_FILE)
    if _kf is not None:
        st.session_state["kf_df"] = _kf

tab_main, tab_settings = st.tabs(["🧮 Калькулятор", "⚙ Настройки"])

# ==================== ВКЛАДКА НАСТРОЙКИ ====================
with tab_settings:
    if not st.session_state.get("settings_ok", False):
        st.markdown("## 🔒 Настройки доступны только владельцу")
        pwd = st.text_input("Пароль", type="password", key="settings_pwd_input")
        if st.button("Войти"):
            expected = get_settings_password()
            if not expected:
                st.error('Пароль не задан. Добавьте в секреты: [app] settings_password = "..."')
            elif pwd == expected:
                st.session_state["settings_ok"] = True
                st.rerun()
            else:
                st.error("Неверный пароль")
    else:
        st.markdown("## Настройки")

        # --- Базовая ставка визита ---
        st.markdown("### Базовая ставка визита")
        cur_rate = float(st.session_state["settings"].get("base_visit_rate", 0.0))
        new_rate = st.number_input(
            "Базовая ставка визита, руб",
            min_value=0.0, value=cur_rate, step=1.0, format="%.2f",
            key="settings_base_rate",
        )
        if st.button("💾 Сохранить базовую ставку"):
            payload = json.dumps({"base_visit_rate": float(new_rate)},
                                 ensure_ascii=False, indent=2).encode("utf-8")
            ok, msg = github_put_file(SETTINGS_FILE, payload, "Update settings.json")
            if ok:
                st.session_state["settings"] = {"base_visit_rate": float(new_rate)}
                st.success("Сохранено")
            else:
                st.error(f"Ошибка: {msg}")

        st.markdown("---")

        # --- Справочник НП ---
        st.markdown("### Справочник НП (spravochnik.json)")
        if "sprav_df" in st.session_state:
            st.success(f"✅ Загружен: {len(st.session_state['sprav_df'])} строк")
        else:
            st.warning("❌ Не загружен")

        st.download_button(
            "⬇ Шаблон справочника НП (Excel)",
            template_sprav_bytes(),
            "spravochnik_template.xlsx",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

        up_sp = st.file_uploader("Загрузите справочник НП (Excel)",
                                 type=["xlsx"], key="up_sp")
        if up_sp is not None:
            if st.button("💾 Сохранить справочник НП"):
                df_new = read_excel(up_sp)
                payload = json.dumps(
                    df_new.to_dict(orient="records"), ensure_ascii=False, indent=2
                ).encode("utf-8")
                ok, msg = github_put_file(SPRAVOCHNIK_FILE, payload, "Update spravochnik.json")
                if ok:
                    st.session_state["sprav_df"] = df_new
                    st.success(f"Сохранено: {len(df_new)} строк")
                else:
                    st.error(f"Ошибка: {msg}")

        st.markdown("---")

        # --- КФ сложности / локальной ---
        st.markdown("### КФ сложности и локальной по регионам (kf.xlsx)")
        if "kf_df" in st.session_state:
            st.success(f"✅ Загружен: {len(st.session_state['kf_df'])} строк")
        else:
            st.warning("❌ Не загружен")

        st.download_button(
            "⬇ Шаблон kf (Excel)",
            template_kf_bytes(),
            "kf_template.xlsx",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

        up_kf = st.file_uploader("Загрузите файл КФ (Excel)",
                                 type=["xlsx"], key="up_kf")
        if up_kf is not None:
            if st.button("💾 Сохранить kf.xlsx"):
                kf_new = read_excel(up_kf)
                ok, msg = github_put_file(KF_FILE, df_to_xlsx_bytes(kf_new), "Update kf.xlsx")
                if ok:
                    st.session_state["kf_df"] = kf_new
                    st.success(f"Сохранено: {len(kf_new)} строк")
                else:
                    st.error(f"Ошибка: {msg}")

        st.markdown("---")

        # --- Суммарные КФ округов ---
        st.markdown("### Суммарный КФ округов (okrug_kf.json)")
        okrug_kf = st.session_state["okrug_kf"]
        new_okrug_kf = {}
        for ok in OKRUG_KF_KEYS:
            val = st.number_input(
                OKRUG_DISPLAY.get(ok, ok),
                min_value=0.0, max_value=10.0, step=0.05,
                value=float(okrug_kf.get(ok, 0.0)),
                key=f"settings_okrug_kf_{ok}",
            )
            new_okrug_kf[ok] = round(val, 2)
        if st.button("💾 Сохранить КФ округов"):
            payload = json.dumps(new_okrug_kf, ensure_ascii=False, indent=2).encode("utf-8")
            ok, msg = github_put_file(OKRUG_KF_FILE, payload, "Update okrug_kf.json")
            if ok:
                st.session_state["okrug_kf"] = new_okrug_kf
                st.success("Сохранено")
            else:
                st.error(f"Ошибка: {msg}")

        st.markdown("---")

        # --- Коэффициенты КФ категории ---
        st.markdown("### КФ категории (coefficients.json)")
        kf_cat = st.session_state["coeffs"]["kf_category"]
        new_kf_cat = {}
        for cat in range(1, 7):
            val = st.number_input(
                f"Категория {cat}",
                min_value=0.0, max_value=5.0, step=0.05,
                value=float(kf_cat.get(cat, 0.0)),
                key=f"settings_kf_cat_{cat}",
            )
            new_kf_cat[cat] = round(val, 2)
        if st.button("💾 Сохранить КФ категории"):
            payload = json.dumps(
                {"kf_category": {str(k): v for k, v in new_kf_cat.items()}},
                ensure_ascii=False, indent=2
            ).encode("utf-8")
            ok, msg = github_put_file(COEFFICIENTS_FILE, payload, "Update coefficients.json")
            if ok:
                st.session_state["coeffs"] = {"kf_category": new_kf_cat}
                st.success("Сохранено")
            else:
                st.error(f"Ошибка: {msg}")

        st.markdown("---")
        st.markdown("### Статус в GitHub")
        for fname in [SETTINGS_FILE, COEFFICIENTS_FILE, KF_FILE, OKRUG_KF_FILE, SPRAVOCHNIK_FILE]:
            content, sha = github_get_file(fname)
            if content is not None:
                st.caption(f"✅ {fname} — {len(content)} байт")
            else:
                st.caption(f"❌ {fname} — не найден")

        st.markdown("---")
        if st.button("🚪 Выйти из настроек"):
            st.session_state["settings_ok"] = False
            st.rerun()

# ==================== ВКЛАДКА КАЛЬКУЛЯТОР ====================
with tab_main:
    base_rate = float(st.session_state["settings"].get("base_visit_rate", 0.0))
    if base_rate <= 0:
        st.warning("Базовая ставка визита не задана. Укажите её во вкладке «⚙ Настройки».")

    scenario = st.radio("Сценарий", ["Есть АП", "Нет АП"], horizontal=True)

    # ---------- Есть АП ----------
    if scenario == "Есть АП":
        st.markdown("### Загрузите АП")
        st.caption("Колонки: Город, Область, Кол-во визитов")

        st.download_button(
            "⬇ Шаблон АП (Excel)",
            template_ap_bytes(),
            "ap_template.xlsx",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

        ap_file = st.file_uploader("АП (Excel)", type=["xlsx"], key="ap_file")

        sprav_df = st.session_state.get("sprav_df")
        if sprav_df is None:
            st.info("Справочник НП не загружен. Зайдите в «⚙ Настройки».")

        if ap_file is not None and sprav_df is not None and base_rate > 0:
            if st.button("1️⃣ Рассчитать стоимость проекта"):
                with st.spinner("Считаем..."):
                    ap_df = read_excel(ap_file)
                    try:
                        total, detail, warnings = calculate_ap(
                            ap_df, sprav_df,
                            st.session_state["coeffs"],
                            st.session_state.get("kf_df"),
                            base_rate,
                        )
                        st.session_state["result_total"] = total
                        st.session_state["result_scenario"] = "Есть АП"
                        st.session_state["result_warnings"] = warnings
                        st.session_state["card_drivers"] = collect_card_drivers(
                            "Есть АП", ap_file=ap_file, detail=detail
                        )
                    except ValueError as e:
                        st.error(f"Ошибка: {e}")

        if "result_total" in st.session_state and st.session_state.get("result_scenario") == "Есть АП":
            st.markdown("## Стоимость проекта")
            st.markdown(f"# {st.session_state['result_total']:,.2f} руб".replace(",", " "))
            pdf = build_project_pdf(
                st.session_state["result_total"],
                st.session_state.get("card_drivers", []),
            )
            st.download_button("⬇ Скачать карточку проекта (PDF)", pdf,
                               "project_card.pdf", "application/pdf")
            warns = st.session_state.get("result_warnings", [])
            if warns:
                with st.expander(f"⚠ Предупреждения ({len(warns)})"):
                    for w in warns:
                        st.write(f"• {w}")

    # ---------- Нет АП ----------
    else:
        st.markdown("### Выбор округов")
        mode = st.radio("Что считаем", ["РФ (все округа)", "Выбрать округа"], horizontal=True)

        okrug_kf = st.session_state.get("okrug_kf", {})
        points_map = {}

        if mode == "РФ (все округа)":
            selected = [RF]
            st.markdown("### Кол-во точек")
            points_map[RF] = st.number_input(
                "Общее кол-во точек по РФ",
                min_value=0, value=0, step=1, key="pts_RF",
            )
        else:
            selected = []
            st.markdown("### Выберите округа")
            for ok in OKRUGS:
                regions = OKRUG_REGIONS.get(ok, [])
                with st.expander(OKRUG_DISPLAY.get(ok, ok)):
                    if regions:
                        st.caption("Регионы: " + ", ".join(regions))
                    else:
                        st.caption("Регионы не заданы")
                    include = st.checkbox("Включить в расчёт", key=f"inc_{ok}")
                    if include:
                        selected.append(ok)
                        points_map[ok] = st.number_input(
                            "Кол-во точек",
                            min_value=0, value=0, step=1, key=f"pts_{ok}",
                        )

        if selected and base_rate > 0:
            if st.button("2️⃣ Рассчитать стоимость проекта"):
                total, detail = calculate_no_ap(selected, points_map, okrug_kf, base_rate)
                st.session_state["result_total"] = total
                st.session_state["result_scenario"] = "Нет АП"
                st.session_state["card_drivers"] = collect_card_drivers(
                    "Нет АП", mode=mode, selected=selected, points_map=points_map
                )

        if "result_total" in st.session_state and st.session_state.get("result_scenario") == "Нет АП":
            st.markdown("## Стоимость проекта")
            st.markdown(f"# {st.session_state['result_total']:,.2f} руб".replace(",", " "))
            pdf = build_project_pdf(
                st.session_state["result_total"],
                st.session_state.get("card_drivers", []),
            )
            st.download_button("⬇ Скачать карточку проекта (PDF)", pdf,
                               "project_card.pdf", "application/pdf")
