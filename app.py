import datetime
import os
import re
import io
import json
import math
import colorsys
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.chart import LineChart, Reference
from openpyxl.chart.marker import Marker
from openpyxl.chart.axis import ChartLines
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties
from openpyxl.chart.label import DataLabelList
import altair as alt
import streamlit as st

# ==========================================
# 0. 網頁基本設定與動態路徑初始化（免鎖死電腦帳號與環境）
# ==========================================
st.set_page_config(
    page_title="IPQC 智慧巡檢手機 App", page_icon="📱", layout="centered"
)

# 以 app.py 自己所在的資料夾為基準：
# - 放桌面就自動讀桌面\raw data 與 桌面\images
# - 放 GitHub / Codespaces / Streamlit Cloud 就自動讀專案內上傳的資料夾
APP_ROOT_DIR = os.path.dirname(os.path.abspath(__file__))
DESKTOP_BASE_DIR = os.path.join(APP_ROOT_DIR, "raw data")
os.makedirs(DESKTOP_BASE_DIR, exist_ok=True)

IMAGES_BASE_DIR = os.path.join(APP_ROOT_DIR, "images")

DEFAULT_ASSEMBLY_LABEL = "【預設 / 單一規格】"
ASSEMBLY_DISPLAY_ORDER = ["轉部組合", "定部組合", "馬達組合"]
IGNORED_SPEC_SHEETS = {"共用", "通用", "說明", "範本", "Sheet1"}


def _read_spec_sheet_mapping(line: str) -> dict[str, list[str]]:
    """
    直接讀取 raw data/<產線>/規格表.xlsx 的工作表分頁名稱，解析出 {機種: [組合清單]}：
    - 分頁名稱為「機種_組合」（例如 BLM389 484_轉部組合）-> 機種="BLM389 484", 組合="轉部組合"
    - 分頁名稱為「機種」（不含底線，例如 BLM468）-> 機種="BLM468", 組合=DEFAULT_ASSEMBLY_LABEL
    """
    mapping: dict[str, list[str]] = {}
    spec_path = os.path.join(DESKTOP_BASE_DIR, str(line).strip(), "規格表.xlsx")
    if not os.path.isfile(spec_path):
        return mapping

    try:
        wb = openpyxl.load_workbook(spec_path, read_only=True, data_only=True)
        sheet_names = list(wb.sheetnames)
        wb.close()
    except Exception:
        try:
            sheet_names = pd.ExcelFile(spec_path).sheet_names
        except Exception:
            return mapping

    for raw_name in sheet_names:
        s_name = str(raw_name).strip()
        if not s_name or s_name.startswith(".") or s_name.startswith("_") or s_name in IGNORED_SPEC_SHEETS:
            continue

        if "_" in s_name:
            model_part, asm_part = s_name.split("_", 1)
            model_clean = model_part.strip()
            asm_clean = asm_part.strip() or DEFAULT_ASSEMBLY_LABEL
        else:
            model_clean = s_name
            asm_clean = DEFAULT_ASSEMBLY_LABEL

        if not model_clean:
            continue
        mapping.setdefault(model_clean, [])
        if asm_clean not in mapping[model_clean]:
            mapping[model_clean].append(asm_clean)

    return mapping


def get_line_models(line: str) -> list[str]:
    """取得指定產線下的所有機種（優先讀取 規格表.xlsx 分頁，並合併已存在的機種資料夾）"""
    line_clean = str(line).strip()
    spec_map = _read_spec_sheet_mapping(line_clean)
    models = list(spec_map.keys())

    line_dir = os.path.join(DESKTOP_BASE_DIR, line_clean)
    if os.path.isdir(line_dir):
        folder_models = sorted([
            d for d in os.listdir(line_dir)
            if os.path.isdir(os.path.join(line_dir, d)) and not d.startswith(".")
        ])
        for fm in folder_models:
            if fm not in models:
                models.append(fm)

    return models


def get_model_assemblies(line: str, model: str) -> list[str]:
    """
    取得指定產線與機種下的所有組合：
    1. 直接讀取該產線 規格表.xlsx 中對應此機種的分頁名稱（機種_組合 或 機種）
    2. 合併硬碟中已存在的組合子資料夾（排除 YYYY-MM 月份資料夾）
    3. 依 轉部組合、定部組合、馬達組合 優先排序
    """
    line_clean = str(line).strip()
    model_clean = str(model).strip()

    spec_map = _read_spec_sheet_mapping(line_clean)
    subs = list(spec_map.get(model_clean, []))

    model_dir = os.path.join(DESKTOP_BASE_DIR, line_clean, model_clean)
    if os.path.isdir(model_dir):
        folder_subs = [
            d for d in os.listdir(model_dir)
            if os.path.isdir(os.path.join(model_dir, d))
            and not re.fullmatch(r"\d{4}-\d{2}", d)
            and not d.startswith(".")
        ]
        for fs in folder_subs:
            if fs not in subs:
                subs.append(fs)

    if not subs:
        return [DEFAULT_ASSEMBLY_LABEL]

    named_subs = [a for a in subs if a != DEFAULT_ASSEMBLY_LABEL]
    ordered = [a for a in ASSEMBLY_DISPLAY_ORDER if a in named_subs] + sorted([a for a in named_subs if a not in ASSEMBLY_DISPLAY_ORDER])
    if DEFAULT_ASSEMBLY_LABEL in subs:
        ordered.append(DEFAULT_ASSEMBLY_LABEL)
    return ordered if ordered else [DEFAULT_ASSEMBLY_LABEL]


def get_month_history_dir(base_dir: str, month_str: str) -> str:
    """取得各月份項目資料夾路徑：<base_dir>/<YYYY-MM>（與規格表.xlsx 同層）"""
    return os.path.join(base_dir, str(month_str).strip())


def get_months_in_date_range(start_dt: datetime.date, end_dt: datetime.date) -> list[str]:
    """回傳起訖日期區間內涵蓋的所有 YYYY-MM 月份字串清單"""
    if start_dt > end_dt:
        start_dt, end_dt = end_dt, start_dt
    months = []
    cur_y, cur_m = start_dt.year, start_dt.month
    end_y, end_m = end_dt.year, end_dt.month
    while (cur_y, cur_m) <= (end_y, end_m):
        months.append(f"{cur_y:04d}-{cur_m:02d}")
        if cur_m == 12:
            cur_y += 1
            cur_m = 1
        else:
            cur_m += 1
    return months


def get_spec_and_data_dir(line: str, model: str, assembly: str = "") -> str:
    """取得 raw data 所在的實際資料夾路徑"""
    base_model_dir = os.path.join(DESKTOP_BASE_DIR, str(line).strip(), str(model).strip())
    asm_clean = str(assembly).strip()
    if asm_clean and asm_clean != DEFAULT_ASSEMBLY_LABEL:
        return os.path.join(base_model_dir, asm_clean)
    return base_model_dir


def resolve_item_image_path(line: str, model: str, item_no, assembly: str = "") -> str | None:
    """依同層 images/<產線>/<機種>[/<組合>]/ 尋找 item_<編號> 圖片"""
    candidate_dirs = []
    asm_clean = str(assembly).strip()
    if asm_clean and asm_clean != DEFAULT_ASSEMBLY_LABEL:
        candidate_dirs.append(os.path.join(IMAGES_BASE_DIR, str(line).strip(), str(model).strip(), asm_clean))
    candidate_dirs.append(os.path.join(IMAGES_BASE_DIR, str(line).strip(), str(model).strip()))

    item_no_str = str(item_no).strip()
    exts = {".png", ".jpg", ".jpeg", ".webp", ".bmp", ".gif"}

    for target_dir in candidate_dirs:
        if not os.path.isdir(target_dir):
            continue
        try:
            for fname in os.listdir(target_dir):
                fpath = os.path.join(target_dir, fname)
                if not os.path.isfile(fpath):
                    continue
                stem, ext = os.path.splitext(fname)
                if ext.lower() in exts and stem.lower() == f"item_{item_no_str}".lower():
                    return fpath
        except Exception:
            continue

    return None


def _safe_float(val):
    if val is None:
        return None
    s = str(val).strip()
    if s == "" or s.lower() == "nan" or s.lower() == "none":
        return None
    try:
        f = float(s)
        return None if math.isnan(f) else f
    except Exception:
        return None


def _clean_text(val, fallback: str = "") -> str:
    if val is None:
        return fallback
    s = str(val).strip()
    if s.lower() in ("nan", "none"):
        return fallback
    return s


def compute_short_long_capability(df_item: pd.DataFrame, lsl: float | None, usl: float | None) -> dict:
    """
    同時計算單一檢驗項目的：
    - 短期能力（Cp, Cpk）：以每次巡檢為子組推估組內標準差 sigma_within
    - 長期能力（Pp, Ppk）：以篩選區間內全部有效數值計算整體標準差 s_overall (ddof=1)
    """
    valid_df = df_item.copy()
    valid_df["_val"] = pd.to_numeric(valid_df["實測值/結果"], errors="coerce")
    valid_df = valid_df.dropna(subset=["_val"])

    vals = valid_df["_val"]
    n = len(vals)
    has_lsl = lsl is not None and not math.isnan(lsl) and lsl != 999.0
    has_usl = usl is not None and not math.isnan(usl) and usl < 999.0

    mean_v = float(vals.mean()) if n > 0 else None
    std_overall = float(vals.std(ddof=1)) if n >= 2 else None

    sg_cols = [c for c in ["指定檢驗日期", "時段", "班別"] if c in valid_df.columns]
    if sg_cols:
        grouped = list(valid_df.groupby(sg_cols, sort=False))
    else:
        grouped = [(idx, valid_df.iloc[[idx]]) for idx in range(len(valid_df))]

    subgroup_count = len(grouped)

    c4_table = {
        2: 0.7979, 3: 0.8862, 4: 0.9213, 5: 0.9400,
        6: 0.9515, 7: 0.9594, 8: 0.9650, 9: 0.9693, 10: 0.9727,
    }
    dof_sum = 0.0
    ss_sum = 0.0
    multi_pt_groups = 0
    for _, g in grouped:
        k = len(g)
        if k >= 2:
            var_k = float(g["_val"].var(ddof=1))
            dof_sum += (k - 1)
            ss_sum += (k - 1) * var_k
            multi_pt_groups += 1

    std_within = None
    within_method = ""
    if dof_sum > 0 and multi_pt_groups > 0:
        sp = math.sqrt(ss_sum / dof_sum)
        avg_k = int(round(dof_sum / multi_pt_groups))
        c4 = c4_table.get(avg_k, 1.0 - 1.0 / (4.0 * max(avg_k, 2) - 3.0))
        std_within = sp / c4 if c4 > 0 else sp
        within_method = "子組合併標準差"
    elif subgroup_count >= 2:
        sg_means = [float(g["_val"].mean()) for _, g in grouped]
        mrs = [abs(sg_means[i] - sg_means[i - 1]) for i in range(1, len(sg_means))]
        if mrs:
            std_within = (sum(mrs) / len(mrs)) / 1.128
            within_method = "相鄰子組移動全距"

    result = {
        "n": n,
        "subgroup_count": subgroup_count,
        "mean": mean_v,
        "std_within": std_within,
        "std_overall": std_overall,
        "cp": None,
        "cpk": None,
        "pp": None,
        "ppk": None,
        "has_lsl": has_lsl,
        "has_usl": has_usl,
        "note": "",
    }

    if n < 2:
        result["note"] = "有效數值不足 2 筆，尚無法計算短期與長期製程能力。"
        return result
    if not has_lsl and not has_usl:
        result["note"] = "此項目未設定數值型規格上下限。"
        return result

    def calc_pair(sigma: float | None):
        if sigma is None or sigma <= 0:
            return None, None
        cap_val = (usl - lsl) / (6.0 * sigma) if (has_lsl and has_usl) else None
        candidates = []
        if has_usl:
            candidates.append((usl - mean_v) / (3.0 * sigma))
        if has_lsl:
            candidates.append((mean_v - lsl) / (3.0 * sigma))
        capk_val = min(candidates) if candidates else None
        return cap_val, capk_val

    result["cp"], result["cpk"] = calc_pair(std_within)
    result["pp"], result["ppk"] = calc_pair(std_overall)

    w_str = f"{std_within:.4f}（{within_method}）" if std_within is not None else "—"
    o_str = f"{std_overall:.4f}" if std_overall is not None else "—"
    result["note"] = f"短期組內標準差：{w_str}（共 {subgroup_count} 次巡檢子組）｜長期整體標準差：{o_str}。"
    return result


def sort_point_labels(points) -> list[str]:
    """依抽樣顆數與點號自然排序量測點序（例如 點 1, 點 2... 或 1-點 1... 5-點 6、左/中/右）"""
    pts_clean = [str(p).strip() for p in points if p is not None and str(p).strip() != ""]
    unique_pts = list(dict.fromkeys(pts_clean))
    lcr_rank = {"左": 1, "中": 2, "右": 3}

    def _pt_key(label: str):
        m_pair = re.match(r"^(\d+)-(?:點\s*(\d+)|(左|中|右))$", label)
        if m_pair:
            sample_idx = int(m_pair.group(1))
            if m_pair.group(2):
                return (0, sample_idx, int(m_pair.group(2)), label)
            return (0, sample_idx, lcr_rank.get(m_pair.group(3), 99), label)

        if label in lcr_rank:
            return (1, 0, lcr_rank[label], label)

        m_single = re.search(r"(\d+)", label)
        if m_single:
            return (2, 0, int(m_single.group(1)), label)

        return (3, 999, 999, label)

    return sorted(unique_pts, key=_pt_key)


def get_distinct_point_colors(count: int) -> list[str]:
    """產生最多支援 36+ 個量測點且彼此顏色不同的 HEX 色碼清單（不含 #）"""
    base_palette = [
        "0072B2", "E69F00", "009E73", "D55E00", "CC79A7", "56B4E9",
        "1F77B4", "FF7F0E", "2CA02C", "9467BD", "8C564B", "E377C2",
        "17BECF", "004488", "DDAA33", "BB5566", "332288", "117733",
        "882255", "44AA99", "999933", "AA4499", "6699CC", "661100",
        "008080", "FF1493", "4B0082", "7FFF00", "FF4500", "1E90FF",
        "DAA520", "2E8B57", "C71585", "4682B4", "D2691E", "6A5ACD",
    ]
    colors = list(base_palette)
    if count > len(colors):
        extra_needed = count - len(colors)
        for idx in range(extra_needed):
            hue = (idx * 0.618033988749895) % 1.0
            lightness = 0.42 if idx % 2 == 0 else 0.56
            saturation = 0.78
            r, g, b = colorsys.hls_to_rgb(hue, lightness, saturation)
            hex_code = f"{int(round(r * 255)):02X}{int(round(g * 255)):02X}{int(round(b * 255)):02X}"
            colors.append(hex_code)
    return colors[:max(count, 1)]


# ==========================================
# 0-1. 機種快取檔自動管理（存於「快取檔」資料夾：e.g. BLM468快取檔.json）
# ==========================================
CACHE_BACKUP_DIR = os.path.join(DESKTOP_BASE_DIR, "快取檔")


def _sanitize_filename_part(name: str) -> str:
    cleaned = re.sub(r'[\\/:*?"<>|]', "_", str(name or "").strip())
    return cleaned if cleaned else "預設機種"


def get_model_cache_file(model: str | None = None) -> str | None:
    """依機種名稱產生 <DESKTOP_BASE_DIR>/快取檔/<機種>快取檔.json 路徑"""
    target_model = str(model or "").strip()
    if not target_model:
        meta_obj = st.session_state.get("meta", {}) if hasattr(st, "session_state") else {}
        target_model = str(meta_obj.get("model", "")).strip()
    if not target_model:
        return None
    safe_model = _sanitize_filename_part(target_model)
    return os.path.join(CACHE_BACKUP_DIR, f"{safe_model}快取檔.json")


def _parse_cache_payload(data: dict) -> dict:
    restored_cache = {}
    if isinstance(data, dict) and "session_cache" in data:
        for k_str, v in data["session_cache"].items():
            try:
                k_eval = eval(k_str)
                restored_cache[k_eval] = v
            except Exception:
                pass
    return {
        "inspection_data": data.get("inspection_data", {}) if isinstance(data, dict) else {},
        "session_cache": restored_cache,
        "meta": data.get("meta", {}) if isinstance(data, dict) else {},
        "handling_notes": data.get("handling_notes", {}) if isinstance(data, dict) else {},
    }


def save_disk_cache(model: str | None = None):
    """將目前機種的快取自動存入「快取檔」資料夾下的 <機種>快取檔.json（不細分組合）"""
    cache_file = get_model_cache_file(model)
    if not cache_file:
        return
    try:
        os.makedirs(CACHE_BACKUP_DIR, exist_ok=True)
        cache_data_serializable = {
            "inspection_data": st.session_state.get("inspection_data", {}),
            "session_cache": {str(k): v for k, v in st.session_state.get("session_cache", {}).items()},
            "meta": st.session_state.get("meta", {}),
            "handling_notes": st.session_state.get("handling_notes", {}),
        }
        with open(cache_file, "w", encoding="utf-8") as f:
            json.dump(cache_data_serializable, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def load_disk_cache(model: str | None = None) -> dict | None:
    """讀取「快取檔」資料夾中指定機種的 <機種>快取檔.json；若未指定機種則找最新更新的機種快取檔"""
    cache_file = get_model_cache_file(model)
    if cache_file:
        if os.path.exists(cache_file):
            try:
                with open(cache_file, "r", encoding="utf-8") as f:
                    return _parse_cache_payload(json.load(f))
            except Exception:
                return None
        return None

    if os.path.isdir(CACHE_BACKUP_DIR):
        cache_files = []
        try:
            for fname in os.listdir(CACHE_BACKUP_DIR):
                if fname.endswith("快取檔.json") and not fname.startswith("."):
                    fpath = os.path.join(CACHE_BACKUP_DIR, fname)
                    if os.path.isfile(fpath):
                        cache_files.append((os.path.getmtime(fpath), fpath))
        except Exception:
            cache_files = []

        if cache_files:
            cache_files.sort(key=lambda x: x[0], reverse=True)
            try:
                with open(cache_files[0][1], "r", encoding="utf-8") as f:
                    return _parse_cache_payload(json.load(f))
            except Exception:
                return None

    return None


def collect_ng_and_changes_by_date_range(start_dt: datetime.date, end_dt: datetime.date) -> list[dict]:
    """
    掃描所有產線 / 機種（含組合），彙整指定日期區間 [start_dt, end_dt] 內的 NG 異常與變化點備註。
    支援跨月份掃描，並依每筆紀錄的「檢驗日期」精準篩選區間。
    """
    results = []
    if not os.path.isdir(DESKTOP_BASE_DIR):
        return results

    d_min = min(start_dt, end_dt)
    d_max = max(start_dt, end_dt)
    target_months = get_months_in_date_range(d_min, d_max)

    def _in_range(d_val: str) -> bool:
        d_clean = str(d_val).strip()[:10]
        if not d_clean:
            return False
        try:
            parsed_d = datetime.date.fromisoformat(d_clean)
            return d_min <= parsed_d <= d_max
        except Exception:
            return False

    lines = sorted([
        d for d in os.listdir(DESKTOP_BASE_DIR)
        if os.path.isdir(os.path.join(DESKTOP_BASE_DIR, d)) and d != "快取檔" and not d.startswith(".")
    ])

    for line in lines:
        models = get_line_models(line)
        for model in models:
            assemblies = get_model_assemblies(line, model)
            for asm in assemblies:
                data_dir = get_spec_and_data_dir(line, model, asm)

                excel_files = []
                seen_files = set()
                for m_str in target_months:
                    month_dir = get_month_history_dir(data_dir, m_str)
                    if os.path.isdir(month_dir):
                        for fname in sorted(os.listdir(month_dir)):
                            if fname.endswith(".xlsx") and fname != "規格表.xlsx" and not fname.startswith("~$"):
                                fpath = os.path.join(month_dir, fname)
                                if fpath not in seen_files:
                                    seen_files.add(fpath)
                                    excel_files.append(fpath)

                ng_rows = []
                change_rows = []
                seen_ng = set()
                seen_change = set()

                for fpath in excel_files:
                    try:
                        df_raw = pd.read_excel(fpath, sheet_name="raw data", dtype={"實測值/結果": str})
                    except Exception:
                        try:
                            df_raw = pd.read_excel(fpath, sheet_name=0, dtype={"實測值/結果": str})
                        except Exception:
                            continue

                    if df_raw.empty or "指定檢驗日期" not in df_raw.columns:
                        continue

                    mask_range = df_raw["指定檢驗日期"].astype(str).str.strip().apply(_in_range)
                    df_sub = df_raw[mask_range]
                    if df_sub.empty:
                        continue

                    for _, r in df_sub.iterrows():
                        r_date = _clean_text(r.get("指定檢驗日期", ""))[:10]
                        ino = _clean_text(r.get("項次編號", ""))
                        iname = _clean_text(r.get("項次名稱", ""))
                        pt = _clean_text(r.get("量測點序", ""))
                        val = _clean_text(r.get("實測值/結果", ""))
                        status = _clean_text(r.get("判定結果", ""))
                        remark = _clean_text(r.get("異常備註", ""))
                        change_rm = _clean_text(r.get("變化點備註", ""))
                        sess = _clean_text(r.get("時段", ""))
                        shift_v = _clean_text(r.get("班別", ""))
                        insp = _clean_text(r.get("檢驗人員", ""))

                        if status == "NG":
                            ng_key = (r_date, ino, iname, pt, val, sess, shift_v, remark)
                            if ng_key not in seen_ng:
                                seen_ng.add(ng_key)
                                ng_rows.append({
                                    "檢驗日期": r_date,
                                    "時段/班別": f"{sess} {shift_v}".strip(),
                                    "項次": f"{ino}. {iname}".strip(". "),
                                    "量測點序": pt,
                                    "實測值": val,
                                    "異常備註": remark or "（未填寫）",
                                    "檢驗人員": insp,
                                })

                        if change_rm:
                            chg_key = (r_date, ino, iname, sess, shift_v, change_rm)
                            if chg_key not in seen_change:
                                seen_change.add(chg_key)
                                change_rows.append({
                                    "檢驗日期": r_date,
                                    "時段/班別": f"{sess} {shift_v}".strip(),
                                    "項次": f"{ino}. {iname}".strip(". "),
                                    "變化點備註": change_rm,
                                    "檢驗人員": insp,
                                })

                # 補充該機種快取檔中落在區間內尚未送出 Excel 的 NG / 變化點
                m_cache = load_disk_cache(model)
                if m_cache:
                    meta_c = m_cache.get("meta", {})
                    c_date_str = str(meta_c.get("inspection_date", "")).strip()[:10]
                    if (
                        str(meta_c.get("line", "")).strip() == line
                        and str(meta_c.get("model", "")).strip() == model
                        and str(meta_c.get("assembly", DEFAULT_ASSEMBLY_LABEL)).strip() == asm
                        and _in_range(c_date_str)
                    ):
                        items_map = {str(it[0]).strip(): it for it in meta_c.get("items_def", [])}
                        sess_c = _clean_text(meta_c.get("session_time", ""))
                        shift_c = _clean_text(meta_c.get("shift", ""))
                        insp_c = _clean_text(meta_c.get("inspector", ""))
                        for ino_k, d_val in m_cache.get("inspection_data", {}).items():
                            ino_s = str(ino_k).strip()
                            it_info = items_map.get(ino_s)
                            iname_s = _clean_text(it_info[1]) if it_info else ""
                            vals_list = d_val.get("values", [])
                            for idx_v, v_item in enumerate(vals_list):
                                v_clean = _clean_text(v_item)
                                if not v_clean:
                                    continue
                                is_v_ng = False
                                if it_info and it_info[4] == "numeric":
                                    fv = _safe_float(v_clean)
                                    if fv is not None:
                                        if it_info[6] is not None and fv < it_info[6]:
                                            is_v_ng = True
                                        if it_info[7] is not None and fv > it_info[7]:
                                            is_v_ng = True
                                elif v_clean == "NG":
                                    is_v_ng = True
                                if is_v_ng:
                                    pt_lbl = get_point_label(
                                        ino_s, idx_v,
                                        total_pts=it_info[5] if it_info else len(vals_list),
                                        sample_count=it_info[9] if (it_info and len(it_info) > 9) else 1,
                                        point_mode=it_info[10] if (it_info and len(it_info) > 10) else "編號",
                                    )
                                    rm_s = _clean_text(d_val.get("remark", "")) or "（未填寫）"
                                    ng_key = (c_date_str, ino_s, iname_s, pt_lbl, v_clean, sess_c, shift_c, rm_s)
                                    if ng_key not in seen_ng:
                                        seen_ng.add(ng_key)
                                        ng_rows.append({
                                            "檢驗日期": c_date_str,
                                            "時段/班別": f"{sess_c} {shift_c}".strip() + " [暫存]",
                                            "項次": f"{ino_s}. {iname_s}".strip(". "),
                                            "量測點序": pt_lbl,
                                            "實測值": v_clean,
                                            "異常備註": rm_s,
                                            "檢驗人員": insp_c,
                                        })
                            chg_s = _clean_text(d_val.get("change_remark", ""))
                            if chg_s:
                                chg_key = (c_date_str, ino_s, iname_s, sess_c, shift_c, chg_s)
                                if chg_key not in seen_change:
                                    seen_change.add(chg_key)
                                    change_rows.append({
                                        "檢驗日期": c_date_str,
                                        "時段/班別": f"{sess_c} {shift_c}".strip() + " [暫存]",
                                        "項次": f"{ino_s}. {iname_s}".strip(". "),
                                        "變化點備註": chg_s,
                                        "檢驗人員": insp_c,
                                    })

                ng_rows.sort(key=lambda x: (x.get("檢驗日期", ""), x.get("時段/班別", ""), x.get("項次", "")))
                change_rows.sort(key=lambda x: (x.get("檢驗日期", ""), x.get("時段/班別", ""), x.get("項次", "")))

                asm_label = f" / {asm}" if asm and asm != DEFAULT_ASSEMBLY_LABEL else ""
                results.append({
                    "title": f"{line} / {model}{asm_label}",
                    "line": line,
                    "model": model,
                    "assembly": asm,
                    "ng_rows": ng_rows,
                    "change_rows": change_rows,
                })

    return results


def build_ng_summary_excel_bytes(export_rows: list[dict]) -> bytes:
    """將篩選後的 NG 異常與變化點總覽整理成帶有格式與分頁的 Excel Bytes"""
    cols = ["檢驗日期", "產線", "機種", "組合", "類型", "時段/班別", "項次", "點序", "實測值", "備註", "人員"]
    df_all = pd.DataFrame(export_rows) if export_rows else pd.DataFrame(columns=cols)
    for c in cols:
        if c not in df_all.columns:
            df_all[c] = ""
    df_all = df_all[cols]

    df_ng = df_all[df_all["類型"] == "NG"].reset_index(drop=True)
    df_chg = df_all[df_all["類型"] == "變化點"].reset_index(drop=True)

    wb = openpyxl.Workbook()
    ws_all = wb.active
    ws_all.title = "總覽明細"
    ws_ng = wb.create_sheet(title="NG異常明細")
    ws_chg = wb.create_sheet(title="變化點明細")

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    normal_font = Font(name="Calibri", size=11)
    ng_font = Font(name="Calibri", size=11, bold=True, color="C00000")
    chg_font = Font(name="Calibri", size=11, bold=True, color="9C6500")
    thin_border = Border(
        left=Side(style="thin", color="D3D3D3"),
        right=Side(style="thin", color="D3D3D3"),
        top=Side(style="thin", color="D3D3D3"),
        bottom=Side(style="thin", color="D3D3D3"),
    )

    def _populate_sheet(ws, df_target: pd.DataFrame):
        ws.append(cols)
        for col_idx in range(1, len(cols) + 1):
            c = ws.cell(row=1, column=col_idx)
            c.fill = header_fill
            c.font = header_font
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = thin_border

        type_col_idx = cols.index("類型") + 1
        for r_idx, row_vals in enumerate(dataframe_to_rows(df_target, index=False, header=False), start=2):
            ws.append(row_vals)
            row_type = str(row_vals[type_col_idx - 1])
            for c_idx in range(1, len(cols) + 1):
                cell = ws.cell(row=r_idx, column=c_idx)
                cell.border = thin_border
                cell.alignment = Alignment(vertical="center", horizontal="center" if c_idx <= 9 else "left")
                if c_idx == type_col_idx and row_type == "NG":
                    cell.font = ng_font
                elif c_idx == type_col_idx and row_type == "變化點":
                    cell.font = chg_font
                else:
                    cell.font = normal_font

        for col in ws.columns:
            max_w = max(len(str(cell.value or "")) for cell in col)
            col_letter = openpyxl.utils.get_column_letter(col[0].column)
            ws.column_dimensions[col_letter].width = max(max_w + 6, 12)

    _populate_sheet(ws_all, df_all)
    _populate_sheet(ws_ng, df_ng)
    _populate_sheet(ws_chg, df_chg)

    output_buf = io.BytesIO()
    wb.save(output_buf)
    output_buf.seek(0)
    return output_buf.getvalue()


disk_backup = load_disk_cache()

if "page" not in st.session_state:
    st.session_state.page = "login"
if "inspection_data" not in st.session_state:
    st.session_state.inspection_data = disk_backup.get("inspection_data", {}) if disk_backup else {}
if "meta" not in st.session_state:
    st.session_state.meta = disk_backup.get("meta", {}) if disk_backup else {}
if "submitted_records" not in st.session_state:
    st.session_state.submitted_records = {}
if "session_cache" not in st.session_state:
    st.session_state.session_cache = disk_backup.get("session_cache", {}) if disk_backup else {}
if "handling_notes" not in st.session_state:
    st.session_state.handling_notes = disk_backup.get("handling_notes", {}) if disk_backup else {}

if "last_saved_path" not in st.session_state:
    st.session_state.last_saved_path = ""
if "last_excel_path" not in st.session_state:
    st.session_state.last_excel_path = ""
if "show_ng_warning" not in st.session_state:
    st.session_state.show_ng_warning = False
if "last_edited_item" not in st.session_state:
    st.session_state.last_edited_item = None
if "current_tab" not in st.session_state:
    st.session_state.current_tab = "📏 尺寸與高度"
if "spec_warnings" not in st.session_state:
    st.session_state.spec_warnings = []
if "hide_ok_items" not in st.session_state:
    st.session_state.hide_ok_items = False

# ==========================================
# 1. 核心函式：依「機種_組合」工作表讀取產線「規格表.xlsx」＋防呆健檢
# ==========================================
def validate_spec_dataframe(df_spec: pd.DataFrame, sheet_label: str) -> list[str]:
    """檢查規格表欄位完整性、上下限合理性與點數/抽樣顆數倍數關係"""
    warnings_list = []
    required_cols = ["項次編號", "項次名稱", "資料類型", "量測點數", "規格下限", "規格上限"]
    missing_cols = [c for c in required_cols if c not in df_spec.columns]
    if missing_cols:
        warnings_list.append(f"工作表【{sheet_label}】缺少必要欄位：{', '.join(missing_cols)}")
        return warnings_list

    seen_nos = set()
    for idx, row in df_spec.iterrows():
        row_num = idx + 2
        ino = str(row.get("項次編號", "")).strip()
        if not ino or ino.lower() == "nan":
            continue
        if ino in seen_nos:
            warnings_list.append(f"第 {row_num} 列（項次 {ino}）：項次編號重複。")
        seen_nos.add(ino)

        itype = str(row.get("資料類型", "numeric")).strip().lower()
        pts_v = _safe_float(row.get("量測點數", 1))
        smp_v = _safe_float(row.get("抽樣顆數", 1))
        lsl_v = _safe_float(row.get("規格下限"))
        usl_v = _safe_float(row.get("規格上限"))

        if pts_v is not None and pts_v <= 0:
            warnings_list.append(f"項次 {ino}：量測點數不可小於或等於 0。")
        if pts_v is not None and smp_v is not None and smp_v > 1 and int(pts_v) % int(smp_v) != 0:
            warnings_list.append(
                f"項次 {ino}：量測點數（{int(pts_v)}）無法被抽樣顆數（{int(smp_v)}）整除，點位標籤將改採連續編號。"
            )
        if itype == "numeric":
            has_l = lsl_v is not None and lsl_v != 999.0
            has_u = usl_v is not None and usl_v < 999.0
            if not has_l and not has_u:
                warnings_list.append(f"項次 {ino}：資料類型為 numeric，但未設定規格上下限。")
            elif has_l and has_u and lsl_v > usl_v:
                warnings_list.append(f"項次 {ino}：規格下限（{lsl_v}）大於規格上限（{usl_v}），請確認是否填反。")
    return warnings_list


def _parse_spec_rows(df_spec: pd.DataFrame) -> list:
    items = []
    for _, row in df_spec.iterrows():
        item_no_str = str(row.get("項次編號", "")).strip()
        if not item_no_str or item_no_str.lower() == "nan":
            continue
        pts_val = _safe_float(row.get("量測點數", 1))
        sample_val = _safe_float(row.get("抽樣顆數", 1))
        mode_raw = str(row.get("點位模式", "")).strip()
        if not mode_raw or mode_raw.lower() == "nan":
            mode_raw = "編號"
        lsl_val = _safe_float(row.get("規格下限"))
        usl_val = _safe_float(row.get("規格上限"))
        items.append((
            item_no_str,
            str(row.get("項次名稱", "")).strip(),
            str(row.get("量測方法", "")).strip(),
            str(row.get("規格描述", "")).strip(),
            str(row.get("資料類型", "numeric")).strip(),
            int(pts_val) if pts_val is not None else 1,
            lsl_val,
            usl_val,
            str(row.get("頻率", "")).strip(),
            max(1, int(sample_val)) if sample_val is not None else 1,
            mode_raw,
        ))
    return items


def load_items_definition(line, model, assembly=""):
    line_clean = str(line).strip()
    model_clean = str(model).strip()
    asm_clean = str(assembly).strip()

    line_dir = os.path.join(DESKTOP_BASE_DIR, line_clean)
    os.makedirs(line_dir, exist_ok=True)
    spec_file_path = os.path.join(line_dir, "規格表.xlsx")

    if not os.path.exists(spec_file_path):
        st.error(
            f"🚨 **找不到該產線的規格表！**\n\n"
            f"請確認是否已將 `規格表.xlsx` 放入：\n`{spec_file_path}`"
        )
        return []

    try:
        excel_file = pd.ExcelFile(spec_file_path)
        sheet_names = excel_file.sheet_names
        sheet_map = {str(s).strip(): s for s in sheet_names}

        candidate_keys = []
        if asm_clean and asm_clean != DEFAULT_ASSEMBLY_LABEL:
            candidate_keys.append(f"{model_clean}_{asm_clean}")
        candidate_keys.append(model_clean)
        candidate_keys.extend(["共用", "通用"])

        matched_sheet = None
        for cand in candidate_keys:
            if cand in sheet_map:
                matched_sheet = sheet_map[cand]
                break

        if matched_sheet is None:
            expected_name = f"{model_clean}_{asm_clean}" if (asm_clean and asm_clean != DEFAULT_ASSEMBLY_LABEL) else model_clean
            st.error(
                f"🚨 **在【{spec_file_path}】找不到對應工作表！**\n\n"
                f"預期工作表名稱：`{expected_name}`（或 `{model_clean}`）\n"
                f"現有工作表：{', '.join(sheet_names)}"
            )
            return []

        df_spec = pd.read_excel(excel_file, sheet_name=matched_sheet, dtype={"項次編號": str})
        st.session_state.spec_warnings = validate_spec_dataframe(df_spec, matched_sheet)
        return _parse_spec_rows(df_spec)
    except Exception as e:
        st.error(f"❌ 讀取 【{spec_file_path}】 失敗！錯誤訊息：{e}")
        return []


def load_spec_limits(line, model, item_no, assembly=""):
    items_def = load_items_definition(line, model, assembly)
    target_no = str(item_no).strip()
    for item in items_def:
        if str(item[0]).strip() == target_no:
            return item[6], item[7]
    return None, None

# ==========================================
# 2. 輔助工具函式
# ==========================================
def get_point_label(item_no, p_idx, total_pts=1, sample_count=1, point_mode="編號"):
    """依抽樣顆數與點位模式產生點位標籤（支援 1-點 1～5-點 6、左/中/右、點 1...）"""
    samples = max(1, int(sample_count or 1))
    total = max(1, int(total_pts or 1))
    use_lcr = any(k in str(point_mode).lower() for k in ["左", "中", "右", "lcr"])

    if use_lcr:
        lcr_labels = ["左", "中", "右"]
        pt_text = lcr_labels[p_idx % 3]
        if samples > 1 and total % samples == 0:
            pts_per_sample = total // samples
            sample_no = (p_idx // pts_per_sample) + 1
            return f"{sample_no}-{pt_text}"
        return pt_text

    if samples > 1 and total % samples == 0:
        pts_per_sample = total // samples
        sample_no = (p_idx // pts_per_sample) + 1
        pt_no = (p_idx % pts_per_sample) + 1
        return f"{sample_no}-點 {pt_no}"

    return f"點 {p_idx + 1}"

def get_weekday_str(date_str):
    try:
        dt = datetime.datetime.strptime(date_str, "%Y-%m-%d")
        weekdays = ["星期一", "星期二", "星期三", "星期四", "星期五", "星期六", "星期日"]
        return weekdays[dt.weekday()]
    except Exception:
        return ""

def get_month_str(date_str):
    try:
        dt = datetime.datetime.strptime(date_str, "%Y-%m-%d")
        return dt.strftime("%Y-%m")
    except Exception:
        return "Unknown_Month"

def load_inspection_data_for_session(target_date_str, session_time, line, model, items_def, assembly=""):
    data = {}
    asm_key = assembly if assembly else DEFAULT_ASSEMBLY_LABEL
    for cache_key, cached_data in st.session_state.session_cache.items():
        if len(cache_key) == 5:
            c_line, c_model, d_str, s_time, c_asm_item = cache_key
            if c_line == line and c_model == model and d_str == target_date_str and s_time == session_time:
                c_asm, item_no = c_asm_item
                if c_asm == asm_key:
                    data[item_no] = cached_data
        elif len(cache_key) == 4:
            d_str, s_time, c_asm, item_no = cache_key
            if d_str == target_date_str and s_time == session_time and c_asm == asm_key:
                data[item_no] = cached_data
        elif len(cache_key) == 3 and asm_key == DEFAULT_ASSEMBLY_LABEL:
            d_str, s_time, item_no = cache_key
            if d_str == target_date_str and s_time == session_time:
                data[item_no] = cached_data
            
    if data:
        return data

    item_pts_dict = {str(item[0]): item[5] for item in items_def}
    item_records = {}
    for r in st.session_state.submitted_records.values():
        if (
            r.get("指定檢驗日期") == target_date_str
            and r.get("時段") == session_time
            and r.get("產線") == line
            and r.get("機種") == model
            and r.get("組合", DEFAULT_ASSEMBLY_LABEL) == asm_key
        ):
            ino = str(r["項次編號"])
            if ino not in item_records:
                item_records[ino] = []
            item_records[ino].append(r)
            
    for ino, recs in item_records.items():
        recs_sorted = sorted(recs, key=lambda x: x["量測點序"])
        vals = [str(r["實測值/結果"]) for r in recs_sorted]
        statuses = [r["判定結果"] for r in recs_sorted]
        remarks = [r.get("異常備註", "") for r in recs_sorted if r.get("異常備註", "")]
        change_rm = recs_sorted[0].get("變化點備註", "") if recs_sorted else ""
        
        overall_status = "NG" if "NG" in statuses else "OK"
        total_pts = item_pts_dict.get(ino, len(vals))
        if len(vals) < total_pts:
            overall_status = "未填完"
            
        data[ino] = {
            "status": overall_status,
            "values": vals,
            "remark": remarks[0] if remarks else "",
            "change_remark": change_rm,
            "filled_time": recs_sorted[0].get("檢驗時間", "")
        }
        
    return data


def _clear_detail_item_callback(
    item_no: str,
    total_pts: int,
    asm_str: str,
    line_str: str,
    model_str: str,
    insp_date_str: str,
    sess_time: str,
):
    """僅清除此項資料與輸入框狀態並更新快取檔，留在目前填寫畫面"""
    empty_item = {
        "status": "未填寫",
        "values": [],
        "remark": "",
        "change_remark": "",
        "filled_time": "",
        "ng_points": [],
    }
    st.session_state.inspection_data[item_no] = empty_item
    asm_key = asm_str or DEFAULT_ASSEMBLY_LABEL
    cache_tuple = (line_str, model_str, insp_date_str, sess_time, (asm_key, item_no))
    st.session_state.session_cache.pop(cache_tuple, None)

    for p in range(max(1, int(total_pts or 1))):
        k_val = f"input_val_{asm_str}_{item_no}_{p}"
        if k_val in st.session_state:
            st.session_state[k_val] = ""

    k_txt = f"input_txt_{asm_str}_{item_no}"
    if k_txt in st.session_state:
        st.session_state[k_txt] = ""

    k_sb = f"input_sb_{asm_str}_{item_no}"
    if k_sb in st.session_state:
        st.session_state[k_sb] = "OK"

    k_rm = f"input_rm_{asm_str}_{item_no}"
    if k_rm in st.session_state:
        st.session_state[k_rm] = ""

    k_cr = f"input_cr_{asm_str}_{item_no}"
    if k_cr in st.session_state:
        st.session_state[k_cr] = ""

    save_disk_cache(model_str)

# ==========================================
# 3. 登入與基本設定頁面
# ==========================================
if st.session_state.page == "login":
    st.title("🏭 IPQC 行動巡檢系統")
    st.markdown("### 請設定本次巡檢基本資訊與時段")

    desktop_base = DESKTOP_BASE_DIR
    if os.path.exists(desktop_base):
        existing_lines = sorted([
            d for d in os.listdir(desktop_base)
            if os.path.isdir(os.path.join(desktop_base, d)) and d != "快取檔" and not d.startswith(".")
        ])
    else:
        existing_lines = []
    if not existing_lines:
        existing_lines = ["ERC", "AKC"]

    prev_line = st.session_state.meta.get("line", "")
    line_default_idx = existing_lines.index(prev_line) if prev_line in existing_lines else 0
    selected_line = st.selectbox("產線", existing_lines, index=line_default_idx, key="login_line_select")
    
    existing_models = get_line_models(selected_line)
    if not existing_models:
        existing_models = ["BLM223", "BLM243"]

    prev_model = st.session_state.meta.get("model", "")
    model_default_idx = existing_models.index(prev_model) if prev_model in existing_models else 0
    selected_model = st.selectbox("機種", existing_models, index=model_default_idx, key="login_model_select")

    available_assemblies = get_model_assemblies(selected_line, selected_model)
    prev_asm = st.session_state.meta.get("assembly", "")
    asm_default_idx = available_assemblies.index(prev_asm) if prev_asm in available_assemblies else 0
    selected_assembly = st.selectbox("組合（轉部組合 / 定部組合 / 馬達組合）", available_assemblies, index=asm_default_idx, key="login_assembly_select")

    with st.form("login_form"):
        inspector = st.text_input("檢驗人員", value=st.session_state.meta.get("inspector", ""))
        shift = st.selectbox("班別", ["早班", "中班", "夜班"], index=["早班", "中班", "夜班"].index(st.session_state.meta.get("shift", "早班")) if st.session_state.meta.get("shift") in ["早班", "中班", "夜班"] else 0)
        session_time = st.selectbox("巡檢時段", ["上午", "下午"], index=["上午", "下午"].index(st.session_state.meta.get("session_time", "上午")) if st.session_state.meta.get("session_time") in ["上午", "下午"] else 0)
        
        target_date = st.date_input("檢驗日期", value=datetime.date.today())

        submitted = st.form_submit_button("🚀 進入巡檢主選單")
        if submitted:
            if not str(inspector).strip():
                st.error("⚠️ 請先輸入「檢驗人員」姓名或工號再進入主選單！")
            else:
                target_date_str = str(target_date)
                loaded_items_def = load_items_definition(selected_line, selected_model, selected_assembly)
                if loaded_items_def:
                    model_cache = load_disk_cache(selected_model)
                    if model_cache:
                        st.session_state.inspection_data = model_cache.get("inspection_data", {})
                        st.session_state.session_cache = model_cache.get("session_cache", {})
                        st.session_state.handling_notes = model_cache.get("handling_notes", {})
                    elif st.session_state.meta.get("model") != selected_model:
                        st.session_state.inspection_data = {}
                        st.session_state.session_cache = {}
                        st.session_state.handling_notes = {}

                    st.session_state.meta = {
                        "inspector": inspector.strip(), "shift": shift, "session_time": session_time,
                        "inspection_date": target_date_str, "line": selected_line, "model": selected_model,
                        "assembly": selected_assembly, "items_def": loaded_items_def
                    }
                    loaded_session = load_inspection_data_for_session(
                        target_date_str, session_time, selected_line, selected_model, loaded_items_def, selected_assembly
                    )
                    if loaded_session:
                        st.session_state.inspection_data = loaded_session
                    save_disk_cache(selected_model)
                    st.session_state.page = "dashboard"
                    st.rerun()

    st.markdown("---")
    if st.button("📈 歷史區間與趨勢圖查詢", use_container_width=True):
        st.session_state.page = "query_history"
        st.rerun()

    if st.button("🚨 NG 異常與變化點總覽", use_container_width=True):
        st.session_state.page = "ng_summary"
        st.rerun()

# ==========================================
# 4. 主選單儀表板
# ==========================================
elif st.session_state.page == "dashboard":
    meta = st.session_state.meta
    asm_display = meta.get("assembly", DEFAULT_ASSEMBLY_LABEL)
    if "items_def" not in meta or not meta["items_def"]:
        meta["items_def"] = load_items_definition(meta["line"], meta["model"], asm_display)
        
    items_def = meta["items_def"]
    items_dict = {str(item[0]).strip(): item for item in items_def}

    title_asm_part = f" - {asm_display}" if asm_display and asm_display != DEFAULT_ASSEMBLY_LABEL else ""
    st.title(f"📋 {meta.get('line', 'ERC')}產線 - {meta.get('model', 'BLM223')}{title_asm_part} 巡檢選單")

    if st.session_state.get("spec_warnings"):
        with st.expander(f"⚠️ 規格表設定提醒（共 {len(st.session_state.spec_warnings)} 項）", expanded=False):
            for w_msg in st.session_state.spec_warnings:
                st.warning(w_msg)

    dash_assemblies = get_model_assemblies(meta["line"], meta["model"])
    if len(dash_assemblies) > 1:
        cur_asm_idx = dash_assemblies.index(asm_display) if asm_display in dash_assemblies else 0
        new_asm = st.selectbox("🔧 切換檢驗組合", dash_assemblies, index=cur_asm_idx, key="dashboard_assembly_picker")
        if new_asm != asm_display:
            new_items_def = load_items_definition(meta["line"], meta["model"], new_asm)
            if new_items_def:
                meta["assembly"] = new_asm
                meta["items_def"] = new_items_def
                st.session_state.inspection_data = load_inspection_data_for_session(
                    str(meta["inspection_date"]), meta["session_time"], meta["line"], meta["model"], new_items_def, new_asm
                )
                save_disk_cache(meta["model"])
                st.rerun()

    raw_date = meta.get("inspection_date", str(datetime.date.today()))
    current_date_val = datetime.datetime.strptime(raw_date, "%Y-%m-%d").date() if isinstance(raw_date, str) else raw_date

    selected_date = st.date_input("📅 當前檢驗/補登日期", value=datetime.date.today() if "inspection_date" not in meta else current_date_val, key="dashboard_date_picker")
    selected_date_str = str(selected_date)

    if selected_date_str != str(meta.get("inspection_date")):
        meta["inspection_date"] = selected_date_str
        st.session_state.inspection_data = load_inspection_data_for_session(
            selected_date_str, meta["session_time"], meta["line"], meta["model"], items_def, asm_display
        )
        save_disk_cache(meta["model"])
        st.rerun()

    st.caption(f"人員：{meta.get('inspector', '')} | 班別：{meta.get('shift', '')} ({meta.get('session_time', '')})")

    total_items = len(items_def)
    completed_count = sum(1 for v in st.session_state.inspection_data.values() if v.get("status") in ["OK", "NG", "未填完"])
    ng_item_count = sum(1 for v in st.session_state.inspection_data.values() if v.get("status") == "NG")
    unfinished_count = total_items - sum(1 for v in st.session_state.inspection_data.values() if v.get("status") in ["OK", "NG"])
    st.progress(completed_count / total_items if total_items > 0 else 0, text=f"總進度：已處理 {completed_count} / {total_items} 項（NG：{ng_item_count} 項｜未完成：{unfinished_count} 項）")
    st.markdown("---")

    tabs_list = ["📏 尺寸與高度", "💪 強度與扭力", "📐 角度與精度", "🔬 目視與清潔", "🧩 其他特殊"]
    group_mapping = {t: [] for t in tabs_list}

    for item in items_def:
        no, name, method, spec = item[0], str(item[1]), str(item[2]), str(item[3])
        m_lower = method.lower()
        combined_text = f"{name} {method} {spec}".lower()

        if any(kw in m_lower for kw in ["萬材", "扭力", "拉力"]):
            group_mapping[tabs_list[1]].append(no)
        elif any(kw in m_lower for kw in ["cmm", "c.m.m", "投影機", "粗度計", "粗糙度", "電子秤", "微歐姆計", "測試機", "百分錶", "高斯計"]):
            group_mapping[tabs_list[2]].append(no)
        elif any(kw in m_lower for kw in ["高度規", "游標尺", "分厘卡", "柱塞規", "尺"]):
            group_mapping[tabs_list[0]].append(no)
        elif any(kw in combined_text for kw in ["目視", "清潔", "外觀", "標籤", "顯微鏡"]):
            group_mapping[tabs_list[3]].append(no)
        else:
            group_mapping[tabs_list[4]].append(no)

    if st.session_state.last_edited_item is not None:
        for t_name, n_list in group_mapping.items():
            if st.session_state.last_edited_item in n_list:
                st.session_state.current_tab = t_name
                break

    current_tab_idx = tabs_list.index(st.session_state.current_tab) if st.session_state.current_tab in tabs_list else 0

    current_tab = st.radio("📌 切換檢驗分類", tabs_list, index=current_tab_idx, key="active_tab_radio", horizontal=True)
    st.session_state.current_tab = current_tab

    def _sync_hide_ok_state():
        st.session_state.hide_ok_items = st.session_state.get("dash_only_pending_ng", False)

    only_pending_or_ng = st.checkbox(
        "⚠️ 只顯示未填寫 / 尚未填完 / NG 異常項目（隱藏已 OK）",
        value=st.session_state.hide_ok_items,
        key="dash_only_pending_ng",
        on_change=_sync_hide_ok_state,
    )
    st.session_state.hide_ok_items = only_pending_or_ng
    st.divider()

    displayed_in_tab = 0
    for no in group_mapping[current_tab]:
        if str(no).strip() not in items_dict:
            continue
        item_def = items_dict[str(no).strip()]
        _, name, method, spec, itype, pts, min_v, max_v, freq, sample_cnt, pt_mode = item_def

        if no not in st.session_state.inspection_data:
            st.session_state.inspection_data[no] = {
                "status": "未填寫", "values": [], "remark": "", "change_remark": "", "filled_time": ""
            }

        item_info = st.session_state.inspection_data[no]
        status = item_info["status"]

        if only_pending_or_ng and status == "OK":
            continue

        displayed_in_tab += 1
        if status == "OK": badge = "🟢 OK"
        elif status == "NG": badge = "🔴 NG (異常)"
        elif status == "未填完": badge = "⚠️ 尚未填完"
        else: badge = "⚪ 未填"

        freq_label = {"every_session": "🔥 每場必驗", "once_day": "⭐ 一天一次", "periodic": "🔬 週期補登"}.get(freq, "")

        st.markdown(f"<div id='item_{no}'></div>", unsafe_allow_html=True)

        c1, c2, c3 = st.columns([3, 1.8, 1.2])
        with c1:
            st.markdown(f"**{no}. {name}**")
            st.caption(f"{method} | {spec} | [{freq_label}]")
        with c2:
            st.markdown(f"**{badge}**")
        with c3:
            if st.button("填寫", key=f"b_{no}", use_container_width=True):
                st.session_state.current_item = {
                    "no": no, "name": name, "spec": spec, "itype": itype, "pts": pts,
                    "min": min_v, "max": max_v, "freq": freq, "sample_count": sample_cnt, "point_mode": pt_mode
                }
                st.session_state.page = "detail"
                st.rerun()
        st.divider()

    if displayed_in_tab == 0 and only_pending_or_ng:
        st.success("✅ 此分類底下的項目皆已填寫完成且判定為 OK！")

    if st.session_state.last_edited_item is not None:
        target_id = f"item_{st.session_state.last_edited_item}"
        scroll_js = f"""
            <script>
                const element = window.parent.document.getElementById('{target_id}');
                if (element) {{
                    element.scrollIntoView({{ behavior: 'smooth', block: 'center' }});
                }}
            </script>
        """
        st.components.v1.html(scroll_js, height=0)
        st.session_state.last_edited_item = None

    # ==========================================
    # 處理意見（定部組合自動帶出 ★當班鐵心模號、列號(1/4H)：，其餘組合當一般備註欄）
    # ==========================================
    note_key = f"{meta.get('line', '')}|{meta.get('model', '')}|{meta.get('inspection_date', '')}|{meta.get('session_time', '')}|{asm_display}"
    is_stator = "定部組合" in str(asm_display)
    default_prefix = "★當班鐵心模號、列號(1/4H)：" if is_stator else ""
    note_label = "📝 處理意見（定部組合：★當班鐵心模號、列號(1/4H)）" if is_stator else "📝 處理意見 / 備註"
    note_placeholder = "例如：★當班鐵心模號、列號(1/4H)：A12-34 / 5" if is_stator else "可輸入當班其他備註事項..."

    saved_note = st.session_state.handling_notes.get(note_key, default_prefix)
    widget_note_key = f"handling_note_input_{note_key}"
    if widget_note_key not in st.session_state:
        st.session_state[widget_note_key] = saved_note

    def _on_handling_note_change():
        st.session_state.handling_notes[note_key] = st.session_state.get(widget_note_key, "")
        save_disk_cache(meta.get("model"))

    current_handling_note = st.text_area(
        note_label,
        key=widget_note_key,
        placeholder=note_placeholder,
        height=100,
        on_change=_on_handling_note_change,
    )
    st.session_state.handling_notes[note_key] = current_handling_note

    def _has_any_ng_in_data(data: dict, item_def) -> bool:
        if data.get("status") == "NG":
            return True
        min_v = item_def[6] if item_def else None
        max_v = item_def[7] if item_def else None
        for val in data.get("values", []):
            v_clean = _clean_text(val)
            if not v_clean:
                continue
            if item_def and item_def[4] == "numeric":
                fv = _safe_float(v_clean)
                if fv is not None:
                    if min_v is not None and fv < min_v:
                        return True
                    if max_v is not None and fv > max_v:
                        return True
            elif v_clean == "NG":
                return True
        return False

    def execute_submission():
        tw_timezone = datetime.timezone(datetime.timedelta(hours=8))
        now_dt = datetime.datetime.now(tw_timezone)
        submission_time = now_dt.strftime("%Y-%m-%d %H:%M:%S")
        submission_time_only = now_dt.strftime("%H:%M:%S")
        
        target_date_str = str(meta["inspection_date"])
        weekday_str = get_weekday_str(target_date_str)
        month_str = get_month_str(target_date_str)
        current_session_time = meta["session_time"]
        current_assembly = meta.get("assembly", DEFAULT_ASSEMBLY_LABEL)

        keys_to_delete = [
            k for k in st.session_state.submitted_records.keys()
            if k[0] == target_date_str and k[1] == current_session_time and k[2] == current_assembly
        ]
        for k in keys_to_delete:
            del st.session_state.submitted_records[k]

        for item_no, data in st.session_state.inspection_data.items():
            item_def = items_dict.get(str(item_no).strip())
            has_content = any(_clean_text(v) != "" for v in data.get("values", [])) or _clean_text(data.get("change_remark", "")) != ""
            if data.get("status") in ["OK", "NG", "未填完"] and has_content:
                item_name = item_def[1] if item_def else ""
                item_pts = item_def[5] if item_def else len(data["values"])
                min_v = item_def[6] if item_def else None
                max_v = item_def[7] if item_def else None
                item_samples = item_def[9] if (item_def and len(item_def) > 9) else 1
                item_mode = item_def[10] if (item_def and len(item_def) > 10) else "編號"
                item_time = _clean_text(data.get("filled_time", ""), submission_time)

                for idx, val in enumerate(data["values"]):
                    v_clean = _clean_text(val)
                    if v_clean == "":
                        continue
                    record_key = (target_date_str, current_session_time, current_assembly, item_no, idx)
                    
                    is_point_ng = False
                    if item_def and item_def[4] == "numeric":
                        fv = _safe_float(v_clean)
                        if fv is not None:
                            if min_v is not None and fv < min_v:
                                is_point_ng = True
                            if max_v is not None and fv > max_v:
                                is_point_ng = True
                    elif v_clean == "NG":
                        is_point_ng = True
                    
                    point_status = "NG" if is_point_ng else "OK"
                    point_remark = _clean_text(data.get("remark", "")) if is_point_ng else ""
                    point_label_str = get_point_label(item_no, idx, total_pts=item_pts, sample_count=item_samples, point_mode=item_mode)

                    st.session_state.submitted_records[record_key] = {
                        "檢驗時間": item_time,
                        "指定檢驗日期": target_date_str,
                        "星期": weekday_str,
                        "送出時間": submission_time_only,
                        "檢驗人員": _clean_text(meta.get("inspector", "")),
                        "班別": meta["shift"],
                        "時段": current_session_time,
                        "產線": meta["line"],
                        "機種": meta["model"],
                        "組合": current_assembly,
                        "項次編號": str(item_no),
                        "項次名稱": item_name,
                        "量測點序": point_label_str,
                        "實測值/結果": v_clean,
                        "判定結果": point_status,
                        "異常備註": point_remark,
                        "變化點備註": _clean_text(data.get("change_remark", "")) if idx == 0 else "",
                        "處理意見": _clean_text(current_handling_note) if idx == 0 else "",
                    }

        today_records = [
            r for r in st.session_state.submitted_records.values()
            if r.get("指定檢驗日期") == target_date_str
            and r.get("班別") == meta["shift"]
            and r.get("時段", current_session_time) == current_session_time
            and r.get("組合", DEFAULT_ASSEMBLY_LABEL) == current_assembly
        ]

        df_res = pd.DataFrame(today_records) if today_records else pd.DataFrame(columns=[
            "檢驗時間", "指定檢驗日期", "星期", "送出時間", "檢驗人員", "班別", "時段",
            "產線", "機種", "組合", "項次編號", "項次名稱", "量測點序", "實測值/結果", "判定結果", "異常備註", "變化點備註", "處理意見"
        ])

        desktop_path = get_spec_and_data_dir(meta["line"], meta["model"], current_assembly)
        month_data_dir = get_month_history_dir(desktop_path, month_str)
        os.makedirs(month_data_dir, exist_ok=True)

        try:
            if not df_res.empty:
                for (item_no, item_name), group_df in df_res.groupby(["項次編號", "項次名稱"]):
                    safe_item_name = str(item_name).replace("/", "_")
                    file_name_xlsx = f"{month_str}_項目{item_no}_{safe_item_name}.xlsx"
                    file_path_xlsx = os.path.join(month_data_dir, file_name_xlsx)

                    if os.path.exists(file_path_xlsx):
                        try:
                            existing_xlsx_df = pd.read_excel(file_path_xlsx, sheet_name="raw data", dtype={"實測值/結果": str})
                        except Exception:
                            existing_xlsx_df = pd.read_excel(file_path_xlsx, sheet_name=0, dtype={"實測值/結果": str})

                        if "時間" in existing_xlsx_df.columns and "送出時間" not in existing_xlsx_df.columns:
                            existing_xlsx_df = existing_xlsx_df.rename(columns={"時間": "送出時間"})

                        existing_xlsx_df["指定檢驗日期"] = existing_xlsx_df["指定檢驗日期"].astype(str)
                        if "時段" not in existing_xlsx_df.columns:
                            existing_xlsx_df["時段"] = current_session_time

                        existing_xlsx_df = existing_xlsx_df[
                            ~((existing_xlsx_df["指定檢驗日期"] == target_date_str) & (existing_xlsx_df["班別"] == meta["shift"]) & (existing_xlsx_df["時段"] == current_session_time))
                        ]
                        combined_xlsx_df = pd.concat([existing_xlsx_df, group_df], ignore_index=True)
                    else:
                        combined_xlsx_df = group_df

                    if not combined_xlsx_df.empty and "指定檢驗日期" in combined_xlsx_df.columns:
                        combined_xlsx_df = combined_xlsx_df.sort_values(
                            by=["指定檢驗日期", "時段", "檢驗時間"], ascending=[True, True, True]
                        ).reset_index(drop=True)

                    wb = openpyxl.Workbook()
                    ws = wb.active
                    ws.title = "raw data"

                    headers = list(combined_xlsx_df.columns)
                    ws.append(headers)

                    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
                    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
                    spec_header_fill = PatternFill(start_color="C00000", end_color="C00000", fill_type="solid")
                    spec_header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
                    normal_font = Font(name="Calibri", size=11)
                    ng_font = Font(name="Calibri", size=11, bold=True, color="FF0000")
                    thin_border = Border(
                        left=Side(style='thin', color='D3D3D3'), right=Side(style='thin', color='D3D3D3'),
                        top=Side(style='thin', color='D3D3D3'), bottom=Side(style='thin', color='D3D3D3')
                    )

                    for col_num in range(1, len(headers) + 1):
                        cell = ws.cell(row=1, column=col_num)
                        cell.fill = header_fill
                        cell.font = header_font
                        cell.alignment = Alignment(horizontal="center", vertical="center")
                        cell.border = thin_border

                    status_col_idx = headers.index("判定結果") + 1 if "判定結果" in headers else 15
                    val_col_idx = headers.index("實測值/結果") + 1 if "實測值/結果" in headers else 14

                    for r_idx, row in enumerate(dataframe_to_rows(combined_xlsx_df, index=False, header=False), start=2):
                        ws.append(row)
                        row_status = str(row[status_col_idx - 1])

                        for c_idx in range(1, len(row) + 1):
                            cell = ws.cell(row=r_idx, column=c_idx)
                            cell.border = thin_border
                            cell.alignment = Alignment(vertical="center")

                            if c_idx == val_col_idx:
                                val_str = str(cell.value)
                                try:
                                    if "." in val_str:
                                        cell.value = float(val_str)
                                        cell.number_format = f"0.{'0' * len(val_str.split('.')[1])}"
                                    else:
                                        cell.value = int(val_str)
                                        cell.number_format = "0"
                                except ValueError:
                                    pass

                            if c_idx == status_col_idx and row_status == "NG":
                                cell.font = ng_font
                            else:
                                cell.font = normal_font

                    for col in ws.columns:
                        max_len_width = max(len(str(cell.value or '')) for cell in col)
                        col_letter = openpyxl.utils.get_column_letter(col[0].column)
                        ws.column_dimensions[col_letter].width = max(max_len_width + 4, 12)

                    item_def_info = items_dict.get(str(item_no).strip())
                    if not combined_xlsx_df.empty and item_def_info and item_def_info[4] == "numeric":
                        ws_chart = wb.create_sheet(title="推移圖")
                        
                        available_points = combined_xlsx_df["量測點序"].unique().tolist()
                        sorted_points = sort_point_labels(available_points)

                        chart_dict = {}
                        x_labels = []
                        
                        for label in sorted_points:
                            sub_df = combined_xlsx_df[combined_xlsx_df["量測點序"] == label]
                            chart_dict[label] = sub_df["實測值/結果"].tolist()
                            
                        for _, r in combined_xlsx_df[combined_xlsx_df["量測點序"] == sorted_points[0]].iterrows():
                            dt_str = str(r['指定檢驗日期']).split()[0]
                            sess_str = str(r.get('時段', ''))
                            suffix = "(上)" if "上午" in sess_str else "(下)"
                            x_labels.append(f"{dt_str}{suffix}")
                            
                        chart_dict["X_Labels"] = x_labels
                        
                        max_len_data = max([len(v) for v in chart_dict.values()]) if chart_dict else 0
                        for k in chart_dict.keys():
                            while len(chart_dict[k]) < max_len_data:
                                chart_dict[k].append(None)
                                
                        min_spec = item_def_info[6]
                        max_spec = item_def_info[7]
                        
                        extra_cols = []
                        if max_spec is not None and max_spec < 999.0:
                            extra_cols.append("規格上限(USL)")
                        if min_spec is not None and min_spec != 999.0:
                            extra_cols.append("規格下限(LSL)")

                        full_chart_headers = ["檢驗時間序"] + sorted_points + extra_cols

                        for idx, h_text in enumerate(full_chart_headers):
                            cell = ws_chart.cell(row=1, column=1 + idx, value=h_text)
                            if "規格" in h_text:
                                cell.fill = spec_header_fill
                                cell.font = spec_header_font
                            else:
                                cell.fill = header_fill
                                cell.font = header_font
                            cell.alignment = Alignment(horizontal="center", vertical="center")
                            cell.border = thin_border
                            ws_chart.column_dimensions[openpyxl.utils.get_column_letter(1 + idx)].width = 16

                        for r_idx in range(max_len_data):
                            row_num = 2 + r_idx
                            c_x = ws_chart.cell(row=row_num, column=1, value=chart_dict["X_Labels"][r_idx])
                            c_x.border = thin_border
                            c_x.alignment = Alignment(vertical="center", horizontal="center")
                            
                            for c_idx, label in enumerate(sorted_points):
                                col_pos = 1 + 1 + c_idx
                                val_raw = chart_dict[label][r_idx]
                                f_num = _safe_float(val_raw)
                                c_y = ws_chart.cell(row=row_num, column=col_pos, value=f_num)
                                c_y.border = thin_border
                                if f_num is not None:
                                    c_y.number_format = "0.00"

                        for r_idx in range(max_len_data):
                            row_num = 2 + r_idx
                            curr_col_offset = 1 + 1 + len(sorted_points)
                            if max_spec is not None and max_spec < 999.0:
                                c_usl = ws_chart.cell(row=row_num, column=curr_col_offset, value=max_spec)
                                c_usl.border = thin_border
                                c_usl.number_format = "0.00"
                                curr_col_offset += 1
                            if min_spec is not None and min_spec != 999.0:
                                c_lsl = ws_chart.cell(row=row_num, column=curr_col_offset, value=min_spec)
                                c_lsl.border = thin_border
                                c_lsl.number_format = "0.00"

                        if max_len_data >= 1:
                            chart = LineChart()
                            chart.title = f"【項目 {item_no}】 {item_name} 推移趨勢圖"
                            chart.style = 13
                            chart.y_axis.title = "實測數值"
                            chart.x_axis.title = "檢驗日期與時間序"
                            chart.width = 25
                            chart.height = 12

                            chart.x_axis.delete = False
                            chart.x_axis.graphicalProperties = GraphicalProperties()
                            chart.x_axis.graphicalProperties.line = LineProperties()
                            chart.x_axis.graphicalProperties.line.solidFill = "000000"
                            chart.x_axis.majorTickMark = "out"

                            chart.y_axis.delete = False
                            chart.y_axis.graphicalProperties = GraphicalProperties()
                            chart.y_axis.graphicalProperties.line = LineProperties()
                            chart.y_axis.graphicalProperties.line.solidFill = "000000"
                            chart.y_axis.majorTickMark = "out"
                            chart.y_axis.majorGridlines = ChartLines()

                            total_series_cols = len(sorted_points) + len(extra_cols)
                            data_ref = Reference(ws_chart, min_col=2, min_row=1, max_col=1 + total_series_cols, max_row=1 + max_len_data)
                            cats_ref = Reference(ws_chart, min_col=1, min_row=2, max_row=1 + max_len_data)
                            
                            chart.add_data(data_ref, titles_from_data=True)
                            chart.set_categories(cats_ref)
                            
                            distinct_data_colors = get_distinct_point_colors(len(sorted_points))
                            
                            for i, s in enumerate(chart.series):
                                s.smooth = False
                                if i < len(sorted_points):
                                    s.marker = Marker(symbol="circle", size=5)
                                    s.graphicalProperties.line.solidFill = distinct_data_colors[i]
                                    s.graphicalProperties.line.width = 25000
                                else:
                                    s.graphicalProperties.line.solidFill = "FF0000"
                                    s.graphicalProperties.line.width = 20000
                                    s.graphicalProperties.line.dashStyle = "dash"
                            
                            ws_chart.add_chart(chart, f"{openpyxl.utils.get_column_letter(total_series_cols + 3)}2")

                    wb.save(file_path_xlsx)

            st.session_state.last_saved_path = month_data_dir
            st.session_state.last_excel_path = month_data_dir
            st.session_state.show_ng_warning = False

            for item_no in list(st.session_state.inspection_data.keys()):
                st.session_state.inspection_data[item_no] = {
                    "status": "未填寫",
                    "values": [],
                    "remark": "",
                    "change_remark": "",
                    "filled_time": "",
                    "ng_points": [],
                }
            st.session_state.session_cache = {
                k: v for k, v in st.session_state.session_cache.items()
                if not (
                    len(k) == 5
                    and k[0] == meta["line"]
                    and k[1] == meta["model"]
                    and k[2] == target_date_str
                    and k[3] == current_session_time
                    and k[4][0] == current_assembly
                )
            }
            st.session_state.handling_notes.pop(note_key, None)

            st.session_state.page = "export"
            save_disk_cache(meta["model"])
            st.rerun()
        except PermissionError:
            st.error("❌ 存檔失敗！請先關閉正在開啟的 Excel 檔案再試一次。")

    if st.button("🚀 確認送出並累積記錄", type="primary", use_container_width=True):
        has_ng_items = any(
            _has_any_ng_in_data(v, items_dict.get(str(k).strip()))
            for k, v in st.session_state.inspection_data.items()
        )
        if has_ng_items:
            st.session_state.show_ng_warning = True
        else:
            execute_submission()

    if st.session_state.show_ng_warning:
        st.warning("⚠️ 注意：檢驗資料中包含【NG】異常項目！")
        col_yes, col_no = st.columns(2)
        with col_yes:
            if st.button("🚨 確定送出", type="primary", use_container_width=True):
                execute_submission()
        with col_no:
            if st.button("↩️ 返回檢驗檢查", use_container_width=True):
                st.session_state.show_ng_warning = False
                st.rerun()

    if st.button("🔄 重新設定基本資料", use_container_width=True):
        st.session_state.page = "login"
        st.rerun()

# ==========================================
# 5. 單一項目詳細填寫頁面
# ==========================================
elif st.session_state.page == "detail":
    cur = st.session_state.current_item
    meta = st.session_state.meta
    st.subheader(f"📝 填寫：項次 {cur['no']} - {cur['name']}")
    st.markdown(f"**規範要求：** `{cur['spec']}`")

    line_str = str(meta.get("line", "")).strip()
    model_str = str(meta.get("model", "")).strip()
    asm_str = str(meta.get("assembly", "")).strip()
    image_path = resolve_item_image_path(line_str, model_str, cur["no"], asm_str)

    if image_path and os.path.exists(image_path):
        st.image(image_path, caption=f"【{model_str}｜項次 {cur['no']} 量測位置示意圖】", width="stretch")
    else:
        if asm_str and asm_str != DEFAULT_ASSEMBLY_LABEL:
            expected_path = os.path.join(IMAGES_BASE_DIR, line_str, model_str, asm_str, f"item_{cur['no']}.png")
        else:
            expected_path = os.path.join(IMAGES_BASE_DIR, line_str, model_str, f"item_{cur['no']}.png")
        st.info(f"💡 尚未找到此項目示意圖，請將照片放於：`{expected_path}`")

    st.divider()

    if cur["no"] not in st.session_state.inspection_data:
        st.session_state.inspection_data[cur["no"]] = {
            "status": "未填寫", "values": [], "remark": "", "change_remark": "", "filled_time": ""
        }

    saved = st.session_state.inspection_data[cur["no"]]
    entered_vals = []
    is_ng = False
    ng_points = []
    filled_count = 0
    has_invalid_number = False

    has_lsl_bound = cur["min"] is not None and not math.isnan(cur["min"]) and cur["min"] != 999.0
    has_usl_bound = cur["max"] is not None and not math.isnan(cur["max"]) and cur["max"] < 999.0
    spec_span = (cur["max"] - cur["min"]) if (has_lsl_bound and has_usl_bound and cur["max"] > cur["min"]) else None

    if cur["itype"] == "numeric":
        cols_per_row = min(3, cur["pts"])
        for i in range(0, cur["pts"], cols_per_row):
            cols = st.columns(cols_per_row)
            for j in range(cols_per_row):
                p = i + j
                if p < cur["pts"]:
                    with cols[j]:
                        point_display_label = get_point_label(
                            cur["no"], p,
                            total_pts=cur["pts"],
                            sample_count=cur.get("sample_count", 1),
                            point_mode=cur.get("point_mode", "編號")
                        )
                        
                        cache_key = f"input_val_{asm_str}_{cur['no']}_{p}"
                        if cache_key not in st.session_state:
                            d_val_raw = saved["values"][p] if ("values" in saved and p < len(saved["values"])) else ""
                            st.session_state[cache_key] = str(d_val_raw) if d_val_raw != "" else ""

                        v_input = st.text_input(point_display_label, key=cache_key)
                        
                        cleaned_v = v_input.strip()
                        if cleaned_v != "":
                            entered_vals.append(cleaned_v)
                            filled_count += 1
                            try:
                                f_val = float(cleaned_v)
                                if math.isnan(f_val) or math.isinf(f_val):
                                    raise ValueError("invalid float")
                                out_of_spec = False
                                if has_lsl_bound and f_val < cur["min"]:
                                    out_of_spec = True
                                if has_usl_bound and f_val > cur["max"]:
                                    out_of_spec = True
                                if out_of_spec:
                                    is_ng = True
                                    ng_points.append(p + 1)
                                    st.error(f"🔴 數值 ({f_val}) 超出規格範圍 ({cur['min']} ~ {cur['max']})！")
                                elif spec_span is not None:
                                    margin = spec_span * 0.10
                                    if (f_val - cur["min"]) <= margin or (cur["max"] - f_val) <= margin:
                                        st.warning(f"⚠️ 數值 ({f_val}) 接近規格邊界，請留意製程偏移。")
                            except ValueError:
                                has_invalid_number = True
                                st.error("❌ 請輸入有效的數值")
                        else:
                            entered_vals.append("")

    elif cur["itype"] == "text_input":
        cache_key = f"input_txt_{asm_str}_{cur['no']}"
        if cache_key not in st.session_state:
            d_val = str(saved["values"][0]) if saved["values"] else ""
            st.session_state[cache_key] = d_val
            
        v = st.text_input("輸入檢查結果或代碼", key=cache_key)
        entered_vals.append(v.strip())
        if v.strip() != "": filled_count += 1
    
    else:
        cache_key = f"input_sb_{asm_str}_{cur['no']}"
        if cache_key not in st.session_state:
            d_choice = saved["values"][0] if saved["values"] else "OK"
            st.session_state[cache_key] = d_choice

        v = st.selectbox("檢查結果", ["OK", "NG"], key=cache_key)
        entered_vals.append(v)
        filled_count += 1
        if v == "NG":
            is_ng = True
            ng_points.append(1)

    rm_cache_key = f"input_rm_{asm_str}_{cur['no']}"
    if rm_cache_key not in st.session_state:
        st.session_state[rm_cache_key] = saved.get("remark", "")
    remark = st.text_area("異常備註", key=rm_cache_key)

    cr_cache_key = f"input_cr_{asm_str}_{cur['no']}"
    if cr_cache_key not in st.session_state:
        st.session_state[cr_cache_key] = saved.get("change_remark", "")
    change_remark = st.text_area("變化點備註", key=cr_cache_key)

    st.divider()
    can_save = (filled_count > 0) and (not has_invalid_number)

    c_save, c_clear, c_back = st.columns(3)
    with c_save:
        save_clicked = st.button("💾 儲存並返回", type="primary", disabled=not can_save, use_container_width=True)
    with c_clear:
        st.button(
            "🗑️ 清除此項紀錄",
            use_container_width=True,
            on_click=_clear_detail_item_callback,
            kwargs={
                "item_no": str(cur["no"]),
                "total_pts": int(cur.get("pts", 1) or 1),
                "asm_str": asm_str,
                "line_str": line_str,
                "model_str": model_str,
                "insp_date_str": str(meta.get("inspection_date", "")),
                "sess_time": str(meta.get("session_time", "")),
            },
        )
    with c_back:
        back_clicked = st.button("↩️ 取消返回", use_container_width=True)

    if save_clicked and can_save:
        tw_timezone = datetime.timezone(datetime.timedelta(hours=8))
        now_str = datetime.datetime.now(tw_timezone).strftime("%Y-%m-%d %H:%M:%S")

        new_status = "未填完" if filled_count < cur["pts"] else ("NG" if is_ng else "OK")
        item_data = {
            "status": new_status, "values": entered_vals, "remark": remark.strip() if (is_ng or new_status == "NG") else "",
            "change_remark": change_remark.strip(), "filled_time": now_str, "ng_points": ng_points,
        }
        st.session_state.inspection_data[cur["no"]] = item_data
        st.session_state.session_cache[(line_str, model_str, str(meta["inspection_date"]), meta["session_time"], (asm_str or DEFAULT_ASSEMBLY_LABEL, cur["no"]))] = item_data
        
        save_disk_cache(model_str)

        st.session_state.last_edited_item = cur["no"]
        st.session_state.page = "dashboard"
        st.rerun()

    if back_clicked:
        st.session_state.last_edited_item = cur["no"]
        st.session_state.page = "dashboard"
        st.rerun()

# ==========================================
# 6. 數據匯出完成頁面
# ==========================================
elif st.session_state.page == "export":
    st.title("📊 檢驗資料與 Raw Data 匯出")
    saved_path = st.session_state.get("last_saved_path", "")
    st.success("🎉 總表已成功更新！")
    st.info(f"📂 **儲存路徑：** `{saved_path}`")

    meta = st.session_state.meta
    target_date_str = meta.get("inspection_date", str(datetime.date.today()))
    current_assembly = meta.get("assembly", DEFAULT_ASSEMBLY_LABEL)
    today_records = [
        r for r in st.session_state.submitted_records.values()
        if r.get("指定檢驗日期") == target_date_str and r.get("組合", DEFAULT_ASSEMBLY_LABEL) == current_assembly
    ]
    if today_records:
        st.dataframe(pd.DataFrame(today_records).reset_index(drop=True), use_container_width=True)

    col_next, col_query, col_ng = st.columns(3)
    with col_next:
        if st.button("🔄 登入下一個班別/時段", type="primary", use_container_width=True):
            st.session_state.inspection_data = {}
            save_disk_cache(meta.get("model"))
            st.session_state.page = "login"
            st.rerun()
    with col_query:
        if st.button("📈 查詢歷史區間趨勢", use_container_width=True):
            st.session_state.page = "query_history"
            st.rerun()
    with col_ng:
        if st.button("🚨 查看 NG 與變化點", use_container_width=True):
            st.session_state.page = "ng_summary"
            st.rerun()

# ==========================================
# 7. 歷史數據與區間趨勢查詢頁面
# ==========================================
elif st.session_state.page == "query_history":
    st.title("📈 歷史數據與區間趨勢查詢")
    desktop_base = DESKTOP_BASE_DIR
    lines = sorted([
        d for d in os.listdir(desktop_base)
        if os.path.isdir(os.path.join(desktop_base, d)) and d != "快取檔" and not d.startswith(".")
    ]) if os.path.exists(desktop_base) else []
    
    if not lines:
        st.warning("⚠️ 目前尚無任何產線資料夾。")
        if st.button("↩️ 返回登入頁面"): st.session_state.page = "login"; st.rerun()
    else:
        q_line = st.selectbox("選擇產線", lines, key="q_line")
        models = get_line_models(q_line)
        if not models:
            st.warning(f"⚠️ 產線【{q_line}】尚未在 `規格表.xlsx` 建立機種分頁，也沒有歷史資料。")
        else:
            q_model = st.selectbox("選擇機種", models, key="q_model")
            q_assemblies = get_model_assemblies(q_line, q_model)
            q_assembly = st.selectbox("選擇組合", q_assemblies, key="q_assembly")
            data_dir = get_spec_and_data_dir(q_line, q_model, q_assembly)

            month_folders = []
            if os.path.isdir(data_dir):
                month_folders = sorted([
                    d for d in os.listdir(data_dir)
                    if os.path.isdir(os.path.join(data_dir, d)) and re.fullmatch(r"\d{4}-\d{2}", d)
                ], reverse=True)

            month_options = ["全部月份"] + month_folders
            selected_month = st.selectbox("選擇月份資料夾", month_options, key="q_month")

            candidate_entries = []
            if selected_month == "全部月份":
                for m_folder in sorted(month_folders):
                    m_dir = os.path.join(data_dir, m_folder)
                    for fname in os.listdir(m_dir):
                        if fname.endswith(".xlsx") and fname != "規格表.xlsx" and not fname.startswith("~$"):
                            candidate_entries.append((f"[{m_folder}] {fname}", os.path.join(m_dir, fname), m_folder))
                if os.path.isdir(data_dir):
                    for fname in os.listdir(data_dir):
                        fpath = os.path.join(data_dir, fname)
                        if os.path.isfile(fpath) and fname.endswith(".xlsx") and fname != "規格表.xlsx" and not fname.startswith("~$"):
                            candidate_entries.append((f"[未歸檔] {fname}", fpath, "同層"))
            else:
                m_dir = os.path.join(data_dir, selected_month)
                if os.path.isdir(m_dir):
                    for fname in os.listdir(m_dir):
                        if fname.endswith(".xlsx") and fname != "規格表.xlsx" and not fname.startswith("~$"):
                            candidate_entries.append((fname, os.path.join(m_dir, fname), selected_month))

            if not candidate_entries:
                st.info("ℹ️ 此產線 / 機種 / 組合目前尚未有已送出的歷史檢驗 Excel 紀錄。")
            else:
                item_groups = {}
                for disp_label, fpath, m_lbl in candidate_entries:
                    fname_only = os.path.basename(fpath)
                    m_match = re.search(r"項目([A-Za-z0-9-]+)", fname_only)
                    ino_key = m_match.group(1).strip() if m_match else fname_only
                    n_match = re.search(r"項目[A-Za-z0-9-]+_(.+?)\.xlsx$", fname_only)
                    iname_str = n_match.group(1).strip() if n_match else fname_only
                    group_key = f"項目{ino_key}_{iname_str}" if m_match else fname_only
                    item_groups.setdefault(group_key, []).append((disp_label, fpath, m_lbl, ino_key))

                def item_sort_key(g_key):
                    m = re.search(r"項目(\d+)", g_key)
                    main_no = int(m.group(1)) if m else 999
                    sub_m = re.search(r"項目\d+-(\d+)", g_key)
                    sub_no = int(sub_m.group(1)) if sub_m else 0
                    return (main_no, sub_no, g_key)

                sorted_group_keys = sorted(item_groups.keys(), key=item_sort_key)
                q_item_group = st.selectbox("選擇檢驗項目", sorted_group_keys, key="q_file")
                matched_files = item_groups[q_item_group]
                raw_ino = matched_files[0][3].strip() if matched_files else ""
                target_item_no = raw_ino if re.fullmatch(r"[A-Za-z0-9-]+", raw_ino) else None

                df_list = []
                for _, fpath, _, _ in matched_files:
                    try:
                        df_one = pd.read_excel(fpath, sheet_name="raw data", dtype={"實測值/結果": str})
                        if not df_one.empty:
                            if "項次編號" in df_one.columns and target_item_no:
                                sub_match = df_one[df_one["項次編號"].astype(str).str.strip() == target_item_no]
                                df_one = sub_match if not sub_match.empty else df_one
                            if not df_one.empty:
                                df_list.append(df_one)
                    except Exception as read_err:
                        st.error(f"❌ 讀取檔案失敗（{os.path.basename(fpath)}）：{read_err}\n\n（提示：若該 Excel 檔案正在背景開啟，請先將其關閉）")

                df_history = pd.concat(df_list, ignore_index=True) if df_list else pd.DataFrame()
                if not df_history.empty and "指定檢驗日期" in df_history.columns:
                    sort_cols = [c for c in ["指定檢驗日期", "時段", "檢驗時間"] if c in df_history.columns]
                    if sort_cols:
                        df_history = df_history.sort_values(by=sort_cols, ascending=True).reset_index(drop=True)
                
                if not df_history.empty and "指定檢驗日期" in df_history.columns:
                    min_d = pd.to_datetime(df_history["指定檢驗日期"].min()).date()
                    max_d = pd.to_datetime(df_history["指定檢驗日期"].max()).date()
                    
                    col_d1, col_d2 = st.columns(2)
                    start_date = col_d1.date_input("起始日期", value=min_d)
                    end_date = col_d2.date_input("結束日期", value=max_d)

                    if start_date > end_date:
                        st.warning("⚠️ 「起始日期」晚於「結束日期」，請重新選擇正確的日期區間。")

                    all_available_points = df_history["量測點序"].dropna().unique().tolist()
                    sorted_available_points = sort_point_labels(all_available_points)

                    selected_points = st.multiselect("🎯 選擇要顯示的量測點序", options=sorted_available_points, default=sorted_available_points)

                    df_history["dt_parsed"] = pd.to_datetime(df_history["指定檢驗日期"]).dt.date
                    filtered_df = df_history[(df_history["dt_parsed"] >= start_date) & (df_history["dt_parsed"] <= end_date)]
                    
                    if selected_points:
                        filtered_df = filtered_df[filtered_df["量測點序"].isin(selected_points)]

                    st.dataframe(filtered_df.drop(columns=["dt_parsed"]).reset_index(drop=True), use_container_width=True)

                    if pd.to_numeric(filtered_df["實測值/結果"], errors="coerce").notna().sum() > 0:
                        chart_data = filtered_df[["指定檢驗日期", "時段", "檢驗時間", "量測點序", "實測值/結果"]].copy()
                        chart_data["實測值/結果"] = pd.to_numeric(chart_data["實測值/結果"], errors="coerce")
                        chart_data["時間序"] = chart_data["指定檢驗日期"].astype(str) + " " + chart_data["時段"].apply(lambda x: "(上)" if "上午" in str(x) else "(下)")
                        
                        lookup_no = target_item_no
                        if "項次編號" in filtered_df.columns and not filtered_df["項次編號"].dropna().empty:
                            first_no = str(filtered_df["項次編號"].dropna().iloc[0]).strip()
                            if first_no:
                                lookup_no = first_no

                        lsl, usl = load_spec_limits(q_line, q_model, lookup_no, q_assembly) if lookup_no else (None, None)

                        cap_title_col, cap_note_col = st.columns([4, 1.3])
                        with cap_title_col:
                            st.markdown(f"#### 📐 {q_item_group} 短期 / 長期製程能力指標")
                        with cap_note_col:
                            with st.popover("📐 公式備註", use_container_width=True):
                                st.markdown(
                                    """
                                    #### 1. 短期製程能力（Cp / Cpk）
                                    評估**單次巡檢子組內部**的短期穩定度（依「指定檢驗日期 + 時段 + 班別」分為一組），分母使用組內標準差 $\\sigma_{\\text{within}}$：
                                    * **情況 A｜每次巡檢有 $\\ge 2$ 筆數值（多點位或抽多顆全選時）：**
                                      系統會優先計算各巡檢子組內部的變異，經自由度加權合併後除以子組修正係數 $c_4$ 估算 $\\sigma_{\\text{within}}$（**子組合併標準差**）。
                                    * **情況 B｜每次巡檢僅有 $1$ 筆數值（單點項目，或上方只勾選單一點位查看時）：**
                                      因單一子組內無法直接計算標準差，改用相鄰兩次巡檢數值差的絕對值（移動全距 $\\text{MR}_i = |\\bar{x}_i - \\bar{x}_{i-1}|$）取平均後除以常數 $1.128$（$n=2$ 管制圖常數 $d_2 = 1.128$）估算 $\\sigma_{\\text{within}}$（**相鄰子組移動全距**）。
                                    * **計算公式：**
                                      $$\\text{Cp} = \\frac{\\text{USL} - \\text{LSL}}{6\\sigma_{\\text{within}}}$$
                                      $$\\text{Cpk} = \\min\\left(\\frac{\\text{USL} - \\mu}{3\\sigma_{\\text{within}}},\\; \\frac{\\mu - \\text{LSL}}{3\\sigma_{\\text{within}}}\\right)$$

                                    ---

                                    #### 2. 長期製程績效（Pp / Ppk）
                                    評估**整個篩選日期區間內**包含跨天、跨班與批次偏移後的整體表現，分母使用全部有效數值的整體樣本標準差 $s_{\\text{overall}}$（分母 $n - 1$）：
                                    * **計算公式：**
                                      $$\\text{Pp} = \\frac{\\text{USL} - \\text{LSL}}{6s_{\\text{overall}}}$$
                                      $$\\text{Ppk} = \\min\\left(\\frac{\\text{USL} - \\mu}{3s_{\\text{overall}}},\\; \\frac{\\mu - \\text{LSL}}{3s_{\\text{overall}}}\\right)$$

                                    ---

                                    #### 3. 補充說明
                                    * **符號定義：** $\\text{USL}$ 為規格上限、$\\text{LSL}$ 為規格下限、$\\mu$ 為篩選區間內有效樣本平均值。
                                    * **單邊規格：** 若該項目僅設定單側上限（USL）或單側下限（LSL），僅計算對應側的 `Cpk` 與 `Ppk`，`Cp` 與 `Pp` 顯示為 `—`。
                                    * **判讀參考：** 一般製程能力常以 $\\ge 1.33$ 為良好、$1.00 \\sim 1.33$ 需持續監控、$< 1.00$ 表示製程變異或中心偏移已超出規格容許範圍。
                                    """
                                )

                        cap_res = compute_short_long_capability(filtered_df, lsl=lsl, usl=usl)

                        def fmt_idx(v):
                            return f"{v:.2f}" if v is not None else "—"

                        r1, r2, r3 = st.columns(3)
                        r1.metric("有效樣本數", f"{cap_res['n']}")
                        r2.metric("平均值", f"{cap_res['mean']:.3f}" if cap_res["mean"] is not None else "—")
                        r3.metric("巡檢子組數", f"{cap_res['subgroup_count']}")

                        c_short1, c_short2, c_long1, c_long2 = st.columns(4)
                        c_short1.metric("短期 Cp", fmt_idx(cap_res["cp"]))
                        c_short2.metric("短期 Cpk", fmt_idx(cap_res["cpk"]))
                        c_long1.metric("長期 Pp", fmt_idx(cap_res["pp"]))
                        c_long2.metric("長期 Ppk", fmt_idx(cap_res["ppk"]))

                        if cap_res["note"]:
                            st.caption(f"ℹ️ {cap_res['note']}（項次編號：`{lookup_no or '無'}`）")
                        
                        st.markdown("#### 📊 製程實測值與規格上下限趨勢圖")

                        show_history_labels = st.checkbox("在歷史趨勢圖上顯示數值標籤", value=False, key="show_history_labels_cb")
                        
                        has_usl = usl is not None and not math.isnan(usl) and usl < 999.0
                        has_lsl = lsl is not None and not math.isnan(lsl) and lsl != 999.0

                        spec_info_html = "<div style='padding: 8px 12px; background-color: #f8f9fa; border-left: 4px solid #1f77b4; margin-bottom: 10px; font-size: 14px; border-radius: 4px;'>"
                        if has_usl:
                            spec_info_html += f"🔴 <b style='color: red;'>規格上限 (USL):</b> {usl}&nbsp;&nbsp;&nbsp;&nbsp;"
                        if has_lsl:
                            spec_info_html += f"🔴 <b style='color: red;'>規格下限 (LSL):</b> {lsl}"
                        if not has_usl and not has_lsl:
                            spec_info_html += f"ℹ️ 此項目未設定數值型規格上下限（項次編號：`{lookup_no or '無'}`）"
                        spec_info_html += "</div>"
                        st.markdown(spec_info_html, unsafe_allow_html=True)

                        melted_df = chart_data.dropna(subset=["實測值/結果"]).copy()
                        
                        if not melted_df.empty:
                            extended_categories = melted_df["時間序"].unique().tolist()
                            active_points = sort_point_labels(
                                selected_points if selected_points else melted_df["量測點序"].dropna().unique().tolist()
                            )
                            point_hex_colors = [f"#{c}" for c in get_distinct_point_colors(len(active_points))]
                            y_scale = alt.Scale(zero=False)
                            
                            base_chart = alt.Chart(melted_df).encode(
                                x=alt.X('時間序:N', title='檢驗時間序', sort=extended_categories),
                                y=alt.Y('實測值/結果:Q', title='實測數值', scale=y_scale),
                                color=alt.Color(
                                    '量測點序:N',
                                    title='量測點序',
                                    scale=alt.Scale(domain=active_points, range=point_hex_colors)
                                )
                            )
                            
                            lines = base_chart.mark_line(point=True)
                            chart_layers = [lines]
                            
                            if show_history_labels:
                                text_labels = base_chart.mark_text(
                                    align='left',
                                    baseline='middle',
                                    dx=7,
                                    dy=-7,
                                    fontSize=11
                                ).encode(text='實測值/結果:Q')
                                chart_layers.append(text_labels)

                            if has_usl:
                                usl_df = pd.DataFrame({
                                    '時間序': extended_categories,
                                    'limit_val': [float(usl)] * len(extended_categories),
                                    'limit_label': [f"USL ({usl})"] * len(extended_categories)
                                })
                                usl_line = alt.Chart(usl_df).mark_line(
                                    color='#d90429', strokeDash=[6, 4], strokeWidth=2
                                ).encode(
                                    x=alt.X('時間序:N', sort=extended_categories),
                                    y=alt.Y('limit_val:Q', scale=y_scale)
                                )
                                usl_text = alt.Chart(usl_df.iloc[[0]]).mark_text(
                                    align='left', baseline='bottom', dx=4, dy=-4, color='#d90429', fontWeight='bold', fontSize=11
                                ).encode(
                                    x=alt.X('時間序:N', sort=extended_categories),
                                    y=alt.Y('limit_val:Q', scale=y_scale),
                                    text='limit_label:N'
                                )
                                chart_layers.extend([usl_line, usl_text])
                                
                            if has_lsl:
                                lsl_df = pd.DataFrame({
                                    '時間序': extended_categories,
                                    'limit_val': [float(lsl)] * len(extended_categories),
                                    'limit_label': [f"LSL ({lsl})"] * len(extended_categories)
                                })
                                lsl_line = alt.Chart(lsl_df).mark_line(
                                    color='#d90429', strokeDash=[6, 4], strokeWidth=2
                                ).encode(
                                    x=alt.X('時間序:N', sort=extended_categories),
                                    y=alt.Y('limit_val:Q', scale=y_scale)
                                )
                                lsl_text = alt.Chart(lsl_df.iloc[[0]]).mark_text(
                                    align='left', baseline='top', dx=4, dy=6, color='#d90429', fontWeight='bold', fontSize=11
                                ).encode(
                                    x=alt.X('時間序:N', sort=extended_categories),
                                    y=alt.Y('limit_val:Q', scale=y_scale),
                                    text='limit_label:N'
                                )
                                chart_layers.extend([lsl_line, lsl_text])
                                
                            dynamic_width = max(650, len(extended_categories) * 55)
                            
                            final_chart = alt.layer(*chart_layers).properties(
                                width=dynamic_width,
                                height=400
                            ).interactive()
                            
                            st.altair_chart(final_chart, use_container_width=True)

        st.markdown("---")
        if st.button("↩️ 返回登入頁面", use_container_width=True):
            st.session_state.page = "login"
            st.rerun()

# ==========================================
# 8. NG 異常與變化點總覽頁面（支援自由選擇起訖日期區間＋Excel 匯出）
# ==========================================
elif st.session_state.page == "ng_summary":
    st.title("🚨 NG 異常與變化點總覽")
    st.caption("自由選擇起始與結束日期，彙整各產線/機種的 NG 與變化點並一鍵匯出 Excel。")

    today_obj = datetime.date.today()
    default_start = today_obj.replace(day=1)

    col_d1, col_d2, col_ref = st.columns([2, 2, 1.2])
    with col_d1:
        ng_start_date = st.date_input("起始日期", value=default_start, key="ng_start_date")
    with col_d2:
        ng_end_date = st.date_input("結束日期", value=today_obj, key="ng_end_date")
    with col_ref:
        st.markdown("<div style='height: 28px;'></div>", unsafe_allow_html=True)
        if st.button("🔄 重新讀取", use_container_width=True):
            st.rerun()

    if ng_start_date > ng_end_date:
        st.warning("⚠️ 「起始日期」晚於「結束日期」，系統已自動以兩者之間較早至較晚的日期範圍彙整，建議重新確認起訖日期。")

    d_start_actual = min(ng_start_date, ng_end_date)
    d_end_actual = max(ng_start_date, ng_end_date)
    range_label = f"{d_start_actual} ~ {d_end_actual}"
    file_range_tag = f"{d_start_actual}_至_{d_end_actual}"

    entries = collect_ng_and_changes_by_date_range(d_start_actual, d_end_actual)

    if not entries:
        st.info("目前尚未找到任何產線/機種資料夾。")
    else:
        active_entries = [e for e in entries if e["ng_rows"] or e["change_rows"]]
        total_ng_cnt = sum(len(e["ng_rows"]) for e in entries)
        total_chg_cnt = sum(len(e["change_rows"]) for e in entries)

        m1, m2, m3 = st.columns(3)
        m1.metric("有異常/變化點機種", f"{len(active_entries)} / {len(entries)}")
        m2.metric("NG 筆數", f"{total_ng_cnt}")
        m3.metric("變化點筆數", f"{total_chg_cnt}")

        c_flt1, c_flt2 = st.columns([2, 1.5])
        with c_flt1:
            keyword = st.text_input("🔍 篩選日期 / 產線 / 機種 / 項次 / 備註", value="", placeholder="輸入關鍵字...", key="ng_filter_kw")
        with c_flt2:
            st.markdown("<div style='height: 28px;'></div>", unsafe_allow_html=True)
            show_all_models = st.checkbox("顯示無異常機種", value=False, key="ng_show_all_models")

        kw_clean = keyword.strip().lower()
        shown_count = 0
        export_rows = []

        for entry in entries:
            ng_list = entry["ng_rows"]
            chg_list = entry["change_rows"]
            has_event = bool(ng_list or chg_list)

            if not show_all_models and not has_event:
                continue

            combined_rows = []
            raw_export_items = []
            for r in ng_list:
                row_disp = {
                    "檢驗日期": r.get("檢驗日期", ""),
                    "類型": "🔴 NG",
                    "時段/班別": r.get("時段/班別", ""),
                    "項次": r.get("項次", ""),
                    "點序": r.get("量測點序", ""),
                    "實測值": r.get("實測值", ""),
                    "備註": r.get("異常備註", ""),
                    "人員": r.get("檢驗人員", ""),
                }
                combined_rows.append(row_disp)
                raw_export_items.append(("NG", row_disp))

            for r in chg_list:
                row_disp = {
                    "檢驗日期": r.get("檢驗日期", ""),
                    "類型": "🟡 變化點",
                    "時段/班別": r.get("時段/班別", ""),
                    "項次": r.get("項次", ""),
                    "點序": "—",
                    "實測值": "—",
                    "備註": r.get("變化點備註", ""),
                    "人員": r.get("檢驗人員", ""),
                }
                combined_rows.append(row_disp)
                raw_export_items.append(("變化點", row_disp))

            if kw_clean:
                title_match = kw_clean in entry["title"].lower()
                if not title_match:
                    filtered_pairs = [
                        (t_plain, row_d) for t_plain, row_d in raw_export_items
                        if any(kw_clean in str(v).lower() for v in row_d.values())
                    ]
                    raw_export_items = filtered_pairs
                    combined_rows = [row_d for _, row_d in filtered_pairs]
                if not title_match and not combined_rows:
                    continue

            asm_export = entry["assembly"] if entry["assembly"] != DEFAULT_ASSEMBLY_LABEL else "單一規格"
            if raw_export_items:
                for t_plain, row_d in raw_export_items:
                    export_rows.append({
                        "檢驗日期": row_d["檢驗日期"],
                        "產線": entry["line"],
                        "機種": entry["model"],
                        "組合": asm_export,
                        "類型": t_plain,
                        "時段/班別": row_d["時段/班別"],
                        "項次": row_d["項次"],
                        "點序": row_d["點序"],
                        "實測值": row_d["實測值"],
                        "備註": row_d["備註"],
                        "人員": row_d["人員"],
                    })
            elif show_all_models:
                export_rows.append({
                    "檢驗日期": range_label,
                    "產線": entry["line"],
                    "機種": entry["model"],
                    "組合": asm_export,
                    "類型": "無異常",
                    "時段/班別": "—",
                    "項次": "—",
                    "點序": "—",
                    "實測值": "—",
                    "備註": f"{range_label} 無 NG 異常與變化點備註",
                    "人員": "—",
                })

            shown_count += 1
            badge_parts = []
            if ng_list:
                badge_parts.append(f"NG {len(ng_list)}")
            if chg_list:
                badge_parts.append(f"變化點 {len(chg_list)}")
            status_tag = f"（{' / '.join(badge_parts)}）" if badge_parts else "（無異常與變化點）"

            with st.expander(f"🏭 {entry['title']} {status_tag}", expanded=bool(ng_list or chg_list)):
                if combined_rows:
                    st.dataframe(pd.DataFrame(combined_rows), use_container_width=True, hide_index=True)
                else:
                    st.caption(f"{range_label} 無 NG 異常與變化點備註。")

        if export_rows:
            xlsx_bytes = build_ng_summary_excel_bytes(export_rows)
            st.download_button(
                label=f"📥 匯出 {range_label} NG 與變化點總覽 (.xlsx)",
                data=xlsx_bytes,
                file_name=f"NG異常與變化點總覽_{file_range_tag}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                type="primary",
            )

        if shown_count == 0:
            if kw_clean:
                st.info(f"找不到符合「{keyword.strip()}」的紀錄。")
            else:
                st.success(f"✅ {range_label} 各產線/機種皆無 NG 異常與變化點備註。")

    st.markdown("---")
    if st.button("↩️ 返回登入頁面", use_container_width=True):
        st.session_state.page = "login"
        st.rerun()