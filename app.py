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
import altair as alt
import streamlit as st
from supabase import create_client, Client

# ==========================================
# 0. 網頁基本設定與 Supabase 連線初始化
# ==========================================
st.set_page_config(
    page_title="IPQC 智慧巡檢手機 App (雲端版)", page_icon="📱", layout="centered"
)

DEFAULT_ASSEMBLY_LABEL = "【預設 / 單一規格】"
ASSEMBLY_DISPLAY_ORDER = ["轉部組合", "定部組合", "馬達組合"]
SUPABASE_IMAGE_BUCKET = "ipqc-images"


@st.cache_resource
def get_supabase_client() -> Client:
    return create_client(
        st.secrets["SUPABASE_URL"],
        st.secrets["SUPABASE_KEY"],
    )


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


def sort_point_labels(points) -> list[str]:
    pts_clean = [str(p).strip() for p in points if p is not None and str(p).strip() != ""]
    unique_pts = list(dict.fromkeys(pts_clean))
    lcr_rank = {"左": 1, "中": 2, "右": 3}

    def _pt_key(label: str):
        m_pair = re.match(r"^(\d+)-(?:點\s*(\d+)|(左|中|右))$", label)
        if m_pair:
            return (0, int(m_pair.group(1)), int(m_pair.group(2)) if m_pair.group(2) else lcr_rank.get(m_pair.group(3), 99), label)
        if label in lcr_rank:
            return (1, 0, lcr_rank[label], label)
        m_single = re.search(r"(\d+)", label)
        if m_single:
            return (2, 0, int(m_single.group(1)), label)
        return (3, 999, 999, label)

    return sorted(unique_pts, key=_pt_key)


# ==========================================
# 0-1. Supabase 讀寫工具函式
# ==========================================
@st.cache_data(ttl=60)
def fetch_all_spec_keys() -> pd.DataFrame:
    """取得 Supabase ipqc_specs 中現有的 產線/機種/組合 清單（快取 60 秒加速選單）"""
    try:
        sb = get_supabase_client()
        res = sb.table("ipqc_specs").select("產線, 機種, 組合").execute()
        if not res.data:
            return pd.DataFrame(columns=["產線", "機種", "組合"])
        return pd.DataFrame(res.data).drop_duplicates()
    except Exception:
        return pd.DataFrame(columns=["產線", "機種", "組合"])


def get_available_lines() -> list[str]:
    df = fetch_all_spec_keys()
    if df.empty:
        return []
    return sorted(df["產線"].dropna().astype(str).str.strip().unique().tolist())


def get_available_models(line: str) -> list[str]:
    df = fetch_all_spec_keys()
    if df.empty:
        return []
    sub = df[df["產線"].astype(str).str.strip() == str(line).strip()]
    return sorted(sub["機種"].dropna().astype(str).str.strip().unique().tolist())


def get_model_assemblies(line: str, model: str) -> list[str]:
    df = fetch_all_spec_keys()
    if df.empty:
        return [DEFAULT_ASSEMBLY_LABEL]
    sub = df[
        (df["產線"].astype(str).str.strip() == str(line).strip())
        & (df["機種"].astype(str).str.strip() == str(model).strip())
    ]
    subs = [str(x).strip() for x in sub["組合"].dropna().unique().tolist() if str(x).strip()]
    if not subs:
        return [DEFAULT_ASSEMBLY_LABEL]
    return [a for a in ASSEMBLY_DISPLAY_ORDER if a in subs] + sorted(
        [a for a in subs if a not in ASSEMBLY_DISPLAY_ORDER]
    )


def resolve_item_image_url(line: str, model: str, item_no, assembly: str = "") -> tuple[str | None, str]:
    """從 Supabase Storage ipqc-images 取得量測示意圖公開網址"""
    line_s = str(line).strip()
    model_s = str(model).strip()
    asm_s = str(assembly).strip()
    item_no_str = str(item_no).strip()

    candidate_folders = []
    if asm_s and asm_s != DEFAULT_ASSEMBLY_LABEL:
        candidate_folders.append(f"{line_s}/{model_s}/{asm_s}")
        default_expected = f"{line_s}/{model_s}/{asm_s}/item_{item_no_str}.png"
    else:
        default_expected = f"{line_s}/{model_s}/item_{item_no_str}.png"
    candidate_folders.append(f"{line_s}/{model_s}")

    target_stem = f"item_{item_no_str}".lower()
    exts = {".png", ".jpg", ".jpeg", ".webp", ".bmp", ".gif"}

    try:
        sb = get_supabase_client()
        for folder_path in candidate_folders:
            files = sb.storage.from_(SUPABASE_IMAGE_BUCKET).list(folder_path)
            if not files:
                continue
            for f in files:
                fname = f.get("name", "")
                stem, ext = os.path.splitext(fname)
                if ext.lower() in exts and stem.lower() == target_stem:
                    full_path = f"{folder_path}/{fname}"
                    url = sb.storage.from_(SUPABASE_IMAGE_BUCKET).get_public_url(full_path)
                    return url, full_path
    except Exception:
        pass
    return None, default_expected


def save_records_to_supabase(
    records: list[dict],
    target_date_str: str,
    shift: str,
    session_time: str,
    line: str,
    model: str,
    assembly: str,
):
    """覆蓋更新本次巡檢紀錄至 Supabase ipqc_records"""
    if not records:
        return
    sb = get_supabase_client()
    (
        sb.table("ipqc_records")
        .delete()
        .eq("指定檢驗日期", target_date_str)
        .eq("班別", shift)
        .eq("時段", session_time)
        .eq("產線", line)
        .eq("機種", model)
        .eq("組合", assembly)
        .execute()
    )
    sb.table("ipqc_records").insert(records).execute()


def fetch_history_from_supabase(
    line: str,
    model: str,
    assembly: str,
    item_no: str | None = None,
    start_date: str | None = None,
    end_date: str | None = None,
) -> pd.DataFrame:
    sb = get_supabase_client()
    query = (
        sb.table("ipqc_records")
        .select("*")
        .eq("產線", line)
        .eq("機種", model)
        .eq("組合", assembly)
    )
    if item_no:
        query = query.eq("項次編號", str(item_no).strip())
    if start_date:
        query = query.gte("指定檢驗日期", str(start_date))
    if end_date:
        query = query.lte("指定檢驗日期", str(end_date))
    res = query.order("指定檢驗日期", desc=False).execute()
    return pd.DataFrame(res.data) if res.data else pd.DataFrame()


def load_inspection_data_for_session(
    target_date_str: str,
    session_time: str,
    line: str,
    model: str,
    items_def: list,
    assembly: str = "",
) -> dict:
    """優先從 session_cache 讀取，若無則嘗試從 Supabase 載入當日該時段已送出紀錄"""
    data = {}
    asm_key = assembly if assembly else DEFAULT_ASSEMBLY_LABEL

    for cache_key, cached_data in st.session_state.session_cache.items():
        if len(cache_key) == 5:
            c_line, c_model, d_str, s_time, c_asm_item = cache_key
            if c_line == line and c_model == model and d_str == target_date_str and s_time == session_time:
                c_asm, item_no = c_asm_item
                if c_asm == asm_key:
                    data[item_no] = cached_data
    if data:
        return data

    # 若快取為空，嘗試從 Supabase 查詢該場次既有紀錄
    try:
        df_s = fetch_history_from_supabase(line, model, asm_key, start_date=target_date_str, end_date=target_date_str)
        if not df_s.empty and "時段" in df_s.columns:
            df_s = df_s[df_s["時段"].astype(str).str.strip() == str(session_time).strip()]
        if not df_s.empty:
            item_pts_dict = {str(item[0]).strip(): item[5] for item in items_def}
            for ino, g in df_s.groupby("項次編號"):
                ino_s = str(ino).strip()
                g_sorted = g.copy()
                pts_sorted = sort_point_labels(g_sorted["量測點序"].tolist())
                pt_order = {p: i for i, p in enumerate(pts_sorted)}
                g_sorted["_ord"] = g_sorted["量測點序"].map(lambda x: pt_order.get(str(x).strip(), 999))
                g_sorted = g_sorted.sort_values("_ord")

                vals = [str(x) for x in g_sorted["實測值/結果"].tolist()]
                statuses = [str(x) for x in g_sorted["判定結果"].tolist()]
                remarks = [_clean_text(x) for x in g_sorted["異常備註"].tolist() if _clean_text(x)]
                chg_remarks = [_clean_text(x) for x in g_sorted["變化點備註"].tolist() if _clean_text(x)]
                overall = "NG" if "NG" in statuses else "OK"
                if len(vals) < item_pts_dict.get(ino_s, len(vals)):
                    overall = "未填完"

                data[ino_s] = {
                    "status": overall,
                    "values": vals,
                    "remark": remarks[0] if remarks else "",
                    "change_remark": chg_remarks[0] if chg_remarks else "",
                    "filled_time": _clean_text(g_sorted["檢驗時間"].iloc[0]) if "檢驗時間" in g_sorted.columns else "",
                }
    except Exception:
        pass
    return data


def collect_ng_and_changes_from_supabase(start_dt: datetime.date, end_dt: datetime.date) -> list[dict]:
    d_min = min(start_dt, end_dt)
    d_max = max(start_dt, end_dt)
    sb = get_supabase_client()
    res = (
        sb.table("ipqc_records")
        .select("*")
        .gte("指定檢驗日期", str(d_min))
        .lte("指定檢驗日期", str(d_max))
        .execute()
    )
    if not res.data:
        return []

    df_all = pd.DataFrame(res.data)
    grouped = {}
    for _, r in df_all.iterrows():
        line = _clean_text(r.get("產線", ""))
        model = _clean_text(r.get("機種", ""))
        asm = _clean_text(r.get("組合", DEFAULT_ASSEMBLY_LABEL))
        key = (line, model, asm)
        if key not in grouped:
            asm_label = f" / {asm}" if asm and asm != DEFAULT_ASSEMBLY_LABEL else ""
            grouped[key] = {
                "title": f"{line} / {model}{asm_label}",
                "line": line,
                "model": model,
                "assembly": asm,
                "ng_rows": [],
                "change_rows": [],
            }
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
            grouped[key]["ng_rows"].append({
                "檢驗日期": r_date,
                "時段/班別": f"{sess} {shift_v}".strip(),
                "項次": f"{ino}. {iname}".strip(". "),
                "量測點序": pt,
                "實測值": val,
                "異常備註": remark or "（未填寫）",
                "檢驗人員": insp,
            })
        if change_rm:
            grouped[key]["change_rows"].append({
                "檢驗日期": r_date,
                "時段/班別": f"{sess} {shift_v}".strip(),
                "項次": f"{ino}. {iname}".strip(". "),
                "變化點備註": change_rm,
                "檢驗人員": insp,
            })

    results = list(grouped.values())
    for entry in results:
        entry["ng_rows"].sort(key=lambda x: (x.get("檢驗日期", ""), x.get("時段/班別", ""), x.get("項次", "")))
        entry["change_rows"].sort(key=lambda x: (x.get("檢驗日期", ""), x.get("時段/班別", ""), x.get("項次", "")))
    return results


# ==========================================
# 0-2. 規格表上傳與讀取（Supabase ipqc_specs）
# ==========================================
def _parse_sheet_name_to_model_asm(sheet_name: str) -> tuple[str, str]:
    s = str(sheet_name).strip()
    if "_" in s:
        model_part, asm_part = s.rsplit("_", 1)
        return model_part.strip(), asm_part.strip()
    return s, DEFAULT_ASSEMBLY_LABEL


def upload_spec_excel_to_supabase(uploaded_file, line_name: str) -> tuple[bool, str]:
    line_clean = str(line_name).strip()
    if not line_clean:
        return False, "請先輸入產線名稱！"
    try:
        excel_file = pd.ExcelFile(uploaded_file)
        sb = get_supabase_client()
        total_rows = 0
        updated_sheets = []

        for sheet_name in excel_file.sheet_names:
            df_spec = pd.read_excel(excel_file, sheet_name=sheet_name, dtype={"項次編號": str})
            if df_spec.empty or "項次編號" not in df_spec.columns:
                continue
            model_name, asm_name = _parse_sheet_name_to_model_asm(sheet_name)
            rows_to_insert = []
            for _, row in df_spec.iterrows():
                item_no_str = str(row.get("項次編號", "")).strip()
                if not item_no_str or item_no_str.lower() == "nan":
                    continue
                pts_v = _safe_float(row.get("量測點數", 1))
                smp_v = _safe_float(row.get("抽樣顆數", 1))
                lsl_v = _safe_float(row.get("規格下限"))
                usl_v = _safe_float(row.get("規格上限"))
                mode_raw = str(row.get("點位模式", "")).strip()
                if not mode_raw or mode_raw.lower() == "nan":
                    mode_raw = "編號"
                rows_to_insert.append({
                    "產線": line_clean,
                    "機種": model_name,
                    "組合": asm_name,
                    "項次編號": item_no_str,
                    "項次名稱": _clean_text(row.get("項次名稱", "")),
                    "量測方法": _clean_text(row.get("量測方法", "")),
                    "規格描述": _clean_text(row.get("規格描述", "")),
                    "資料類型": _clean_text(row.get("資料類型", "numeric"), "numeric"),
                    "量測點數": max(1, int(pts_v)) if pts_v is not None else 1,
                    "規格下限": lsl_v,
                    "規格上限": usl_v,
                    "頻率": _clean_text(row.get("頻率", "")),
                    "抽樣顆數": max(1, int(smp_v)) if smp_v is not None else 1,
                    "點位模式": mode_raw,
                })
            if not rows_to_insert:
                continue
            (
                sb.table("ipqc_specs")
                .delete()
                .eq("產線", line_clean)
                .eq("機種", model_name)
                .eq("組合", asm_name)
                .execute()
            )
            sb.table("ipqc_specs").insert(rows_to_insert).execute()
            total_rows += len(rows_to_insert)
            updated_sheets.append(f"{sheet_name} ({len(rows_to_insert)} 項)")

        if total_rows == 0:
            return False, "找不到任何有效的規格列，請確認 Excel 欄位包含「項次編號」。"
        fetch_all_spec_keys.clear()
        return True, f"成功更新產線【{line_clean}】共 {total_rows} 筆規格：\n" + "、".join(updated_sheets)
    except Exception as e:
        return False, f"更新失敗：{e}"


def sync_all_specs_from_raw_data(base_dir: str = "raw data") -> tuple[bool, list[str]]:
    """自動掃描 raw data/<產線>/規格表.xlsx 並批次覆蓋更新至 Supabase ipqc_specs"""
    if not os.path.isdir(base_dir):
        return False, [f"找不到資料夾：`{base_dir}`，請確認它與 app.py 在同一層目錄。"]

    logs = []
    success_count = 0
    for entry in sorted(os.listdir(base_dir)):
        line_dir = os.path.join(base_dir, entry)
        if not os.path.isdir(line_dir):
            continue
        spec_path = os.path.join(line_dir, "規格表.xlsx")
        if not os.path.isfile(spec_path):
            logs.append(f"⚠️ 【{entry}】跳過：找不到 `規格表.xlsx`")
            continue
        try:
            with open(spec_path, "rb") as f:
                ok, msg = upload_spec_excel_to_supabase(f, entry)
            if ok:
                success_count += 1
                logs.append(f"✅ {msg}")
            else:
                logs.append(f"❌ 【{entry}】{msg}")
        except Exception as e:
            logs.append(f"❌ 【{entry}】讀取失敗：{e}")

    if success_count == 0 and not logs:
        return False, ["在 `raw data` 底下找不到任何產線子資料夾。"]
    return success_count > 0, logs


def validate_spec_dataframe(df_spec: pd.DataFrame, sheet_label: str) -> list[str]:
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
            warnings_list.append(f"項次 {ino}：量測點數（{int(pts_v)}）無法被抽樣顆數（{int(smp_v)}）整除，點位標籤將改採連續編號。")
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
        items.append((
            item_no_str,
            _clean_text(row.get("項次名稱", "")),
            _clean_text(row.get("量測方法", "")),
            _clean_text(row.get("規格描述", "")),
            _clean_text(row.get("資料類型", "numeric"), "numeric"),
            int(pts_val) if pts_val is not None else 1,
            _safe_float(row.get("規格下限")),
            _safe_float(row.get("規格上限")),
            _clean_text(row.get("頻率", "")),
            max(1, int(sample_val)) if sample_val is not None else 1,
            mode_raw,
        ))
    return items


def load_items_definition(line, model, assembly=""):
    sb = get_supabase_client()
    line_clean = str(line).strip()
    model_clean = str(model).strip()
    asm_clean = str(assembly).strip() or DEFAULT_ASSEMBLY_LABEL
    res = (
        sb.table("ipqc_specs")
        .select("*")
        .eq("產線", line_clean)
        .eq("機種", model_clean)
        .eq("組合", asm_clean)
        .execute()
    )
    if not res.data and asm_clean != DEFAULT_ASSEMBLY_LABEL:
        res = (
            sb.table("ipqc_specs")
            .select("*")
            .eq("產線", line_clean)
            .eq("機種", model_clean)
            .eq("組合", DEFAULT_ASSEMBLY_LABEL)
            .execute()
        )
    if not res.data:
        st.warning(f"⚠️ 在雲端資料庫找不到 【{line_clean} / {model_clean} / {asm_clean}】 的規格表，請先至登入頁「⚙️ 規格表與示意圖管理」上傳。")
        return []
    df_spec = pd.DataFrame(res.data)
    st.session_state.spec_warnings = validate_spec_dataframe(df_spec, f"{model_clean}_{asm_clean}")
    return _parse_spec_rows(df_spec)


def load_spec_limits(line, model, item_no, assembly=""):
    items_def = load_items_definition(line, model, assembly)
    target_no = str(item_no).strip()
    for item in items_def:
        if str(item[0]).strip() == target_no:
            return item[6], item[7]
    return None, None


# ==========================================
# 0-3. 統計、排序、顏色與 Excel 匯出（含推移圖）
# ==========================================
def compute_short_long_capability(df_item: pd.DataFrame, lsl: float | None, usl: float | None) -> dict:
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
    grouped = list(valid_df.groupby(sg_cols, sort=False)) if sg_cols else [(idx, valid_df.iloc[[idx]]) for idx in range(len(valid_df))]
    subgroup_count = len(grouped)
    c4_table = {2: 0.7979, 3: 0.8862, 4: 0.9213, 5: 0.9400, 6: 0.9515, 7: 0.9594, 8: 0.9650, 9: 0.9693, 10: 0.9727}
    dof_sum, ss_sum, multi_pt_groups = 0.0, 0.0, 0
    for _, g in grouped:
        k = len(g)
        if k >= 2:
            dof_sum += (k - 1)
            ss_sum += (k - 1) * float(g["_val"].var(ddof=1))
            multi_pt_groups += 1
    std_within, within_method = None, ""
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
        "n": n, "subgroup_count": subgroup_count, "mean": mean_v,
        "std_within": std_within, "std_overall": std_overall,
        "cp": None, "cpk": None, "pp": None, "ppk": None,
        "has_lsl": has_lsl, "has_usl": has_usl, "note": "",
    }
    if n < 2:
        result["note"] = "有效數值不足 2 筆，尚無法計算短期與長期製程能力。"
        return result
    if not has_lsl and not has_usl:
        result["note"] = "此項目未設定數值型規格上下限。"
        return result

    def calc_pair(sigma):
        if sigma is None or sigma <= 0:
            return None, None
        cp_v = (usl - lsl) / (6.0 * sigma) if (has_lsl and has_usl) else None
        cands = []
        if has_usl:
            cands.append((usl - mean_v) / (3.0 * sigma))
        if has_lsl:
            cands.append((mean_v - lsl) / (3.0 * sigma))
        return cp_v, (min(cands) if cands else None)

    result["cp"], result["cpk"] = calc_pair(std_within)
    result["pp"], result["ppk"] = calc_pair(std_overall)
    w_str = f"{std_within:.4f}（{within_method}）" if std_within is not None else "—"
    o_str = f"{std_overall:.4f}" if std_overall is not None else "—"
    result["note"] = f"短期組內標準差：{w_str}（共 {subgroup_count} 次巡檢子組）｜長期整體標準差：{o_str}。"
    return result


def get_distinct_point_colors(count: int) -> list[str]:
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
        for idx in range(count - len(colors)):
            hue = (idx * 0.618033988749895) % 1.0
            lightness = 0.42 if idx % 2 == 0 else 0.56
            r, g, b = colorsys.hls_to_rgb(hue, lightness, 0.78)
            colors.append(f"{int(round(r * 255)):02X}{int(round(g * 255)):02X}{int(round(b * 255)):02X}")
    return colors[:max(count, 1)]


def get_point_label(item_no, p_idx, total_pts=1, sample_count=1, point_mode="編號"):
    samples = max(1, int(sample_count or 1))
    total = max(1, int(total_pts or 1))
    use_lcr = any(k in str(point_mode).lower() for k in ["左", "中", "右", "lcr"])
    if use_lcr:
        lcr_labels = ["左", "中", "右"]
        pt_text = lcr_labels[p_idx % 3]
        if samples > 1 and total % samples == 0:
            return f"{(p_idx // (total // samples)) + 1}-{pt_text}"
        return pt_text
    if samples > 1 and total % samples == 0:
        pts_per_sample = total // samples
        return f"{(p_idx // pts_per_sample) + 1}-點 {(p_idx % pts_per_sample) + 1}"
    return f"點 {p_idx + 1}"


def get_weekday_str(date_str):
    try:
        dt = datetime.datetime.strptime(date_str, "%Y-%m-%d")
        return ["星期一", "星期二", "星期三", "星期四", "星期五", "星期六", "星期日"][dt.weekday()]
    except Exception:
        return ""


def build_ng_summary_excel_bytes(export_rows: list[dict]) -> bytes:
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
        left=Side(style="thin", color="D3D3D3"), right=Side(style="thin", color="D3D3D3"),
        top=Side(style="thin", color="D3D3D3"), bottom=Side(style="thin", color="D3D3D3"),
    )

    for ws, df_target in [(ws_all, df_all), (ws_ng, df_ng), (ws_chg, df_chg)]:
        ws.append(cols)
        for col_idx in range(1, len(cols) + 1):
            c = ws.cell(row=1, column=col_idx)
            c.fill, c.font, c.border = header_fill, header_font, thin_border
            c.alignment = Alignment(horizontal="center", vertical="center")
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
            ws.column_dimensions[openpyxl.utils.get_column_letter(col[0].column)].width = max(max_w + 6, 12)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


def build_history_excel_bytes(df_target: pd.DataFrame, item_label: str, lsl: float | None, usl: float | None) -> bytes:
    """匯出歷史明細 Excel，若為數值型項目則一併產生「推移圖」工作表"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "raw data"

    drop_cols = [c for c in ["id", "created_at", "dt_parsed", "_item_label"] if c in df_target.columns]
    df_clean = df_target.drop(columns=drop_cols).copy()
    headers = list(df_clean.columns)
    ws.append(headers)

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    spec_header_fill = PatternFill(start_color="C00000", end_color="C00000", fill_type="solid")
    spec_header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    normal_font = Font(name="Calibri", size=11)
    ng_font = Font(name="Calibri", size=11, bold=True, color="FF0000")
    thin_border = Border(
        left=Side(style="thin", color="D3D3D3"), right=Side(style="thin", color="D3D3D3"),
        top=Side(style="thin", color="D3D3D3"), bottom=Side(style="thin", color="D3D3D3"),
    )

    for col_num in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_num)
        cell.fill, cell.font, cell.border = header_fill, header_font, thin_border
        cell.alignment = Alignment(horizontal="center", vertical="center")

    status_col_idx = headers.index("判定結果") + 1 if "判定結果" in headers else 15
    val_col_idx = headers.index("實測值/結果") + 1 if "實測值/結果" in headers else 14

    for r_idx, row in enumerate(dataframe_to_rows(df_clean, index=False, header=False), start=2):
        ws.append(row)
        row_status = str(row[status_col_idx - 1]) if status_col_idx - 1 < len(row) else ""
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
            cell.font = ng_font if (c_idx == status_col_idx and row_status == "NG") else normal_font

    for col in ws.columns:
        max_len_width = max(len(str(cell.value or "")) for cell in col)
        ws.column_dimensions[openpyxl.utils.get_column_letter(col[0].column)].width = max(max_len_width + 4, 12)

    # 若含數值資料則產生推移圖工作表
    if not df_clean.empty and pd.to_numeric(df_clean["實測值/結果"], errors="coerce").notna().sum() > 0:
        ws_chart = wb.create_sheet(title="推移圖")
        available_points = df_clean["量測點序"].dropna().unique().tolist()
        sorted_points = sort_point_labels(available_points)

        chart_dict = {}
        for label in sorted_points:
            sub_df = df_clean[df_clean["量測點序"] == label]
            chart_dict[label] = sub_df["實測值/結果"].tolist()

        x_labels = []
        if sorted_points:
            for _, r in df_clean[df_clean["量測點序"] == sorted_points[0]].iterrows():
                dt_str = str(r.get("指定檢驗日期", "")).split()[0]
                sess_str = str(r.get("時段", ""))
                suffix = "(上)" if "上午" in sess_str else "(下)"
                x_labels.append(f"{dt_str}{suffix}")
        chart_dict["X_Labels"] = x_labels

        max_len_data = max([len(v) for v in chart_dict.values()]) if chart_dict else 0
        for k in chart_dict.keys():
            while len(chart_dict[k]) < max_len_data:
                chart_dict[k].append(None)

        extra_cols = []
        if usl is not None and not math.isnan(usl) and usl < 999.0:
            extra_cols.append("規格上限(USL)")
        if lsl is not None and not math.isnan(lsl) and lsl != 999.0:
            extra_cols.append("規格下限(LSL)")

        full_chart_headers = ["檢驗時間序"] + sorted_points + extra_cols
        for idx, h_text in enumerate(full_chart_headers):
            cell = ws_chart.cell(row=1, column=1 + idx, value=h_text)
            cell.fill = spec_header_fill if "規格" in h_text else header_fill
            cell.font = spec_header_font if "規格" in h_text else header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = thin_border
            ws_chart.column_dimensions[openpyxl.utils.get_column_letter(1 + idx)].width = 16

        for r_idx in range(max_len_data):
            row_num = 2 + r_idx
            c_x = ws_chart.cell(row=row_num, column=1, value=chart_dict["X_Labels"][r_idx])
            c_x.border = thin_border
            c_x.alignment = Alignment(vertical="center", horizontal="center")
            for c_idx, label in enumerate(sorted_points):
                f_num = _safe_float(chart_dict[label][r_idx])
                c_y = ws_chart.cell(row=row_num, column=2 + c_idx, value=f_num)
                c_y.border = thin_border
                if f_num is not None:
                    c_y.number_format = "0.00"
            curr_col = 2 + len(sorted_points)
            if "規格上限(USL)" in extra_cols:
                c_usl = ws_chart.cell(row=row_num, column=curr_col, value=float(usl))
                c_usl.border = thin_border
                c_usl.number_format = "0.00"
                curr_col += 1
            if "規格下限(LSL)" in extra_cols:
                c_lsl = ws_chart.cell(row=row_num, column=curr_col, value=float(lsl))
                c_lsl.border = thin_border
                c_lsl.number_format = "0.00"

        if max_len_data >= 1:
            chart = LineChart()
            chart.title = f"【{item_label}】推移趨勢圖"
            chart.style = 13
            chart.y_axis.title = "實測數值"
            chart.x_axis.title = "檢驗日期與時間序"
            chart.width = 25
            chart.height = 12
            chart.x_axis.delete = False
            chart.x_axis.graphicalProperties = GraphicalProperties()
            chart.x_axis.graphicalProperties.line = LineProperties(solidFill="000000")
            chart.x_axis.majorTickMark = "out"
            chart.y_axis.delete = False
            chart.y_axis.graphicalProperties = GraphicalProperties()
            chart.y_axis.graphicalProperties.line = LineProperties(solidFill="000000")
            chart.y_axis.majorTickMark = "out"
            chart.y_axis.majorGridlines = ChartLines()

            total_series_cols = len(sorted_points) + len(extra_cols)
            data_ref = Reference(ws_chart, min_col=2, min_row=1, max_col=1 + total_series_cols, max_row=1 + max_len_data)
            cats_ref = Reference(ws_chart, min_col=1, min_row=2, max_row=1 + max_len_data)
            chart.add_data(data_ref, titles_from_data=True)
            chart.set_categories(cats_ref)

            distinct_colors = get_distinct_point_colors(len(sorted_points))
            for i, s in enumerate(chart.series):
                s.smooth = False
                if i < len(sorted_points):
                    s.marker = Marker(symbol="circle", size=5)
                    s.graphicalProperties.line.solidFill = distinct_colors[i]
                    s.graphicalProperties.line.width = 25000
                else:
                    s.graphicalProperties.line.solidFill = "FF0000"
                    s.graphicalProperties.line.width = 20000
                    s.graphicalProperties.line.dashStyle = "dash"
            ws_chart.add_chart(chart, f"{openpyxl.utils.get_column_letter(total_series_cols + 3)}2")

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


def _clear_detail_item_callback(
    item_no: str,
    total_pts: int,
    asm_str: str,
    line_str: str,
    model_str: str,
    insp_date_str: str,
    sess_time: str,
):
    """僅清除此項資料與輸入框狀態，留在目前填寫畫面"""
    st.session_state.inspection_data[item_no] = {
        "status": "未填寫", "values": [], "remark": "",
        "change_remark": "", "filled_time": "", "ng_points": [],
    }
    asm_key = asm_str or DEFAULT_ASSEMBLY_LABEL
    cache_tuple = (line_str, model_str, insp_date_str, sess_time, (asm_key, item_no))
    st.session_state.session_cache.pop(cache_tuple, None)

    for p in range(max(1, int(total_pts or 1))):
        k_val = f"input_val_{asm_str}_{item_no}_{p}"
        if k_val in st.session_state:
            st.session_state[k_val] = ""
    for k_other, reset_val in [
        (f"input_txt_{asm_str}_{item_no}", ""),
        (f"input_sb_{asm_str}_{item_no}", "OK"),
        (f"input_rm_{asm_str}_{item_no}", ""),
        (f"input_cr_{asm_str}_{item_no}", ""),
    ]:
        if k_other in st.session_state:
            st.session_state[k_other] = reset_val


# Session State 初始化
for k, v in [
    ("page", "login"),
    ("inspection_data", {}),
    ("meta", {}),
    ("session_cache", {}),
    ("handling_notes", {}),
    ("show_ng_warning", False),
    ("last_edited_item", None),
    ("current_tab", "📏 尺寸與高度"),
    ("spec_warnings", []),
    ("hide_ok_items", False),
]:
    if k not in st.session_state:
        st.session_state[k] = v


# ==========================================
# 1. 登入與基本設定頁面
# ==========================================
if st.session_state.page == "login":
    st.title("🏭 IPQC 行動巡檢系統（雲端版）")
    st.markdown("### 請設定本次巡檢基本資訊與時段")

    existing_lines = get_available_lines()
    if not existing_lines:
        st.info("💡 雲端資料庫目前還沒有任何規格表，請先點選下方「⚙️ 規格表與示意圖管理」同步或上傳 `規格表.xlsx`！")
        selected_line = st.text_input("產線", value="ERC")
        selected_model = st.text_input("機種", value="BLM223")
        selected_assembly = DEFAULT_ASSEMBLY_LABEL
    else:
        selected_line = st.selectbox("產線", existing_lines, key="login_line_select")
        existing_models = get_available_models(selected_line)
        selected_model = st.selectbox("機種", existing_models, key="login_model_select")
        available_assemblies = get_model_assemblies(selected_line, selected_model)
        prev_asm = st.session_state.meta.get("assembly", "")
        asm_idx = available_assemblies.index(prev_asm) if prev_asm in available_assemblies else 0
        selected_assembly = st.selectbox(
            "組合（轉部組合 / 定部組合 / 馬達組合）", available_assemblies, index=asm_idx, key="login_assembly_select"
        )

    with st.form("login_form"):
        inspector = st.text_input("檢驗人員", value=st.session_state.meta.get("inspector", ""))
        prev_shift = st.session_state.meta.get("shift", "早班")
        shift = st.selectbox("班別", ["早班", "中班", "夜班"], index=["早班", "中班", "夜班"].index(prev_shift) if prev_shift in ["早班", "中班", "夜班"] else 0)
        prev_sess = st.session_state.meta.get("session_time", "上午")
        session_time = st.selectbox("巡檢時段", ["上午", "下午"], index=["上午", "下午"].index(prev_sess) if prev_sess in ["上午", "下午"] else 0)
        target_date = st.date_input("檢驗日期", value=datetime.date.today())

        submitted = st.form_submit_button("🚀 進入巡檢主選單")
        if submitted:
            if not str(inspector).strip():
                st.error("⚠️ 請先輸入「檢驗人員」姓名或工號再進入主選單！")
            else:
                target_date_str = str(target_date)
                loaded_items_def = load_items_definition(selected_line, selected_model, selected_assembly)
                if loaded_items_def:
                    st.session_state.meta = {
                        "inspector": inspector.strip(),
                        "shift": shift,
                        "session_time": session_time,
                        "inspection_date": target_date_str,
                        "line": selected_line,
                        "model": selected_model,
                        "assembly": selected_assembly,
                        "items_def": loaded_items_def,
                    }
                    st.session_state.inspection_data = load_inspection_data_for_session(
                        target_date_str, session_time, selected_line, selected_model, loaded_items_def, selected_assembly
                    )
                    st.session_state.page = "dashboard"
                    st.rerun()

    st.markdown("---")
    if st.button("📈 歷史區間與趨勢圖查詢", use_container_width=True):
        st.session_state.page = "query_history"
        st.rerun()
    if st.button("🚨 NG 異常與變化點總覽", use_container_width=True):
        st.session_state.page = "ng_summary"
        st.rerun()
    if st.button("⚙️ 規格表與示意圖管理（雲端上傳）", use_container_width=True):
        st.session_state.page = "spec_admin"
        st.rerun()


# ==========================================
# 2. 主選單儀表板
# ==========================================
elif st.session_state.page == "dashboard":
    meta = st.session_state.meta
    asm_display = meta.get("assembly", DEFAULT_ASSEMBLY_LABEL)
    items_def = meta.get("items_def") or load_items_definition(meta["line"], meta["model"], asm_display)
    meta["items_def"] = items_def
    items_dict = {str(item[0]).strip(): item for item in items_def}

    title_asm_part = f" - {asm_display}" if asm_display and asm_display != DEFAULT_ASSEMBLY_LABEL else ""
    st.title(f"📋 {meta.get('line', '')}產線 - {meta.get('model', '')}{title_asm_part} 巡檢選單")

    if st.session_state.get("spec_warnings"):
        with st.expander(f"⚠️ 規格表設定提醒（共 {len(st.session_state.spec_warnings)} 項）", expanded=False):
            for w_msg in st.session_state.spec_warnings:
                st.warning(w_msg)

    # 主選單直接切換檢驗組合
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
                st.rerun()

    # 主選單直接切換檢驗/補登日期
    raw_date = meta.get("inspection_date", str(datetime.date.today()))
    current_date_val = datetime.datetime.strptime(raw_date, "%Y-%m-%d").date() if isinstance(raw_date, str) else raw_date
    selected_date = st.date_input("📅 當前檢驗/補登日期", value=current_date_val, key="dashboard_date_picker")
    selected_date_str = str(selected_date)
    if selected_date_str != str(meta.get("inspection_date")):
        meta["inspection_date"] = selected_date_str
        st.session_state.inspection_data = load_inspection_data_for_session(
            selected_date_str, meta["session_time"], meta["line"], meta["model"], items_def, asm_display
        )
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
        _, name, method, spec, itype, pts, min_v, max_v, freq, sample_cnt, pt_mode = items_dict[str(no).strip()]
        if no not in st.session_state.inspection_data:
            st.session_state.inspection_data[no] = {"status": "未填寫", "values": [], "remark": "", "change_remark": "", "filled_time": ""}
        status = st.session_state.inspection_data[no]["status"]
        if only_pending_or_ng and status == "OK":
            continue

        displayed_in_tab += 1
        badge = {"OK": "🟢 OK", "NG": "🔴 NG (異常)", "未填完": "⚠️ 尚未填完"}.get(status, "⚪ 未填")
        freq_label = {"every_session": "🔥 每場必驗", "once_day": "⭐ 一天一次", "periodic": "🔬 週期補登"}.get(freq, "")

        st.markdown(f"<div id='item_{no}'></div>", unsafe_allow_html=True)
        c1, c2, c3 = st.columns([3, 1.8, 1.2])
        with c1:
            st.markdown(f"**{no}. {name}**")
            st.caption(f"{method} | {spec} | [{freq_label}]" if freq_label else f"{method} | {spec}")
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

    # 自動捲動回上次編輯項目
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

    # 處理意見（定部組合自動帶出 ★當班鐵心模號、列號(1/4H)：）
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

    current_handling_note = st.text_area(
        note_label, key=widget_note_key, placeholder=note_placeholder, height=100, on_change=_on_handling_note_change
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
        tw_tz = datetime.timezone(datetime.timedelta(hours=8))
        now_dt = datetime.datetime.now(tw_tz)
        sub_time = now_dt.strftime("%Y-%m-%d %H:%M:%S")
        sub_time_only = now_dt.strftime("%H:%M:%S")
        target_date_str = str(meta["inspection_date"])
        weekday_str = get_weekday_str(target_date_str)
        current_session_time = meta["session_time"]
        current_assembly = meta.get("assembly", DEFAULT_ASSEMBLY_LABEL)

        records_to_save = []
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
                item_time = _clean_text(data.get("filled_time", ""), sub_time)
                for idx, val in enumerate(data["values"]):
                    v_clean = _clean_text(val)
                    if v_clean == "":
                        continue
                    is_pt_ng = False
                    if item_def and item_def[4] == "numeric":
                        fv = _safe_float(v_clean)
                        if fv is not None:
                            if min_v is not None and fv < min_v:
                                is_pt_ng = True
                            if max_v is not None and fv > max_v:
                                is_pt_ng = True
                    elif v_clean == "NG":
                        is_pt_ng = True
                    records_to_save.append({
                        "檢驗時間": item_time,
                        "指定檢驗日期": target_date_str,
                        "星期": weekday_str,
                        "送出時間": sub_time_only,
                        "檢驗人員": _clean_text(meta.get("inspector", "")),
                        "班別": meta["shift"],
                        "時段": current_session_time,
                        "產線": meta["line"],
                        "機種": meta["model"],
                        "組合": current_assembly,
                        "項次編號": str(item_no),
                        "項次名稱": item_name,
                        "量測點序": get_point_label(item_no, idx, total_pts=item_pts, sample_count=item_samples, point_mode=item_mode),
                        "實測值/結果": v_clean,
                        "判定結果": "NG" if is_pt_ng else "OK",
                        "異常備註": _clean_text(data.get("remark", "")) if is_pt_ng else "",
                        "變化點備註": _clean_text(data.get("change_remark", "")) if idx == 0 else "",
                        "處理意見": _clean_text(current_handling_note) if idx == 0 else "",
                    })

        if not records_to_save:
            st.warning("⚠️ 目前沒有任何已填寫的檢驗數值可送出。")
            return

        with st.spinner("正在寫入 Supabase 雲端資料庫..."):
            save_records_to_supabase(records_to_save, target_date_str, meta["shift"], current_session_time, meta["line"], meta["model"], current_assembly)

        st.session_state.last_submitted_df = pd.DataFrame(records_to_save)
        st.session_state.session_cache = {
            k: v for k, v in st.session_state.session_cache.items()
            if not (len(k) == 5 and k[0] == meta["line"] and k[1] == meta["model"] and k[2] == target_date_str and k[3] == current_session_time and k[4][0] == current_assembly)
        }
        st.session_state.handling_notes.pop(note_key, None)
        st.session_state.inspection_data = {}
        st.session_state.show_ng_warning = False
        st.session_state.page = "export"
        st.rerun()

    if st.button("🚀 確認送出並存至雲端資料庫", type="primary", use_container_width=True):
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
# 3. 單一項目詳細填寫頁面
# ==========================================
elif st.session_state.page == "detail":
    cur = st.session_state.current_item
    meta = st.session_state.meta
    st.subheader(f"📝 填寫：項次 {cur['no']} - {cur['name']}")
    st.markdown(f"**規範要求：** `{cur['spec']}`")

    line_str = str(meta.get("line", "")).strip()
    model_str = str(meta.get("model", "")).strip()
    asm_str = str(meta.get("assembly", "")).strip()

    img_url, expected_path = resolve_item_image_url(line_str, model_str, cur["no"], asm_str)
    if img_url:
        st.image(img_url, caption=f"【{model_str}｜項次 {cur['no']} 量測位置示意圖】", use_container_width=True)
    else:
        st.info(f"💡 尚未找到此項目示意圖，請至「⚙️ 規格表與示意圖管理」上傳，或放於 Supabase Storage：`ipqc-images/{expected_path}`")

    st.divider()
    if cur["no"] not in st.session_state.inspection_data:
        st.session_state.inspection_data[cur["no"]] = {
            "status": "未填寫", "values": [], "remark": "", "change_remark": "", "filled_time": ""
        }
    saved = st.session_state.inspection_data[cur["no"]]
    entered_vals, is_ng, ng_points, filled_count, has_invalid_number = [], False, [], 0, False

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
                            cur["no"], p, total_pts=cur["pts"],
                            sample_count=cur.get("sample_count", 1), point_mode=cur.get("point_mode", "編號")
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
                                out_of_spec = (has_lsl_bound and f_val < cur["min"]) or (has_usl_bound and f_val > cur["max"])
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
            st.session_state[cache_key] = str(saved["values"][0]) if saved.get("values") else ""
        v = st.text_input("輸入檢查結果或代碼", key=cache_key)
        entered_vals.append(v.strip())
        if v.strip() != "":
            filled_count += 1
    else:
        cache_key = f"input_sb_{asm_str}_{cur['no']}"
        if cache_key not in st.session_state:
            st.session_state[cache_key] = saved["values"][0] if saved.get("values") else "OK"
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
        tw_tz = datetime.timezone(datetime.timedelta(hours=8))
        now_str = datetime.datetime.now(tw_tz).strftime("%Y-%m-%d %H:%M:%S")
        new_status = "未填完" if filled_count < cur["pts"] else ("NG" if is_ng else "OK")
        item_data = {
            "status": new_status, "values": entered_vals,
            "remark": remark.strip() if (is_ng or new_status == "NG") else "",
            "change_remark": change_remark.strip(), "filled_time": now_str, "ng_points": ng_points,
        }
        st.session_state.inspection_data[cur["no"]] = item_data
        st.session_state.session_cache[(line_str, model_str, str(meta["inspection_date"]), meta["session_time"], (asm_str or DEFAULT_ASSEMBLY_LABEL, cur["no"]))] = item_data
        st.session_state.last_edited_item = cur["no"]
        st.session_state.page = "dashboard"
        st.rerun()

    if back_clicked:
        st.session_state.last_edited_item = cur["no"]
        st.session_state.page = "dashboard"
        st.rerun()


# ==========================================
# 4. 數據送出完成頁面
# ==========================================
elif st.session_state.page == "export":
    st.title("📊 檢驗資料已寫入雲端資料庫")
    st.success("🎉 本次巡檢紀錄已成功儲存至 Supabase（`ipqc_records`）！")
    df_last = st.session_state.get("last_submitted_df")
    if isinstance(df_last, pd.DataFrame) and not df_last.empty:
        st.dataframe(df_last.reset_index(drop=True), use_container_width=True)

    c1, c2, c3 = st.columns(3)
    with c1:
        if st.button("🔄 登入下一個班別/時段", type="primary", use_container_width=True):
            st.session_state.page = "login"
            st.rerun()
    with c2:
        if st.button("📈 查詢歷史區間趨勢", use_container_width=True):
            st.session_state.page = "query_history"
            st.rerun()
    with c3:
        if st.button("🚨 查看 NG 與變化點", use_container_width=True):
            st.session_state.page = "ng_summary"
            st.rerun()


# ==========================================
# 5. 歷史數據與區間趨勢查詢頁面（完整保留 Cp/Cpk/Pp/Ppk 公式備註與圖表）
# ==========================================
elif st.session_state.page == "query_history":
    st.title("📈 歷史數據與區間趨勢查詢")
    lines = get_available_lines()
    if not lines:
        st.warning("⚠️ 尚無產線規格資料，請先至「⚙️ 規格表與示意圖管理」同步或上傳。")
    else:
        q_line = st.selectbox("選擇產線", lines, key="q_line")
        models = get_available_models(q_line)
        q_model = st.selectbox("選擇機種", models, key="q_model")
        q_assemblies = get_model_assemblies(q_line, q_model)
        q_assembly = st.selectbox("選擇組合", q_assemblies, key="q_assembly")

        df_all_m = fetch_history_from_supabase(q_line, q_model, q_assembly)
        if df_all_m.empty:
            st.info("ℹ️ 此產線 / 機種 / 組合目前在雲端資料庫尚無任何巡檢紀錄。")
        else:
            df_all_m["_item_label"] = df_all_m["項次編號"].astype(str) + "_" + df_all_m["項次名稱"].astype(str)

            def item_sort_key(g_key):
                m = re.search(r"^(\d+)", g_key)
                main_no = int(m.group(1)) if m else 999
                sub_m = re.search(r"^\d+-(\d+)", g_key)
                sub_no = int(sub_m.group(1)) if sub_m else 0
                return (main_no, sub_no, g_key)

            item_options = sorted(df_all_m["_item_label"].unique().tolist(), key=item_sort_key)
            q_item_group = st.selectbox("選擇檢驗項目", item_options, key="q_item_lbl")
            target_item_no = q_item_group.split("_", 1)[0].strip()

            df_history = df_all_m[df_all_m["_item_label"] == q_item_group].copy()
            sort_cols = [c for c in ["指定檢驗日期", "時段", "檢驗時間"] if c in df_history.columns]
            if sort_cols:
                df_history = df_history.sort_values(by=sort_cols, ascending=True).reset_index(drop=True)

            min_d = pd.to_datetime(df_history["指定檢驗日期"].min()).date()
            max_d = pd.to_datetime(df_history["指定檢驗日期"].max()).date()
            col_d1, col_d2 = st.columns(2)
            start_date = col_d1.date_input("起始日期", value=min_d)
            end_date = col_d2.date_input("結束日期", value=max_d)
            if start_date > end_date:
                st.warning("⚠️ 「起始日期」晚於「結束日期」，請重新選擇正確的日期區間。")

            all_pts = sort_point_labels(df_history["量測點序"].dropna().unique().tolist())
            selected_points = st.multiselect("🎯 選擇要顯示的量測點序", options=all_pts, default=all_pts)

            df_history["dt_parsed"] = pd.to_datetime(df_history["指定檢驗日期"]).dt.date
            filtered_df = df_history[(df_history["dt_parsed"] >= start_date) & (df_history["dt_parsed"] <= end_date)]
            if selected_points:
                filtered_df = filtered_df[filtered_df["量測點序"].isin(selected_points)]

            show_cols = [c for c in filtered_df.columns if c not in ["id", "created_at", "dt_parsed", "_item_label"]]
            st.dataframe(filtered_df[show_cols].reset_index(drop=True), use_container_width=True)

            lsl, usl = load_spec_limits(q_line, q_model, target_item_no, q_assembly)
            xlsx_bytes = build_history_excel_bytes(filtered_df[show_cols], q_item_group, lsl, usl)
            st.download_button(
                label=f"📥 下載 {q_item_group} 歷史資料與推移圖 (.xlsx)",
                data=xlsx_bytes,
                file_name=f"{q_model}_{q_item_group}_{start_date}_至_{end_date}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )

            if pd.to_numeric(filtered_df["實測值/結果"], errors="coerce").notna().sum() > 0:
                cap_title_col, cap_note_col = st.columns([4, 1.3])
                with cap_title_col:
                    st.markdown(f"#### 📐 {q_item_group} 短期 / 長期製程能力指標")
                with cap_note_col:
                    with st.popover("📐 公式備註", use_container_width=True):
                        st.markdown(
                            r"""
                            #### 1. 短期製程能力（Cp / Cpk）
                            評估**單次巡檢子組內部**的短期穩定度（依「指定檢驗日期 + 時段 + 班別」分為一組），分母使用組內標準差 $\sigma_{\text{within}}$：
                            * **情況 A｜每次巡檢有 $\ge 2$ 筆數值（多點位或抽多顆全選時）：**
                              優先計算各巡檢子組內部的變異，經自由度加權合併後除以子組修正係數 $c_4$ 估算 $\sigma_{\text{within}}$（**子組合併標準差**）。
                            * **情況 B｜每次巡檢僅有 $1$ 筆數值（單點項目，或上方只勾選單一點位查看時）：**
                              改用相鄰兩次巡檢數值差的絕對值（移動全距 $\text{MR}_i = |\bar{x}_i - \bar{x}_{i-1}|$）取平均後除以常數 $1.128$ 估算 $\sigma_{\text{within}}$（**相鄰子組移動全距**）。
                            * **計算公式：**
                              $$\text{Cp} = \frac{\text{USL} - \text{LSL}}{6\sigma_{\text{within}}},\quad \text{Cpk} = \min\left(\frac{\text{USL} - \mu}{3\sigma_{\text{within}}},\; \frac{\mu - \text{LSL}}{3\sigma_{\text{within}}}\right)$$

                            ---

                            #### 2. 長期製程績效（Pp / Ppk）
                            評估**整個篩選日期區間內**包含跨天、跨班與批次偏移後的整體表現，分母使用全部有效數值的整體樣本標準差 $s_{\text{overall}}$（分母 $n - 1$）：
                            $$\text{Pp} = \frac{\text{USL} - \text{LSL}}{6s_{\text{overall}}},\quad \text{Ppk} = \min\left(\frac{\text{USL} - \mu}{3s_{\text{overall}}},\; \frac{\mu - \text{LSL}}{3s_{\text{overall}}}\right)$$

                            ---

                            #### 3. 補充說明
                            * **單邊規格：** 若僅設定單側上限（USL）或單側下限（LSL），僅計算對應側的 `Cpk` 與 `Ppk`，`Cp` 與 `Pp` 顯示為 `—`。
                            * **判讀參考：** 一般常以 $\ge 1.33$ 為良好、$1.00 \sim 1.33$ 需持續監控、$< 1.00$ 表示已超出規格容許範圍。
                            """
                        )

                cap_res = compute_short_long_capability(filtered_df, lsl=lsl, usl=usl)

                def fmt_idx(v):
                    return f"{v:.2f}" if v is not None else "—"

                r1, r2, r3 = st.columns(3)
                r1.metric("有效樣本數", f"{cap_res['n']}")
                r2.metric("平均值", f"{cap_res['mean']:.3f}" if cap_res["mean"] is not None else "—")
                r3.metric("巡檢子組數", f"{cap_res['subgroup_count']}")
                c1, c2, c3, c4 = st.columns(4)
                c1.metric("短期 Cp", fmt_idx(cap_res["cp"]))
                c2.metric("短期 Cpk", fmt_idx(cap_res["cpk"]))
                c3.metric("長期 Pp", fmt_idx(cap_res["pp"]))
                c4.metric("長期 Ppk", fmt_idx(cap_res["ppk"]))
                if cap_res["note"]:
                    st.caption(f"ℹ️ {cap_res['note']}（項次編號：`{target_item_no or '無'}`）")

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
                    spec_info_html += f"ℹ️ 此項目未設定數值型規格上下限（項次編號：`{target_item_no or '無'}`）"
                spec_info_html += "</div>"
                st.markdown(spec_info_html, unsafe_allow_html=True)

                chart_data = filtered_df.copy()
                chart_data["實測值/結果"] = pd.to_numeric(chart_data["實測值/結果"], errors="coerce")
                chart_data["時間序"] = chart_data["指定檢驗日期"].astype(str) + " " + chart_data["時段"].apply(lambda x: "(上)" if "上午" in str(x) else "(下)")
                melted_df = chart_data.dropna(subset=["實測值/結果"])

                if not melted_df.empty:
                    ext_cats = melted_df["時間序"].unique().tolist()
                    active_pts = sort_point_labels(selected_points if selected_points else melted_df["量測點序"].dropna().unique().tolist())
                    colors = [f"#{c}" for c in get_distinct_point_colors(len(active_pts))]
                    y_scale = alt.Scale(zero=False)

                    base = alt.Chart(melted_df).encode(
                        x=alt.X("時間序:N", title="檢驗時間序", sort=ext_cats),
                        y=alt.Y("實測值/結果:Q", title="實測數值", scale=y_scale),
                        color=alt.Color("量測點序:N", title="量測點序", scale=alt.Scale(domain=active_pts, range=colors)),
                    )
                    layers = [base.mark_line(point=True)]

                    if show_history_labels:
                        layers.append(
                            base.mark_text(align="left", baseline="middle", dx=7, dy=-7, fontSize=11).encode(text="實測值/結果:Q")
                        )
                    if has_usl:
                        u_df = pd.DataFrame({"時間序": ext_cats, "limit": [float(usl)] * len(ext_cats), "limit_label": [f"USL ({usl})"] * len(ext_cats)})
                        layers.append(alt.Chart(u_df).mark_line(color="#d90429", strokeDash=[6, 4], strokeWidth=2).encode(x=alt.X("時間序:N", sort=ext_cats), y=alt.Y("limit:Q", scale=y_scale)))
                        layers.append(alt.Chart(u_df.iloc[[0]]).mark_text(align="left", baseline="bottom", dx=4, dy=-4, color="#d90429", fontWeight="bold", fontSize=11).encode(x=alt.X("時間序:N", sort=ext_cats), y=alt.Y("limit:Q", scale=y_scale), text="limit_label:N"))
                    if has_lsl:
                        l_df = pd.DataFrame({"時間序": ext_cats, "limit": [float(lsl)] * len(ext_cats), "limit_label": [f"LSL ({lsl})"] * len(ext_cats)})
                        layers.append(alt.Chart(l_df).mark_line(color="#d90429", strokeDash=[6, 4], strokeWidth=2).encode(x=alt.X("時間序:N", sort=ext_cats), y=alt.Y("limit:Q", scale=y_scale)))
                        layers.append(alt.Chart(l_df.iloc[[0]]).mark_text(align="left", baseline="top", dx=4, dy=6, color="#d90429", fontWeight="bold", fontSize=11).encode(x=alt.X("時間序:N", sort=ext_cats), y=alt.Y("limit:Q", scale=y_scale), text="limit_label:N"))

                    dynamic_width = max(650, len(ext_cats) * 55)
                    st.altair_chart(alt.layer(*layers).properties(width=dynamic_width, height=400).interactive(), use_container_width=True)

    st.markdown("---")
    if st.button("↩️ 返回登入頁面", use_container_width=True):
        st.session_state.page = "login"
        st.rerun()


# ==========================================
# 6. NG 異常與變化點總覽頁面（完整保留統計卡、篩選與匯出）
# ==========================================
elif st.session_state.page == "ng_summary":
    st.title("🚨 NG 異常與變化點總覽")
    st.caption("自由選擇起始與結束日期，彙整各產線/機種的 NG 與變化點並一鍵匯出 Excel。")

    today_obj = datetime.date.today()
    col_d1, col_d2, col_ref = st.columns([2, 2, 1.2])
    with col_d1:
        ng_start_date = st.date_input("起始日期", value=today_obj.replace(day=1), key="ng_start_date")
    with col_d2:
        ng_end_date = st.date_input("結束日期", value=today_obj, key="ng_end_date")
    with col_ref:
        st.markdown("<div style='height: 28px;'></div>", unsafe_allow_html=True)
        if st.button("🔄 重新讀取", use_container_width=True):
            st.rerun()

    if ng_start_date > ng_end_date:
        st.warning("⚠️ 「起始日期」晚於「結束日期」，系統已自動以兩者之間較早至較晚的日期範圍彙整。")

    d_start_actual = min(ng_start_date, ng_end_date)
    d_end_actual = max(ng_start_date, ng_end_date)
    range_label = f"{d_start_actual} ~ {d_end_actual}"
    file_range_tag = f"{d_start_actual}_至_{d_end_actual}"

    entries = collect_ng_and_changes_from_supabase(d_start_actual, d_end_actual)
    if not entries:
        st.info("此日期區間內目前尚無任何雲端巡檢紀錄。")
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
            if not show_all_models and not (ng_list or chg_list):
                continue

            combined_rows = []
            raw_export_items = []
            for r in ng_list:
                row_disp = {
                    "檢驗日期": r["檢驗日期"], "類型": "🔴 NG", "時段/班別": r["時段/班別"],
                    "項次": r["項次"], "點序": r["量測點序"], "實測值": r["實測值"],
                    "備註": r["異常備註"], "人員": r["檢驗人員"],
                }
                combined_rows.append(row_disp)
                raw_export_items.append(("NG", row_disp))
            for r in chg_list:
                row_disp = {
                    "檢驗日期": r["檢驗日期"], "類型": "🟡 變化點", "時段/班別": r["時段/班別"],
                    "項次": r["項次"], "點序": "—", "實測值": "—",
                    "備註": r["變化點備註"], "人員": r["檢驗人員"],
                }
                combined_rows.append(row_disp)
                raw_export_items.append(("變化點", row_disp))

            if kw_clean:
                title_match = kw_clean in entry["title"].lower()
                if not title_match:
                    filtered_pairs = [(t, d) for t, d in raw_export_items if any(kw_clean in str(v).lower() for v in d.values())]
                    raw_export_items = filtered_pairs
                    combined_rows = [d for _, d in filtered_pairs]
                if not title_match and not combined_rows:
                    continue

            asm_export = entry["assembly"] if entry["assembly"] != DEFAULT_ASSEMBLY_LABEL else "單一規格"
            if raw_export_items:
                for t_plain, row_d in raw_export_items:
                    export_rows.append({
                        "檢驗日期": row_d["檢驗日期"], "產線": entry["line"], "機種": entry["model"],
                        "組合": asm_export, "類型": t_plain, "時段/班別": row_d["時段/班別"],
                        "項次": row_d["項次"], "點序": row_d["點序"], "實測值": row_d["實測值"],
                        "備註": row_d["備註"], "人員": row_d["人員"],
                    })
            elif show_all_models:
                export_rows.append({
                    "檢驗日期": range_label, "產線": entry["line"], "機種": entry["model"],
                    "組合": asm_export, "類型": "無異常", "時段/班別": "—", "項次": "—",
                    "點序": "—", "實測值": "—", "備註": f"{range_label} 無 NG 異常與變化點備註", "人員": "—",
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
            st.download_button(
                label=f"📥 匯出 {range_label} NG 與變化點總覽 (.xlsx)",
                data=build_ng_summary_excel_bytes(export_rows),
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


# ==========================================
# 7. 規格表與量測示意圖管理頁面（雲端上傳）
# ==========================================
elif st.session_state.page == "spec_admin":
    st.title("⚙️ 規格表與示意圖管理（雲端同步）")
    admin_pwd = st.text_input("管理員密碼", type="password", placeholder="預設為 1234")

    tab_spec, tab_img = st.tabs(["📊 上傳規格表 Excel", "🖼️ 上傳量測示意圖"])

    with tab_spec:
        st.markdown("#### 🚀 一鍵批次同步（推薦）")
        st.caption("自動掃描專案內 `raw data/<產線名稱>/規格表.xlsx`，一次寫入或覆蓋所有產線規格。")
        if st.button("🔄 一鍵掃描 raw data 同步全部規格表", type="primary", use_container_width=True):
            if admin_pwd != "1234":
                st.error("⚠️ 管理員密碼錯誤。")
            else:
                with st.spinner("正在掃描 raw data 並同步至 Supabase..."):
                    ok, logs = sync_all_specs_from_raw_data("raw data")
                for line_log in logs:
                    if line_log.startswith("✅"):
                        st.success(line_log)
                    elif line_log.startswith("⚠️"):
                        st.warning(line_log)
                    else:
                        st.error(line_log)

        st.markdown("---")
        st.markdown("#### 📄 單獨上傳單一產線 Excel")
        st.caption("在電腦改好 規格表.xlsx 後直接上傳，所有手機重整網頁即同步更新。")
        target_line = st.text_input("產線名稱", placeholder="例如：ERC、AKC、Halla")
        uploaded_spec = st.file_uploader("選擇 規格表.xlsx", type=["xlsx"])
        if st.button("📤 上傳並覆蓋更新規格", type="primary", use_container_width=True):
            if admin_pwd != "1234":
                st.error("⚠️ 管理員密碼錯誤。")
            elif not target_line.strip() or uploaded_spec is None:
                st.warning("⚠️ 請輸入產線名稱並選擇 規格表.xlsx。")
            else:
                with st.spinner("正在寫入 Supabase ipqc_specs..."):
                    ok, msg = upload_spec_excel_to_supabase(uploaded_spec, target_line)
                st.success(f"✅ {msg}") if ok else st.error(f"❌ {msg}")

    with tab_img:
        st.caption("上傳後的圖片會存入 Supabase Storage `ipqc-images`，填寫頁面會自動顯示（會自動建立多層資料夾）。")
        img_line = st.text_input("產線名稱（圖片路徑）", value="ERC")
        img_model = st.text_input("機種名稱（圖片路徑）", value="BLM223")
        img_asm = st.text_input("組合名稱（若無可留空）", value="")
        img_item_no = st.text_input("項次編號", placeholder="例如：1")
        uploaded_img = st.file_uploader("選擇示意圖檔案", type=["png", "jpg", "jpeg", "webp"])
        if st.button("🖼️ 上傳示意圖", type="primary", use_container_width=True):
            if admin_pwd != "1234":
                st.error("⚠️ 管理員密碼錯誤。")
            elif not img_line.strip() or not img_model.strip() or not img_item_no.strip() or uploaded_img is None:
                st.warning("⚠️ 請填寫產線、機種、項次編號並選擇圖片。")
            else:
                ext = os.path.splitext(uploaded_img.name)[1].lower() or ".png"
                if img_asm.strip():
                    dest_path = f"{img_line.strip()}/{img_model.strip()}/{img_asm.strip()}/item_{img_item_no.strip()}{ext}"
                else:
                    dest_path = f"{img_line.strip()}/{img_model.strip()}/item_{img_item_no.strip()}{ext}"
                try:
                    sb = get_supabase_client()
                    sb.storage.from_(SUPABASE_IMAGE_BUCKET).upload(
                        dest_path,
                        uploaded_img.getvalue(),
                        file_options={"content-type": uploaded_img.type or "image/png", "upsert": "true"},
                    )
                    st.success(f"✅ 上傳成功！路徑：`{dest_path}`")
                except Exception as e:
                    st.error(f"❌ 上傳失敗：{e}")

    st.markdown("---")
    if st.button("↩️ 返回登入頁面", use_container_width=True):
        st.session_state.page = "login"
        st.rerun()