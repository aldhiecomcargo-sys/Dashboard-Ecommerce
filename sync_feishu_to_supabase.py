#!/usr/bin/env python3
"""
Sinkronisasi Data dari Feishu Online Sheets (3 Tab Gabungan: Trend_Efficiency_Data,
Penalty_Data, Volume_Data — atau 4 Tab Lama: Trend_Data, Efficiency_Data, Penalty_Data, Volume_Data)
ke Supabase (chunked format v5) untuk Dashboard E-Commerce J&T Cargo.

1) Tarik langsung dari Feishu Online Sheets (Spreadsheet Token default: Oi4vsCckDhxQbDtrlCLlSBnHgjA):
   Set env FEISHU_APP_ID dan FEISHU_APP_SECRET, lalu jalankan:
     python sync_feishu_to_supabase.py --feishu-sheet Oi4vsCckDhxQbDtrlCLlSBnHgjA

2) Atau dari file Excel lokal (.xlsx) hasil download:
     python sync_feishu_to_supabase.py "Template_Import_Dashboard_E-Commerce.xlsx"

Dependensi opsional untuk Excel: pip install openpyxl
(Untuk --feishu-sheet murni memakai Python standard library, tanpa library tambahan!)
"""

import argparse
import concurrent.futures
import datetime as dt
import json
import os
import tempfile
import urllib.error
import urllib.parse
import urllib.request
from collections import defaultdict

SUPABASE_URL = os.environ.get("SUPABASE_URL", "https://pdjrbzyvddhbtithhrxj.supabase.co")
SUPABASE_KEY = os.environ.get("SUPABASE_KEY", "sb_publishable_AoPAo-fU6AUYXP2xmDuHAg_xTzApnKG")
SUPABASE_TABLE = os.environ.get("SUPABASE_TABLE", "dashboard_snapshots")
ROW_ID = os.environ.get("SUPABASE_ROW_ID", "latest_e_commerce")
CHUNK_SIZE = 12000

FEISHU_DOMAIN = os.environ.get("FEISHU_DOMAIN", "https://open.larksuite.com").rstrip("/")
FEISHU_APP_ID = os.environ.get("FEISHU_APP_ID", "")
FEISHU_APP_SECRET = os.environ.get("FEISHU_APP_SECRET", "")
DEFAULT_SPREADSHEET_TOKEN = "Oi4vsCckDhxQbDtrlCLlSBnHgjA"


def _unwrap_cell(v):
    """Ubah nilai sel kompleks dari Feishu API (list/dict rich-text/link/mention) menjadi teks/angka datar."""
    if isinstance(v, list):
        parts = [_unwrap_cell(x) for x in v]
        return " ".join(str(p).strip() for p in parts if p not in (None, "")).strip()
    if isinstance(v, dict):
        t = str(v.get("type") or "").strip()
        # Jika Feishu mengembalikan placeholder #UNSUPPORT VALUE saat UnformattedValue, tandai sentinel
        if t.upper() in ("#UNSUPPORT VALUE", "UNSUPPORT VALUE"):
            return "__FEISHU_UNSUPPORT__"
        for k in ("text", "name", "value", "label", "link"):
            if v.get(k) not in (None, ""):
                return _unwrap_cell(v[k])
        return ""
    return v


def _is_unsupport_cell(v):
    if isinstance(v, dict):
        t = str(v.get("type") or "").upper()
        if "UNSUPPORT" in t:
            return True
    s = str(v or "")
    return "#UNSUPPORT VALUE" in s or "__FEISHU_UNSUPPORT__" in s


def norm_date(v):
    v = _unwrap_cell(v)
    if v is None or v == "" or _is_unsupport_cell(v):
        return ""
    if isinstance(v, (dt.datetime, dt.date)):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, (int, float)) and 20000 < float(v) < 90000:
        base = dt.datetime(1899, 12, 30) + dt.timedelta(days=int(float(v) + 1e-7))
        return base.strftime("%Y-%m-%d")
    s = str(v).strip()
    if not s:
        return ""
    if s.replace(".", "", 1).isdigit():
        num = float(s)
        if 20000 < num < 90000:
            base = dt.datetime(1899, 12, 30) + dt.timedelta(days=int(num + 1e-7))
            return base.strftime("%Y-%m-%d")
    if len(s) >= 10 and s[4] == "-" and s[7] == "-":
        return s[:10]
    # Tangani format D/M/YYYY atau DD/MM/YYYY vs M/D/YYYY atau MM/DD/YYYY (mis. 12/15/2026)
    s_date = s.split(" ")[0].strip()
    m_sep = None
    for sep in ("/", "-"):
        parts = s_date.split(sep)
        if len(parts) == 3 and all(p.isdigit() for p in parts):
            m_sep = (int(parts[0]), int(parts[1]), int(parts[2]))
            break
    if m_sep:
        p1, p2, p3 = m_sep
        if p1 > 1000:  # YYYY-MM-DD / YYYY/MM/DD
            try:
                return dt.date(p1, p2, p3).strftime("%Y-%m-%d")
            except Exception:
                pass
        elif p3 > 1000:
            # Jika angka kedua > 12 (mis. 12/15/2026), jelas formatnya MM/DD/YYYY
            if p2 > 12 and 1 <= p1 <= 12:
                try:
                    return dt.date(p3, p1, p2).strftime("%Y-%m-%d")
                except Exception:
                    pass
            # Selain itu utamakan DD-MM-YYYY / DD/MM/YYYY
            try:
                return dt.date(p3, p2, p1).strftime("%Y-%m-%d")
            except Exception:
                try:
                    return dt.date(p3, p1, p2).strftime("%Y-%m-%d")
                except Exception:
                    pass
    for fmt in ("%d-%m-%Y", "%d/%m/%Y", "%m/%d/%Y", "%m-%d-%Y", "%Y/%m/%d"):
        try:
            return dt.datetime.strptime(s_date, fmt).strftime("%Y-%m-%d")
        except Exception:
            pass
    return s[:10]


def norm_plat(v, default="Unknown Platform"):
    v = _unwrap_cell(v)
    if v is None or _is_unsupport_cell(v):
        return default
    s = str(v).strip()
    if not s or s.lower() in ("nan", "none", "null"):
        return default
    low = s.lower()
    if low == "shopee":
        return "Shopee"
    if low == "tiktok":
        return "TikTok"
    if low == "lazada":
        return "Lazada"
    if low == "blibli":
        return "Blibli"
    if low == "tokopedia":
        return "Tokopedia"
    if "paket e-commerce" in low or "电商件" in s:
        return "Paket E-commerce 电商件"
    return s


def norm_str(v, default=""):
    v = _unwrap_cell(v)
    if v is None or _is_unsupport_cell(v):
        return default
    s = " ".join(str(v).strip().split())
    if not s or s.lower() in ("nan", "none", "null", "#n/a", "#ref!", "#value!", "#name?"):
        return default
    return s


def norm_num(v):
    v = _unwrap_cell(v)
    if v is None or v == "" or _is_unsupport_cell(v):
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(" ", "")
    if not s:
        return 0.0
    # Tangani format angka lokal Indonesia / desimal koma (mis. "0,5" atau "0,33") vs pemisah ribuan (mis. "1,234")
    if "," in s and "." not in s:
        parts = s.split(",")
        if len(parts) == 2 and len(parts[1]) != 3:
            s = parts[0] + "." + parts[1]
        else:
            s = s.replace(",", "")
    else:
        s = s.replace(",", "")
    try:
        return float(s)
    except Exception:
        return 0.0


def norm_kat(v, default="Lainnya 其他"):
    s = norm_str(v, default)
    low = s.lower()
    if "broken" in low or "破损" in s:
        return "Broken 破损"
    if "stuck" in low or "卡住" in s:
        return "Stuck 卡住"
    if "fake" in low or "虚假" in s:
        return "Fake Scan 虚假扫描"
    return s


def feishu_json(url, method="GET", body=None, token=None):
    headers = {"Content-Type": "application/json; charset=utf-8"}
    if token:
        headers["Authorization"] = f"Bearer {token}"
    data = json.dumps(body).encode("utf-8") if body is not None else None
    req = urllib.request.Request(url, data=data, headers=headers, method=method)
    with urllib.request.urlopen(req, timeout=60) as resp:
        obj = json.loads(resp.read().decode("utf-8"))
    if obj.get("code") != 0:
        raise RuntimeError(f"Feishu API error ({url}): {obj}")
    return obj


def get_feishu_tenant_token():
    if not FEISHU_APP_ID or not FEISHU_APP_SECRET:
        raise RuntimeError("FEISHU_APP_ID dan FEISHU_APP_SECRET belum diatur.")
    res = feishu_json(
        f"{FEISHU_DOMAIN}/open-apis/auth/v3/tenant_access_token/internal",
        method="POST",
        body={"app_id": FEISHU_APP_ID, "app_secret": FEISHU_APP_SECRET},
    )
    return res["tenant_access_token"]


def iter_feishu_sheet_rows(tat, spreadsheet_token, sheet_id, max_col_letter="L", total_rows=None, batch_rows=8000):
    # Baca paralel per batch (8.000 baris sekali request, 4 worker) agar 500rb+ baris selesai 3-4x lebih cepat
    limit = total_rows or 600000
    ranges = []
    start = 1
    while start <= limit:
        end = min(start + batch_rows - 1, limit)
        ranges.append((start, end))
        start = end + 1

    def fetch_batch(se):
        s_row, e_row = se
        rng = urllib.parse.quote(f"{sheet_id}!A{s_row}:{max_col_letter}{e_row}", safe="!")
        url = (
            f"{FEISHU_DOMAIN}/open-apis/sheets/v2/spreadsheets/{spreadsheet_token}"
            f"/values/{rng}?valueRenderOption=UnformattedValue&dateTimeRenderOption=FormattedString"
        )
        res = feishu_json(url, token=tat)
        values = (res.get("data") or {}).get("valueRange", {}).get("values") or []
        if not values:
            return []
        has_unsupport = any(_is_unsupport_cell(cell) for row in values if row for cell in row)
        if has_unsupport:
            for alt_opt in ("FormattedValue", "ToString"):
                alt_url = (
                    f"{FEISHU_DOMAIN}/open-apis/sheets/v2/spreadsheets/{spreadsheet_token}"
                    f"/values/{rng}?valueRenderOption={alt_opt}&dateTimeRenderOption=FormattedString"
                )
                try:
                    alt_res = feishu_json(alt_url, token=tat)
                    alt_vals = (alt_res.get("data") or {}).get("valueRange", {}).get("values") or []
                    for r_idx, row in enumerate(values):
                        if not row or r_idx >= len(alt_vals) or not alt_vals[r_idx]:
                            continue
                        for c_idx, cell in enumerate(row):
                            if _is_unsupport_cell(cell) and c_idx < len(alt_vals[r_idx]):
                                alt_cell = alt_vals[r_idx][c_idx]
                                if alt_cell not in (None, "") and not _is_unsupport_cell(alt_cell):
                                    row[c_idx] = alt_cell
                    if not any(_is_unsupport_cell(c) for r in values if r for c in r):
                        break
                except Exception as ex:
                    print(f"[Feishu Sheets] Peringatan fallback {alt_opt} A{s_row}:{max_col_letter}{e_row}: {ex}")
        return values

    # Proses bertahap per gelombang 4 batch paralel agar tetap berurutan dan bisa berhenti saat baris kosong
    WAVE = 4
    empty_streak = 0
    for idx in range(0, len(ranges), WAVE):
        wave_ranges = ranges[idx:idx + WAVE]
        with concurrent.futures.ThreadPoolExecutor(max_workers=WAVE) as ex:
            results = list(ex.map(fetch_batch, wave_ranges))
        stop_after_wave = False
        for (s_row, _), values in zip(wave_ranges, results):
            if not values:
                stop_after_wave = True
                break
            has_non_empty = False
            for row in values:
                if row and any(c not in (None, "") for c in row):
                    has_non_empty = True
                    empty_streak = 0
                    yield row
                else:
                    empty_streak += 1
            if not has_non_empty and empty_streak >= batch_rows:
                stop_after_wave = True
                break
            if len(values) < batch_rows and s_row > 1:
                stop_after_wave = True
                break
        if stop_after_wave:
            break


def load_rows_from_feishu_sheet(spreadsheet_token):
    tat = get_feishu_tenant_token()
    meta = feishu_json(
        f"{FEISHU_DOMAIN}/open-apis/sheets/v3/spreadsheets/{spreadsheet_token}/sheets/query",
        token=tat,
    )
    sheets = (meta.get("data") or {}).get("sheets") or []
    by_title = {str(s.get("title") or "").strip(): s for s in sheets}
    print("[Feishu Sheets] Tab ditemukan:", [s.get("title") for s in sheets])

    def read_tab(title, max_col):
        info = by_title.get(title)
        if not info:
            raise RuntimeError(f"Tab '{title}' tidak ditemukan pada Feishu Sheets {spreadsheet_token}")
        sid = info["sheet_id"]
        rc = (info.get("grid_properties") or {}).get("row_count") or 500000
        print(f"[Feishu Sheets] Membaca '{title}' (sheet_id={sid}, max_rows={rc:,}) ...")
        return iter_feishu_sheet_rows(tat, spreadsheet_token, sid, max_col_letter=max_col, total_rows=rc)

    if "Trend_Efficiency_Data" in by_title:
        return aggregate_tabs(
            trend_iter=None,
            eff_iter=None,
            pen_iter=read_tab("Penalty_Data", "L"),
            vol_iter=read_tab("Volume_Data", "F"),
            combined_te_iter=read_tab("Trend_Efficiency_Data", "H"),
            t_sheet_name="Trend_Efficiency_Data",
            e_sheet_name="Trend_Efficiency_Data",
        )
    if "Trend_Data" in by_title and "Efficiency_Data" in by_title:
        return aggregate_tabs(
            trend_iter=read_tab("Trend_Data", "F"),
            eff_iter=read_tab("Efficiency_Data", "H"),
            pen_iter=read_tab("Penalty_Data", "L"),
            vol_iter=read_tab("Volume_Data", "F"),
        )
    if "Efficiency_Data" in by_title:
        return aggregate_tabs(
            trend_iter=None,
            eff_iter=None,
            pen_iter=read_tab("Penalty_Data", "L"),
            vol_iter=read_tab("Volume_Data", "F"),
            combined_te_iter=read_tab("Efficiency_Data", "H"),
            t_sheet_name="Efficiency_Data",
            e_sheet_name="Efficiency_Data",
        )
    raise RuntimeError(
        f"Tab 'Trend_Efficiency_Data' (atau 'Trend_Data' & 'Efficiency_Data') tidak ditemukan pada Feishu Sheets {spreadsheet_token}"
    )


def load_rows_from_excel(xlsx_path):
    import openpyxl

    print(f"[Excel] Membaca {xlsx_path} ...")
    wb = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=True)
    try:
        names = set(wb.sheetnames)
        if "Trend_Efficiency_Data" in names:
            return aggregate_tabs(
                trend_iter=None,
                eff_iter=None,
                pen_iter=wb["Penalty_Data"].iter_rows(values_only=True),
                vol_iter=wb["Volume_Data"].iter_rows(values_only=True),
                combined_te_iter=wb["Trend_Efficiency_Data"].iter_rows(values_only=True),
                t_sheet_name="Trend_Efficiency_Data",
                e_sheet_name="Trend_Efficiency_Data",
            )
        if "Trend_Data" in names and "Efficiency_Data" in names:
            return aggregate_tabs(
                trend_iter=wb["Trend_Data"].iter_rows(values_only=True),
                eff_iter=wb["Efficiency_Data"].iter_rows(values_only=True),
                pen_iter=wb["Penalty_Data"].iter_rows(values_only=True),
                vol_iter=wb["Volume_Data"].iter_rows(values_only=True),
            )
        return aggregate_tabs(
            trend_iter=None,
            eff_iter=None,
            pen_iter=wb["Penalty_Data"].iter_rows(values_only=True),
            vol_iter=wb["Volume_Data"].iter_rows(values_only=True),
            combined_te_iter=wb["Efficiency_Data"].iter_rows(values_only=True),
            t_sheet_name="Efficiency_Data",
            e_sheet_name="Efficiency_Data",
        )
    finally:
        wb.close()


def aggregate_four_tabs(trend_iter, eff_iter, pen_iter, vol_iter):
    return aggregate_tabs(trend_iter, eff_iter, pen_iter, vol_iter)


def aggregate_tabs(
    trend_iter,
    eff_iter,
    pen_iter,
    vol_iter,
    combined_te_iter=None,
    t_sheet_name="Trend_Data",
    e_sheet_name="Efficiency_Data",
):
    dict_arr = []
    dict_idx = {}

    def get_id(val):
        s = str(val)
        if s not in dict_idx:
            dict_idx[s] = len(dict_arr)
            dict_arr.append(s)
        return dict_idx[s]

    t_agg = defaultdict(float)
    e_agg = defaultdict(lambda: [0.0, 0.0, 0.0])

    if combined_te_iter is not None:
        # Tab gabungan Trend_Efficiency_Data (Kolom A..H):
        # - Tren komplain menarik pure kolom F (Complaint Count)
        # - Efisiensi menarik kolom F (Complaint Count), G (Efektif Count), H (Tidak Efektif Count)
        for i, row in enumerate(combined_te_iter):
            if i == 0 or not row or row[0] is None:
                continue
            d = norm_date(row[0])
            if not d:
                continue
            area = norm_str(row[2], "Unknown Area")
            outlet = norm_str(row[4], "Unknown")
            cnt = norm_num(row[5] if len(row) > 5 else 0)
            ef = norm_num(row[6] if len(row) > 6 else 0)
            tef = norm_num(row[7] if len(row) > 7 else 0)

            t_key = (d, norm_plat(row[1]), area, norm_kat(row[3], "Lainnya 其他"), outlet)
            t_agg[t_key] += cnt

            e_key = (d, norm_plat(row[1], "Semua Platform"), area, norm_kat(row[3], "Lainnya 其他"), outlet)
            arr = e_agg[e_key]
            arr[0] += cnt
            arr[1] += ef
            arr[2] += tef
    else:
        # 1. Trend_Data
        for i, row in enumerate(trend_iter):
            if i == 0 or not row or row[0] is None:
                continue
            d = norm_date(row[0])
            if not d:
                continue
            key = (d, norm_plat(row[1]), norm_str(row[2], "Unknown Area"), norm_kat(row[3], "Lainnya 其他"), norm_str(row[4], "Unknown"))
            t_agg[key] += norm_num(row[5] if len(row) > 5 else 0)

        # 2. Efficiency_Data
        for i, row in enumerate(eff_iter):
            if i == 0 or not row or row[0] is None:
                continue
            d = norm_date(row[0])
            if not d:
                continue
            key = (d, norm_plat(row[1], "Semua Platform"), norm_str(row[2], "Unknown Area"), norm_kat(row[3], "Lainnya 其他"), norm_str(row[4], "Unknown"))
            arr = e_agg[key]
            arr[0] += norm_num(row[5] if len(row) > 5 else 0)
            arr[1] += norm_num(row[6] if len(row) > 6 else 0)
            arr[2] += norm_num(row[7] if len(row) > 7 else 0)

    # 3. Penalty_Data (simpan juga kolom A = Periode / 周期 agar bisa difilter per periode vs per tanggal)
    p_agg = defaultdict(lambda: [0.0, 0.0])
    for i, row in enumerate(pen_iter):
        if i == 0 or not row or len(row) < 10 or row[1] is None:
            continue
        d = norm_date(row[1])
        if not d:
            continue
        raw_per = norm_str(row[0], "")
        per_num = "".join(ch for ch in raw_per if ch.isdigit()) if raw_per else ""
        if per_num:
            periode = str(int(per_num))
        elif len(d) >= 7 and d[5:7].isdigit():
            periode = str(int(d[5:7]))
        else:
            periode = ""
        area = norm_str(row[4], "Unknown Area")
        pj = norm_str(row[3], "Unknown")
        l1 = norm_str(row[7], "Lainnya 其他")
        plat = norm_plat(row[9], "Unknown Platform")
        pemb = norm_num(row[10] if len(row) > 10 else 0)
        nom = norm_num(row[11] if len(row) > 11 else 0)
        arr = p_agg[(d, area, pj, l1, plat, periode)]
        arr[0] += pemb
        arr[1] += nom

    # 4. Volume_Data
    v_agg = defaultdict(float)
    for i, row in enumerate(vol_iter):
        if i == 0 or not row or len(row) < 6 or row[2] is None:
            continue
        d = norm_date(row[2])
        if not d:
            continue
        vol = norm_num(row[4])
        if vol <= 0:
            continue
        area = norm_str(row[1], "Unknown Area")
        plat = norm_plat(row[5], "Paket E-commerce 电商件")
        v_agg[(d, area, plat)] += vol

    t_list = [[d, get_id(pl), get_id(ar), get_id(ka), get_id(ou), round(c, 2) if c % 1 else int(c)]
              for (d, pl, ar, ka, ou), c in sorted(t_agg.items())]
    e_list = [[d, get_id(pl), get_id(ar), get_id(ka), get_id(ou),
               int(round(a[0])), int(round(a[1])), int(round(a[2]))]
              for (d, pl, ar, ka, ou), a in sorted(e_agg.items())]
    p_list = [[d, get_id(ar), get_id(pj), get_id(l1), get_id(pl), round(a[0], 4), round(a[1], 2), per]
              for (d, ar, pj, l1, pl, per), a in sorted(p_agg.items())]
    vol_list = [[d, get_id(ar), get_id(pl), round(v, 2) if v % 1 else int(v)]
                for (d, ar, pl), v in sorted(v_agg.items())]

    now_iso = dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    m_meta = {}
    for d, *_ in t_list:
        ym = d[:7]
        if ym not in m_meta:
            m_meta[ym] = {"isFinal": False, "rows": 0}
        m_meta[ym]["rows"] += 1

    print(f"[Agregasi] Trend={len(t_list):,} | Eff={len(e_list):,} | Penalty={len(p_list):,} | Volume={len(vol_list):,} | Dict={len(dict_arr):,}")
    return {
        "v": 5,
        "exportedAt": now_iso,
        "dict": dict_arr,
        "t": t_list,
        "e": e_list,
        "p": p_list,
        "vol": vol_list,
        "m": m_meta,
        "s": {"t": t_sheet_name, "e": e_sheet_name, "p": "Penalty_Data", "vol": "Volume_Data"},
    }


def sb_post(row_id, payload_obj, row_count, exported_at):
    endpoint = f"{SUPABASE_URL}/rest/v1/{SUPABASE_TABLE}?on_conflict=id"
    headers = {
        "apikey": SUPABASE_KEY,
        "Content-Type": "application/json",
        "Prefer": "resolution=merge-duplicates,return=minimal",
    }
    if not SUPABASE_KEY.startswith("sb_"):
        headers["Authorization"] = f"Bearer {SUPABASE_KEY}"
    body = json.dumps([{
        "id": row_id,
        "payload": payload_obj,
        "row_count": row_count,
        "updated_at": exported_at,
    }], ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    req = urllib.request.Request(endpoint, data=body, headers=headers, method="POST")
    with urllib.request.urlopen(req, timeout=60) as resp:
        if resp.status not in (200, 201, 204):
            raise RuntimeError(f"HTTP {resp.status}")


def upload_v5_chunked(snap):
    exported_at = snap["exportedAt"]
    chunks = []
    for prefix, key in (("t", "t"), ("e", "e"), ("p", "p"), ("vol", "vol")):
        arr = snap[key]
        for idx, i in enumerate(range(0, len(arr), CHUNK_SIZE)):
            part_id = f"{ROW_ID}__{prefix}_{idx}"
            part_arr = arr[i:i + CHUNK_SIZE]
            chunks.append((part_id, {"v": 4, key: part_arr}, len(part_arr)))

    total = len(chunks) + 1
    part_ids = [pid for pid, _, _ in chunks]
    print(f"[Supabase] Mengunggah {len(chunks)} bagian secara paralel (6 worker) ...")
    with concurrent.futures.ThreadPoolExecutor(max_workers=6) as ex:
        futs = {ex.submit(sb_post, pid, obj, cnt, exported_at): (pid, cnt) for pid, obj, cnt in chunks}
        done = 0
        for fut in concurrent.futures.as_completed(futs):
            pid, cnt = futs[fut]
            fut.result()
            done += 1
            if done % 15 == 0 or done == len(chunks):
                print(f"[Supabase] Progres upload: {done}/{total} ({pid}) ...")

    manifest = {
        "v": 4,
        "chunked": True,
        "exportedAt": exported_at,
        "dict": snap["dict"],
        "partIds": part_ids,
        "m": snap["m"],
        "s": snap["s"],
    }
    total_rows = len(snap["t"]) + len(snap["e"]) + len(snap["p"]) + len(snap["vol"])
    print(f"[Supabase] Upload manifest {ROW_ID} ({total_rows:,} total grup) ...")
    sb_post(ROW_ID, manifest, total_rows, exported_at)
    print(f"[SUKSES] Semua 4 tab berhasil disinkronkan ke Supabase pada {exported_at}!")


def main():
    parser = argparse.ArgumentParser(description="Sync 4-tab Feishu Sheets / Excel ke Supabase")
    parser.add_argument("excel", nargs="?", help="Path file Excel 4 tab (.xlsx)")
    parser.add_argument("--feishu-sheet", default="", help="Spreadsheet token Feishu Sheets (misal Oi4vsCckDhxQbDtrlCLlSBnHgjA)")
    parser.add_argument("--export-json", default="", help="Simpan juga ke file JSON lokal (opsional)")
    args = parser.parse_args()

    if args.excel:
        snap = load_rows_from_excel(args.excel)
    else:
        token = args.feishu_sheet or os.environ.get("FEISHU_SPREADSHEET_TOKEN") or DEFAULT_SPREADSHEET_TOKEN
        snap = load_rows_from_feishu_sheet(token)

    if args.export_json:
        with open(args.export_json, "w", encoding="utf-8") as f:
            json.dump(snap, f, ensure_ascii=False, separators=(",", ":"))
        print(f"[JSON] Disimpan ke {args.export_json}")
    upload_v5_chunked(snap)


if __name__ == "__main__":
    main()
