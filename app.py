# -*- coding: utf-8 -*-
"""
Backend FastAPI cho Phần mềm Tra cứu Mác Thép & Gang Nội bộ Công ty Đúc
Dữ liệu nền: Key to Steel v2005.11 (40.163 mác quốc tế) + Mác nội bộ Công ty.
"""

import hashlib
import io
import json
import os
import re
import secrets
import sqlite3
from collections import defaultdict
from datetime import datetime
from typing import Dict, List, Optional

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from fastapi import Depends, FastAPI, File, Header, HTTPException, Query, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "kts_database.db")
SAMPLE_DB_PATH = os.path.join(BASE_DIR, "sample_rack.db")
STATIC_DIR = os.path.join(BASE_DIR, "static")
JS_DIR = os.path.join(BASE_DIR, "js")
DATA_DIR = os.path.join(BASE_DIR, "data")
ADMIN_CONFIG_PATH = os.path.join(BASE_DIR, "admin_config.json")
# Mặc định mật khẩu Admin là: vico@2026 (SHA-256: ee2b60d43958c518f1dc1dca3722f88d2269610e13a19317b6b17e0e71746273)
DEFAULT_ADMIN_HASH = hashlib.sha256(
    os.environ.get("VICO_ADMIN_PASSWORD", "vico@2026").encode("utf-8")
).hexdigest()
# Mặc định mã PIN KCS/Xưởng là: 123456 (SHA-256: 8d969eef6ecad3c29a3a629280e686cf0c3f5d5a86aff3ca12020c923adc6c92)
DEFAULT_KCS_PIN_HASH = hashlib.sha256(
    os.environ.get("VICO_KCS_PIN", "123456").encode("utf-8")
).hexdigest()
ACTIVE_ADMIN_TOKENS = set()
ACTIVE_KCS_TOKENS = set()


def load_admin_config() -> dict:
    if os.path.exists(ADMIN_CONFIG_PATH):
        try:
            with open(ADMIN_CONFIG_PATH, "r", encoding="utf-8") as f:
                data = json.load(f)
                if isinstance(data, dict):
                    return data
        except Exception:
            pass
    return {}


def save_admin_config(updates: dict):
    cfg = load_admin_config()
    cfg.update(updates)
    cfg["updated_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with open(ADMIN_CONFIG_PATH, "w", encoding="utf-8") as f:
        json.dump(cfg, f, indent=2)


def get_admin_password_hash() -> str:
    return load_admin_config().get("password_hash") or DEFAULT_ADMIN_HASH


def save_admin_password_hash(new_hash: str):
    save_admin_config({"password_hash": new_hash})


def get_kcs_pin_hash() -> str:
    return load_admin_config().get("kcs_pin_hash") or DEFAULT_KCS_PIN_HASH


def save_kcs_pin_hash(new_hash: str):
    save_admin_config({"kcs_pin_hash": new_hash})


def verify_admin(x_admin_token: Optional[str] = Header(None)):
    if not x_admin_token or x_admin_token not in ACTIVE_ADMIN_TOKENS:
        raise HTTPException(
            status_code=403,
            detail="Từ chối truy cập: Chỉ Quản trị viên (Admin chuyên trách) mới có quyền thực hiện thao tác này.",
        )
    return True


def verify_kcs_or_admin(
    x_admin_token: Optional[str] = Header(None),
    x_kcs_token: Optional[str] = Header(None),
):
    if x_admin_token and x_admin_token in ACTIVE_ADMIN_TOKENS:
        return "admin"
    if x_kcs_token and x_kcs_token in ACTIVE_KCS_TOKENS:
        return "kcs"
    raise HTTPException(
        status_code=403,
        detail="Từ chối truy cập: Vui lòng mở khóa mã PIN KCS/Xưởng hoặc đăng nhập Admin để nhập/sửa mẫu.",
    )

app = FastAPI(
    title="Hệ thống Tra cứu Mác Thép & Gang - Công ty Đúc",
    version="1.0.0",
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)


def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def get_sample_db():
    conn = sqlite3.connect(SAMPLE_DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def ensure_sample_rack_tables():
    conn = get_sample_db()
    try:
        cur = conn.cursor()
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS sample_rack_config (
                area_code TEXT PRIMARY KEY,
                area_name TEXT NOT NULL,
                form_title TEXT NOT NULL,
                slot_count INTEGER NOT NULL,
                paper_size TEXT NOT NULL,
                cols_per_row INTEGER NOT NULL DEFAULT 6,
                cycles_per_page INTEGER NOT NULL DEFAULT 8,
                updated_at TEXT
            )
            """
        )
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS sample_rack_logs (
                id TEXT PRIMARY KEY,
                area_code TEXT NOT NULL,
                sample_date TEXT NOT NULL,
                slot_no INTEGER NOT NULL,
                shift TEXT NOT NULL,
                cycle_no INTEGER NOT NULL DEFAULT 1,
                heat_grade TEXT DEFAULT '',
                note TEXT DEFAULT '',
                created_by TEXT DEFAULT '',
                created_at TEXT,
                updated_at TEXT,
                deleted INTEGER NOT NULL DEFAULT 0
            )
            """
        )
        cur.execute(
            "CREATE INDEX IF NOT EXISTS idx_sample_logs_area_date ON sample_rack_logs(area_code, sample_date, slot_no)"
        )

        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        defaults = [
            ("DISA", "Khu vực DISA", "BẢNG LƯU MẪU PHÂN TÍCH", 18, "A5_LANDSCAPE", 6, 1, now_str),
            ("DUC1", "Khu vực Đúc 1", "GIÁ LƯU MẪU KIỂM SOÁT", 24, "A4_PORTRAIT", 6, 8, now_str),
        ]
        for row in defaults:
            cur.execute(
                """
                INSERT OR IGNORE INTO sample_rack_config (
                    area_code, area_name, form_title, slot_count, paper_size,
                    cols_per_row, cycles_per_page, updated_at
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                """,
                row,
            )
        conn.commit()
    finally:
        conn.close()


def normalize_code(text: str) -> str:
    if not text:
        return ""
    return re.sub(r"[^A-Z0-9]", "", text.upper())


# --- Pydantic Models ---
class ChemElementInput(BaseModel):
    element: str
    c_min: Optional[float] = None
    c_max: Optional[float] = None
    c_approx: Optional[float] = None
    internal_min: Optional[float] = None
    internal_max: Optional[float] = None
    c_text: Optional[str] = ""


class MechPropInput(BaseModel):
    dimen: Optional[str] = ""
    y_min: Optional[float] = None
    y_max: Optional[float] = None
    t_min: Optional[float] = None
    t_max: Optional[float] = None
    e_min: Optional[float] = None
    i_min: Optional[float] = None
    hardness: Optional[str] = ""


class InternalMaterialPayload(BaseModel):
    material: str
    internal_code: Optional[str] = ""
    standard: Optional[str] = "NOI_BO"
    country: Optional[str] = "Việt Nam (Nội bộ Công ty)"
    grp_code: Optional[int] = 6
    subgroup: Optional[str] = ""
    subgroup_desc: Optional[str] = ""
    comment: Optional[str] = ""
    application: Optional[str] = ""
    product_form: Optional[str] = ""
    heat_treatment: Optional[str] = ""
    casting_notes: Optional[str] = ""
    equivalent_vk_key: Optional[int] = None
    crt_num: Optional[int] = None
    chem: List[ChemElementInput] = []
    mech: List[MechPropInput] = []


class SpectrometerRequest(BaseModel):
    elements: Dict[str, float]
    tolerance_pct: float = 15.0
    standard: Optional[str] = None
    grp_code: Optional[int] = None
    only_internal: bool = False
    limit: int = 50


# --- API Endpoints ---

@app.get("/api/meta")
def get_metadata():
    conn = get_db()
    cur = conn.cursor()

    cur.execute(
        """
        SELECT s.standard, s.country, s.is_internal, COUNT(m.vk_key) as mat_count
        FROM standards s
        LEFT JOIN materials m ON m.standard = s.standard
        GROUP BY s.standard
        ORDER BY s.is_internal DESC, mat_count DESC, s.standard ASC
        """
    )
    standards = [dict(r) for r in cur.fetchall()]

    cur.execute(
        """
        SELECT g.grp_code, g.grp_desc, g.grp_desc_vi, COUNT(m.vk_key) as mat_count
        FROM steel_groups g
        LEFT JOIN materials m ON m.grp_code = g.grp_code
        GROUP BY g.grp_code
        ORDER BY g.grp_code ASC
        """
    )
    groups = [dict(r) for r in cur.fetchall()]

    cur.execute("SELECT COUNT(*) FROM materials")
    total_materials = cur.fetchone()[0]

    cur.execute("SELECT COUNT(*) FROM materials WHERE is_internal = 1")
    internal_materials = cur.fetchone()[0]

    conn.close()
    return {
        "total_materials": total_materials,
        "internal_materials": internal_materials,
        "standards": standards,
        "steel_groups": groups,
        "common_elements": [
            "C", "Si", "Mn", "P", "S", "Cr", "Ni", "Mo", "Cu", "V", "W", "Al", "Ti", "Nb", "B", "Mg", "Co", "N"
        ],
    }


@app.get("/api/materials")
def search_materials(
    q: str = Query("", description="Từ khóa tên mác thép, mã nội bộ hoặc tiêu chuẩn"),
    standard: str = Query("", description="Lọc theo bộ tiêu chuẩn"),
    grp_code: Optional[int] = Query(None, description="Lọc theo nhóm vật liệu (1..10)"),
    only_internal: bool = Query(False, description="Chỉ hiện mác nội bộ công ty"),
    y_min: Optional[float] = Query(None, description="Giới hạn chảy tối thiểu Re (MPa)"),
    t_min: Optional[float] = Query(None, description="Độ bền kéo tối thiểu Rm (MPa)"),
    t_max: Optional[float] = Query(None, description="Độ bền kéo tối đa Rm (MPa)"),
    e_min: Optional[float] = Query(None, description="Độ giãn dài tối thiểu A (%)"),
    i_min: Optional[float] = Query(None, description="Độ dai va đập tối thiểu KV (J)"),
    hardness_q: str = Query("", description="Từ khóa độ cứng (VD: HB, HRC, 200)"),
    ht_q: str = Query("", description="Từ khóa nhiệt luyện / ứng dụng / ghi chú đúc"),
    page: int = Query(1, ge=1),
    page_size: int = Query(30, ge=5, le=2000),
):
    conn = get_db()
    cur = conn.cursor()

    where_clauses = []
    params = []

    q_clean = q.strip()
    q_norm = normalize_code(q_clean)

    if q_clean:
        where_clauses.append(
            "(m.material_norm LIKE ? OR m.material LIKE ? OR m.internal_code LIKE ? OR m.subgroup LIKE ?)"
        )
        params.extend([f"%{q_norm}%", f"%{q_clean}%", f"%{q_clean}%", f"%{q_clean}%"])

    if standard:
        where_clauses.append("m.standard = ?")
        params.append(standard)

    if grp_code is not None:
        where_clauses.append("m.grp_code = ?")
        params.append(grp_code)

    if only_internal:
        where_clauses.append("m.is_internal = 1")

    if ht_q.strip():
        hq = f"%{ht_q.strip()}%"
        where_clauses.append(
            "(m.heat_treatment LIKE ? OR m.application LIKE ? OR m.comment LIKE ? OR m.casting_notes LIKE ? OR m.subgroup_desc LIKE ?)"
        )
        params.extend([hq, hq, hq, hq, hq])

    # Lọc theo cơ tính nếu có bất kỳ điều kiện cơ tính nào
    mech_conds = []
    mech_params = []
    if y_min is not None:
        mech_conds.append("(mp.y_min >= ? OR mp.y_max >= ? OR mp.y_approx >= ?)")
        mech_params.extend([y_min, y_min, y_min])
    if t_min is not None:
        mech_conds.append("(mp.t_min >= ? OR mp.t_max >= ? OR mp.t_approx >= ?)")
        mech_params.extend([t_min, t_min, t_min])
    if t_max is not None:
        mech_conds.append("(mp.t_min <= ? OR mp.t_max <= ? OR mp.t_approx <= ?)")
        mech_params.extend([t_max, t_max, t_max])
    if e_min is not None:
        mech_conds.append("(mp.e_min >= ? OR mp.e_max >= ? OR mp.e_approx >= ?)")
        mech_params.extend([e_min, e_min, e_min])
    if i_min is not None:
        mech_conds.append("(mp.i_min >= ? OR mp.i_max >= ? OR mp.i_approx >= ?)")
        mech_params.extend([i_min, i_min, i_min])
    if hardness_q.strip():
        mech_conds.append("mp.hardness LIKE ?")
        mech_params.append(f"%{hardness_q.strip()}%")

    if mech_conds:
        sub_sql = " AND ".join(mech_conds)
        where_clauses.append(f"EXISTS (SELECT 1 FROM mech_props mp WHERE mp.vk_key = m.vk_key AND {sub_sql})")
        params.extend(mech_params)

    where_sql = ("WHERE " + " AND ".join(where_clauses)) if where_clauses else ""

    # Đếm tổng số kết quả
    cur.execute(f"SELECT COUNT(*) FROM materials m {where_sql}", params)
    total = cur.fetchone()[0]

    # Sắp xếp thông minh: Ưu tiên khớp chính xác mã chuẩn hóa -> khớp đầu chuỗi -> mác nội bộ
    order_params = []
    if q_norm:
        order_sql = """
        ORDER BY
            CASE
                WHEN m.material_norm = ? THEN 0
                WHEN m.internal_code = ? THEN 1
                WHEN m.is_internal = 1 AND m.material_norm LIKE ? THEN 2
                WHEN m.material_norm LIKE ? THEN 3
                WHEN m.is_internal = 1 THEN 4
                ELSE 5
            END,
            LENGTH(m.material) ASC,
            m.material ASC
        """
        order_params = [q_norm, q_clean.upper(), f"{q_norm}%", f"{q_norm}%"]
    else:
        order_sql = "ORDER BY m.is_internal DESC, m.material ASC"

    offset = (page - 1) * page_size
    sql = f"""
        SELECT
            m.vk_key, m.material, m.standard, m.country, m.grp_code,
            g.grp_desc_vi, m.subgroup, m.subgroup_desc,
            m.chem_preview, m.mech_preview,
            m.is_internal, m.internal_code, m.casting_notes
        FROM materials m
        LEFT JOIN steel_groups g ON g.grp_code = m.grp_code
        {where_sql}
        {order_sql}
        LIMIT ? OFFSET ?
    """
    cur.execute(sql, params + order_params + [page_size, offset])
    items = [dict(r) for r in cur.fetchall()]

    conn.close()
    return {
        "total": total,
        "page": page,
        "page_size": page_size,
        "items": items,
    }


@app.get("/api/materials/{vk_key}")
def get_material_detail(vk_key: int):
    conn = get_db()
    cur = conn.cursor()

    cur.execute(
        """
        SELECT m.*, g.grp_desc, g.grp_desc_vi
        FROM materials m
        LEFT JOIN steel_groups g ON g.grp_code = m.grp_code
        WHERE m.vk_key = ?
        """,
        (vk_key,),
    )
    row = cur.fetchone()
    if not row:
        conn.close()
        raise HTTPException(status_code=404, detail="Không tìm thấy mác vật liệu")

    mat = dict(row)

    # Lấy danh sách tiêu chuẩn nhánh (mat_specs)
    cur.execute(
        "SELECT * FROM mat_specs WHERE vk_key = ? ORDER BY key_num ASC",
        (vk_key,),
    )
    specs = [dict(r) for r in cur.fetchall()]
    spec_map = {s["key_num"]: s["subgroup"] for s in specs}

    # Lấy thành phần hóa học
    cur.execute(
        "SELECT * FROM chem_comp WHERE vk_key = ? ORDER BY key_num ASC, id ASC",
        (vk_key,),
    )
    chem_list = []
    for r in cur.fetchall():
        d = dict(r)
        d["subgroup"] = spec_map.get(d["key_num"], mat.get("subgroup") or "")
        chem_list.append(d)

    # Lấy cơ tính nhiệt độ thường
    cur.execute(
        "SELECT * FROM mech_props WHERE vk_key = ? ORDER BY key_num ASC, no ASC, id ASC",
        (vk_key,),
    )
    mech_list = []
    for r in cur.fetchall():
        d = dict(r)
        d["subgroup"] = spec_map.get(d["key_num"], mat.get("subgroup") or "")
        mech_list.append(d)

    # Lấy cơ tính nhiệt độ cao
    cur.execute(
        "SELECT * FROM high_temp_props WHERE vk_key = ? ORDER BY temperature ASC",
        (vk_key,),
    )
    htm_list = [dict(r) for r in cur.fetchall()]

    # Lấy hướng dẫn nhiệt luyện
    cur.execute(
        "SELECT * FROM heat_treatments WHERE vk_key = ? ORDER BY key_num ASC, id ASC",
        (vk_key,),
    )
    ht_list = []
    for r in cur.fetchall():
        d = dict(r)
        d["subgroup"] = spec_map.get(d["key_num"], mat.get("subgroup") or "")
        ht_list.append(d)

    # Lấy danh sách mác tương đương (Cross-Reference)
    cur.execute("SELECT DISTINCT crt_num FROM cross_ref WHERE vk_key = ?", (vk_key,))
    crt_nums = [r[0] for r in cur.fetchall()]

    equivalents = []
    if crt_nums:
        placeholders = ",".join(["?"] * len(crt_nums))
        cur.execute(
            f"""
            SELECT DISTINCT
                m.vk_key, m.material, m.standard, m.country,
                m.subgroup, m.chem_preview, m.mech_preview,
                m.is_internal, m.internal_code, c.crt_num
            FROM cross_ref c
            JOIN materials m ON m.vk_key = c.vk_key
            WHERE c.crt_num IN ({placeholders}) AND m.vk_key != ?
            ORDER BY
                m.is_internal DESC,
                CASE m.standard
                    WHEN 'NOI_BO' THEN 0
                    WHEN 'TCVN' THEN 1
                    WHEN 'JIS' THEN 2
                    WHEN 'ASTM' THEN 3
                    WHEN 'AISI' THEN 4
                    WHEN 'SAE' THEN 5
                    WHEN 'DIN' THEN 6
                    WHEN 'EN' THEN 7
                    WHEN 'GOST' THEN 8
                    WHEN 'GB' THEN 9
                    WHEN 'ISO' THEN 10
                    ELSE 11
                END,
                m.standard ASC,
                m.material ASC
            """,
            crt_nums + [vk_key],
        )
        seen_eq = set()
        for r in cur.fetchall():
            if r["vk_key"] not in seen_eq:
                seen_eq.add(r["vk_key"])
                equivalents.append(dict(r))

    conn.close()
    mat["specs"] = specs
    mat["chem"] = chem_list
    mat["mech"] = mech_list
    mat["high_temp"] = htm_list
    mat["heat_treatments"] = ht_list
    mat["crt_nums"] = crt_nums
    mat["equivalents"] = equivalents
    return mat


@app.post("/api/spectrometer-match")
def match_spectrometer(req: SpectrometerRequest):
    """
    Thuật toán đối sánh kết quả bắn Quang phổ (Spectrometer) tại lò nấu luyện:
    - Đầu vào: % các nguyên tố vừa phân tích (VD: C=0.21, Si=0.45, Mn=0.75, Cr=0.15...)
    - Chấm điểm từng mác thép theo mức độ nằm trong dải tiêu chuẩn [c_min, c_max] và dải nội bộ [internal_min, internal_max].
    - Phạt điểm nếu mác thép yêu cầu nguyên tố hợp kim chính (c_min >= 0.25%) mà mẫu quang phổ không có.
    """
    active_elems = {
        k.strip(): float(v)
        for k, v in req.elements.items()
        if v is not None and str(v).strip() != "" and float(v) >= 0
    }
    if not active_elems:
        raise HTTPException(status_code=400, detail="Vui lòng nhập ít nhất 1 nguyên tố hóa học")

    conn = get_db()
    cur = conn.cursor()

    # Tìm ứng viên dựa trên nguyên tố chính có hàm lượng đáng kể (ưu tiên C hoặc nguyên tố có giá trị lớn nhất)
    primary_elem = "C" if "C" in active_elems and active_elems["C"] > 0 else max(active_elems, key=active_elems.get)
    p_val = active_elems[primary_elem]
    tol_ratio = max(req.tolerance_pct, 5.0) / 100.0
    abs_margin = max(p_val * (tol_ratio * 2.0), 0.08 if primary_elem == "C" else 0.50)

    where_filters = ["c.element = ?"]
    params = [
        primary_elem,
        p_val + abs_margin,
        p_val - abs_margin,
        p_val - abs_margin,
        p_val + abs_margin,
    ]
    sql_candidates = """
        SELECT DISTINCT c.vk_key, c.key_num
        FROM chem_comp c
        JOIN materials m ON m.vk_key = c.vk_key
        WHERE c.element = ?
          AND (c.c_min IS NOT NULL OR c.c_max IS NOT NULL OR c.c_approx IS NOT NULL)
          AND (
              (
                  (c.c_min IS NULL OR c.c_min <= ?)
                  AND (c.c_max IS NULL OR c.c_max >= ?)
              )
              OR (c.c_approx IS NOT NULL AND c.c_approx BETWEEN ? AND ?)
          )
    """
    if req.standard:
        sql_candidates += " AND m.standard = ?"
        params.append(req.standard)
    if req.grp_code is not None:
        sql_candidates += " AND m.grp_code = ?"
        params.append(req.grp_code)
    if req.only_internal:
        sql_candidates += " AND m.is_internal = 1"

    sql_candidates += " ORDER BY m.is_internal DESC, (c.c_min IS NOT NULL AND c.c_max IS NOT NULL) DESC LIMIT 3500"
    cur.execute(sql_candidates, params)
    cand_pairs = cur.fetchall()
    if not cand_pairs:
        conn.close()
        return {"items": [], "total_evaluated": 0}

    cand_vks = list({r[0] for r in cand_pairs})
    cand_set = {(r[0], r[1]) for r in cand_pairs}

    # Lấy toàn bộ thành phần hóa học của các ứng viên
    placeholders = ",".join(["?"] * len(cand_vks))
    cur.execute(
        f"""
        SELECT vk_key, key_num, element, c_min, c_max, c_approx, internal_min, internal_max
        FROM chem_comp
        WHERE vk_key IN ({placeholders})
          AND (c_min IS NOT NULL OR c_max IS NOT NULL OR c_approx IS NOT NULL)
        """,
        cand_vks,
    )
    chem_by_pair = defaultdict(dict)
    for r in cur.fetchall():
        pair = (r["vk_key"], r["key_num"])
        if pair in cand_set:
            chem_by_pair[pair][r["element"].upper()] = dict(r)

    # Lấy thông tin mác thép của các ứng viên
    cur.execute(
        f"""
        SELECT m.vk_key, m.material, m.standard, m.country, m.grp_code,
               g.grp_desc_vi, m.subgroup, m.chem_preview, m.mech_preview,
               m.is_internal, m.internal_code
        FROM materials m
        LEFT JOIN steel_groups g ON g.grp_code = m.grp_code
        WHERE m.vk_key IN ({placeholders})
        """,
        cand_vks,
    )
    mat_map = {r["vk_key"]: dict(r) for r in cur.fetchall()}

    scored_by_vk = {}
    input_upper = {k.upper(): (k, v) for k, v in active_elems.items()}

    for (vk, kn), spec_elems in chem_by_pair.items():
        total_weight = 0.0
        earned_score = 0.0
        bounded_count = 0
        elem_details = []
        hard_reject = False

        # 1. Kiểm tra các nguyên tố người dùng đã nhập
        for el_up, (el_orig, val) in input_upper.items():
            weight = 2.5 if el_up in ("C", "SI", "MN", "CR", "NI", "MO", "MG") else 1.0
            spec = spec_elems.get(el_up)

            if not spec:
                # Nếu người dùng nhập hàm lượng hợp kim đáng kể (>= 0.10%) mà mác thép không quy định nguyên tố này -> trừ điểm nhẹ
                if val >= 0.35 and el_up not in ("FE",):
                    total_weight += weight
                    earned_score += 0.0
                    elem_details.append(
                        {
                            "element": el_orig,
                            "actual": val,
                            "range": "Không quy định",
                            "status": "excess",
                            "note": f"Dư {el_orig} ({val:g}%)",
                        }
                    )
                elif val >= 0.08 and el_up not in ("FE", "SI", "MN"):
                    total_weight += 0.35
                continue

            total_weight += weight
            cmin = spec["c_min"]
            cmax = spec["c_max"]
            capr = spec["c_approx"]
            imin = spec["internal_min"]
            imax = spec["internal_max"]

            if cmin is not None and cmax is not None:
                bounded_count += 1

            if cmin is None and cmax is None and capr is not None:
                cmin = capr * 0.85
                cmax = capr * 1.15

            range_str = (
                f"{cmin:g} - {cmax:g}"
                if (cmin is not None and cmax is not None)
                else f"≤ {cmax:g}"
                if cmax is not None
                else f"≥ {cmin:g}"
                if cmin is not None
                else "N/A"
            )

            # Kiểm tra nằm trong dải tiêu chuẩn
            in_std = True
            dev_ratio = 0.0
            status = "ok"
            note = "Đạt chuẩn"

            if cmin is not None and val < cmin:
                in_std = False
                span = max(cmax - cmin, cmin * 0.2, 0.05) if cmax is not None else max(cmin * 0.25, 0.05)
                dev_ratio = (cmin - val) / span
                status = "low"
                note = f"Thấp hơn Min ({val - cmin:+.3f}%)"
            elif cmax is not None and val > cmax:
                in_std = False
                span = max(cmax - cmin, cmax * 0.2, 0.05) if cmin is not None else max(cmax * 0.25, 0.02)
                dev_ratio = (val - cmax) / span
                status = "high"
                note = f"Vượt Max ({val - cmax:+.3f}%)"

            if in_std:
                if (imin is not None and val < imin) or (imax is not None and val > imax):
                    earned_score += weight * 0.94
                    note = f"Đạt chuẩn (Ngoài dải mục tiêu nội bộ {imin or 0:g}-{imax or 'Max'})"
                else:
                    earned_score += weight * 1.0
            else:
                if dev_ratio > 2.5:
                    hard_reject = True
                    break
                elem_score = max(0.0, 1.0 - (dev_ratio / (1.0 + tol_ratio * 4.0)))
                earned_score += weight * elem_score

            elem_details.append(
                {
                    "element": el_orig,
                    "actual": val,
                    "range": range_str,
                    "status": status,
                    "note": note,
                }
            )

        if hard_reject or total_weight == 0:
            continue

        # 2. Kiểm tra các nguyên tố hợp kim bắt buộc của mác thép mà người dùng KHÔNG nhập
        for el_up, spec in spec_elems.items():
            if el_up not in input_upper and el_up not in ("FE", "(C+MN)/6", "CE", "CEV"):
                cmin = spec["c_min"]
                if cmin is not None and cmin >= 0.20:
                    penalty_w = 2.5 if cmin >= 1.0 else 1.2
                    total_weight += penalty_w
                    elem_details.append(
                        {
                            "element": spec["element"],
                            "actual": 0.0,
                            "range": f"≥ {cmin:g}" if spec["c_max"] is None else f"{cmin:g} - {spec['c_max']:g}",
                            "status": "missing",
                            "note": f"Thiếu {spec['element']} (Yêu cầu ≥ {cmin:g}%)",
                        }
                    )

        match_pct = round((earned_score / total_weight) * 100.0, 1)
        if match_pct < 35.0:
            continue

        if vk not in scored_by_vk or (match_pct, bounded_count) > (scored_by_vk[vk]["match_pct"], scored_by_vk[vk]["bounded_count"]):
            mat_info = dict(mat_map.get(vk, {}))
            mat_info["match_pct"] = match_pct
            mat_info["bounded_count"] = bounded_count
            mat_info["elem_details"] = elem_details
            scored_by_vk[vk] = mat_info

    results = sorted(
        scored_by_vk.values(),
        key=lambda x: (x["match_pct"], x.get("is_internal", 0), x.get("bounded_count", 0)),
        reverse=True,
    )[: req.limit]

    conn.close()
    return {
        "total_evaluated": len(cand_vks),
        "items": results,
    }


@app.get("/api/compare")
def compare_materials(vk_keys: str = Query(..., description="Danh sách vk_key cách nhau dấu phẩy, VD: 9000001,10001")):
    keys = [int(k.strip()) for k in vk_keys.split(",") if k.strip().isdigit()][:6]
    if not keys:
        raise HTTPException(status_code=400, detail="Danh sách mã vật liệu không hợp lệ")

    items = [get_material_detail(k) for k in keys]
    # Tập hợp danh sách tất cả các nguyên tố hóa học xuất hiện ở các mác được so sánh
    all_elements = []
    for item in items:
        for c in item["chem"]:
            el = c["element"]
            if el not in all_elements:
                all_elements.append(el)

    return {
        "materials": items,
        "all_elements": all_elements,
    }


# --- Quản trị viên (Admin Authentication) & Quản lý Mác Nội Bộ Công Ty Đúc (CRUD) ---

class AdminLoginRequest(BaseModel):
    password: str


class AdminChangePasswordRequest(BaseModel):
    old_password: str
    new_password: str


@app.post("/api/admin/login")
def admin_login(req: AdminLoginRequest):
    pw_hash = hashlib.sha256(req.password.strip().encode("utf-8")).hexdigest()
    if pw_hash != get_admin_password_hash():
        raise HTTPException(status_code=401, detail="Mật khẩu Quản trị viên (Admin) không chính xác!")
    token = secrets.token_hex(24)
    ACTIVE_ADMIN_TOKENS.add(token)
    return {"status": "ok", "token": token, "message": "Đã đăng nhập quyền Quản trị viên (Admin)"}


@app.post("/api/admin/change-password")
def admin_change_password(req: AdminChangePasswordRequest, _admin: bool = Depends(verify_admin)):
    old_hash = hashlib.sha256(req.old_password.strip().encode("utf-8")).hexdigest()
    if old_hash != get_admin_password_hash():
        raise HTTPException(status_code=401, detail="Mật khẩu hiện tại không đúng!")
    if len(req.new_password.strip()) < 4:
        raise HTTPException(status_code=400, detail="Mật khẩu mới phải có ít nhất 4 ký tự")
    new_hash = hashlib.sha256(req.new_password.strip().encode("utf-8")).hexdigest()
    save_admin_password_hash(new_hash)
    return {"status": "ok", "password_hash": new_hash, "message": "Đã cập nhật mật khẩu Quản trị viên thành công!"}


@app.post("/api/sync-google-sheet")
def sync_google_sheet_backend():
    """Tải trực tiếp dữ liệu mới nhất từ Google Sheet 'NCCN-Vật liệu - Mác thép' và cập nhật vào kts_database.db."""
    import csv
    import urllib.parse
    import urllib.request
    from import_vico_sheet import VICO_JSON_PATH, import_vico_grades

    sheet_id = "1IcZfCBDyr1oQjFc1bkEJ_0ZdO2imQ114SVj0KYR5u4c"
    sheet_name = urllib.parse.quote("NCCN-Vật liệu - Mác thép")
    url = f"https://docs.google.com/spreadsheets/d/{sheet_id}/gviz/tq?tqx=out:csv&sheet={sheet_name}"

    try:
        req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
        raw_csv = urllib.request.urlopen(req, timeout=20).read().decode("utf-8")
        csv_rows = list(csv.reader(io.StringIO(raw_csv)))

        # Đọc nhóm hiện có từ vico_sheet_extracted.json để bảo toàn phân nhóm cho các mã cũ
        old_group_by_code = {}
        if os.path.exists(VICO_JSON_PATH):
            try:
                with open(VICO_JSON_PATH, "r", encoding="utf-8") as f:
                    for item in json.load(f):
                        old_group_by_code[item["code"].upper()] = item.get("group", "")
            except Exception:
                pass

        extracted = []
        for idx, r in enumerate(csv_rows[1:], 1):
            vals = list(r) + [""] * 7
            stt, code, name, std_hint, chem, mech, note = [str(x).strip() for x in vals[:7]]
            if not code:
                continue
            grp = old_group_by_code.get(code.upper(), "Khac/Chua phan loai")
            extracted.append(
                {
                    "row": idx + 2,
                    "stt": stt,
                    "group": grp,
                    "code": code,
                    "name": name,
                    "std_hint": std_hint,
                    "chem": chem,
                    "mech": mech,
                    "note": note,
                }
            )

        with open(VICO_JSON_PATH, "w", encoding="utf-8") as f:
            json.dump(extracted, f, ensure_ascii=False, indent=2)

        conn = get_db()
        import_vico_grades(conn)
        conn.close()
        return {
            "status": "ok",
            "count": len(extracted),
            "message": f"Đã đồng bộ trực tiếp {len(extracted)} mác nội bộ từ Google Sheet vào cơ sở dữ liệu!",
        }
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Không thể kết nối Google Sheet: {e}")


@app.get("/google_apps_script_sync.gs")
def get_gas_script_file():
    gas_path = os.path.join(BASE_DIR, "google_apps_script_sync.gs")
    if os.path.exists(gas_path):
        return FileResponse(gas_path, media_type="text/plain; charset=utf-8")
    raise HTTPException(status_code=404, detail="Không tìm thấy file google_apps_script_sync.gs")


def _build_previews(chem_list: List[ChemElementInput], mech_list: List[MechPropInput]):
    c_parts = []
    for c in chem_list[:6]:
        if c.c_min is not None and c.c_max is not None:
            c_parts.append(f"{c.element}: {c.c_min:g}-{c.c_max:g}")
        elif c.c_max is not None:
            c_parts.append(f"{c.element}: ≤{c.c_max:g}")
        elif c.c_min is not None:
            c_parts.append(f"{c.element}: ≥{c.c_min:g}")

    m_parts = []
    if mech_list:
        m0 = mech_list[0]
        if m0.y_min or m0.y_max:
            v = f"{m0.y_min:g}-{m0.y_max:g}" if (m0.y_min and m0.y_max) else f"≥{m0.y_min:g}" if m0.y_min else f"≤{m0.y_max:g}"
            m_parts.append(f"Re: {v} MPa")
        if m0.t_min or m0.t_max:
            v = f"{m0.t_min:g}-{m0.t_max:g}" if (m0.t_min and m0.t_max) else f"≥{m0.t_min:g}" if m0.t_min else f"≤{m0.t_max:g}"
            m_parts.append(f"Rm: {v} MPa")
        if m0.e_min:
            m_parts.append(f"A: ≥{m0.e_min:g}%")
        if m0.hardness:
            m_parts.append(f"Độ cứng: {m0.hardness}")

    return " | ".join(c_parts), " | ".join(m_parts)


@app.post("/api/internal")
def create_internal_material(payload: InternalMaterialPayload, _admin: bool = Depends(verify_admin)):
    if not payload.material.strip():
        raise HTTPException(status_code=400, detail="Tên mác vật liệu không được để trống")

    conn = get_db()
    cur = conn.cursor()

    cur.execute("SELECT MAX(vk_key) FROM materials WHERE vk_key >= 9000000")
    max_vk = cur.fetchone()[0]
    new_vk = (max_vk + 1) if max_vk else 9000001

    c_prev, m_prev = _build_previews(payload.chem, payload.mech)
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    cur.execute(
        """
        INSERT INTO materials (
            vk_key, material, material_norm, standard, country,
            grp_code, subgroup, subgroup_desc, comment,
            application, product_form, heat_treatment,
            chem_preview, mech_preview, is_internal, internal_code, casting_notes, updated_at
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 1, ?, ?, ?)
        """,
        (
            new_vk,
            payload.material.strip(),
            normalize_code(payload.material),
            payload.standard or "NOI_BO",
            payload.country or "Việt Nam (Nội bộ Công ty)",
            payload.grp_code or 6,
            payload.subgroup or "",
            payload.subgroup_desc or "",
            payload.comment or "",
            payload.application or "",
            payload.product_form or "",
            payload.heat_treatment or "",
            c_prev,
            m_prev,
            payload.internal_code or "",
            payload.casting_notes or "",
            now_str,
        ),
    )

    for c in payload.chem:
        if c.element.strip():
            cur.execute(
                """
                INSERT INTO chem_comp (vk_key, key_num, element, c_min, c_max, c_approx, c_text, internal_min, internal_max)
                VALUES (?, 1, ?, ?, ?, ?, ?, ?, ?)
                """,
                (new_vk, c.element.strip(), c.c_min, c.c_max, c.c_approx, c.c_text or "", c.internal_min, c.internal_max),
            )

    for idx, m in enumerate(payload.mech, 1):
        cur.execute(
            """
            INSERT INTO mech_props (vk_key, key_num, no, dimen, y_min, y_max, t_min, t_max, e_min, i_min, hardness)
            VALUES (?, 1, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (new_vk, idx, m.dimen or "", m.y_min, m.y_max, m.t_min, m.t_max, m.e_min, m.i_min, m.hardness or ""),
        )

    if payload.heat_treatment:
        cur.execute(
            "INSERT INTO heat_treatments (vk_key, key_num, treatment_text) VALUES (?, 1, ?)",
            (new_vk, payload.heat_treatment),
        )

    # Liên kết nhóm tương đương (Cross-reference)
    target_crt = payload.crt_num
    if not target_crt and payload.equivalent_vk_key:
        cur.execute("SELECT crt_num FROM cross_ref WHERE vk_key = ? LIMIT 1", (payload.equivalent_vk_key,))
        r = cur.fetchone()
        if r:
            target_crt = r[0]
        else:
            # Tạo mã nhóm CRT_NUM mới cho cặp này
            cur.execute("SELECT MAX(crt_num) FROM cross_ref")
            max_crt = cur.fetchone()[0] or 100000
            target_crt = max_crt + 1
            cur.execute(
                "INSERT INTO cross_ref (vk_key, crt_num, ref_type) VALUES (?, ?, 'INTERNAL')",
                (payload.equivalent_vk_key, target_crt),
            )

    if target_crt:
        cur.execute(
            "INSERT INTO cross_ref (vk_key, crt_num, ref_type) VALUES (?, ?, 'INTERNAL')",
            (new_vk, target_crt),
        )

    conn.commit()
    conn.close()
    return {"status": "ok", "vk_key": new_vk, "message": f"Đã thêm mác nội bộ {payload.material}"}


@app.put("/api/internal/{vk_key}")
def update_internal_material(vk_key: int, payload: InternalMaterialPayload, _admin: bool = Depends(verify_admin)):
    conn = get_db()
    cur = conn.cursor()

    cur.execute("SELECT is_internal FROM materials WHERE vk_key = ?", (vk_key,))
    row = cur.fetchone()
    if not row:
        conn.close()
        raise HTTPException(status_code=404, detail="Không tìm thấy mác vật liệu")
    if row["is_internal"] != 1:
        conn.close()
        raise HTTPException(status_code=400, detail="Chỉ được phép chỉnh sửa trực tiếp Mác nội bộ công ty (Bạn có thể nhân bản mác quốc tế thành mác nội bộ)")

    c_prev, m_prev = _build_previews(payload.chem, payload.mech)
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    cur.execute(
        """
        UPDATE materials SET
            material = ?, material_norm = ?, standard = ?, country = ?,
            grp_code = ?, subgroup = ?, subgroup_desc = ?, comment = ?,
            application = ?, product_form = ?, heat_treatment = ?,
            chem_preview = ?, mech_preview = ?, internal_code = ?, casting_notes = ?, updated_at = ?
        WHERE vk_key = ?
        """,
        (
            payload.material.strip(),
            normalize_code(payload.material),
            payload.standard or "NOI_BO",
            payload.country or "Việt Nam (Nội bộ Công ty)",
            payload.grp_code or 6,
            payload.subgroup or "",
            payload.subgroup_desc or "",
            payload.comment or "",
            payload.application or "",
            payload.product_form or "",
            payload.heat_treatment or "",
            c_prev,
            m_prev,
            payload.internal_code or "",
            payload.casting_notes or "",
            now_str,
            vk_key,
        ),
    )

    cur.execute("DELETE FROM chem_comp WHERE vk_key = ?", (vk_key,))
    for c in payload.chem:
        if c.element.strip():
            cur.execute(
                """
                INSERT INTO chem_comp (vk_key, key_num, element, c_min, c_max, c_approx, c_text, internal_min, internal_max)
                VALUES (?, 1, ?, ?, ?, ?, ?, ?, ?)
                """,
                (vk_key, c.element.strip(), c.c_min, c.c_max, c.c_approx, c.c_text or "", c.internal_min, c.internal_max),
            )

    cur.execute("DELETE FROM mech_props WHERE vk_key = ?", (vk_key,))
    for idx, m in enumerate(payload.mech, 1):
        cur.execute(
            """
            INSERT INTO mech_props (vk_key, key_num, no, dimen, y_min, y_max, t_min, t_max, e_min, i_min, hardness)
            VALUES (?, 1, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (vk_key, idx, m.dimen or "", m.y_min, m.y_max, m.t_min, m.t_max, m.e_min, m.i_min, m.hardness or ""),
        )

    cur.execute("DELETE FROM heat_treatments WHERE vk_key = ?", (vk_key,))
    if payload.heat_treatment:
        cur.execute(
            "INSERT INTO heat_treatments (vk_key, key_num, treatment_text) VALUES (?, 1, ?)",
            (vk_key, payload.heat_treatment),
        )

    if payload.crt_num or payload.equivalent_vk_key:
        cur.execute("DELETE FROM cross_ref WHERE vk_key = ?", (vk_key,))
        target_crt = payload.crt_num
        if not target_crt and payload.equivalent_vk_key:
            cur.execute("SELECT crt_num FROM cross_ref WHERE vk_key = ? LIMIT 1", (payload.equivalent_vk_key,))
            r = cur.fetchone()
            target_crt = r[0] if r else None
        if target_crt:
            cur.execute(
                "INSERT INTO cross_ref (vk_key, crt_num, ref_type) VALUES (?, ?, 'INTERNAL')",
                (vk_key, target_crt),
            )

    conn.commit()
    conn.close()
    return {"status": "ok", "vk_key": vk_key, "message": f"Đã cập nhật mác nội bộ {payload.material}"}


@app.delete("/api/internal/{vk_key}")
def delete_internal_material(vk_key: int, _admin: bool = Depends(verify_admin)):
    conn = get_db()
    cur = conn.cursor()
    cur.execute("SELECT is_internal, material FROM materials WHERE vk_key = ?", (vk_key,))
    row = cur.fetchone()
    if not row:
        conn.close()
        raise HTTPException(status_code=404, detail="Không tìm thấy mác vật liệu")
    if row["is_internal"] != 1:
        conn.close()
        raise HTTPException(status_code=400, detail="Không thể xóa mác vật liệu chuẩn quốc tế của Key to Steel")

    for tbl in ("materials", "chem_comp", "mech_props", "heat_treatments", "cross_ref", "mat_specs"):
        cur.execute(f"DELETE FROM {tbl} WHERE vk_key = ?", (vk_key,))

    conn.commit()
    conn.close()
    return {"status": "ok", "message": f"Đã xóa mác nội bộ {row['material']}"}


# --- Xuất dữ liệu Excel (.xlsx) ---

@app.get("/api/export/excel")
def export_excel(vk_keys: str = Query("", description="Danh sách vk_key cách nhau dấu phẩy (Bỏ trống để xuất toàn bộ Mác Nội bộ)")):
    conn = get_db()
    cur = conn.cursor()

    if vk_keys.strip():
        keys = [int(k.strip()) for k in vk_keys.split(",") if k.strip().isdigit()]
    else:
        cur.execute("SELECT vk_key FROM materials WHERE is_internal = 1 ORDER BY vk_key ASC")
        keys = [r[0] for r in cur.fetchall()]

    conn.close()
    if not keys:
        raise HTTPException(status_code=400, detail="Không có mác vật liệu nào để xuất Excel")

    details = [get_material_detail(k) for k in keys]

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Thong_So_Mac_Thep"

    header_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    sub_fill = PatternFill(start_color="DBEAFE", end_color="DBEAFE", fill_type="solid")
    header_font = Font(name="Arial", size=11, bold=True, color="FFFFFF")
    bold_font = Font(name="Arial", size=10, bold=True)
    normal_font = Font(name="Arial", size=10)
    thin_border = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1"),
    )

    headers = [
        "Mã VK_KEY", "Tên Mác Vật Liệu", "Mã Nội Bộ", "Tiêu Chuẩn", "Quốc Gia",
        "Nhóm Vật Liệu", "Tiêu Chuẩn Nhánh",
        "Thành Phần Hóa Học (Tiêu chuẩn)", "Cơ Tính (Tiêu chuẩn)",
        "Chế Độ Nhiệt Luyện", "Ghi Chú Công Nghệ Đúc / Ứng Dụng", "Mác Tương Đương Quốc Tế"
    ]
    ws.append(headers)
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for d in details:
        eq_str = ", ".join([f"{e['material']} ({e['standard']})" for e in d.get("equivalents", [])[:12]])
        notes = "\n".join(filter(None, [d.get("casting_notes"), d.get("application"), d.get("comment")]))
        row_vals = [
            d["vk_key"],
            d["material"],
            d.get("internal_code") or "",
            d.get("standard") or "",
            d.get("country") or "",
            d.get("grp_desc_vi") or "",
            d.get("subgroup") or "",
            d.get("chem_preview") or "",
            d.get("mech_preview") or "",
            d.get("heat_treatment") or "",
            notes,
            eq_str,
        ]
        ws.append(row_vals)
        r_idx = ws.max_row
        for c_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=r_idx, column=c_idx)
            cell.font = bold_font if c_idx == 2 else normal_font
            cell.border = thin_border
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            if d.get("is_internal") == 1 and c_idx in (1, 2, 3):
                cell.fill = sub_fill

    col_widths = [12, 28, 15, 14, 22, 32, 24, 42, 38, 45, 45, 45]
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

    # Sheet 2: Bảng chi tiết Thành phần hóa học từng nguyên tố
    ws_chem = wb.create_sheet(title="Chi_Tiet_Hoa_Hoc")
    chem_headers = ["Mã VK_KEY", "Tên Mác Vật Liệu", "Tiêu Chuẩn", "Nguyên Tố", "Min (%)", "Max (%)", "Mục Tiêu Nội Bộ Min (%)", "Mục Tiêu Nội Bộ Max (%)", "Ghi Chú"]
    ws_chem.append(chem_headers)
    for col_idx in range(1, len(chem_headers) + 1):
        cell = ws_chem.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font

    for d in details:
        for c in d.get("chem", []):
            ws_chem.append([
                d["vk_key"],
                d["material"],
                d.get("standard") or "",
                c["element"],
                c.get("c_min"),
                c.get("c_max"),
                c.get("internal_min"),
                c.get("internal_max"),
                c.get("c_text") or "",
            ])

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    fname = f"Bang_Thong_So_Mac_Thep_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{fname}"'},
    )


# --- Quản lý Giá Lưu Mẫu Kiểm Soát (DISA & Đúc 1) ---

class KcsLoginRequest(BaseModel):
    pin: str


class AdminChangeKcsPinRequest(BaseModel):
    new_pin: str


class SampleConfigUpdatePayload(BaseModel):
    area_name: Optional[str] = None
    form_title: str
    slot_count: int
    paper_size: Optional[str] = None
    cols_per_row: int = 6
    cycles_per_page: int = 8


class SampleLogItemInput(BaseModel):
    id: Optional[str] = None
    area_code: str
    sample_date: str
    slot_no: int
    shift: str = "CA1"
    cycle_no: int = 1
    heat_grade: Optional[str] = ""
    note: Optional[str] = ""
    created_by: Optional[str] = ""


class SampleLogBatchPayload(BaseModel):
    items: List[SampleLogItemInput]


@app.post("/api/kcs/login")
def kcs_login(req: KcsLoginRequest):
    pin_hash = hashlib.sha256(req.pin.strip().encode("utf-8")).hexdigest()
    if pin_hash != get_kcs_pin_hash() and pin_hash != get_admin_password_hash():
        raise HTTPException(status_code=401, detail="Mã PIN KCS/Xưởng không chính xác!")
    token = secrets.token_hex(24)
    ACTIVE_KCS_TOKENS.add(token)
    return {"status": "ok", "token": token, "message": "Đã mở khóa quyền nhập mẫu KCS/Xưởng!"}


@app.post("/api/admin/change-kcs-pin")
def admin_change_kcs_pin(req: AdminChangeKcsPinRequest, _admin: bool = Depends(verify_admin)):
    new_pin = req.new_pin.strip()
    if len(new_pin) < 4:
        raise HTTPException(status_code=400, detail="Mã PIN KCS/Xưởng mới phải có ít nhất 4 ký tự")
    new_hash = hashlib.sha256(new_pin.encode("utf-8")).hexdigest()
    save_kcs_pin_hash(new_hash)
    return {"status": "ok", "kcs_pin_hash": new_hash, "message": "Đã cập nhật mã PIN KCS/Xưởng thành công!"}


@app.get("/api/sample-rack/data")
def get_sample_rack_data():
    ensure_sample_rack_tables()
    conn = get_sample_db()
    try:
        cur = conn.cursor()
        cur.execute("SELECT * FROM sample_rack_config ORDER BY area_code ASC")
        configs = [dict(r) for r in cur.fetchall()]
        cur.execute(
            """
            SELECT * FROM sample_rack_logs
            WHERE deleted = 0
            ORDER BY sample_date DESC, cycle_no DESC, slot_no ASC, shift ASC
            """
        )
        logs = [dict(r) for r in cur.fetchall()]
        return {"status": "ok", "configs": configs, "logs": logs}
    finally:
        conn.close()


@app.put("/api/sample-rack/config/{area_code}")
def update_sample_rack_config(
    area_code: str,
    payload: SampleConfigUpdatePayload,
    _admin: bool = Depends(verify_admin),
):
    code = area_code.strip().upper()
    if code not in ("DISA", "DUC1"):
        raise HTTPException(status_code=400, detail="Mã khu vực không hợp lệ (chỉ hỗ trợ DISA hoặc DUC1)")
    if not (1 <= payload.slot_count <= 200):
        raise HTTPException(status_code=400, detail="Số ô phải nằm trong khoảng từ 1 đến 200")
    if not (1 <= payload.cols_per_row <= 24):
        raise HTTPException(status_code=400, detail="Số ô mỗi hàng phải từ 1 đến 24")
    if not (1 <= payload.cycles_per_page <= 24):
        raise HTTPException(status_code=400, detail="Số cột chu kỳ trên trang phải từ 1 đến 24")

    ensure_sample_rack_tables()
    conn = get_sample_db()
    try:
        cur = conn.cursor()
        cur.execute("SELECT * FROM sample_rack_config WHERE area_code = ?", (code,))
        existing = cur.fetchone()
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        area_name = (payload.area_name or (existing["area_name"] if existing else code)).strip()
        paper_size = (
            payload.paper_size
            or (existing["paper_size"] if existing else ("A5_LANDSCAPE" if code == "DISA" else "A4_PORTRAIT"))
        ).strip()
        form_title = payload.form_title.strip() or (
            "BẢNG LƯU MẪU PHÂN TÍCH" if code == "DISA" else "GIÁ LƯU MẪU KIỂM SOÁT"
        )
        cur.execute(
            """
            INSERT INTO sample_rack_config (
                area_code, area_name, form_title, slot_count, paper_size,
                cols_per_row, cycles_per_page, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(area_code) DO UPDATE SET
                area_name = excluded.area_name,
                form_title = excluded.form_title,
                slot_count = excluded.slot_count,
                paper_size = excluded.paper_size,
                cols_per_row = excluded.cols_per_row,
                cycles_per_page = excluded.cycles_per_page,
                updated_at = excluded.updated_at
            """,
            (
                code,
                area_name,
                form_title,
                payload.slot_count,
                paper_size,
                payload.cols_per_row,
                payload.cycles_per_page,
                now_str,
            ),
        )
        conn.commit()
        cur.execute("SELECT * FROM sample_rack_config WHERE area_code = ?", (code,))
        updated = dict(cur.fetchone())
        return {"status": "ok", "config": updated, "message": f"Đã lưu cấu hình {code} ({payload.slot_count} ô)!"}
    finally:
        conn.close()


@app.post("/api/sample-rack/logs")
def upsert_sample_rack_logs(
    payload: SampleLogBatchPayload,
    _role: str = Depends(verify_kcs_or_admin),
):
    if not payload.items:
        raise HTTPException(status_code=400, detail="Danh sách mẫu cần lưu đang trống")

    ensure_sample_rack_tables()
    conn = get_sample_db()
    try:
        cur = conn.cursor()
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        saved = []
        for it in payload.items:
            area_code = it.area_code.strip().upper()
            if area_code not in ("DISA", "DUC1"):
                raise HTTPException(status_code=400, detail=f"Mã khu vực không hợp lệ: {area_code}")
            sample_date = it.sample_date.strip()
            if not re.match(r"^\d{4}-\d{2}-\d{2}$", sample_date):
                raise HTTPException(status_code=400, detail=f"Ngày mẫu không hợp lệ (YYYY-MM-DD): {sample_date}")
            if it.slot_no < 1 or it.slot_no > 200:
                raise HTTPException(status_code=400, detail=f"Số ô không hợp lệ: {it.slot_no}")
            shift = it.shift.strip().upper()
            if shift not in ("CA1", "CA2"):
                raise HTTPException(status_code=400, detail=f"Ca làm việc không hợp lệ: {shift}")
            cycle_no = max(1, int(it.cycle_no or 1))

            target_id = (it.id or "").strip()
            existing_row = None
            if target_id:
                cur.execute("SELECT * FROM sample_rack_logs WHERE id = ?", (target_id,))
                existing_row = cur.fetchone()
            if not existing_row:
                cur.execute(
                    """
                    SELECT * FROM sample_rack_logs
                    WHERE area_code = ? AND sample_date = ? AND slot_no = ? AND shift = ? AND deleted = 0
                    LIMIT 1
                    """,
                    (area_code, sample_date, it.slot_no, shift),
                )
                existing_row = cur.fetchone()

            if existing_row:
                rec_id = existing_row["id"]
                created_at = existing_row["created_at"] or now_str
                cur.execute(
                    """
                    UPDATE sample_rack_logs SET
                        area_code = ?, sample_date = ?, slot_no = ?, shift = ?, cycle_no = ?,
                        heat_grade = ?, note = ?, created_by = ?, updated_at = ?, deleted = 0
                    WHERE id = ?
                    """,
                    (
                        area_code,
                        sample_date,
                        it.slot_no,
                        shift,
                        cycle_no,
                        (it.heat_grade or "").strip(),
                        (it.note or "").strip(),
                        (it.created_by or "").strip(),
                        now_str,
                        rec_id,
                    ),
                )
            else:
                rec_id = target_id or f"{area_code}_{sample_date.replace('-', '')}_{it.slot_no}_{shift}_{secrets.token_hex(3)}"
                created_at = now_str
                cur.execute(
                    """
                    INSERT INTO sample_rack_logs (
                        id, area_code, sample_date, slot_no, shift, cycle_no,
                        heat_grade, note, created_by, created_at, updated_at, deleted
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 0)
                    """,
                    (
                        rec_id,
                        area_code,
                        sample_date,
                        it.slot_no,
                        shift,
                        cycle_no,
                        (it.heat_grade or "").strip(),
                        (it.note or "").strip(),
                        (it.created_by or "").strip(),
                        created_at,
                        now_str,
                    ),
                )

            cur.execute("SELECT * FROM sample_rack_logs WHERE id = ?", (rec_id,))
            saved.append(dict(cur.fetchone()))

        conn.commit()
        return {"status": "ok", "items": saved, "message": f"Đã lưu {len(saved)} bản ghi lưu mẫu!"}
    finally:
        conn.close()


@app.delete("/api/sample-rack/logs/{log_id}")
def delete_sample_rack_log(log_id: str, _role: str = Depends(verify_kcs_or_admin)):
    ensure_sample_rack_tables()
    conn = get_sample_db()
    try:
        cur = conn.cursor()
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        cur.execute(
            "UPDATE sample_rack_logs SET deleted = 1, updated_at = ? WHERE id = ?",
            (now_str, log_id),
        )
        if cur.rowcount == 0:
            raise HTTPException(status_code=404, detail="Không tìm thấy bản ghi lưu mẫu cần xóa")
        conn.commit()
        return {"status": "ok", "message": "Đã xóa bản ghi lưu mẫu"}
    finally:
        conn.close()


def _fmt_short_date(iso_date: str) -> str:
    try:
        dt = datetime.strptime(iso_date, "%Y-%m-%d")
        return f"{dt.day}/{dt.month}/{str(dt.year)[2:]}"
    except Exception:
        return iso_date


def _fmt_day_month(iso_date: str) -> str:
    try:
        dt = datetime.strptime(iso_date, "%Y-%m-%d")
        return f"{dt.day:02d}/{dt.month:02d}"
    except Exception:
        return iso_date


@app.get("/api/sample-rack/export-excel")
def export_sample_rack_excel(
    area_code: str = Query(..., description="DISA hoặc DUC1"),
    month: str = Query("", description="Tháng dạng YYYY-MM (tùy chọn cho DISA)"),
    include_shift: bool = Query(True, description="Hiển thị ký hiệu Ca 1 / Ca 2"),
    cycle_start: Optional[int] = Query(None, description="Lượt bắt đầu (cho Đúc 1)"),
    cycle_count: Optional[int] = Query(None, description="Số cột lượt hiển thị (cho Đúc 1)"),
):
    code = area_code.strip().upper()
    if code not in ("DISA", "DUC1"):
        raise HTTPException(status_code=400, detail="Mã khu vực không hợp lệ")

    ensure_sample_rack_tables()
    conn = get_sample_db()
    try:
        cur = conn.cursor()
        cur.execute("SELECT * FROM sample_rack_config WHERE area_code = ?", (code,))
        cfg_row = cur.fetchone()
        cfg = dict(cfg_row) if cfg_row else {
            "area_code": code,
            "form_title": "BẢNG LƯU MẪU PHÂN TÍCH" if code == "DISA" else "GIÁ LƯU MẪU KIỂM SOÁT",
            "slot_count": 18 if code == "DISA" else 24,
            "paper_size": "A5_LANDSCAPE" if code == "DISA" else "A4_PORTRAIT",
            "cols_per_row": 6,
            "cycles_per_page": 1 if code == "DISA" else 8,
        }
        cur.execute(
            """
            SELECT * FROM sample_rack_logs
            WHERE area_code = ? AND deleted = 0 AND COALESCE(heat_grade, '') != '__NEW_SHEET__'
            ORDER BY sample_date ASC, cycle_no ASC, slot_no ASC, shift ASC
            """,
            (code,),
        )
        logs = [dict(r) for r in cur.fetchall()]
    finally:
        conn.close()

    wb = openpyxl.Workbook()
    ws = wb.active
    thin_black = Side(style="thin", color="000000")
    med_black = Side(style="medium", color="000000")
    grid_border = Border(left=thin_black, right=thin_black, top=thin_black, bottom=thin_black)
    outer_border = Border(left=med_black, right=med_black, top=med_black, bottom=med_black)

    slot_count = max(1, int(cfg.get("slot_count") or (18 if code == "DISA" else 24)))
    form_title = cfg.get("form_title") or ("BẢNG LƯU MẪU PHÂN TÍCH" if code == "DISA" else "GIÁ LƯU MẪU KIỂM SOÁT")

    if code == "DISA":
        ws.title = "Form_In_A5"
        cols_per_row = max(1, int(cfg.get("cols_per_row") or 6))
        total_cols = cols_per_row + 1
        month_clean = month.strip()
        if re.match(r"^\d{4}-\d{2}$", month_clean):
            yy, mm = month_clean.split("-")
            month_label = f"THÁNG {int(mm):02d}/{yy}"
            filtered_logs = [l for l in logs if l["sample_date"].startswith(month_clean)]
        else:
            month_label = "THÁNG ...../20..."
            filtered_logs = logs

        # Gom dữ liệu mới nhất trên từng ô (hoặc trong tháng chọn)
        slot_entries = defaultdict(list)
        for l in filtered_logs:
            slot_entries[l["slot_no"]].append(l)

        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=total_cols)
        t_cell = ws.cell(row=1, column=1, value=form_title)
        t_cell.font = Font(name="Times New Roman", size=14, bold=True)
        t_cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 24

        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=total_cols)
        m_cell = ws.cell(row=2, column=1, value=month_label)
        m_cell.font = Font(name="Times New Roman", size=12, bold=True)
        m_cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[2].height = 20

        cur_row = 3
        for start_slot in range(1, slot_count + 1, cols_per_row):
            # Hàng SỐ Ô
            lbl_slot = ws.cell(row=cur_row, column=1, value="SỐ Ô")
            lbl_slot.font = Font(name="Times New Roman", size=11, bold=True)
            lbl_slot.alignment = Alignment(horizontal="center", vertical="center")
            lbl_slot.fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
            lbl_slot.border = grid_border
            ws.row_dimensions[cur_row].height = 22

            # Hàng MẪU NGÀY
            lbl_date = ws.cell(row=cur_row + 1, column=1, value="MẪU\nNGÀY")
            lbl_date.font = Font(name="Times New Roman", size=10, bold=True)
            lbl_date.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            lbl_date.border = grid_border
            ws.row_dimensions[cur_row + 1].height = 40

            for offset in range(cols_per_row):
                s_num = start_slot + offset
                col_idx = 2 + offset
                c_slot = ws.cell(row=cur_row, column=col_idx, value=s_num if s_num <= slot_count else "")
                c_slot.font = Font(name="Times New Roman", size=11, bold=True)
                c_slot.alignment = Alignment(horizontal="center", vertical="center")
                c_slot.fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
                c_slot.border = grid_border

                cell_text = ""
                if s_num <= slot_count and slot_entries.get(s_num):
                    # Nhóm theo ngày của lượt mới nhất (hỗ trợ nhiều ngày để chung 1 ô)
                    by_date = defaultdict(set)
                    for item in slot_entries[s_num]:
                        by_date[item["sample_date"]].add(item["shift"])
                    if month_clean:
                        latest_dates = sorted(by_date.keys())[-3:]
                    else:
                        max_cyc = max(int(item.get("cycle_no") or 1) for item in slot_entries[s_num])
                        latest_dates = sorted({
                            item["sample_date"]
                            for item in slot_entries[s_num]
                            if int(item.get("cycle_no") or 1) == max_cyc
                        }) or [sorted(by_date.keys())[-1]]
                    parts = []
                    for d_str in latest_dates:
                        shs = sorted(by_date[d_str])
                        if include_shift:
                            sh_lbl = "+".join("C1" if s == "CA1" else "C2" for s in shs)
                            parts.append(f"{_fmt_day_month(d_str)} ({sh_lbl})")
                        else:
                            parts.append(_fmt_day_month(d_str))
                    cell_text = "\n".join(parts)

                c_date = ws.cell(row=cur_row + 1, column=col_idx, value=cell_text)
                c_date.font = Font(name="Times New Roman", size=10, bold=True)
                c_date.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                c_date.border = grid_border

            cur_row += 2

        ws.column_dimensions["A"].width = 11
        for ci in range(2, total_cols + 1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(ci)].width = 14

        ws.page_setup.paperSize = ws.PAPERSIZE_A5
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 1
        ws.page_margins.left = 0.25
        ws.page_margins.right = 0.25
        ws.page_margins.top = 0.25
        ws.page_margins.bottom = 0.25
    else:
        ws.title = "Form_In_A4"
        num_cycles = max(1, min(24, int(cycle_count or cfg.get("cycles_per_page") or 8)))
        max_cycle = max([int(l.get("cycle_no") or 1) for l in logs], default=1)
        start_c = int(cycle_start) if cycle_start and cycle_start >= 1 else max(1, max_cycle - num_cycles + 1)
        cycles = list(range(start_c, start_c + num_cycles))
        total_cols = 1 + num_cycles

        # Map (slot_no, cycle_no) -> list of logs
        cell_map = defaultdict(list)
        for l in logs:
            cell_map[(int(l["slot_no"]), int(l.get("cycle_no") or 1))].append(l)

        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=total_cols)
        t_cell = ws.cell(row=1, column=1, value=form_title)
        t_cell.font = Font(name="Times New Roman", size=14, bold=True)
        t_cell.alignment = Alignment(horizontal="center", vertical="center")
        t_cell.border = outer_border
        ws.row_dimensions[1].height = 26
        for ci in range(2, total_cols + 1):
            ws.cell(row=1, column=ci).border = grid_border

        for slot in range(1, slot_count + 1):
            r_idx = slot + 1
            max_lines = 1
            c_idx_cell = ws.cell(row=r_idx, column=1, value=slot)
            c_idx_cell.font = Font(name="Times New Roman", size=11, bold=True)
            c_idx_cell.alignment = Alignment(horizontal="center", vertical="center")
            c_idx_cell.fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
            c_idx_cell.border = grid_border

            for offset, cyc in enumerate(cycles):
                col_i = 2 + offset
                entries = cell_map.get((slot, cyc), [])
                text = ""
                if entries:
                    by_d = defaultdict(set)
                    for e in entries:
                        by_d[e["sample_date"]].add(e["shift"])
                    parts = [_fmt_short_date(d_str) for d_str in sorted(by_d.keys())]
                    text = "\n".join(parts)
                    max_lines = max(max_lines, len(parts))
                cell = ws.cell(row=r_idx, column=col_i, value=text)
                cell.font = Font(name="Times New Roman", size=10)
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                cell.border = grid_border
            ws.row_dimensions[r_idx].height = min(48, 16 + max_lines * 12) if max_lines > 1 else 24

        ws.column_dimensions["A"].width = 6
        for ci in range(2, total_cols + 1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(ci)].width = 13

        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.orientation = ws.ORIENTATION_PORTRAIT
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 1
        ws.page_margins.left = 0.3
        ws.page_margins.right = 0.3
        ws.page_margins.top = 0.35
        ws.page_margins.bottom = 0.35

    # Sheet 2: Lịch sử truy xuất chi tiết
    use_shift = code == "DISA"
    ws_log = wb.create_sheet(title="Lich_Su_Chi_Tiet")
    log_headers = (
        ["STT", "Khu Vực", "Ngày Mẫu", "Số Ô", "Ca", "Lượt", "Mác Thép / Số Mẻ", "Người Nhập", "Ghi Chú", "Cập Nhật Lúc"]
        if use_shift
        else ["STT", "Khu Vực", "Ngày Mẫu", "Số Ô", "Lượt", "Mác Thép / Số Mẻ", "Người Nhập", "Ghi Chú", "Cập Nhật Lúc"]
    )
    ws_log.append(log_headers)
    h_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    h_font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
    for ci in range(1, len(log_headers) + 1):
        c = ws_log.cell(row=1, column=ci)
        c.fill = h_fill
        c.font = h_font
        c.alignment = Alignment(horizontal="center", vertical="center")

    for idx, l in enumerate(reversed(logs), 1):
        shift_lbl = "Ca 1" if l["shift"] == "CA1" else "Ca 2"
        if use_shift:
            ws_log.append([
                idx,
                l["area_code"],
                l["sample_date"],
                l["slot_no"],
                shift_lbl,
                l.get("cycle_no") or 1,
                l.get("heat_grade") or "",
                l.get("created_by") or "",
                l.get("note") or "",
                l.get("updated_at") or l.get("created_at") or "",
            ])
        else:
            ws_log.append([
                idx,
                l["area_code"],
                l["sample_date"],
                l["slot_no"],
                l.get("cycle_no") or 1,
                l.get("heat_grade") or "",
                l.get("created_by") or "",
                l.get("note") or "",
                l.get("updated_at") or l.get("created_at") or "",
            ])
        r_cur = ws_log.max_row
        for c_i in range(1, len(log_headers) + 1):
            ws_log.cell(row=r_cur, column=c_i).alignment = Alignment(vertical="top", wrap_text=True)
    col_widths = [7, 10, 14, 9, 10, 8, 22, 16, 30, 20] if use_shift else [7, 10, 14, 9, 8, 22, 16, 30, 20]
    for i, w in enumerate(col_widths, 1):
        ws_log.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    fname = f"Luu_Mau_{code}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{fname}"'},
    )


# Phục vụ giao diện tĩnh & module JS
os.makedirs(STATIC_DIR, exist_ok=True)
os.makedirs(JS_DIR, exist_ok=True)
app.mount("/static", StaticFiles(directory=STATIC_DIR), name="static")
app.mount("/js", StaticFiles(directory=JS_DIR), name="js")
if os.path.isdir(DATA_DIR):
    app.mount("/data", StaticFiles(directory=DATA_DIR), name="data")


@app.get("/")
def serve_index():
    root_index = os.path.join(BASE_DIR, "index.html")
    if os.path.exists(root_index):
        return FileResponse(root_index)
    return FileResponse(os.path.join(STATIC_DIR, "index.html"))
