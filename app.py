"""
Lab Uji Sumber Data 11 IKU — Versi Mandiri (Tanpa Docker)
Berjalan otomatis dalam Dual-Mode:
  1. Mode LARAGON (Lokal): Membaca langsung dari MySQL Laragon (`siakad`, `lppm_mbkm`)
     dan PostgreSQL Laragon (`simpeg`, `keuangan`) via akun read-only `datains_ro`.
  2. Mode CLOUD (Render / Railway / VPS tanpa Docker): Otomatis beralih ke database
     SQLite tertanam di `data/sqlite/`, Excel `data/excel/`, dan JSON `data/json/`
     sehingga seluruh 7 kartu sumber tetap AKTIF (HIJAU) saat di-deploy malam ini!

Menyediakan:
  - Web UI Read-Only Explorer (`/`) + 5 API Internal (`/api/login`, `/api/logout`,
    `/api/sistem`, `/api/tabel`, `/api/isi`)
  - Endpoint Publik REST API SINTA & Anjani & Agregat IKU (`/v1/*`) — siap disambungkan
    ke `https://157-66-9-30.sslip.io/superadmin/sumber-data` (Tipe: REST API)
  - Endpoint Publik Mock Neo Feeder PDDikti (`POST /ws/live2.php` & `GET /Get*`) — siap
    disambungkan ke `https://157-66-9-30.sslip.io/superadmin/sumber-data` (Tipe: Neo Feeder)
"""

import hashlib
import hmac
import json
import os
import sqlite3
import time
from collections import defaultdict
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from fastapi import Cookie, FastAPI, Header, HTTPException, Query, Request, Response
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse
from pydantic import BaseModel

try:
    import pymysql
except ImportError:
    pymysql = None

try:
    import psycopg2
except ImportError:
    psycopg2 = None

APP_DIR = Path(__file__).resolve().parent
DATA_DIR = APP_DIR / "data"
STATIC_DIR = APP_DIR / "static"

# Konfigurasi Autentikasi & Koneksi
ADMIN_USER = os.getenv("ADMIN_USER", "admin")
ADMIN_PASS = os.getenv("ADMIN_PASS", "admin123")
API_KEY = os.getenv("API_KEY", "uji-rahasia-123")
REQUIRE_API_KEY = os.getenv("REQUIRE_API_KEY", "false").lower() == "true"
FEEDER_USER = os.getenv("FEEDER_USER", "admin_feeder")
FEEDER_PASS = os.getenv("FEEDER_PASS", "FeederUji2026")
FEEDER_TOKEN = os.getenv("FEEDER_MOCK_TOKEN", "feeder-token-datains-2025")

RO_USER = os.getenv("DATAINS_RO_USER", "datains_ro")
RO_PASS = os.getenv("DATAINS_RO_PASSWORD", "BacaSaja#2026")
MYSQL_HOST = os.getenv("MYSQL_HOST", "127.0.0.1")
MYSQL_PORT = int(os.getenv("MYSQL_PORT", "3306"))
PG_HOST = os.getenv("PG_HOST", "127.0.0.1")
PG_PORT = int(os.getenv("PG_PORT", "5432"))
IS_VERCEL = bool(os.getenv("VERCEL"))
PREFER_LARAGON = (not IS_VERCEL) and (os.getenv("PREFER_LARAGON", "true").lower() == "true")
SESSION_SECRET = os.getenv("SESSION_SECRET", "datains-lab-uji-secret-key-2026")


def create_session_token(username: str) -> str:
    exp = str(int(time.time()) + 60 * 60 * 8)
    payload = f"{username}|{exp}"
    sig = hmac.new(SESSION_SECRET.encode(), payload.encode(), hashlib.sha256).hexdigest()
    return f"{payload}|{sig}"


def verify_session_token(token: Optional[str]) -> bool:
    if not token:
        return False
    parts = token.split("|")
    if len(parts) != 3:
        return False
    username, exp_str, sig = parts
    try:
        if int(exp_str) < int(time.time()):
            return False
    except ValueError:
        return False
    expected = hmac.new(SESSION_SECRET.encode(), f"{username}|{exp_str}".encode(), hashlib.sha256).hexdigest()
    return hmac.compare_digest(sig, expected)

app = FastAPI(
    title="Lab Uji Sumber Data 11 IKU (Mandiri — Tanpa Docker)",
    description=(
        "Portal Read-Only Explorer 6 Sumber Data Kampus + Data Warehouse Agregat 11 IKU "
        "sekaligus penyedia endpoint REST API SINTA/Anjani & Mock Neo Feeder PDDikti."
    ),
    version="1.0.0",
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


# =============================================================================
# HELPER KONEKSI HYBRID (LIVE LARAGON MYSQL/POSTGRESQL -> FALLBACK SQLITE)
# =============================================================================
def try_mysql(db_name: str):
    if not PREFER_LARAGON or pymysql is None:
        return None
    try:
        return pymysql.connect(
            host=MYSQL_HOST, port=MYSQL_PORT, user=RO_USER, password=RO_PASS,
            database=db_name, charset="utf8mb4", connect_timeout=1
        )
    except Exception:
        return None


def try_postgres(db_name: str):
    if not PREFER_LARAGON or psycopg2 is None:
        return None
    try:
        return psycopg2.connect(
            host=PG_HOST, port=PG_PORT, user=RO_USER, password=RO_PASS,
            dbname=db_name, connect_timeout=1
        )
    except Exception:
        return None


def sqlite_path(filename: str) -> Path:
    return DATA_DIR / "sqlite" / filename


def query_db_tables(source_id: str) -> Tuple[str, List[str]]:
    """Kembalikan (mode_aktif, daftar_tabel) secara aman."""
    if source_id in ("siakad", "lppm_mbkm"):
        conn = try_mysql(source_id)
        if conn:
            try:
                with conn.cursor() as cur:
                    cur.execute("SHOW TABLES")
                    return "MySQL Laragon (Live)", [r[0] for r in cur.fetchall()]
            finally:
                conn.close()
        sf = "siakad_db.sqlite" if source_id == "siakad" else "lppm_mbkm_db.sqlite"
        conn = sqlite3.connect(sqlite_path(sf))
        try:
            cur = conn.cursor()
            cur.execute("SELECT name FROM sqlite_master WHERE type='table' ORDER BY name")
            return "SQLite Cloud (Embedded)", [r[0] for r in cur.fetchall()]
        finally:
            conn.close()

    if source_id in ("simpeg", "keuangan"):
        conn = try_postgres(source_id)
        if conn:
            try:
                with conn.cursor() as cur:
                    cur.execute("SELECT tablename FROM pg_tables WHERE schemaname='public' ORDER BY tablename")
                    return "PostgreSQL Laragon (Live)", [r[0] for r in cur.fetchall()]
            finally:
                conn.close()
        sf = "simpeg_db.sqlite" if source_id == "simpeg" else "keuangan_db.sqlite"
        conn = sqlite3.connect(sqlite_path(sf))
        try:
            cur = conn.cursor()
            cur.execute("SELECT name FROM sqlite_master WHERE type='table' ORDER BY name")
            return "SQLite Cloud (Embedded)", [r[0] for r in cur.fetchall()]
        finally:
            conn.close()

    if source_id == "agregat_iku":
        conn = sqlite3.connect(sqlite_path("dwh_11_iku_2025.sqlite"))
        try:
            cur = conn.cursor()
            cur.execute("SELECT name FROM sqlite_master WHERE type='table' ORDER BY CASE WHEN name='ringkasan_11_iku' THEN 0 ELSE 1 END, name")
            return "SQLite Data Warehouse", [r[0] for r in cur.fetchall()]
        finally:
            conn.close()

    return "Unknown", []


def query_db_rows(source_id: str, table_name: str, limit: int = 200) -> Dict[str, Any]:
    mode, allowed_tables = query_db_tables(source_id)
    if table_name not in allowed_tables:
        raise HTTPException(status_code=404, detail=f"Tabel '{table_name}' tidak ditemukan pada sumber '{source_id}'.")

    if source_id in ("siakad", "lppm_mbkm") and mode.startswith("MySQL"):
        conn = try_mysql(source_id)
        try:
            with conn.cursor() as cur:
                cur.execute(f"SELECT COUNT(*) FROM `{table_name}`")
                total = cur.fetchone()[0]
                cur.execute(f"SELECT * FROM `{table_name}` LIMIT %s", (limit,))
                cols = [d[0] for d in cur.description]
                rows = [dict(zip(cols, [str(v) if v is not None else None for v in r])) for r in cur.fetchall()]
                return {"mode": mode, "total_rows": total, "shown_rows": len(rows), "columns": cols, "rows": rows}
        finally:
            conn.close()

    if source_id in ("simpeg", "keuangan") and mode.startswith("PostgreSQL"):
        conn = try_postgres(source_id)
        try:
            with conn.cursor() as cur:
                cur.execute(f'SELECT COUNT(*) FROM "{table_name}"')
                total = cur.fetchone()[0]
                cur.execute(f'SELECT * FROM "{table_name}" LIMIT %s', (limit,))
                cols = [d[0] for d in cur.description]
                rows = [dict(zip(cols, [str(v) if v is not None else None for v in r])) for r in cur.fetchall()]
                return {"mode": mode, "total_rows": total, "shown_rows": len(rows), "columns": cols, "rows": rows}
        finally:
            conn.close()

    sf_map = {
        "siakad": "siakad_db.sqlite",
        "simpeg": "simpeg_db.sqlite",
        "keuangan": "keuangan_db.sqlite",
        "lppm_mbkm": "lppm_mbkm_db.sqlite",
        "agregat_iku": "dwh_11_iku_2025.sqlite",
    }
    conn = sqlite3.connect(sqlite_path(sf_map[source_id]))
    try:
        cur = conn.cursor()
        cur.execute(f'SELECT COUNT(*) FROM "{table_name}"')
        total = cur.fetchone()[0]
        cur.execute(f'SELECT * FROM "{table_name}" LIMIT ?', (limit,))
        cols = [d[0] for d in cur.description]
        rows = [dict(zip(cols, r)) for r in cur.fetchall()]
        return {"mode": mode, "total_rows": total, "shown_rows": len(rows), "columns": cols, "rows": rows}
    finally:
        conn.close()


def read_excel_sheet(filename: str, sheet_name: str, limit: int = 250) -> Dict[str, Any]:
    wb = openpyxl.load_workbook(DATA_DIR / "excel" / filename, data_only=True)
    if sheet_name not in wb.sheetnames:
        raise HTTPException(status_code=404, detail=f"Sheet '{sheet_name}' tidak ditemukan.")
    ws = wb[sheet_name]
    all_rows = list(ws.iter_rows(values_only=True))
    cols = [str(c) for c in all_rows[0]]
    data_rows = [dict(zip(cols, r)) for r in all_rows[1:] if any(v is not None for v in r)]
    return {"mode": "Spreadsheet Excel (.xlsx)", "total_rows": len(data_rows), "shown_rows": min(len(data_rows), limit), "columns": cols, "rows": data_rows[:limit]}


def load_json_file(filename: str) -> Dict[str, Any]:
    with open(DATA_DIR / "json" / filename, encoding="utf-8") as f:
        return json.load(f)


def check_auth(session_id: Optional[str]):
    if not verify_session_token(session_id):
        raise HTTPException(status_code=401, detail="belum login")


def verify_api_key(x_api_key: Optional[str]):
    if REQUIRE_API_KEY and x_api_key != API_KEY:
        raise HTTPException(status_code=401, detail="X-API-Key tidak valid.")


# =============================================================================
# 5 API INTERNAL LAB UJI DATAINS (KOMPATIBEL + PERBAIKAN KEAMANAN & UX)
# =============================================================================
class LoginBody(BaseModel):
    username: str = ""
    password: str = ""


@app.get("/health", tags=["System"])
def health():
    return {"status": "ok", "service": "lab_uji_iku_mandiri"}


@app.post("/api/login", tags=["Lab Uji Internal API"])
def api_login(body: LoginBody, response: Response):
    u = body.username.strip()
    p = body.password.strip()
    if not u or not p:
        return JSONResponse(status_code=400, content={"error": "Username dan password wajib diisi."})
    if u != ADMIN_USER or p != ADMIN_PASS:
        return JSONResponse(status_code=401, content={"error": "Username atau password salah."})
    token = create_session_token(u)
    response.set_cookie(
        key="lab_session", value=token, httponly=True, samesite="lax", max_age=60 * 60 * 8, path="/"
    )
    return {"ok": True, "user": u}


@app.post("/api/logout", tags=["Lab Uji Internal API"])
def api_logout(response: Response, lab_session: Optional[str] = Cookie(default=None)):
    response.delete_cookie("lab_session", path="/")
    return {"ok": True}


@app.get("/api/sistem", tags=["Lab Uji Internal API"])
def api_sistem(request: Request, lab_session: Optional[str] = Cookie(default=None)):
    check_auth(lab_session)
    base_url = str(request.base_url).rstrip("/")
    host_display = request.url.hostname or "127.0.0.1"
    port_display = request.url.port or (443 if request.url.scheme == "https" else 80)

    m_siakad, t_siakad = query_db_tables("siakad")
    m_simpeg, t_simpeg = query_db_tables("simpeg")
    m_keu, t_keu = query_db_tables("keuangan")
    m_lppm, t_lppm = query_db_tables("lppm_mbkm")
    m_dwh, t_dwh = query_db_tables("agregat_iku")

    sistem = [
        {
            "id": "siakad", "nama": "SIAKAD (Sumber 1)", "tipe": m_siakad,
            "iku": "IKU 1, Penyebut IKU 2 & 3", "hidup": len(t_siakad) > 0,
            "host": MYSQL_HOST if m_siakad.startswith("MySQL") else "Embedded SQLite",
            "port": MYSQL_PORT if m_siakad.startswith("MySQL") else "-",
            "db": "siakad", "user": RO_USER, "sandi": RO_PASS, "jumlah_item": len(t_siakad),
        },
        {
            "id": "simpeg", "nama": "SIMPEG / SDM (Sumber 2)", "tipe": m_simpeg,
            "iku": "IKU 4, IKU 8, Penyebut IKU 5", "hidup": len(t_simpeg) > 0,
            "host": PG_HOST if m_simpeg.startswith("PostgreSQL") else "Embedded SQLite",
            "port": PG_PORT if m_simpeg.startswith("PostgreSQL") else "-",
            "db": "simpeg", "user": RO_USER, "sandi": RO_PASS, "jumlah_item": len(t_simpeg),
        },
        {
            "id": "keuangan", "nama": "Keuangan & Audit (Sumber 3)", "tipe": m_keu,
            "iku": "IKU 9 & IKU 11.1 (WTP)", "hidup": len(t_keu) > 0,
            "host": PG_HOST if m_keu.startswith("PostgreSQL") else "Embedded SQLite",
            "port": PG_PORT if m_keu.startswith("PostgreSQL") else "-",
            "db": "keuangan", "user": RO_USER, "sandi": RO_PASS, "jumlah_item": len(t_keu),
        },
        {
            "id": "lppm_mbkm", "nama": "LPPM, Mitra & MBKM (Sumber 4)", "tipe": m_lppm,
            "iku": "IKU 3, IKU 5 & IKU 7 (SDGs)", "hidup": len(t_lppm) > 0,
            "host": MYSQL_HOST if m_lppm.startswith("MySQL") else "Embedded SQLite",
            "port": MYSQL_PORT if m_lppm.startswith("MySQL") else "-",
            "db": "lppm_mbkm", "user": RO_USER, "sandi": RO_PASS, "jumlah_item": len(t_lppm),
        },
        {
            "id": "excel", "nama": "Excel Tracer, ZI & SAKIP (Sumber 5)", "tipe": "Spreadsheet (.xlsx)",
            "iku": "IKU 2, IKU 10 & IKU 11.2", "hidup": (DATA_DIR / "excel" / "tracer_study_alumni.xlsx").exists(),
            "host": "data/excel/", "port": "-", "db": "2 Workbook (3 Sheet)",
            "user": "Read-Only File", "sandi": "-", "jumlah_item": 3,
        },
        {
            "id": "feeder", "nama": "Neo Feeder PDDikti (Sumber 6A)", "tipe": "Web Service JSON-RPC & REST",
            "iku": "Cross-check IKU 1, 2, 4, 7", "hidup": True,
            "host": host_display, "port": port_display, "db": "/ws/live2.php",
            "user": FEEDER_USER, "sandi": FEEDER_PASS, "jumlah_item": 6,
            "public_url": f"{base_url}/ws/live2.php",
        },
        {
            "id": "api", "nama": "API SINTA & Anjani (Sumber 6B)", "tipe": "REST API (JSON)",
            "iku": "IKU 6 (Scopus/WoS) & IKU 11.3", "hidup": (DATA_DIR / "json" / "api_sinta_scopus_wos.json").exists(),
            "host": host_display, "port": port_display, "db": "/v1/*",
            "user": "X-API-Key", "sandi": API_KEY, "jumlah_item": 5,
            "public_url": f"{base_url}/v1/ringkasan",
        },
        {
            "id": "agregat_iku", "nama": "Data Warehouse Agregat 11 IKU", "tipe": m_dwh,
            "iku": "Ringkasan & 11 Detail IKU 2025", "hidup": len(t_dwh) > 0,
            "host": "data/sqlite/", "port": "-", "db": "dwh_11_iku_2025.sqlite",
            "user": "Read-Only Datamart", "sandi": "-", "jumlah_item": len(t_dwh),
        },
    ]
    return {"ok": True, "total_aktif": sum(1 for x in sistem if x["hidup"]), "total_sistem": len(sistem), "sistem": sistem}


@app.get("/api/tabel", tags=["Lab Uji Internal API"])
def api_tabel(s: str = Query(...), lab_session: Optional[str] = Cookie(default=None)):
    check_auth(lab_session)
    if s in ("siakad", "simpeg", "keuangan", "lppm_mbkm", "agregat_iku"):
        mode, tables = query_db_tables(s)
        return {"ok": True, "sumber": s, "mode": mode, "items": tables}
    if s == "excel":
        return {"ok": True, "sumber": s, "mode": "Spreadsheet Excel (.xlsx)", "items": [
            "tracer_study_alumni", "usulan_zona_integritas", "evaluasi_sakip"
        ]}
    if s == "feeder":
        return {"ok": True, "sumber": s, "mode": "Neo Feeder Web Service", "items": [
            "GetProfilPT", "GetProdi", "GetListMahasiswa", "GetListMahasiswaLulusDO", "GetListDosen", "GetListPenugasanDosen"
        ]}
    if s == "api":
        return {"ok": True, "sumber": s, "mode": "REST API (JSON)", "items": [
            "/v1/ringkasan", "/v1/penulis", "/v1/publikasi", "/v1/anjani/laporan", "/v1/iku/agregat"
        ]}
    raise HTTPException(status_code=404, detail="Sumber data tidak dikenal.")


@app.get("/api/isi", tags=["Lab Uji Internal API"])
def api_isi(
    s: str = Query(...),
    t: str = Query(...),
    limit: int = Query(default=200, ge=1, le=2000),
    lab_session: Optional[str] = Cookie(default=None),
):
    check_auth(lab_session)
    if s in ("siakad", "simpeg", "keuangan", "lppm_mbkm", "agregat_iku"):
        return query_db_rows(s, t, limit=limit)
    if s == "excel":
        if t == "tracer_study_alumni":
            return read_excel_sheet("tracer_study_alumni.xlsx", "tracer_study_alumni", limit=limit)
        if t in ("usulan_zona_integritas", "evaluasi_sakip"):
            return read_excel_sheet("tata_kelola_zi_sakip.xlsx", t, limit=limit)
        raise HTTPException(status_code=404, detail="Sheet Excel tidak ditemukan.")
    if s == "feeder":
        res = execute_feeder_action(t, limit=limit, offset=0)
        rows = res["data"]
        cols = list(rows[0].keys()) if rows else []
        return {"mode": "Neo Feeder Web Service", "total_rows": len(rows), "shown_rows": len(rows), "columns": cols, "rows": rows}
    if s == "api":
        if t == "/v1/ringkasan":
            ring = compute_sinta_ringkasan()
            rows = [{"indikator": k, "nilai": json.dumps(v, ensure_ascii=False) if isinstance(v, dict) else v} for k, v in ring.items()]
            return {"mode": "REST API (JSON)", "total_rows": len(rows), "shown_rows": len(rows), "columns": ["indikator", "nilai"], "rows": rows}
        if t == "/v1/penulis":
            rows = compute_sinta_penulis()[:limit]
            return {"mode": "REST API (JSON)", "total_rows": len(rows), "shown_rows": len(rows), "columns": list(rows[0].keys()), "rows": rows}
        if t == "/v1/publikasi":
            data = load_json_file("api_sinta_scopus_wos.json")["data"]
            rows = data[:limit]
            return {"mode": "REST API (JSON)", "total_rows": len(data), "shown_rows": len(rows), "columns": list(rows[0].keys()), "rows": rows}
        if t == "/v1/anjani/laporan":
            data = load_json_file("api_anjani_integritas.json")["data"]
            return {"mode": "REST API (JSON)", "total_rows": len(data), "shown_rows": len(data), "columns": list(data[0].keys()), "rows": data}
        if t == "/v1/iku/agregat":
            data = load_json_file("agregat_11_iku_ringkasan.json")["ringkasan_iku"]
            return {"mode": "REST API (JSON)", "total_rows": len(data), "shown_rows": len(data), "columns": list(data[0].keys()), "rows": data}
        raise HTTPException(status_code=404, detail="Endpoint API tidak ditemukan.")
    raise HTTPException(status_code=404, detail="Sumber tidak dikenal.")


# =============================================================================
# ENDPOINT PUBLIK: REST API SINTA, ANJANI & AGREGAT IKU (/v1/*)
# Siap disambungkan ke `157-66-9-30.sslip.io/superadmin/sumber-data` (REST API)
# =============================================================================
def compute_sinta_ringkasan():
    payload = load_json_file("api_sinta_scopus_wos.json")
    pubs = payload["data"]
    scopus = [p for p in pubs if p["terindeks_scopus_wos"]]
    bd = round(sum(p["bobot_dasar"] for p in scopus), 4)
    bk = round(sum(p["bonus_kolaborasi"] for p in scopus), 4)
    tot = round(bd + bk, 4)
    dist = defaultdict(int)
    for p in pubs:
        dist[p["kuartil"]] += 1
    return {
        "source": payload["source"],
        "tahun_pelaporan": payload["tahun_pelaporan"],
        "total_publikasi": len(pubs),
        "total_scopus_wos": len(scopus),
        "total_kolaborasi_internasional": sum(1 for p in scopus if p["kolaborasi_internasional"]),
        "nilai_bobot_dasar": bd,
        "nilai_bonus_kolaborasi": bk,
        "total_nilai_bobot_iku6": tot,
        "persentase_iku6": round((tot / len(pubs)) * 100.0, 2) if pubs else 0.0,
        "distribusi_kuartil": dict(dist),
    }


def compute_sinta_penulis():
    pubs = load_json_file("api_sinta_scopus_wos.json")["data"]
    agg = {}
    for p in pubs:
        sid = p["id_sdm_penulis"]
        if sid not in agg:
            agg[sid] = {"id_sdm": sid, "nuptk": p["nuptk_penulis"], "total_publikasi": 0, "publikasi_scopus_wos": 0, "kolaborasi_internasional": 0, "total_bobot_iku6": 0.0}
        agg[sid]["total_publikasi"] += 1
        if p["terindeks_scopus_wos"]:
            agg[sid]["publikasi_scopus_wos"] += 1
        if p["kolaborasi_internasional"]:
            agg[sid]["kolaborasi_internasional"] += 1
        agg[sid]["total_bobot_iku6"] = round(agg[sid]["total_bobot_iku6"] + p["total_bobot"], 4)
    return sorted(agg.values(), key=lambda x: x["total_bobot_iku6"], reverse=True)


@app.get("/v1/ringkasan", tags=["Public REST API (SINTA / Anjani / IKU)"])
def pub_sinta_ringkasan(x_api_key: Optional[str] = Header(default=None)):
    verify_api_key(x_api_key)
    return compute_sinta_ringkasan()


@app.get("/v1/penulis", tags=["Public REST API (SINTA / Anjani / IKU)"])
def pub_sinta_penulis(limit: int = 100, offset: int = 0, x_api_key: Optional[str] = Header(default=None)):
    verify_api_key(x_api_key)
    items = compute_sinta_penulis()
    return {"total_penulis": len(items), "data": items[offset:offset + limit]}


@app.get("/v1/publikasi", tags=["Public REST API (SINTA / Anjani / IKU)"])
def pub_sinta_publikasi(kuartil: Optional[str] = None, limit: int = 200, offset: int = 0, x_api_key: Optional[str] = Header(default=None)):
    verify_api_key(x_api_key)
    data = load_json_file("api_sinta_scopus_wos.json")["data"]
    if kuartil:
        data = [p for p in data if p["kuartil"].lower() == kuartil.lower()]
    return {"total": len(data), "data": data[offset:offset + limit]}


@app.get("/v1/anjani/laporan", tags=["Public REST API (SINTA / Anjani / IKU)"])
def pub_anjani(status_verifikasi: Optional[str] = None, x_api_key: Optional[str] = Header(default=None)):
    verify_api_key(x_api_key)
    payload = load_json_file("api_anjani_integritas.json")
    data = payload["data"]
    if status_verifikasi:
        data = [d for d in data if d["status_verifikasi"].lower() == status_verifikasi.lower()]
    return {
        "total_tiket_masuk": len(payload["data"]),
        "total_terverifikasi_iku11_3": sum(1 for d in payload["data"] if d["status_verifikasi"] == "Terverifikasi"),
        "data": data,
    }


@app.get("/v1/iku/agregat", tags=["Public REST API (SINTA / Anjani / IKU)"])
def pub_iku_agregat(x_api_key: Optional[str] = Header(default=None)):
    verify_api_key(x_api_key)
    return load_json_file("agregat_11_iku_ringkasan.json")


@app.get("/v1/iku/detail/{tabel}", tags=["Public REST API (SINTA / Anjani / IKU)"])
def pub_iku_detail(tabel: str, limit: int = 200, x_api_key: Optional[str] = Header(default=None)):
    verify_api_key(x_api_key)
    res = query_db_rows("agregat_iku", tabel, limit=limit)
    return {"sumber": "Data Warehouse Agregat 11 IKU", "tabel": tabel, "total": res["total_rows"], "data": res["rows"]}


# =============================================================================
# ENDPOINT PUBLIK REST API UNTUK 5 SUMBER LAINNYA (SIAKAD, SIMPEG, KEUANGAN, LPPM, EXCEL)
# Memungkinkan SELURUH 8 kartu ditarik langsung ke `157-66-9-30.sslip.io/superadmin/sumber-data`
# =============================================================================
@app.get("/v1/siakad/program-studi", tags=["Public REST API — Sumber 1 (SIAKAD)"])
def pub_siakad_prodi(limit: int = 200, x_api_key: Optional[str] = Header(default=None)):
    verify_api_key(x_api_key)
    res = query_db_rows("siakad", "program_studi", limit=limit)
    return {"sumber": "SIAKAD (Sumber 1)", "tabel": "program_studi", "total": res["total_rows"], "data": res["rows"]}


@app.get("/v1/siakad/mahasiswa", tags=["Public REST API — Sumber 1 (SIAKAD)"])
def pub_siakad_mhs(limit: int = 2000, x_api_key: Optional[str] = Header(default=None)):
    verify_api_key(x_api_key)
    res = query_db_rows("siakad", "mahasiswa", limit=limit)
    return {"sumber": "SIAKAD (Sumber 1)", "tabel": "mahasiswa", "total": res["total_rows"], "data": res["rows"]}


@app.get("/v1/siakad/lulusan", tags=["Public REST API — Sumber 1 (SIAKAD)"])
def pub_siakad_lulusan(limit: int = 500, x_api_key: Optional[str] = Header(default=None)):
    verify_api_key(x_api_key)
    res = query_db_rows("siakad", "lulusan_periode", limit=limit)
    return {"sumber": "SIAKAD (Sumber 1)", "tabel": "lulusan_periode", "total": res["total_rows"], "data": res["rows"]}


@app.get("/v1/simpeg/dosen", tags=["Public REST API — Sumber 2 (SIMPEG)"])
def pub_simpeg_dosen(limit: int = 500, x_api_key: Optional[str] = Header(default=None)):
    verify_api_key(x_api_key)
    res = query_db_rows("simpeg", "dosen_sdm", limit=limit)
    return {"sumber": "SIMPEG / SDM (Sumber 2)", "tabel": "dosen_sdm", "total": res["total_rows"], "data": res["rows"]}


@app.get("/v1/simpeg/rekognisi", tags=["Public REST API — Sumber 2 (SIMPEG)"])
def pub_simpeg_rekognisi(limit: int = 500, x_api_key: Optional[str] = Header(default=None)):
    verify_api_key(x_api_key)
    res = query_db_rows("simpeg", "rekognisi_internasional", limit=limit)
    return {"sumber": "SIMPEG / SDM (Sumber 2)", "tabel": "rekognisi_internasional", "total": res["total_rows"], "data": res["rows"]}


@app.get("/v1/simpeg/kebijakan", tags=["Public REST API — Sumber 2 (SIMPEG)"])
def pub_simpeg_kebijakan(limit: int = 500, x_api_key: Optional[str] = Header(default=None)):
    verify_api_key(x_api_key)
    res = query_db_rows("simpeg", "keterlibatan_kebijakan", limit=limit)
    return {"sumber": "SIMPEG / SDM (Sumber 2)", "tabel": "keterlibatan_kebijakan", "total": res["total_rows"], "data": res["rows"]}


@app.get("/v1/keuangan/pendapatan", tags=["Public REST API — Sumber 3 (Keuangan)"])
def pub_keuangan_pendapatan(limit: int = 200, x_api_key: Optional[str] = Header(default=None)):
    verify_api_key(x_api_key)
    res = query_db_rows("keuangan", "realisasi_pendapatan", limit=limit)
    return {"sumber": "Keuangan & Audit (Sumber 3)", "tabel": "realisasi_pendapatan", "total": res["total_rows"], "data": res["rows"]}


@app.get("/v1/keuangan/audit", tags=["Public REST API — Sumber 3 (Keuangan)"])
def pub_keuangan_audit(limit: int = 100, x_api_key: Optional[str] = Header(default=None)):
    verify_api_key(x_api_key)
    res = query_db_rows("keuangan", "opini_audit_keuangan", limit=limit)
    return {"sumber": "Keuangan & Audit (Sumber 3)", "tabel": "opini_audit_keuangan", "total": res["total_rows"], "data": res["rows"]}


@app.get("/v1/lppm/mbkm", tags=["Public REST API — Sumber 4 (LPPM & MBKM)"])
def pub_lppm_mbkm(limit: int = 500, x_api_key: Optional[str] = Header(default=None)):
    verify_api_key(x_api_key)
    res = query_db_rows("lppm_mbkm", "kegiatan_prestasi_mahasiswa", limit=limit)
    return {"sumber": "LPPM, Mitra & MBKM (Sumber 4)", "tabel": "kegiatan_prestasi_mahasiswa", "total": res["total_rows"], "data": res["rows"]}


@app.get("/v1/lppm/mitra", tags=["Public REST API — Sumber 4 (LPPM & MBKM)"])
def pub_lppm_mitra(limit: int = 200, x_api_key: Optional[str] = Header(default=None)):
    verify_api_key(x_api_key)
    res = query_db_rows("lppm_mbkm", "kerja_sama_mitra", limit=limit)
    return {"sumber": "LPPM, Mitra & MBKM (Sumber 4)", "tabel": "kerja_sama_mitra", "total": res["total_rows"], "data": res["rows"]}


@app.get("/v1/lppm/luaran", tags=["Public REST API — Sumber 4 (LPPM & MBKM)"])
def pub_lppm_luaran(limit: int = 500, x_api_key: Optional[str] = Header(default=None)):
    verify_api_key(x_api_key)
    res = query_db_rows("lppm_mbkm", "luaran_kerja_sama", limit=limit)
    return {"sumber": "LPPM, Mitra & MBKM (Sumber 4)", "tabel": "luaran_kerja_sama", "total": res["total_rows"], "data": res["rows"]}


@app.get("/v1/lppm/sdgs", tags=["Public REST API — Sumber 4 (LPPM & MBKM)"])
def pub_lppm_sdgs(limit: int = 500, x_api_key: Optional[str] = Header(default=None)):
    verify_api_key(x_api_key)
    res = query_db_rows("lppm_mbkm", "program_tridharma_sdgs", limit=limit)
    return {"sumber": "LPPM, Mitra & MBKM (Sumber 4)", "tabel": "program_tridharma_sdgs", "total": res["total_rows"], "data": res["rows"]}


@app.get("/v1/excel/tracer-study", tags=["Public REST API — Sumber 5 (Excel)"])
def pub_excel_tracer(limit: int = 500, x_api_key: Optional[str] = Header(default=None)):
    verify_api_key(x_api_key)
    res = read_excel_sheet("tracer_study_alumni.xlsx", "tracer_study_alumni", limit=limit)
    return {"sumber": "Excel Tracer, ZI & SAKIP (Sumber 5)", "sheet": "tracer_study_alumni", "total": res["total_rows"], "data": res["rows"]}


@app.get("/v1/excel/zona-integritas", tags=["Public REST API — Sumber 5 (Excel)"])
def pub_excel_zi(limit: int = 100, x_api_key: Optional[str] = Header(default=None)):
    verify_api_key(x_api_key)
    res = read_excel_sheet("tata_kelola_zi_sakip.xlsx", "usulan_zona_integritas", limit=limit)
    return {"sumber": "Excel Tracer, ZI & SAKIP (Sumber 5)", "sheet": "usulan_zona_integritas", "total": res["total_rows"], "data": res["rows"]}


@app.get("/v1/excel/sakip", tags=["Public REST API — Sumber 5 (Excel)"])
def pub_excel_sakip(limit: int = 100, x_api_key: Optional[str] = Header(default=None)):
    verify_api_key(x_api_key)
    res = read_excel_sheet("tata_kelola_zi_sakip.xlsx", "evaluasi_sakip", limit=limit)
    return {"sumber": "Excel Tracer, ZI & SAKIP (Sumber 5)", "sheet": "evaluasi_sakip", "total": res["total_rows"], "data": res["rows"]}


# =============================================================================
# ENDPOINT PUBLIK: MOCK NEO FEEDER PDDIKTI (POST /ws/live2.php & GET /Get*)
# Siap disambungkan ke `157-66-9-30.sslip.io/superadmin/sumber-data` (Neo Feeder)
# =============================================================================
def execute_feeder_action(act: str, limit: int = 100, offset: int = 0):
    if act == "GetProfilPT":
        return {"error_code": 0, "error_desc": "", "data": [load_json_file("api_feeder_pddikti_summary.json")]}
    if act == "GetProdi":
        return {"error_code": 0, "error_desc": "", "data": query_db_rows("siakad", "program_studi", limit=limit)["rows"]}
    if act == "GetListMahasiswa":
        return {"error_code": 0, "error_desc": "", "data": query_db_rows("siakad", "mahasiswa", limit=limit)["rows"]}
    if act == "GetListMahasiswaLulusDO":
        rows = [r for r in query_db_rows("siakad", "mahasiswa", limit=2000)["rows"] if r.get("status_studi") in ("Lulus Tepat Waktu", "Lulus Terlambat", "DO", "Pindah")]
        return {"error_code": 0, "error_desc": "", "data": rows[offset:offset + limit]}
    if act == "GetListDosen":
        return {"error_code": 0, "error_desc": "", "data": query_db_rows("simpeg", "dosen_sdm", limit=limit)["rows"]}
    if act == "GetListPenugasanDosen":
        return {"error_code": 0, "error_desc": "", "data": query_db_rows("simpeg", "keterlibatan_kebijakan", limit=limit)["rows"]}
    raise HTTPException(status_code=400, detail=f"Action Neo Feeder tidak dikenal: {act}")


class FeederBody(BaseModel):
    act: str
    username: Optional[str] = None
    password: Optional[str] = None
    token: Optional[str] = None
    limit: int = 100
    offset: int = 0


@app.post("/ws/live2.php", tags=["Public Neo Feeder PDDikti"])
def feeder_ws(req: FeederBody):
    if req.act == "GetToken":
        if req.username == FEEDER_USER and req.password == FEEDER_PASS:
            return {"error_code": 0, "error_desc": "", "data": {"token": FEEDER_TOKEN}}
        return {"error_code": 100, "error_desc": "Username atau password Feeder salah", "data": {}}
    if req.token != FEEDER_TOKEN:
        return {"error_code": 106, "error_desc": "Token tidak valid", "data": []}
    return execute_feeder_action(req.act, req.limit, req.offset)


@app.get("/GetProfilPT", tags=["Public Neo Feeder PDDikti"])
def rest_profil_pt():
    return execute_feeder_action("GetProfilPT")


@app.get("/GetProdi", tags=["Public Neo Feeder PDDikti"])
def rest_prodi(limit: int = 100):
    return execute_feeder_action("GetProdi", limit=limit)


@app.get("/GetListMahasiswa", tags=["Public Neo Feeder PDDikti"])
def rest_mhs(limit: int = 100):
    return execute_feeder_action("GetListMahasiswa", limit=limit)


@app.get("/GetListMahasiswaLulusDO", tags=["Public Neo Feeder PDDikti"])
def rest_mhs_lulus_do(limit: int = 100):
    return execute_feeder_action("GetListMahasiswaLulusDO", limit=limit)


@app.get("/GetListDosen", tags=["Public Neo Feeder PDDikti"])
def rest_dosen(limit: int = 100):
    return execute_feeder_action("GetListDosen", limit=limit)


@app.get("/GetListPenugasanDosen", tags=["Public Neo Feeder PDDikti"])
def rest_penugasan(limit: int = 100):
    return execute_feeder_action("GetListPenugasanDosen", limit=limit)


# =============================================================================
# FRONTEND EXPLORER & CUSTOM HTTP 404 HANDLER
# =============================================================================
@app.get("/", response_class=HTMLResponse, include_in_schema=False)
def serve_home():
    return HTMLResponse(content=(STATIC_DIR / "index.html").read_text(encoding="utf-8"))


@app.exception_handler(404)
async def custom_404_handler(request: Request, exc):
    if request.url.path.startswith(("/api/", "/v1/", "/ws/")):
        return JSONResponse(status_code=404, content={"error": "Endpoint tidak ditemukan."})
    html = """
    <!doctype html><html lang="id"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
    <title>404 — Halaman Tidak Ditemukan | Lab Uji Sumber Data 11 IKU</title>
    <style>body{font-family:system-ui,-apple-system,sans-serif;background:#f4f6f8;color:#1e293b;display:flex;min-height:100vh;align-items:center;justify-content:center;margin:0}
    .box{background:#fff;padding:32px;border-radius:12px;border:1px solid #e2e8f0;max-width:440px;text-align:center;box-shadow:0 4px 20px rgba(0,0,0,.05)}
    h1{color:#004d33;margin:0 0 8px;font-size:44px}p{color:#475569;margin:0 0 20px}
    a{display:inline-block;background:#004d33;color:#fff;text-decoration:none;padding:10px 18px;border-radius:8px;font-weight:600}</style></head>
    <body><div class="box"><h1>404</h1><p>Halaman yang Anda tuju tidak ditemukan pada Lab Uji Sumber Data 11 IKU.</p><a href="/">← Kembali ke Beranda</a></div></body></html>
    """
    return HTMLResponse(content=html, status_code=404)
